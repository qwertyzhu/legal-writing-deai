#!/usr/bin/env python3
"""Generate Microsoft Word native Track Changes (.docx redlines) for De-AI legal revisions.

Operates directly on the original `.docx` OOXML (`word/document.xml`) via `lxml` so
existing typography, styles, margins, headers/footers, and table layouts stay intact.

Two ways to supply revisions:
  1. Explicit paragraph map (`--edits-json edits.json`): 100% deterministic mapping
     `[{"paragraph_index": 2, "revised_text": "..."}]` (use `--dump-paragraphs` first).
  2. Revised text/markdown/docx file (`revised_input`): aligns non-empty paragraphs
     against the original editable paragraphs and emits character-level `<w:del>` /
     `<w:ins>` revisions (plus whole-paragraph delete/insert when paragraph counts differ).

Built-in bidirectional integrity verification guarantees:
  - Rejecting all revisions in `redline.docx` == original `.docx` text
  - Accepting all revisions in `redline.docx` == expected revised text (== `clean.docx`)
  - Every `<w:ins>` / `<w:del>` has a unique `w:id`, valid `w:author`, and ISO-8601 `w:date`
"""

from __future__ import annotations

import argparse
from copy import deepcopy
from datetime import datetime, timezone
from difflib import SequenceMatcher
import json
from pathlib import Path
import re
import sys
import zipfile

try:
    from lxml import etree
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "docx_track_changes.py requires `lxml`. Install with: python -m pip install lxml"
    ) from exc


W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_URI = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_URI}}}"
XML_SPACE = f"{{{XML_URI}}}space"
SAFE_XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)


def _parse_xml(xml_bytes: bytes) -> etree._Element:
    return etree.fromstring(xml_bytes, parser=SAFE_XML_PARSER)

# Elements inside a paragraph that signal complex structure we refuse to mutate silently.
UNSAFE_PARA_TAGS = {
    f"{W}ins",
    f"{W}del",
    f"{W}moveFrom",
    f"{W}moveTo",
    f"{W}fldChar",
    f"{W}instrText",
    f"{W}fldSimple",
    f"{W}hyperlink",
    f"{W}drawing",
    f"{W}pict",
    f"{W}object",
    f"{W}commentRangeStart",
    f"{W}commentRangeEnd",
    f"{W}commentReference",
    f"{W}footnoteReference",
    f"{W}endnoteReference",
    f"{W}tab",
    f"{W}br",
    f"{W}cr",
}


class TrackChangesError(ValueError):
    """Raised when DOCX redline generation or verification fails."""


# ---------------------------------------------------------------------------
# Paragraph discovery & text extraction
# ---------------------------------------------------------------------------


def _is_merged_or_nested_table(tbl: etree._Element) -> bool:
    for elem in tbl.iter():
        if elem is not tbl and elem.tag == f"{W}tbl":
            return True
        if elem.tag in (f"{W}gridSpan", f"{W}vMerge"):
            return True
    return False


def iter_editable_paragraphs(doc_root: etree._Element) -> list[tuple[etree._Element, str]]:
    """Return top-level body paragraphs and simple (non-merged, non-nested) table cell paragraphs."""
    body = doc_root.find(f"{W}body")
    if body is None:
        raise TrackChangesError("word/document.xml is missing <w:body>")
    found: list[tuple[etree._Element, str]] = []
    for child in body:
        if child.tag == f"{W}p":
            found.append((child, "body"))
        elif child.tag == f"{W}tbl":
            if _is_merged_or_nested_table(child):
                continue
            for tc in child.findall(f".//{W}tc"):
                for p in tc.findall(f"{W}p"):
                    found.append((p, "table_cell"))
    return found


def paragraph_unsafe_reasons(p: etree._Element) -> list[str]:
    reasons: set[str] = set()
    for elem in p.iter():
        if elem.tag in UNSAFE_PARA_TAGS:
            local = etree.QName(elem.tag).localname
            reasons.add(local)
    return sorted(reasons)


def extract_paragraph_text(p: etree._Element, mode: str = "current") -> str:
    """Extract paragraph text under mode: 'current', 'accept_all', or 'reject_all'."""
    buf: list[str] = []

    def walk(node: etree._Element) -> None:
        tag = node.tag
        if tag == f"{W}del":
            if mode == "reject_all":
                for sub in node:
                    walk(sub)
            return
        if tag == f"{W}ins":
            if mode in ("current", "accept_all"):
                for sub in node:
                    walk(sub)
            return
        if tag == f"{W}t" and node.text:
            buf.append(node.text)
            return
        if tag == f"{W}delText" and node.text:
            if mode == "reject_all":
                buf.append(node.text)
            return
        if tag == f"{W}tab":
            buf.append("\t")
            return
        if tag in (f"{W}br", f"{W}cr"):
            buf.append("\n")
            return
        for sub in node:
            walk(sub)

    walk(p)
    return "".join(buf)


def extract_document_paragraphs(docx_path: Path, mode: str = "current") -> list[str]:
    """Extract all paragraphs (body + all tables) in document order for full-doc integrity checks."""
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = _parse_xml(zf.read("word/document.xml"))
    body = root.find(f"{W}body")
    if body is None:
        return []
    out: list[str] = []
    for p in body.iter(f"{W}p"):
        # Paragraph deletion / insertion markers on paragraph properties
        ppr = p.find(f"{W}pPr")
        p_rpr = ppr.find(f"{W}rPr") if ppr is not None else None
        p_is_deleted = p_rpr is not None and p_rpr.find(f"{W}del") is not None
        p_is_inserted = p_rpr is not None and p_rpr.find(f"{W}ins") is not None
        if mode == "accept_all" and p_is_deleted:
            continue
        if mode == "reject_all" and p_is_inserted:
            continue
        out.append(extract_paragraph_text(p, mode=mode))
    return out


# ---------------------------------------------------------------------------
# Run-level formatting preservation & diff emission
# ---------------------------------------------------------------------------


def _serialize_rpr(rpr: etree._Element | None) -> bytes:
    if rpr is None:
        return b""
    return etree.tostring(rpr, encoding="utf-8")


def _extract_char_styles(p: etree._Element) -> tuple[str, list[etree._Element | None]]:
    chars: list[str] = []
    styles: list[etree._Element | None] = []
    for child in p:
        if child.tag != f"{W}r":
            continue
        rpr = child.find(f"{W}rPr")
        for sub in child:
            if sub.tag == f"{W}t" and sub.text:
                for ch in sub.text:
                    chars.append(ch)
                    styles.append(deepcopy(rpr) if rpr is not None else None)
    return "".join(chars), styles


def _make_run(text: str, rpr: etree._Element | None, *, deleted: bool = False) -> etree._Element:
    r = etree.Element(f"{W}r")
    if rpr is not None:
        r.append(deepcopy(rpr))
    t = etree.SubElement(r, f"{W}delText" if deleted else f"{W}t")
    if text != text.strip() or "  " in text or deleted:
        t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def _group_styled_runs(
    text: str, styles: list[etree._Element | None], *, deleted: bool = False
) -> list[etree._Element]:
    if not text:
        return []
    runs: list[etree._Element] = []
    start = 0
    prev_key = _serialize_rpr(styles[0])
    for idx in range(1, len(text)):
        key = _serialize_rpr(styles[idx])
        if key != prev_key:
            runs.append(_make_run(text[start:idx], styles[start], deleted=deleted))
            start = idx
            prev_key = key
    runs.append(_make_run(text[start:], styles[start], deleted=deleted))
    return runs


def _next_revision_id(root: etree._Element) -> int:
    max_id = 0
    for elem in root.iter():
        val = elem.get(f"{W}id")
        if val is not None and val.isdigit():
            max_id = max(max_id, int(val))
    return max_id + 1


def _apply_paragraph_redline(
    p: etree._Element,
    new_text: str,
    *,
    author: str,
    iso_date: str,
    id_counter: list[int],
    clean_mode: bool = False,
) -> tuple[int, int]:
    """Mutate `<w:p>` in place with native `<w:del>`/`<w:ins>` (or clean runs). Returns (del_ops, ins_ops)."""
    orig_text, orig_styles = _extract_char_styles(p)
    if orig_text == new_text:
        return (0, 0)

    default_style = orig_styles[0] if orig_styles else None
    ppr = p.find(f"{W}pPr")
    bookmarks = [
        child for child in list(p) if child.tag in (f"{W}bookmarkStart", f"{W}bookmarkEnd")
    ]

    for child in list(p):
        p.remove(child)
    if ppr is not None:
        p.append(ppr)
    for bm in bookmarks:
        p.append(bm)

    matcher = SequenceMatcher(None, orig_text, new_text, autojunk=False)
    del_ops = 0
    ins_ops = 0

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for run in _group_styled_runs(orig_text[i1:i2], orig_styles[i1:i2], deleted=False):
                p.append(run)
        elif tag in ("delete", "replace"):
            if not clean_mode:
                del_el = etree.Element(f"{W}del")
                del_el.set(f"{W}id", str(id_counter[0]))
                id_counter[0] += 1
                del_el.set(f"{W}author", author)
                del_el.set(f"{W}date", iso_date)
                for run in _group_styled_runs(orig_text[i1:i2], orig_styles[i1:i2], deleted=True):
                    del_el.append(run)
                p.append(del_el)
                del_ops += 1
            if tag == "replace":
                ins_style = (
                    orig_styles[i1]
                    if i1 < len(orig_styles)
                    else (orig_styles[i1 - 1] if i1 > 0 else default_style)
                )
                ins_text = new_text[j1:j2]
                if clean_mode:
                    p.append(_make_run(ins_text, ins_style, deleted=False))
                else:
                    ins_el = etree.Element(f"{W}ins")
                    ins_el.set(f"{W}id", str(id_counter[0]))
                    id_counter[0] += 1
                    ins_el.set(f"{W}author", author)
                    ins_el.set(f"{W}date", iso_date)
                    ins_el.append(_make_run(ins_text, ins_style, deleted=False))
                    p.append(ins_el)
                    ins_ops += 1
        elif tag == "insert":
            ins_style = (
                orig_styles[i1 - 1]
                if i1 > 0 and orig_styles
                else (orig_styles[i1] if i1 < len(orig_styles) else default_style)
            )
            ins_text = new_text[j1:j2]
            if clean_mode:
                p.append(_make_run(ins_text, ins_style, deleted=False))
            else:
                ins_el = etree.Element(f"{W}ins")
                ins_el.set(f"{W}id", str(id_counter[0]))
                id_counter[0] += 1
                ins_el.set(f"{W}author", author)
                ins_el.set(f"{W}date", iso_date)
                ins_el.append(_make_run(ins_text, ins_style, deleted=False))
                p.append(ins_el)
                ins_ops += 1

    return (del_ops, ins_ops)


def _mark_paragraph_deleted(
    p: etree._Element,
    *,
    author: str,
    iso_date: str,
    id_counter: list[int],
    clean_mode: bool = False,
) -> int:
    if clean_mode:
        parent = p.getparent()
        if parent is not None:
            parent.remove(p)
        return 1
    orig_text, orig_styles = _extract_char_styles(p)
    ppr = p.find(f"{W}pPr")
    if ppr is None:
        ppr = etree.Element(f"{W}pPr")
        p.insert(0, ppr)
    p_rpr = ppr.find(f"{W}rPr")
    if p_rpr is None:
        p_rpr = etree.SubElement(ppr, f"{W}rPr")
    p_del = etree.SubElement(p_rpr, f"{W}del")
    p_del.set(f"{W}id", str(id_counter[0]))
    id_counter[0] += 1
    p_del.set(f"{W}author", author)
    p_del.set(f"{W}date", iso_date)

    bookmarks = [
        child for child in list(p) if child.tag in (f"{W}bookmarkStart", f"{W}bookmarkEnd")
    ]
    for child in list(p):
        if child is not ppr:
            p.remove(child)
    for bm in bookmarks:
        p.append(bm)
    if orig_text:
        del_el = etree.Element(f"{W}del")
        del_el.set(f"{W}id", str(id_counter[0]))
        id_counter[0] += 1
        del_el.set(f"{W}author", author)
        del_el.set(f"{W}date", iso_date)
        for run in _group_styled_runs(orig_text, orig_styles, deleted=True):
            del_el.append(run)
        p.append(del_el)
    return 1


def _make_inserted_paragraph(
    template_p: etree._Element,
    new_text: str,
    *,
    author: str,
    iso_date: str,
    id_counter: list[int],
    clean_mode: bool = False,
) -> etree._Element:
    new_p = etree.Element(f"{W}p")
    tpl_ppr = template_p.find(f"{W}pPr")
    new_ppr = deepcopy(tpl_ppr) if tpl_ppr is not None else etree.Element(f"{W}pPr")
    new_p.append(new_ppr)

    _, tpl_styles = _extract_char_styles(template_p)
    run_style = tpl_styles[0] if tpl_styles else None

    if clean_mode:
        new_p.append(_make_run(new_text, run_style, deleted=False))
        return new_p

    p_rpr = new_ppr.find(f"{W}rPr")
    if p_rpr is None:
        p_rpr = etree.SubElement(new_ppr, f"{W}rPr")
    p_ins = etree.SubElement(p_rpr, f"{W}ins")
    p_ins.set(f"{W}id", str(id_counter[0]))
    id_counter[0] += 1
    p_ins.set(f"{W}author", author)
    p_ins.set(f"{W}date", iso_date)

    ins_el = etree.Element(f"{W}ins")
    ins_el.set(f"{W}id", str(id_counter[0]))
    id_counter[0] += 1
    ins_el.set(f"{W}author", author)
    ins_el.set(f"{W}date", iso_date)
    ins_el.append(_make_run(new_text, run_style, deleted=False))
    new_p.append(ins_el)
    return new_p


# ---------------------------------------------------------------------------
# Alignment for revised text input
# ---------------------------------------------------------------------------


def _read_revised_paragraphs(path: Path, strip_sections: bool = False) -> list[str]:
    if path.suffix.lower() == ".docx":
        raw_paras = extract_document_paragraphs(path, mode="accept_all")
        return [p.strip() for p in raw_paras if p.strip()]
    text = path.read_text(encoding="utf-8-sig")
    if strip_sections:
        part1 = re.search(
            r"(?m)^\s*(?:#{1,4}\s*|\*\*)?第一部分[：:\s]*修改后的完整文书[^\n]*\n",
            text,
        )
        part2 = re.search(
            r"(?m)^\s*(?:#{1,4}\s*|\*\*)?第二部分[：:\s]*可能影响法律含义的修改[^\n]*",
            text,
        )
        if part1 and part2 and part2.start() > part1.end():
            text = text[part1.end() : part2.start()]
        elif part1:
            text = text[part1.end() :]
        elif part2:
            text = text[: part2.start()]
    lines: list[str] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        # Strip leading markdown heading hashes when aligning against Word paragraphs
        line = re.sub(r"^#{1,6}\s+", "", line)
        lines.append(line)
    return lines


def _paragraph_similarity(a: str, b: str) -> float:
    if not a and not b:
        return 1.0
    return SequenceMatcher(None, a, b, autojunk=False).ratio()


def align_nonempty_paragraphs(orig_texts: list[str], rev_texts: list[str]) -> list[tuple[str, int | None, int | None]]:
    """Align original non-empty paragraphs with revised non-empty paragraphs.

    Returns operations:
      ("pair", orig_pos, rev_pos)
      ("delete", orig_pos, None)
      ("insert", None, rev_pos)
    """
    n, m = len(orig_texts), len(rev_texts)

    # Dynamic programming alignment maximizing character similarity (even when n == m,
    # a deleted paragraph plus an inserted paragraph elsewhere should not be force-paired).
    gap_penalty = -0.15
    dp = [[0.0] * (m + 1) for _ in range(n + 1)]
    bt = [[""] * (m + 1) for _ in range(n + 1)]
    for i in range(1, n + 1):
        dp[i][0] = i * gap_penalty
        bt[i][0] = "del"
    for j in range(1, m + 1):
        dp[0][j] = j * gap_penalty
        bt[0][j] = "ins"

    for i in range(1, n + 1):
        for j in range(1, m + 1):
            sim = _paragraph_similarity(orig_texts[i - 1], rev_texts[j - 1])
            pair_score = dp[i - 1][j - 1] + (sim if sim >= 0.18 else sim - 0.35)
            del_score = dp[i - 1][j] + gap_penalty
            ins_score = dp[i][j - 1] + gap_penalty
            if pair_score >= del_score and pair_score >= ins_score:
                dp[i][j] = pair_score
                bt[i][j] = "pair"
            elif del_score >= ins_score:
                dp[i][j] = del_score
                bt[i][j] = "del"
            else:
                dp[i][j] = ins_score
                bt[i][j] = "ins"

    ops: list[tuple[str, int | None, int | None]] = []
    i, j = n, m
    while i > 0 or j > 0:
        move = bt[i][j]
        if move == "pair":
            ops.append(("pair", i - 1, j - 1))
            i -= 1
            j -= 1
        elif move == "del":
            ops.append(("delete", i - 1, None))
            i -= 1
        else:
            ops.append(("insert", None, j - 1))
            j -= 1
    ops.reverse()
    return ops


# ---------------------------------------------------------------------------
# Write & verify DOCX
# ---------------------------------------------------------------------------


def _write_modified_docx(src: Path, dst: Path, new_document_xml: bytes) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "word/document.xml":
                zout.writestr(item, new_document_xml)
            else:
                zout.writestr(item, zin.read(item.filename))


def verify_redline_docx(
    original_docx: Path,
    redline_docx: Path,
    expected_accepted_paragraphs: list[str],
    clean_docx: Path | None = None,
) -> dict:
    """Verify OOXML structural health and bidirectional accept/reject text identity."""
    orig_rejected_paras = extract_document_paragraphs(original_docx, mode="reject_all")
    rejected_paras = extract_document_paragraphs(redline_docx, mode="reject_all")
    accepted_paras = extract_document_paragraphs(redline_docx, mode="accept_all")

    with zipfile.ZipFile(redline_docx, "r") as zf:
        root = _parse_xml(zf.read("word/document.xml"))

    rev_ids: list[str] = []
    xml_errors: list[str] = []
    ins_count = 0
    del_count = 0
    for elem in root.iter():
        if elem.tag in (f"{W}ins", f"{W}del"):
            if elem.tag == f"{W}ins":
                ins_count += 1
                if elem.find(f".//{W}delText") is not None:
                    xml_errors.append("Found <w:delText> inside <w:ins>")
            else:
                del_count += 1
                if elem.find(f".//{W}t") is not None:
                    xml_errors.append("Found <w:t> inside <w:del>")
            rid = elem.get(f"{W}id")
            if not rid:
                xml_errors.append(f"Missing w:id on {elem.tag}")
            else:
                rev_ids.append(rid)
            if not elem.get(f"{W}author"):
                xml_errors.append(f"Missing w:author on id={rid}")
            if not elem.get(f"{W}date"):
                xml_errors.append(f"Missing w:date on id={rid}")

    duplicate_ids = sorted({x for x in rev_ids if rev_ids.count(x) > 1})
    if duplicate_ids:
        xml_errors.append(f"Duplicate revision w:id values: {duplicate_ids}")

    reject_matches_original = rejected_paras == orig_rejected_paras
    accept_matches_expected = accepted_paras == expected_accepted_paragraphs
    clean_matches_accept = True
    if clean_docx is not None:
        clean_paras = extract_document_paragraphs(clean_docx, mode="current")
        clean_matches_accept = clean_paras == accepted_paras

    ok = (
        not xml_errors
        and reject_matches_original
        and accept_matches_expected
        and clean_matches_accept
    )
    return {
        "status": "ok" if ok else "failed",
        "ins_elements": ins_count,
        "del_elements": del_count,
        "unique_revision_ids": len(set(rev_ids)),
        "reject_matches_original": reject_matches_original,
        "accept_matches_expected": accept_matches_expected,
        "clean_matches_accept": clean_matches_accept,
        "xml_errors": xml_errors,
    }


def generate_redline_from_edits(
    original_docx: Path,
    edits: list[dict],
    output_docx: Path,
    *,
    clean_output_docx: Path | None = None,
    author: str = "Legal-DeAI",
    iso_date: str | None = None,
) -> dict:
    """Apply explicit paragraph edits (`[{"paragraph_index": int, "revised_text": str}]`)."""
    if original_docx.resolve() == output_docx.resolve():
        raise TrackChangesError("Refusing to overwrite original .docx in place.")
    if clean_output_docx and original_docx.resolve() == clean_output_docx.resolve():
        raise TrackChangesError("Refusing to overwrite original .docx with clean output.")

    stamp = iso_date or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    with zipfile.ZipFile(original_docx, "r") as zf:
        xml_bytes = zf.read("word/document.xml")

    redline_root = _parse_xml(xml_bytes)
    clean_root = _parse_xml(xml_bytes) if clean_output_docx else None

    redline_paras = iter_editable_paragraphs(redline_root)
    clean_paras = iter_editable_paragraphs(clean_root) if clean_root is not None else None
    id_counter = [_next_revision_id(redline_root)]

    edit_map: dict[int, str | None] = {}
    for item in edits:
        idx = item["paragraph_index"]
        if not isinstance(idx, int) or idx < 0 or idx >= len(redline_paras):
            raise TrackChangesError(f"Invalid paragraph_index: {idx} (total editable: {len(redline_paras)})")
        if idx in edit_map:
            raise TrackChangesError(f"Duplicate paragraph_index in edits: {idx}")
        edit_map[idx] = item.get("revised_text")

    modified = 0
    deleted = 0
    skipped: list[dict] = []

    for idx, new_text in sorted(edit_map.items()):
        p, loc = redline_paras[idx]
        reasons = paragraph_unsafe_reasons(p)
        if reasons:
            skipped.append({"paragraph_index": idx, "location": loc, "reasons": reasons})
            continue
        if new_text is None:
            _mark_paragraph_deleted(p, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=False)
            if clean_paras is not None:
                _mark_paragraph_deleted(
                    clean_paras[idx][0], author=author, iso_date=stamp, id_counter=[0], clean_mode=True
                )
            deleted += 1
        else:
            d_ops, i_ops = _apply_paragraph_redline(
                p, new_text, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=False
            )
            if clean_paras is not None:
                _apply_paragraph_redline(
                    clean_paras[idx][0], new_text, author=author, iso_date=stamp, id_counter=[0], clean_mode=True
                )
            if d_ops or i_ops:
                modified += 1

    redline_bytes = etree.tostring(redline_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    _write_modified_docx(original_docx, output_docx, redline_bytes)
    if clean_output_docx and clean_root is not None:
        clean_bytes = etree.tostring(clean_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        _write_modified_docx(original_docx, clean_output_docx, clean_bytes)

    # Independent check against original + applied non-skipped edits
    expected_from_orig = _compute_expected_accepted_for_edits(original_docx, edit_map, {s["paragraph_index"] for s in skipped})
    verification = verify_redline_docx(original_docx, output_docx, expected_from_orig, clean_output_docx)
    if verification["status"] != "ok":
        raise TrackChangesError(f"Redline verification failed: {verification}")

    return {
        "mode": "edits_json",
        "modified_paragraphs": modified,
        "deleted_paragraphs": deleted,
        "inserted_paragraphs": 0,
        "skipped_paragraphs": skipped,
        "verification": verification,
    }


def _compute_expected_accepted_for_edits(
    original_docx: Path, edit_map: dict[int, str | None], skipped_indices: set[int]
) -> list[str]:
    with zipfile.ZipFile(original_docx, "r") as zf:
        root = _parse_xml(zf.read("word/document.xml"))
    editable = iter_editable_paragraphs(root)
    p_to_idx = {id(p): i for i, (p, _) in enumerate(editable)}
    body = root.find(f"{W}body")
    expected: list[str] = []
    assert body is not None
    for p in body.iter(f"{W}p"):
        idx = p_to_idx.get(id(p))
        if idx is not None and idx in edit_map and idx not in skipped_indices:
            new_text = edit_map[idx]
            if new_text is None:
                continue
            expected.append(new_text)
        else:
            expected.append(extract_paragraph_text(p, mode="current"))
    return expected


def generate_redline_from_text(
    original_docx: Path,
    revised_input: Path,
    output_docx: Path,
    *,
    clean_output_docx: Path | None = None,
    author: str = "Legal-DeAI",
    iso_date: str | None = None,
    strip_sections: bool = False,
) -> dict:
    """Align non-empty paragraphs of original_docx with revised_input and emit OOXML Track Changes."""
    if original_docx.resolve() == output_docx.resolve():
        raise TrackChangesError("Refusing to overwrite original .docx in place.")
    if clean_output_docx and original_docx.resolve() == clean_output_docx.resolve():
        raise TrackChangesError("Refusing to overwrite original .docx with clean output.")

    stamp = iso_date or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    rev_paras = _read_revised_paragraphs(revised_input, strip_sections=strip_sections)
    if not rev_paras:
        raise TrackChangesError("Revised input contains no non-empty paragraphs.")

    with zipfile.ZipFile(original_docx, "r") as zf:
        xml_bytes = zf.read("word/document.xml")

    redline_root = _parse_xml(xml_bytes)
    clean_root = _parse_xml(xml_bytes) if clean_output_docx else None

    redline_editable = iter_editable_paragraphs(redline_root)
    clean_editable = iter_editable_paragraphs(clean_root) if clean_root is not None else None
    id_counter = [_next_revision_id(redline_root)]

    # Restrict alignment to non-empty body paragraphs (skip empty spacer lines)
    nonempty_indices: list[int] = []
    nonempty_texts: list[str] = []
    for idx, (p, loc) in enumerate(redline_editable):
        if loc != "body":
            continue
        t = extract_paragraph_text(p, mode="current").strip()
        if t:
            nonempty_indices.append(idx)
            nonempty_texts.append(t)

    if not nonempty_indices:
        raise TrackChangesError("Original .docx has no non-empty body paragraphs to align.")

    ops = align_nonempty_paragraphs(nonempty_texts, rev_paras)

    modified = 0
    deleted = 0
    inserted = 0
    skipped: list[dict] = []

    # Track insertions right after anchor paragraph
    last_anchor_idx = nonempty_indices[0]
    pending_inserts_after: dict[int, list[str]] = {}
    pending_inserts_before_first: list[str] = []

    expected_by_edit_idx: dict[int, str | None] = {}

    deleted_clean_indices: list[int] = []

    for kind, oi, rj in ops:
        if kind == "pair":
            assert oi is not None and rj is not None
            eidx = nonempty_indices[oi]
            last_anchor_idx = eidx
            p, loc = redline_editable[eidx]
            reasons = paragraph_unsafe_reasons(p)
            if reasons:
                skipped.append({"paragraph_index": eidx, "location": loc, "reasons": reasons})
                continue
            d_ops, i_ops = _apply_paragraph_redline(
                p, rev_paras[rj], author=author, iso_date=stamp, id_counter=id_counter, clean_mode=False
            )
            if clean_editable is not None:
                _apply_paragraph_redline(
                    clean_editable[eidx][0],
                    rev_paras[rj],
                    author=author,
                    iso_date=stamp,
                    id_counter=[0],
                    clean_mode=True,
                )
            expected_by_edit_idx[eidx] = rev_paras[rj]
            if d_ops or i_ops:
                modified += 1
        elif kind == "delete":
            assert oi is not None
            eidx = nonempty_indices[oi]
            last_anchor_idx = eidx
            p, loc = redline_editable[eidx]
            reasons = paragraph_unsafe_reasons(p)
            if reasons:
                skipped.append({"paragraph_index": eidx, "location": loc, "reasons": reasons})
                continue
            _mark_paragraph_deleted(p, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=False)
            deleted_clean_indices.append(eidx)
            expected_by_edit_idx[eidx] = None
            deleted += 1
        elif kind == "insert":
            assert rj is not None
            if oi is None and last_anchor_idx == nonempty_indices[0] and not expected_by_edit_idx and not skipped:
                pending_inserts_before_first.append(rev_paras[rj])
            else:
                pending_inserts_after.setdefault(last_anchor_idx, []).append(rev_paras[rj])
            inserted += 1

    # Materialize inserted paragraphs in redline & clean trees BEFORE removing deleted clean paragraphs
    def insert_paragraphs(root_editable: list[tuple[etree._Element, str]], clean_mode: bool) -> None:
        if pending_inserts_before_first:
            first_p = root_editable[nonempty_indices[0]][0]
            parent = first_p.getparent()
            assert parent is not None
            pos = list(parent).index(first_p)
            for offset, text in enumerate(pending_inserts_before_first):
                np = _make_inserted_paragraph(
                    first_p, text, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=clean_mode
                )
                parent.insert(pos + offset, np)
        for anchor_idx, texts in pending_inserts_after.items():
            anchor_p = root_editable[anchor_idx][0]
            parent = anchor_p.getparent()
            assert parent is not None
            pos = list(parent).index(anchor_p) + 1
            for offset, text in enumerate(texts):
                np = _make_inserted_paragraph(
                    anchor_p, text, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=clean_mode
                )
                parent.insert(pos + offset, np)

    insert_paragraphs(redline_editable, clean_mode=False)
    if clean_editable is not None:
        insert_paragraphs(clean_editable, clean_mode=True)
        for eidx in deleted_clean_indices:
            _mark_paragraph_deleted(
                clean_editable[eidx][0], author=author, iso_date=stamp, id_counter=[0], clean_mode=True
            )

    redline_bytes = etree.tostring(redline_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    _write_modified_docx(original_docx, output_docx, redline_bytes)
    if clean_output_docx and clean_root is not None:
        clean_bytes = etree.tostring(clean_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        _write_modified_docx(original_docx, clean_output_docx, clean_bytes)

    # Independently build expected accepted paragraphs from original + operations
    expected_accepted = _compute_expected_accepted_for_alignment(
        original_docx,
        expected_by_edit_idx,
        pending_inserts_before_first,
        pending_inserts_after,
        nonempty_indices[0],
    )
    verification = verify_redline_docx(original_docx, output_docx, expected_accepted, clean_output_docx)
    if verification["status"] != "ok":
        raise TrackChangesError(f"Redline verification failed: {verification}")

    return {
        "mode": "text_alignment",
        "modified_paragraphs": modified,
        "deleted_paragraphs": deleted,
        "inserted_paragraphs": inserted,
        "skipped_paragraphs": skipped,
        "verification": verification,
    }


def _compute_expected_accepted_for_alignment(
    original_docx: Path,
    expected_by_edit_idx: dict[int, str | None],
    inserts_before_first: list[str],
    inserts_after: dict[int, list[str]],
    first_nonempty_idx: int,
) -> list[str]:
    with zipfile.ZipFile(original_docx, "r") as zf:
        root = _parse_xml(zf.read("word/document.xml"))
    editable = iter_editable_paragraphs(root)
    p_to_idx = {id(p): i for i, (p, _) in enumerate(editable)}
    body = root.find(f"{W}body")
    assert body is not None
    out: list[str] = []
    for p in body.iter(f"{W}p"):
        idx = p_to_idx.get(id(p))
        if idx == first_nonempty_idx and inserts_before_first:
            out.extend(inserts_before_first)
        if idx is not None and idx in expected_by_edit_idx:
            val = expected_by_edit_idx[idx]
            if val is not None:
                out.append(val)
        else:
            out.append(extract_paragraph_text(p, mode="current"))
        if idx is not None and idx in inserts_after:
            out.extend(inserts_after[idx])
    return out


def dump_paragraphs_json(original_docx: Path, out_path: Path | None = None) -> list[dict]:
    with zipfile.ZipFile(original_docx, "r") as zf:
        root = _parse_xml(zf.read("word/document.xml"))
    editable = iter_editable_paragraphs(root)
    records = []
    for idx, (p, loc) in enumerate(editable):
        records.append(
            {
                "paragraph_index": idx,
                "location": loc,
                "editable": not bool(paragraph_unsafe_reasons(p)),
                "unsafe_reasons": paragraph_unsafe_reasons(p),
                "text": extract_paragraph_text(p, mode="current"),
            }
        )
    if out_path is not None:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(records, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return records


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description="Emit native Microsoft Word Track Changes (.docx) for legal De-AI revisions."
    )
    parser.add_argument("original", type=Path, help="Original .docx document (never overwritten).")
    parser.add_argument(
        "revised",
        type=Path,
        nargs="?",
        help="Revised .txt / .md / .docx file (omit when using --edits-json or --dump-paragraphs).",
    )
    parser.add_argument("--edits-json", type=Path, help="Explicit paragraph edit map JSON.")
    parser.add_argument("--dump-paragraphs", type=Path, help="Dump editable paragraph index JSON and exit.")
    parser.add_argument("-o", "--output", type=Path, help="Output redline .docx path.")
    parser.add_argument("--clean-output", type=Path, help="Optional clean .docx path with revisions accepted.")
    parser.add_argument("--author", default="Legal-DeAI", help="Revision author name (default: Legal-DeAI).")
    parser.add_argument("--date", dest="iso_date", help="ISO-8601 UTC timestamp (default: current UTC time).")
    parser.add_argument(
        "--strip-sections",
        action="store_true",
        help="Extract Part 1 (修改后的完整文书) from revised input if it includes the 3-part template.",
    )
    parser.add_argument("--verify-json", type=Path, help="Optional path to write verification report JSON.")
    args = parser.parse_args(argv)

    if args.dump_paragraphs:
        records = dump_paragraphs_json(args.original, args.dump_paragraphs)
        print(f"Dumped {len(records)} paragraphs to {args.dump_paragraphs}")
        return 0

    if not args.output:
        parser.error("--output is required unless --dump-paragraphs is specified")

    try:
        if args.edits_json:
            edits = json.loads(args.edits_json.read_text(encoding="utf-8-sig"))
            report = generate_redline_from_edits(
                args.original,
                edits,
                args.output,
                clean_output_docx=args.clean_output,
                author=args.author,
                iso_date=args.iso_date,
            )
        elif args.revised:
            report = generate_redline_from_text(
                args.original,
                args.revised,
                args.output,
                clean_output_docx=args.clean_output,
                author=args.author,
                iso_date=args.iso_date,
                strip_sections=args.strip_sections,
            )
        else:
            parser.error("Provide either a revised file path or --edits-json")
    except TrackChangesError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    if args.verify_json:
        args.verify_json.parent.mkdir(parents=True, exist_ok=True)
        args.verify_json.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
