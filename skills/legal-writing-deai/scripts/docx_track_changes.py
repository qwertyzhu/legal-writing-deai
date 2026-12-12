#!/usr/bin/env python3
"""Generate Microsoft Word native Track Changes & Comments (.docx redlines) for De-AI revisions.

Operates directly on the original `.docx` OOXML (`word/document.xml`, and optionally
`word/comments.xml`) via `lxml` so existing typography, styles, margins, headers/footers,
and table layouts (including merged-cell tables such as SPC standardized pleading forms)
stay intact.

Key capabilities:
  1. Explicit paragraph map (`--edits-json`) or aligned revised text (`revised_input`).
  2. Semantic Chinese diff cleanup: merges tiny 1-2 char accidental equal bridges
     (like isolated "的/了/，") between adjacent edits into clean clause-level redlines
     (disable with `--raw-diff`).
  3. Safe support for merged-cell tables (only nested sub-tables and unsafe complex
     paragraphs with existing track changes, fields, hyperlinks, or drawings are skipped).
  4. Native Microsoft Word Comments (`word/comments.xml`) via `--notes-json` or inline
     `"note"` fields in `--edits-json`, attaching substantive legal-review reasons
     directly beside the corresponding revised paragraphs without overwriting existing comments.
  5. Built-in bidirectional OOXML integrity verification:
       - Rejecting all revisions in `redline.docx` == original `.docx` (rejected state)
       - Accepting all revisions in `redline.docx` == expected revised text (== `clean.docx`)
       - Unique revision & comment `w:id`, valid `w:author`/`w:date`, valid `word/comments.xml`,
         relationships, and `[Content_Types].xml` overrides.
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
REL_URI = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_URI = "http://schemas.openxmlformats.org/package/2006/content-types"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"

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

BRIDGE_FILLER_CHARS = set("的了在和与及并亦其该此于为之以对将把被给向从到，、；：。 ")


class TrackChangesError(ValueError):
    """Raised when DOCX redline or comment generation/verification fails."""


# ---------------------------------------------------------------------------
# Paragraph discovery & text extraction
# ---------------------------------------------------------------------------


def _is_nested_table(tbl: etree._Element) -> bool:
    for elem in tbl.iter():
        if elem is not tbl and elem.tag == f"{W}tbl":
            return True
    return False


def iter_editable_paragraphs(doc_root: etree._Element) -> list[tuple[etree._Element, str]]:
    """Return top-level body paragraphs and non-nested table cell paragraphs (merged cells allowed)."""
    body = doc_root.find(f"{W}body")
    if body is None:
        raise TrackChangesError("word/document.xml is missing <w:body>")
    found: list[tuple[etree._Element, str]] = []
    for child in body:
        if child.tag == f"{W}p":
            found.append((child, "body"))
        elif child.tag == f"{W}tbl":
            if _is_nested_table(child):
                continue
            for tr in child.findall(f"{W}tr"):
                for tc in tr.findall(f"{W}tc"):
                    for p in tc.findall(f"{W}p"):
                        found.append((p, "table_cell"))
    return found


def paragraph_unsafe_reasons(p: etree._Element) -> list[str]:
    reasons: set[str] = set()
    for elem in p.iter():
        if elem.tag in UNSAFE_PARA_TAGS:
            reasons.add(etree.QName(elem.tag).localname)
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
# Semantic diff cleanup (Chinese clause-level de-fragmentation)
# ---------------------------------------------------------------------------


def _is_fragment_bridge(eq_text: str) -> bool:
    if not eq_text:
        return True
    # Never swallow digits or brackets to keep numeric anchors clear
    if any(ch.isdigit() or ch in "[]【】《》“”()" for ch in eq_text):
        return False
    if len(eq_text) <= 2:
        return True
    if len(eq_text) <= 3 and all(ch in BRIDGE_FILLER_CHARS for ch in eq_text):
        return True
    return False


def cleanup_semantic_opcodes(
    orig_text: str, opcodes: list[tuple[str, int, int, int, int]]
) -> list[tuple[str, int, int, int, int]]:
    """Merge tiny accidental equal bridges between adjacent edits into clean Chinese redlines."""
    ops = list(opcodes)
    changed = True
    while changed:
        changed = False
        merged: list[tuple[str, int, int, int, int]] = []
        idx = 0
        while idx < len(ops):
            # Merge adjacent non-equal ops
            if (
                idx + 1 < len(ops)
                and ops[idx][0] != "equal"
                and ops[idx + 1][0] != "equal"
            ):
                _, i1, _, j1, _ = ops[idx]
                _, _, i2, _, j2 = ops[idx + 1]
                tag = "replace" if (i2 > i1 and j2 > j1) else ("delete" if i2 > i1 else "insert")
                merged.append((tag, i1, i2, j1, j2))
                idx += 2
                changed = True
                continue
            # Merge edit + tiny equal bridge + edit
            if (
                idx + 2 < len(ops)
                and ops[idx][0] != "equal"
                and ops[idx + 1][0] == "equal"
                and ops[idx + 2][0] != "equal"
                and _is_fragment_bridge(orig_text[ops[idx + 1][1] : ops[idx + 1][2]])
            ):
                _, i1, _, j1, _ = ops[idx]
                _, _, i2, _, j2 = ops[idx + 2]
                tag = "replace" if (i2 > i1 and j2 > j1) else ("delete" if i2 > i1 else "insert")
                merged.append((tag, i1, i2, j1, j2))
                idx += 3
                changed = True
                continue
            merged.append(ops[idx])
            idx += 1
        ops = merged
    return ops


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


def _next_global_id(*roots: etree._Element | None) -> int:
    max_id = 0
    for root in roots:
        if root is None:
            continue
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
    semantic_cleanup: bool = True,
) -> tuple[int, int]:
    """Mutate `<w:p>` in place with native `<w:del>`/`<w:ins>` (or clean runs)."""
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
    opcodes = matcher.get_opcodes()
    if semantic_cleanup and not clean_mode:
        opcodes = cleanup_semantic_opcodes(orig_text, opcodes)

    del_ops = 0
    ins_ops = 0

    for tag, i1, i2, j1, j2 in opcodes:
        if tag == "equal":
            for run in _group_styled_runs(orig_text[i1:i2], orig_styles[i1:i2], deleted=False):
                p.append(run)
        elif tag in ("delete", "replace"):
            if not clean_mode and i2 > i1:
                del_el = etree.Element(f"{W}del")
                del_el.set(f"{W}id", str(id_counter[0]))
                id_counter[0] += 1
                del_el.set(f"{W}author", author)
                del_el.set(f"{W}date", iso_date)
                for run in _group_styled_runs(orig_text[i1:i2], orig_styles[i1:i2], deleted=True):
                    del_el.append(run)
                p.append(del_el)
                del_ops += 1
            if tag == "replace" and j2 > j1:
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
        elif tag == "insert" and j2 > j1:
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
# Native Word Comments (`word/comments.xml`) support
# ---------------------------------------------------------------------------


def _format_note_lines(note: dict | str) -> list[str]:
    if isinstance(note, str):
        return [ln for ln in note.splitlines() if ln.strip()] or [note]
    if "text" in note and isinstance(note["text"], str):
        return [ln for ln in note["text"].splitlines() if ln.strip()]
    lines: list[str] = []
    if note.get("change_type"):
        lines.append(f"【改动性质】{note['change_type']}")
    if note.get("reason"):
        lines.append(f"【原因】{note['reason']}")
    if note.get("suggestion"):
        lines.append(f"【建议】{note['suggestion']}")
    if not lines:
        raise TrackChangesError(f"Empty comment note specification: {note}")
    return lines


def _attach_comment_to_paragraph(
    p: etree._Element,
    comments_root: etree._Element,
    *,
    note: dict | str,
    author: str,
    iso_date: str,
    id_counter: list[int],
) -> str:
    cid = str(id_counter[0])
    id_counter[0] += 1
    note_author = note.get("author", author) if isinstance(note, dict) else author

    # 1. Add <w:comment> into word/comments.xml
    c_el = etree.SubElement(comments_root, f"{W}comment")
    c_el.set(f"{W}id", cid)
    c_el.set(f"{W}author", str(note_author))
    c_el.set(f"{W}date", iso_date)
    for line in _format_note_lines(note):
        cp = etree.SubElement(c_el, f"{W}p")
        cr = etree.SubElement(cp, f"{W}r")
        ct = etree.SubElement(cr, f"{W}t")
        ct.set(XML_SPACE, "preserve")
        ct.text = line

    # 2. Wrap paragraph content with <w:commentRangeStart> / <w:commentRangeEnd> + reference run
    ppr = p.find(f"{W}pPr")
    insert_pos = list(p).index(ppr) + 1 if ppr is not None else 0
    c_start = etree.Element(f"{W}commentRangeStart")
    c_start.set(f"{W}id", cid)
    p.insert(insert_pos, c_start)

    c_end = etree.Element(f"{W}commentRangeEnd")
    c_end.set(f"{W}id", cid)
    p.append(c_end)

    ref_run = etree.Element(f"{W}r")
    ref_rpr = etree.SubElement(ref_run, f"{W}rPr")
    ref_style = etree.SubElement(ref_rpr, f"{W}rStyle")
    ref_style.set(f"{W}val", "CommentReference")
    c_ref = etree.SubElement(ref_run, f"{W}commentReference")
    c_ref.set(f"{W}id", cid)
    p.append(ref_run)

    return cid


def _ensure_comments_relationship(rels_bytes: bytes) -> bytes:
    rels_root = _parse_xml(rels_bytes)
    existing_ids: set[str] = set()
    for rel in rels_root:
        if rel.get("Type") == COMMENTS_REL_TYPE:
            return rels_bytes
        rid = rel.get("Id")
        if rid:
            existing_ids.add(rid)
    num = 1
    while f"rId{num}" in existing_ids:
        num += 1
    rel_el = etree.SubElement(rels_root, f"{{{REL_URI}}}Relationship")
    rel_el.set("Id", f"rId{num}")
    rel_el.set("Type", COMMENTS_REL_TYPE)
    rel_el.set("Target", "comments.xml")
    return etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _ensure_comments_content_type(ct_bytes: bytes) -> bytes:
    ct_root = _parse_xml(ct_bytes)
    for elem in ct_root:
        if elem.get("PartName") == "/word/comments.xml":
            return ct_bytes
    ov = etree.SubElement(ct_root, f"{{{CT_URI}}}Override")
    ov.set("PartName", "/word/comments.xml")
    ov.set("ContentType", COMMENTS_CONTENT_TYPE)
    return etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _write_modified_docx(
    src: Path,
    dst: Path,
    new_document_xml: bytes,
    *,
    comments_xml: bytes | None = None,
) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set(zin.namelist())
        for item in zin.infolist():
            fname = item.filename
            if fname == "word/document.xml":
                zout.writestr(item, new_document_xml)
            elif comments_xml is not None and fname == "word/comments.xml":
                zout.writestr(item, comments_xml)
            elif comments_xml is not None and fname == "word/_rels/document.xml.rels":
                zout.writestr(item, _ensure_comments_relationship(zin.read(fname)))
            elif comments_xml is not None and fname == "[Content_Types].xml":
                zout.writestr(item, _ensure_comments_content_type(zin.read(fname)))
            else:
                zout.writestr(item, zin.read(fname))
        if comments_xml is not None and "word/comments.xml" not in names:
            zout.writestr("word/comments.xml", comments_xml)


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
        line = re.sub(r"^#{1,6}\s+", "", line)
        lines.append(line)
    return lines


def _paragraph_similarity(a: str, b: str) -> float:
    if not a and not b:
        return 1.0
    return SequenceMatcher(None, a, b, autojunk=False).ratio()


def align_nonempty_paragraphs(
    orig_texts: list[str], rev_texts: list[str]
) -> list[tuple[str, int | None, int | None]]:
    """Align original non-empty paragraphs with revised non-empty paragraphs via DP similarity."""
    n, m = len(orig_texts), len(rev_texts)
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
# Verification engine (Track Changes + Comments)
# ---------------------------------------------------------------------------


def verify_redline_docx(
    original_docx: Path,
    redline_docx: Path,
    expected_accepted_paragraphs: list[str],
    clean_docx: Path | None = None,
    expected_comment_ids: list[str] | None = None,
) -> dict:
    """Verify OOXML structural health, comments integrity, and bidirectional accept/reject text identity."""
    orig_rejected_paras = extract_document_paragraphs(original_docx, mode="reject_all")
    rejected_paras = extract_document_paragraphs(redline_docx, mode="reject_all")
    accepted_paras = extract_document_paragraphs(redline_docx, mode="accept_all")

    with zipfile.ZipFile(redline_docx, "r") as zf:
        zf_names = set(zf.namelist())
        root = _parse_xml(zf.read("word/document.xml"))
        comments_root = _parse_xml(zf.read("word/comments.xml")) if "word/comments.xml" in zf_names else None
        rels_root = (
            _parse_xml(zf.read("word/_rels/document.xml.rels"))
            if "word/_rels/document.xml.rels" in zf_names
            else None
        )
        ct_root = _parse_xml(zf.read("[Content_Types].xml")) if "[Content_Types].xml" in zf_names else None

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

    # Comments OOXML integrity check
    exp_cids = expected_comment_ids or []
    comments_verified = True
    if exp_cids:
        if comments_root is None:
            xml_errors.append("Missing word/comments.xml despite added comments")
            comments_verified = False
        else:
            defined_cids = {c.get(f"{W}id") for c in comments_root.findall(f"{W}comment")}
            starts = [e.get(f"{W}id") for e in root.iter(f"{W}commentRangeStart")]
            ends = [e.get(f"{W}id") for e in root.iter(f"{W}commentRangeEnd")]
            refs = [e.get(f"{W}id") for e in root.iter(f"{W}commentReference")]
            for cid in exp_cids:
                if cid not in defined_cids:
                    xml_errors.append(f"Comment id={cid} missing from word/comments.xml")
                    comments_verified = False
                if starts.count(cid) != 1 or ends.count(cid) != 1 or refs.count(cid) != 1:
                    xml_errors.append(f"Comment id={cid} anchor mismatch (start/end/ref)")
                    comments_verified = False
        has_rel = rels_root is not None and any(r.get("Type") == COMMENTS_REL_TYPE for r in rels_root)
        has_ct = ct_root is not None and any(e.get("PartName") == "/word/comments.xml" for e in ct_root)
        if not has_rel:
            xml_errors.append("Missing comments relationship in word/_rels/document.xml.rels")
            comments_verified = False
        if not has_ct:
            xml_errors.append("Missing /word/comments.xml override in [Content_Types].xml")
            comments_verified = False

    reject_matches_original = rejected_paras == orig_rejected_paras
    accept_matches_expected = accepted_paras == expected_accepted_paragraphs
    clean_matches_accept = True
    if clean_docx is not None:
        clean_paras = extract_document_paragraphs(clean_docx, mode="current")
        clean_matches_accept = clean_paras == accepted_paras

    ok = (
        not xml_errors
        and comments_verified
        and reject_matches_original
        and accept_matches_expected
        and clean_matches_accept
    )
    return {
        "status": "ok" if ok else "failed",
        "ins_elements": ins_count,
        "del_elements": del_count,
        "unique_revision_ids": len(set(rev_ids)),
        "comments_added": len(exp_cids),
        "comments_verified": comments_verified,
        "reject_matches_original": reject_matches_original,
        "accept_matches_expected": accept_matches_expected,
        "clean_matches_accept": clean_matches_accept,
        "xml_errors": xml_errors,
    }


def _load_or_init_comments_root(zf: zipfile.ZipFile) -> etree._Element:
    if "word/comments.xml" in zf.namelist():
        return _parse_xml(zf.read("word/comments.xml"))
    return etree.Element(f"{W}comments", nsmap={"w": W_URI})


# ---------------------------------------------------------------------------
# Entry points: edits JSON & text alignment
# ---------------------------------------------------------------------------


def generate_redline_from_edits(
    original_docx: Path,
    edits: list[dict],
    output_docx: Path,
    *,
    clean_output_docx: Path | None = None,
    notes: list[dict] | None = None,
    author: str = "Legal-DeAI",
    comment_author: str = "Legal-DeAI-Review",
    iso_date: str | None = None,
    semantic_cleanup: bool = True,
) -> dict:
    """Apply explicit paragraph edits (`[{"paragraph_index": int, "revised_text": str, "note"?: ...}]`)."""
    if original_docx.resolve() == output_docx.resolve():
        raise TrackChangesError("Refusing to overwrite original .docx in place.")
    if clean_output_docx and original_docx.resolve() == clean_output_docx.resolve():
        raise TrackChangesError("Refusing to overwrite original .docx with clean output.")

    stamp = iso_date or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    with zipfile.ZipFile(original_docx, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
        existing_comments_root = _parse_xml(zf.read("word/comments.xml")) if "word/comments.xml" in zf.namelist() else None
        comments_root = _load_or_init_comments_root(zf)

    redline_root = _parse_xml(xml_bytes)
    clean_root = _parse_xml(xml_bytes) if clean_output_docx else None

    redline_paras = iter_editable_paragraphs(redline_root)
    clean_paras = iter_editable_paragraphs(clean_root) if clean_root is not None else None
    id_counter = [_next_global_id(redline_root, existing_comments_root)]

    edit_map: dict[int, str | None] = {}
    note_items: list[tuple[int, dict | str]] = []
    for item in edits:
        idx = item["paragraph_index"]
        if not isinstance(idx, int) or idx < 0 or idx >= len(redline_paras):
            raise TrackChangesError(f"Invalid paragraph_index: {idx} (total editable: {len(redline_paras)})")
        if idx in edit_map:
            raise TrackChangesError(f"Duplicate paragraph_index in edits: {idx}")
        edit_map[idx] = item.get("revised_text")
        if item.get("note"):
            note_items.append((idx, item["note"]))

    for nitem in notes or []:
        idx = nitem["paragraph_index"]
        if not isinstance(idx, int) or idx < 0 or idx >= len(redline_paras):
            raise TrackChangesError(f"Invalid note paragraph_index: {idx} (total editable: {len(redline_paras)})")
        note_items.append((idx, nitem))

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
                p,
                new_text,
                author=author,
                iso_date=stamp,
                id_counter=id_counter,
                clean_mode=False,
                semantic_cleanup=semantic_cleanup,
            )
            if clean_paras is not None:
                _apply_paragraph_redline(
                    clean_paras[idx][0],
                    new_text,
                    author=author,
                    iso_date=stamp,
                    id_counter=[0],
                    clean_mode=True,
                    semantic_cleanup=False,
                )
            if d_ops or i_ops:
                modified += 1

    added_cids: list[str] = []
    for idx, note in note_items:
        p, _ = redline_paras[idx]
        cid = _attach_comment_to_paragraph(
            p,
            comments_root,
            note=note,
            author=comment_author,
            iso_date=stamp,
            id_counter=id_counter,
        )
        added_cids.append(cid)

    redline_bytes = etree.tostring(redline_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    comments_bytes = (
        etree.tostring(comments_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if added_cids
        else None
    )
    _write_modified_docx(original_docx, output_docx, redline_bytes, comments_xml=comments_bytes)
    if clean_output_docx and clean_root is not None:
        clean_bytes = etree.tostring(clean_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        _write_modified_docx(original_docx, clean_output_docx, clean_bytes)

    expected_from_orig = _compute_expected_accepted_for_edits(
        original_docx, edit_map, {s["paragraph_index"] for s in skipped}
    )
    verification = verify_redline_docx(
        original_docx,
        output_docx,
        expected_from_orig,
        clean_output_docx,
        expected_comment_ids=added_cids,
    )
    if verification["status"] != "ok":
        raise TrackChangesError(f"Redline verification failed: {verification}")

    return {
        "mode": "edits_json",
        "modified_paragraphs": modified,
        "deleted_paragraphs": deleted,
        "inserted_paragraphs": 0,
        "comments_added": len(added_cids),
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
    assert body is not None
    expected: list[str] = []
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
    notes: list[dict] | None = None,
    author: str = "Legal-DeAI",
    comment_author: str = "Legal-DeAI-Review",
    iso_date: str | None = None,
    strip_sections: bool = False,
    include_tables: bool = False,
    semantic_cleanup: bool = True,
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
        existing_comments_root = _parse_xml(zf.read("word/comments.xml")) if "word/comments.xml" in zf.namelist() else None
        comments_root = _load_or_init_comments_root(zf)

    redline_root = _parse_xml(xml_bytes)
    clean_root = _parse_xml(xml_bytes) if clean_output_docx else None

    redline_editable = iter_editable_paragraphs(redline_root)
    clean_editable = iter_editable_paragraphs(clean_root) if clean_root is not None else None
    id_counter = [_next_global_id(redline_root, existing_comments_root)]

    nonempty_indices: list[int] = []
    nonempty_texts: list[str] = []
    for idx, (p, loc) in enumerate(redline_editable):
        if not include_tables and loc != "body":
            continue
        t = extract_paragraph_text(p, mode="current").strip()
        if t:
            nonempty_indices.append(idx)
            nonempty_texts.append(t)

    if not nonempty_indices:
        raise TrackChangesError("Original .docx has no non-empty paragraphs to align.")

    ops = align_nonempty_paragraphs(nonempty_texts, rev_paras)

    modified = 0
    deleted = 0
    inserted = 0
    skipped: list[dict] = []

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
                p,
                rev_paras[rj],
                author=author,
                iso_date=stamp,
                id_counter=id_counter,
                clean_mode=False,
                semantic_cleanup=semantic_cleanup,
            )
            if clean_editable is not None:
                _apply_paragraph_redline(
                    clean_editable[eidx][0],
                    rev_paras[rj],
                    author=author,
                    iso_date=stamp,
                    id_counter=[0],
                    clean_mode=True,
                    semantic_cleanup=False,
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

    added_cids: list[str] = []
    for nitem in notes or []:
        idx = nitem["paragraph_index"]
        if not isinstance(idx, int) or idx < 0 or idx >= len(redline_editable):
            raise TrackChangesError(f"Invalid note paragraph_index: {idx} (total editable: {len(redline_editable)})")
        p, _ = redline_editable[idx]
        cid = _attach_comment_to_paragraph(
            p,
            comments_root,
            note=nitem,
            author=comment_author,
            iso_date=stamp,
            id_counter=id_counter,
        )
        added_cids.append(cid)

    redline_bytes = etree.tostring(redline_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    comments_bytes = (
        etree.tostring(comments_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if added_cids
        else None
    )
    _write_modified_docx(original_docx, output_docx, redline_bytes, comments_xml=comments_bytes)
    if clean_output_docx and clean_root is not None:
        clean_bytes = etree.tostring(clean_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        _write_modified_docx(original_docx, clean_output_docx, clean_bytes)

    expected_accepted = _compute_expected_accepted_for_alignment(
        original_docx,
        expected_by_edit_idx,
        pending_inserts_before_first,
        pending_inserts_after,
        nonempty_indices[0],
    )
    verification = verify_redline_docx(
        original_docx,
        output_docx,
        expected_accepted,
        clean_output_docx,
        expected_comment_ids=added_cids,
    )
    if verification["status"] != "ok":
        raise TrackChangesError(f"Redline verification failed: {verification}")

    return {
        "mode": "text_alignment",
        "modified_paragraphs": modified,
        "deleted_paragraphs": deleted,
        "inserted_paragraphs": inserted,
        "comments_added": len(added_cids),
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
        reasons = paragraph_unsafe_reasons(p)
        records.append(
            {
                "paragraph_index": idx,
                "location": loc,
                "editable": not bool(reasons),
                "unsafe_reasons": reasons,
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
        description="Emit native Microsoft Word Track Changes & Comments (.docx) for legal De-AI revisions."
    )
    parser.add_argument("original", type=Path, help="Original .docx document (never overwritten).")
    parser.add_argument(
        "revised",
        type=Path,
        nargs="?",
        help="Revised .txt / .md / .docx file (omit when using --edits-json or --dump-paragraphs).",
    )
    parser.add_argument("--edits-json", type=Path, help="Explicit paragraph edit map JSON (may include inline 'note').")
    parser.add_argument("--notes-json", type=Path, help="Optional JSON list of substantive-change Word comments.")
    parser.add_argument("--dump-paragraphs", type=Path, help="Dump editable paragraph index JSON and exit.")
    parser.add_argument("-o", "--output", type=Path, help="Output redline .docx path.")
    parser.add_argument("--clean-output", type=Path, help="Optional clean .docx path with revisions accepted.")
    parser.add_argument("--author", default="Legal-DeAI", help="Revision author name (default: Legal-DeAI).")
    parser.add_argument(
        "--comment-author",
        default="Legal-DeAI-Review",
        help="Comment author name (default: Legal-DeAI-Review).",
    )
    parser.add_argument("--date", dest="iso_date", help="ISO-8601 UTC timestamp (default: current UTC time).")
    parser.add_argument(
        "--strip-sections",
        action="store_true",
        help="Extract Part 1 (修改后的完整文书) from revised input if it includes the 3-part template.",
    )
    parser.add_argument(
        "--include-tables",
        action="store_true",
        help="In text-alignment mode, also align non-empty table cell paragraphs.",
    )
    parser.add_argument(
        "--raw-diff",
        action="store_true",
        help="Disable semantic Chinese bridge-merging cleanup and emit raw char-level diffs.",
    )
    parser.add_argument("--verify-json", type=Path, help="Optional path to write verification report JSON.")
    args = parser.parse_args(argv)

    if args.dump_paragraphs:
        records = dump_paragraphs_json(args.original, args.dump_paragraphs)
        print(f"Dumped {len(records)} paragraphs to {args.dump_paragraphs}")
        return 0

    if not args.output:
        parser.error("--output is required unless --dump-paragraphs is specified")

    notes = json.loads(args.notes_json.read_text(encoding="utf-8-sig")) if args.notes_json else None

    try:
        if args.edits_json:
            edits = json.loads(args.edits_json.read_text(encoding="utf-8-sig"))
            report = generate_redline_from_edits(
                args.original,
                edits,
                args.output,
                clean_output_docx=args.clean_output,
                notes=notes,
                author=args.author,
                comment_author=args.comment_author,
                iso_date=args.iso_date,
                semantic_cleanup=not args.raw_diff,
            )
        elif args.revised:
            report = generate_redline_from_text(
                args.original,
                args.revised,
                args.output,
                clean_output_docx=args.clean_output,
                notes=notes,
                author=args.author,
                comment_author=args.comment_author,
                iso_date=args.iso_date,
                strip_sections=args.strip_sections,
                include_tables=args.include_tables,
                semantic_cleanup=not args.raw_diff,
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
