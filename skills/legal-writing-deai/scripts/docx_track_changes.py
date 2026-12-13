#!/usr/bin/env python3
"""Generate Microsoft Word native Track Changes & Comments (.docx redlines) for De-AI revisions.

Hardened OOXML redline engine:
  - Bounded ZIP reading & chunked pass-through copying (guards archive size, entry count,
    per-XML cap, and total uncompressed budget against ZIP bombs).
  - Atomic temporary writes: validates bidirectional accept/reject & comments integrity
    before publishing via `os.replace`, preventing partial/corrupt outputs or input clobbering.
  - Table cell integrity guard: rejects whole-cell paragraph deletion that would leave an
    empty `<w:tc>` (corrupt per ECMA-376).
  - Numeric decimal ID parsing (`ST_DecimalNumber`, e.g. `+1` == `1`) to prevent collisions.
  - OPC-compliant comments part resolution: creates missing `word/_rels/document.xml.rels`,
    supports legal non-default comment targets, and verifies effective content types.
  - Preserves section layout (`sectPr` stripped from inserted paragraphs, `CT_PPr` order).
  - Protects operative legal words (`不得/应当/...`) and differing run styles during semantic
    diff cleanup; trims shared prefix/suffix and bounds DP/diff work for long repetitive docs.
  - Reports honest `"partial"` status (CLI exit code `3`, overrideable with `--allow-partial`)
    when skipped non-editable paragraphs prevent full application of requested edits.

Exit codes:
  0 = ok (or partial when `--allow-partial` is passed)
  2 = controlled input/validation error (no traceback)
  3 = partial (safe output written, but one or more requested edits were skipped)
"""

from __future__ import annotations

import argparse
from bisect import bisect_left
from collections import Counter
from copy import deepcopy
from datetime import datetime, timezone
from difflib import SequenceMatcher
import json
import lzma
import os
from pathlib import Path
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
import zlib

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
RELS_CONTENT_TYPE = "application/vnd.openxmlformats-package.relationships+xml"

W = f"{{{W_URI}}}"
XML_SPACE = f"{{{XML_URI}}}space"
SAFE_XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)

# Bounded resource & performance budgets (overrideable in tests)
MAX_DOCX_ARCHIVE_BYTES = 50 * 1024 * 1024
MAX_DOCX_ENTRIES = 2000
MAX_DOCX_XML_BYTES = 25 * 1024 * 1024
MAX_DOCX_TOTAL_UNCOMPRESSED_BYTES = 100 * 1024 * 1024
MAX_ALIGN_CELLS = 250_000
MAX_ALIGN_CHAR_WORK = 40_000_000
MAX_PARAGRAPH_DIFF_PRODUCT = 2_000_000
COPY_CHUNK_BYTES = 64 * 1024

RE_DECIMAL_ID = re.compile(r"^[+-]?[0-9]+$")


class TrackChangesError(ValueError):
    """Controlled error raised when DOCX redline/comment generation or validation fails."""


def _parse_xml(xml_bytes: bytes, label: str = "XML") -> etree._Element:
    try:
        return etree.fromstring(xml_bytes, parser=SAFE_XML_PARSER)
    except etree.XMLSyntaxError as exc:
        raise TrackChangesError(f"Malformed {label}: {exc}") from exc


def _decimal_id(value: str | None) -> int | None:
    if value is None:
        return None
    stripped = value.strip()
    if not RE_DECIMAL_ID.match(stripped):
        return None
    return int(stripped)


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
SINGLE_CHAR_PROTECTED = set("不未无非但仅均除应")
PROTECTED_BRIDGE_WORDS = {
    "不得",
    "不能",
    "不应",
    "无需",
    "无须",
    "不予",
    "除外",
    "除非",
    "必须",
    "应当",
    "可以",
    "有权",
    "无权",
    "连带",
    "按份",
    "补充",
    "无罪",
    "免责",
    "自认",
    "认诺",
    "和解",
    "撤诉",
    "反诉",
    "管辖",
    "时效",
    "侵权",
    "违约",
    "解除",
    "撤销",
    "无效",
    "有效",
    "构成",
    "成立",
    "免除",
    "赔偿",
    "返还",
    "举证",
    "推定",
    "恶意",
    "故意",
    "过失",
}
REVISION_ID_TAGS = {
    f"{W}ins",
    f"{W}del",
    f"{W}moveFrom",
    f"{W}moveTo",
    f"{W}pPrChange",
    f"{W}rPrChange",
    f"{W}sectPrChange",
    f"{W}tblPrChange",
    f"{W}trPrChange",
    f"{W}tcPrChange",
    f"{W}tblGridChange",
    f"{W}numberingChange",
}
PPR_HISTORY_TAGS = {
    f"{W}sectPr",
    f"{W}pPrChange",
}
PPR_RPR_HISTORY_TAGS = {
    f"{W}ins",
    f"{W}del",
    f"{W}moveFrom",
    f"{W}moveTo",
    f"{W}rPrChange",
}


# ---------------------------------------------------------------------------
# Path safety, bounded ZIP IO & atomic write helpers
# ---------------------------------------------------------------------------


def _paths_collide(a: Path, b: Path) -> bool:
    if a.resolve() == b.resolve():
        return True
    try:
        if a.exists() and b.exists() and os.path.samefile(a, b):
            return True
    except OSError:
        pass
    return False


def _validate_io_paths(inputs: list[Path | None], outputs: list[Path | None]) -> None:
    clean_in = [p for p in inputs if p is not None]
    clean_out = [p for p in outputs if p is not None]
    for out_p in clean_out:
        for in_p in clean_in:
            if _paths_collide(out_p, in_p):
                raise TrackChangesError(f"Refusing to overwrite input path with output: {out_p}")
    for i in range(len(clean_out)):
        for j in range(i + 1, len(clean_out)):
            if _paths_collide(clean_out[i], clean_out[j]):
                raise TrackChangesError(f"Duplicate output destination paths collide: {clean_out[i]}")


def _atomic_write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=str(path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(content)
        os.replace(tmp_path, path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


_ASCII_LOWER_TRANS = str.maketrans("ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz")
_ZIP_DECOMPRESS_ERRORS = (zipfile.BadZipFile, zlib.error, lzma.LZMAError, EOFError, OSError, RuntimeError, ValueError)
_UNRESERVED_ASCII_BYTES = set(
    list(range(0x41, 0x5B)) + list(range(0x61, 0x7B)) + list(range(0x30, 0x3A)) + [0x2D, 0x2E, 0x5F, 0x7E]
)


def _opc_ascii_lower(name: str) -> str:
    return name.translate(_ASCII_LOWER_TRANS)


def _read_raw_local_name_bytes(zf: zipfile.ZipFile, info: zipfile.ZipInfo) -> bytes:
    """Read and validate the raw local-header filename before using the central name."""
    fp = zf.fp
    if fp is None or not 0 <= info.header_offset <= zf.start_dir - 30:
        raise TrackChangesError(f"Invalid ZIP local-header offset for {info.filename!r}")
    pos = fp.tell()
    try:
        fp.seek(info.header_offset)
        hdr = fp.read(30)
        if len(hdr) != 30 or hdr[:4] != b"PK\x03\x04":
            raise TrackChangesError(f"Invalid ZIP local header for {info.filename!r}")
        nlen = int.from_bytes(hdr[26:28], "little")
        xlen = int.from_bytes(hdr[28:30], "little")
        if info.header_offset + 30 + nlen + xlen + info.compress_size > zf.start_dir:
            raise TrackChangesError(f"ZIP local entry exceeds archive bounds: {info.filename!r}")
        raw = fp.read(nlen)
        if len(raw) != nlen or info.orig_filename != info.filename or raw != info.orig_filename.encode("ascii", errors="replace"):
            raise TrackChangesError(f"ZIP local and central names differ or are invalid: {info.filename!r}")
        return raw
    finally:
        fp.seek(pos)


def _validate_opc_member_name(name: str, raw_bytes: bytes | None = None) -> None:
    if raw_bytes is not None and b"\\" in raw_bytes:
        raise TrackChangesError(f"DOCX archive contains backslash in raw OPC ZIP member name: {name!r}")
    if not name or name.startswith("/") or name.endswith("/") or "\\" in name:
        raise TrackChangesError(f"DOCX archive contains invalid OPC ZIP member name: {name!r}")
    if any(ord(ch) > 0x7F or ord(ch) < 0x20 for ch in name):
        raise TrackChangesError(f"DOCX archive contains non-ASCII or control char in OPC ZIP member name: {name!r}")
    if _opc_ascii_lower(name) != "[content_types].xml" and not re.fullmatch(r"[A-Za-z0-9._~!$&'()*+,;=:@%/-]+", name):
        raise TrackChangesError(f"DOCX archive contains invalid URI characters in OPC member name: {name!r}")
    for seg in name.split("/"):
        if not seg or seg.endswith("."):
            raise TrackChangesError(f"DOCX archive contains invalid OPC path segment in member name: {name!r}")
    idx = 0
    while True:
        idx = name.find("%", idx)
        if idx < 0:
            break
        if idx + 2 >= len(name):
            raise TrackChangesError(f"DOCX archive contains truncated percent-escape in OPC member name: {name!r}")
        hex_pair = name[idx + 1 : idx + 3]
        if not all(ch in "0123456789abcdefABCDEF" for ch in hex_pair):
            raise TrackChangesError(f"DOCX archive contains invalid percent-escape in OPC member name: {name!r}")
        if int(hex_pair, 16) in _UNRESERVED_ASCII_BYTES | {0x2F, 0x5C}:
            raise TrackChangesError(f"DOCX archive contains forbidden percent-encoded character in OPC member name: {name!r}")
        idx += 3


def _open_zip_bounded(docx_path: Path) -> zipfile.ZipFile:
    if not docx_path.is_file():
        raise TrackChangesError(f"DOCX file not found: {docx_path}")
    try:
        size = docx_path.stat().st_size
    except OSError as exc:
        raise TrackChangesError(f"Cannot stat DOCX file {docx_path}: {exc}") from exc
    if size > MAX_DOCX_ARCHIVE_BYTES:
        raise TrackChangesError(
            f"DOCX archive {docx_path} ({size} bytes) exceeds size limit ({MAX_DOCX_ARCHIVE_BYTES} bytes)"
        )
    try:
        zf = zipfile.ZipFile(docx_path, "r")
    except _ZIP_DECOMPRESS_ERRORS as exc:
        raise TrackChangesError(f"Invalid DOCX archive {docx_path}: {exc}") from exc
    infos = zf.infolist()
    if len(infos) > MAX_DOCX_ENTRIES:
        zf.close()
        raise TrackChangesError(
            f"DOCX archive {docx_path} has {len(infos)} entries, exceeding limit ({MAX_DOCX_ENTRIES})"
        )
    seen_lower: set[str] = set()
    for info in infos:
        try:
            _validate_opc_member_name(info.filename, _read_raw_local_name_bytes(zf, info))
        except TrackChangesError:
            zf.close()
            raise
        except _ZIP_DECOMPRESS_ERRORS as exc:
            zf.close()
            raise TrackChangesError(f"Cannot read ZIP local header for {info.filename!r}: {exc}") from exc
        low = _opc_ascii_lower(info.filename)
        if low in seen_lower:
            zf.close()
            raise TrackChangesError(
                f"DOCX archive {docx_path} contains duplicate or OPC-colliding ZIP entry: {info.filename}"
            )
        seen_lower.add(low)
    declared_total = sum(i.file_size for i in infos)
    if declared_total > MAX_DOCX_TOTAL_UNCOMPRESSED_BYTES:
        zf.close()
        raise TrackChangesError(
            f"DOCX archive declared uncompressed total ({declared_total} bytes) exceeds limit "
            f"({MAX_DOCX_TOTAL_UNCOMPRESSED_BYTES} bytes)"
        )
    return zf


def _opc_name_map(zf: zipfile.ZipFile) -> dict[str, str]:
    """Map ASCII lowercase OPC part name -> exact member filename inside the ZIP."""
    return {_opc_ascii_lower(name): name for name in zf.namelist()}


def _read_zip_member_bounded(zf: zipfile.ZipFile, member: str, cap: int | None = None) -> bytes:
    limit = MAX_DOCX_XML_BYTES if cap is None else cap
    opc_map = _opc_name_map(zf)
    actual_name = opc_map.get(_opc_ascii_lower(member))
    if actual_name is None:
        raise TrackChangesError(f"DOCX archive is missing required part: {member}")
    info = zf.getinfo(actual_name)
    if info.file_size > limit:
        raise TrackChangesError(
            f"DOCX part {actual_name} declared size ({info.file_size} bytes) exceeds limit ({limit} bytes)"
        )
    try:
        with zf.open(info, "r") as stream:
            data = stream.read(limit + 1)
    except _ZIP_DECOMPRESS_ERRORS as exc:
        raise TrackChangesError(f"Failed reading DOCX part {actual_name}: {exc}") from exc
    if len(data) > limit:
        raise TrackChangesError(f"DOCX part {actual_name} uncompressed bytes exceed limit ({limit} bytes)")
    return data


# ---------------------------------------------------------------------------
# OPC comments part resolution (ASCII case-insensitive per OPC Part 2)
# ---------------------------------------------------------------------------


def _resolve_opc_target(base_part: str, target: str) -> str:
    t = target.replace("\\", "/").strip()
    if not t or "://" in t:
        raise TrackChangesError(f"Unsupported external or empty comments relationship target: {target!r}")
    if t.startswith("/"):
        norm = posixpath.normpath(t.lstrip("/"))
    else:
        base_dir = posixpath.dirname(base_part)
        norm = posixpath.normpath(posixpath.join(base_dir, t))
    if norm.startswith("..") or norm.startswith("/") or "/../" in f"/{norm}/":
        raise TrackChangesError(f"Unsafe comments relationship target path: {target!r}")
    return norm


def _resolve_internal_comments_part(zf: zipfile.ZipFile) -> str | None:
    opc_map = _opc_name_map(zf)
    rels_actual = opc_map.get("word/_rels/document.xml.rels")
    if rels_actual is None:
        return None
    rels_root = _parse_xml(_read_zip_member_bounded(zf, rels_actual), label=rels_actual)
    for rel in rels_root:
        if rel.get("Type") != COMMENTS_REL_TYPE:
            continue
        if (rel.get("TargetMode") or "").lower() == "external":
            raise TrackChangesError("External comments relationship is not supported")
        target = rel.get("Target") or ""
        norm = _resolve_opc_target("word/document.xml", target)
        return opc_map.get(norm.lower(), norm)
    return None


def _effective_content_type(ct_root: etree._Element, part_name: str) -> str | None:
    part_uri_low = ("/" + part_name.lstrip("/")).lower()
    for elem in ct_root:
        if (
            etree.QName(elem.tag).localname == "Override"
            and (elem.get("PartName") or "").lower() == part_uri_low
        ):
            return elem.get("ContentType")
    ext = posixpath.splitext(part_name)[1].lstrip(".").lower()
    if ext:
        for elem in ct_root:
            if (
                etree.QName(elem.tag).localname == "Default"
                and (elem.get("Extension") or "").lower() == ext
            ):
                return elem.get("ContentType")
    return None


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
    with _open_zip_bounded(docx_path) as zf:
        root = _parse_xml(_read_zip_member_bounded(zf, "word/document.xml"), label="word/document.xml")
    body = root.find(f"{W}body")
    if body is None:
        raise TrackChangesError("word/document.xml is missing <w:body>")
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


def _accepted_in_alignment_scope(doc_root: etree._Element, include_tables: bool) -> list[str]:
    out: list[str] = []
    for p, loc in iter_editable_paragraphs(doc_root):
        if not include_tables and loc != "body":
            continue
        ppr = p.find(f"{W}pPr")
        p_rpr = ppr.find(f"{W}rPr") if ppr is not None else None
        if p_rpr is not None and p_rpr.find(f"{W}del") is not None:
            continue
        txt = extract_paragraph_text(p, mode="accept_all").strip()
        if txt:
            out.append(txt)
    return out


def _element_has_block_content(elem: etree._Element, planned_deletions: set[etree._Element]) -> bool:
    """Return True iff `elem` represents or contains a surviving block item (<w:p> or <w:tbl>)."""
    if elem in planned_deletions:
        return False
    if elem.tag in (f"{W}p", f"{W}tbl"):
        return True
    if elem.tag in (f"{W}sdt", f"{W}customXml"):
        for sub in elem.iter():
            if sub is not elem and sub.tag in (f"{W}p", f"{W}tbl") and sub not in planned_deletions:
                return True
    return False


def _validate_no_empty_cells(planned_deletions: set[etree._Element]) -> None:
    """ECMA-376 requires every <w:tc> to contain at least one surviving block-level child (<w:p>/<w:tbl>)."""
    parents = {p.getparent() for p in planned_deletions if p.getparent() is not None and p.getparent().tag == f"{W}tc"}
    for cell in parents:
        remaining = [child for child in cell if _element_has_block_content(child, planned_deletions)]
        if not remaining:
            raise TrackChangesError(
                "Cannot delete all paragraphs in a table cell (would produce corrupt empty <w:tc>); "
                'clear the final paragraph with revised_text="" instead.'
            )


def _validate_no_sectpr_deletions(planned_deletions: set[etree._Element]) -> None:
    """Refuse whole-paragraph deletion of a paragraph carrying <w:pPr>/<w:sectPr> to preserve section layout."""
    for p in planned_deletions:
        if p.find(f"{W}pPr/{W}sectPr") is not None:
            raise TrackChangesError(
                "Cannot delete a paragraph containing a section break (<w:pPr>/<w:sectPr>); "
                'clear its text with revised_text="" instead to preserve document sections.'
            )


# ---------------------------------------------------------------------------
# Semantic diff cleanup (protects operative legal words, 2-char content words & differing run styles)
# ---------------------------------------------------------------------------


def _serialize_rpr(rpr: etree._Element | None) -> bytes:
    if rpr is None:
        return b""
    return etree.tostring(rpr, encoding="utf-8")


def _is_fragment_bridge(
    eq_text: str,
    *,
    eq_styles: list[etree._Element | None] | None = None,
    anchor_style: etree._Element | None = None,
) -> bool:
    if not eq_text:
        return True
    if eq_text in PROTECTED_BRIDGE_WORDS:
        return False
    if any(ch.isdigit() or ch in "[]【】《》“”()" for ch in eq_text):
        return False
    # Never swallow an unchanged span whose formatting (e.g. bold) differs from surrounding insertion style
    if eq_styles is not None:
        anchor_key = _serialize_rpr(anchor_style)
        for st in eq_styles:
            if _serialize_rpr(st) != anchor_key:
                return False
    # Single-char accidental overlap (excluding core legal negations/limiters)
    if len(eq_text) == 1:
        return eq_text not in SINGLE_CHAR_PROTECTED
    # Multi-char (2-3 chars) bridges are ONLY merged when composed purely of filler words/punctuation
    if len(eq_text) <= 3 and all(ch in BRIDGE_FILLER_CHARS for ch in eq_text):
        return True
    return False


def cleanup_semantic_opcodes(
    orig_text: str,
    opcodes: list[tuple[str, int, int, int, int]],
    orig_styles: list[etree._Element | None] | None = None,
) -> list[tuple[str, int, int, int, int]]:
    """Merge tiny accidental equal bridges between adjacent edits without swallowing legal anchors or styles."""
    ops = list(opcodes)
    changed = True
    while changed:
        changed = False
        merged: list[tuple[str, int, int, int, int]] = []
        idx = 0
        while idx < len(ops):
            if idx + 1 < len(ops) and ops[idx][0] != "equal" and ops[idx + 1][0] != "equal":
                _, i1, _, j1, _ = ops[idx]
                _, _, i2, _, j2 = ops[idx + 1]
                tag = "replace" if (i2 > i1 and j2 > j1) else ("delete" if i2 > i1 else "insert")
                merged.append((tag, i1, i2, j1, j2))
                idx += 2
                changed = True
                continue
            if idx + 2 < len(ops) and ops[idx][0] != "equal" and ops[idx + 1][0] == "equal" and ops[idx + 2][0] != "equal":
                _, i1, _, j1, _ = ops[idx]
                _, eq_i1, eq_i2, _, _ = ops[idx + 1]
                _, _, i2, _, j2 = ops[idx + 2]
                eq_text = orig_text[eq_i1:eq_i2]
                anchor_st = None
                eq_st = None
                if orig_styles is not None:
                    anchor_st = (
                        orig_styles[i1]
                        if i1 < len(orig_styles)
                        else (orig_styles[i1 - 1] if i1 > 0 else (orig_styles[0] if orig_styles else None))
                    )
                    eq_st = orig_styles[eq_i1:eq_i2]
                if _is_fragment_bridge(eq_text, eq_styles=eq_st, anchor_style=anchor_st):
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
# Run-level formatting preservation, CT_PPr ordering & diff emission
# ---------------------------------------------------------------------------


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


def _ensure_ppr_rpr_ordered(ppr: etree._Element) -> etree._Element:
    """Return or create `<w:rPr>` in `<w:pPr>` placed before `<w:sectPr>` / `<w:pPrChange>` per CT_PPr."""
    existing = ppr.find(f"{W}rPr")
    if existing is not None:
        return existing
    rpr = etree.Element(f"{W}rPr")
    for idx, child in enumerate(list(ppr)):
        if child.tag in (f"{W}sectPr", f"{W}pPrChange"):
            ppr.insert(idx, rpr)
            return rpr
    ppr.append(rpr)
    return rpr


def _next_global_id(*roots: etree._Element | None) -> int:
    max_id = 0
    for root in roots:
        if root is None:
            continue
        for elem in root.iter():
            parsed = _decimal_id(elem.get(f"{W}id"))
            if parsed is not None:
                max_id = max(max_id, parsed)
    return max_id + 1


def _compute_bounded_opcodes(orig_text: str, new_text: str) -> list[tuple[str, int, int, int, int]]:
    """Trim exact shared prefix/suffix before running SequenceMatcher, with a work cap."""
    n, m = len(orig_text), len(new_text)
    prefix = 0
    limit = min(n, m)
    while prefix < limit and orig_text[prefix] == new_text[prefix]:
        prefix += 1
    suffix = 0
    while suffix < (limit - prefix) and orig_text[n - 1 - suffix] == new_text[m - 1 - suffix]:
        suffix += 1

    mid_i1, mid_i2 = prefix, n - suffix
    mid_j1, mid_j2 = prefix, m - suffix
    ops: list[tuple[str, int, int, int, int]] = []
    if prefix > 0:
        ops.append(("equal", 0, prefix, 0, prefix))
    if mid_i2 > mid_i1 or mid_j2 > mid_j1:
        if (mid_i2 - mid_i1) * (mid_j2 - mid_j1) > MAX_PARAGRAPH_DIFF_PRODUCT:
            tag = "replace" if (mid_i2 > mid_i1 and mid_j2 > mid_j1) else ("delete" if mid_i2 > mid_i1 else "insert")
            ops.append((tag, mid_i1, mid_i2, mid_j1, mid_j2))
        else:
            matcher = SequenceMatcher(None, orig_text[mid_i1:mid_i2], new_text[mid_j1:mid_j2], autojunk=False)
            for tag, a1, a2, b1, b2 in matcher.get_opcodes():
                ops.append((tag, mid_i1 + a1, mid_i1 + a2, mid_j1 + b1, mid_j1 + b2))
    if suffix > 0:
        ops.append(("equal", n - suffix, n, m - suffix, m))
    return ops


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

    opcodes = _compute_bounded_opcodes(orig_text, new_text)
    if semantic_cleanup and not clean_mode:
        opcodes = cleanup_semantic_opcodes(orig_text, opcodes, orig_styles)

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
    p_rpr = _ensure_ppr_rpr_ordered(ppr)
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


def _strip_rpr_change(rpr: etree._Element | None) -> etree._Element | None:
    if rpr is None:
        return None
    cloned = deepcopy(rpr)
    for ch in list(cloned):
        if ch.tag == f"{W}rPrChange":
            cloned.remove(ch)
    return cloned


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
    # Never clone an anchor paragraph's section break or historical format/mark revisions
    for child in list(new_ppr):
        if child.tag in PPR_HISTORY_TAGS:
            new_ppr.remove(child)
    tpl_p_rpr = new_ppr.find(f"{W}rPr")
    if tpl_p_rpr is not None:
        for child in list(tpl_p_rpr):
            if child.tag in PPR_RPR_HISTORY_TAGS:
                tpl_p_rpr.remove(child)
        if len(tpl_p_rpr) == 0:
            new_ppr.remove(tpl_p_rpr)
    new_p.append(new_ppr)

    _, tpl_styles = _extract_char_styles(template_p)
    run_style = _strip_rpr_change(tpl_styles[0]) if tpl_styles else None

    if clean_mode:
        new_p.append(_make_run(new_text, run_style, deleted=False))
        return new_p

    p_rpr = _ensure_ppr_rpr_ordered(new_ppr)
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
# Native Word Comments (`word/comments.xml` or resolved OPC target)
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
) -> int:
    cid_int = id_counter[0]
    cid = str(cid_int)
    id_counter[0] += 1
    note_author = note.get("author", author) if isinstance(note, dict) else author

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

    return cid_int


def _ensure_comments_relationship(rels_bytes: bytes, comments_part: str) -> bytes:
    rels_root = _parse_xml(rels_bytes, label="word/_rels/document.xml.rels")
    target = posixpath.relpath(comments_part, "word")
    existing_ids: set[str] = set()
    for rel in rels_root:
        if rel.get("Type") == COMMENTS_REL_TYPE:
            if rel.get("Target") != target:
                rel.set("Target", target)
                return etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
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
    rel_el.set("Target", target)
    return etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _ensure_content_type(ct_bytes: bytes, part_name: str, content_type: str) -> bytes:
    ct_root = _parse_xml(ct_bytes, label="[Content_Types].xml")
    if _effective_content_type(ct_root, part_name) == content_type:
        return ct_bytes
    part_uri = "/" + part_name.lstrip("/")
    part_uri_low = part_uri.lower()
    for elem in list(ct_root):
        if (
            etree.QName(elem.tag).localname == "Override"
            and (elem.get("PartName") or "").lower() == part_uri_low
        ):
            ct_root.remove(elem)
    ov = etree.SubElement(ct_root, f"{{{CT_URI}}}Override")
    ov.set("PartName", part_uri)
    ov.set("ContentType", content_type)
    return etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _write_modified_docx_to_path(
    src: Path,
    dst: Path,
    new_document_xml: bytes,
    *,
    comments_part: str = "word/comments.xml",
    comments_xml: bytes | None = None,
) -> None:
    """Write modified DOCX with chunked bounded copy of pass-through members and OPC case consistency."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    total_written = 0

    def account(n: int) -> None:
        nonlocal total_written
        total_written += n
        if total_written > MAX_DOCX_TOTAL_UNCOMPRESSED_BYTES:
            raise TrackChangesError(
                f"Total uncompressed bytes while writing DOCX exceeded budget ({MAX_DOCX_TOTAL_UNCOMPRESSED_BYTES})"
            )

    with _open_zip_bounded(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        opc_map = _opc_name_map(zin)
        creating_rels = comments_xml is not None and "word/_rels/document.xml.rels" not in opc_map
        comments_low = _opc_ascii_lower(comments_part)

        for item in zin.infolist():
            fname = item.filename
            low = _opc_ascii_lower(fname)
            if low == "word/document.xml":
                account(len(new_document_xml))
                zout.writestr(item, new_document_xml)
            elif comments_xml is not None and low == comments_low:
                account(len(comments_xml))
                zout.writestr(item, comments_xml)
            elif comments_xml is not None and low == "word/_rels/document.xml.rels":
                rel_bytes = _ensure_comments_relationship(_read_zip_member_bounded(zin, fname), comments_part)
                account(len(rel_bytes))
                zout.writestr(item, rel_bytes)
            elif comments_xml is not None and low == "[content_types].xml":
                ct_bytes = _ensure_content_type(_read_zip_member_bounded(zin, fname), comments_part, COMMENTS_CONTENT_TYPE)
                if creating_rels:
                    ct_bytes = _ensure_content_type(ct_bytes, "word/_rels/document.xml.rels", RELS_CONTENT_TYPE)
                account(len(ct_bytes))
                zout.writestr(item, ct_bytes)
            else:
                # Stream pass-through part in bounded chunks; convert ZIP/decompressor/encryption errors to TrackChangesError
                out_info = deepcopy(item)
                try:
                    with zin.open(item, "r") as rstream, zout.open(out_info, "w") as wstream:
                        while True:
                            chunk = rstream.read(COPY_CHUNK_BYTES)
                            if not chunk:
                                break
                            account(len(chunk))
                            wstream.write(chunk)
                except TrackChangesError:
                    raise
                except _ZIP_DECOMPRESS_ERRORS as exc:
                    raise TrackChangesError(f"Failed copying pass-through DOCX part {fname}: {exc}") from exc

        if comments_xml is not None:
            if comments_low not in opc_map:
                account(len(comments_xml))
                zout.writestr(comments_part, comments_xml)
            if creating_rels:
                empty_rels = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{REL_URI}"/>'.encode("utf-8")
                rel_bytes = _ensure_comments_relationship(empty_rels, comments_part)
                account(len(rel_bytes))
                zout.writestr("word/_rels/document.xml.rels", rel_bytes)


# ---------------------------------------------------------------------------
# Alignment for revised text input (with symmetric scope & unique exact anchors)
# ---------------------------------------------------------------------------


def _read_revised_paragraphs(
    path: Path, strip_sections: bool = False, include_tables: bool = False
) -> list[str]:
    if not path.is_file():
        raise TrackChangesError(f"Revised input file not found: {path}")
    if path.suffix.lower() == ".docx":
        with _open_zip_bounded(path) as zf:
            rev_root = _parse_xml(_read_zip_member_bounded(zf, "word/document.xml"), label="word/document.xml")
        return _accepted_in_alignment_scope(rev_root, include_tables=include_tables)
    try:
        text = path.read_text(encoding="utf-8-sig").replace("\r\n", "\n").replace("\r", "\n")
    except (OSError, UnicodeDecodeError) as exc:
        raise TrackChangesError(f"Failed to read revised text file {path}: {exc}") from exc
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
    if a == b:
        return 1.0
    if not a or not b:
        return 0.0
    n, m = len(a), len(b)
    # Trim exact shared prefix & suffix first for fast near-match scoring
    limit = min(n, m)
    pre = 0
    while pre < limit and a[pre] == b[pre]:
        pre += 1
    suf = 0
    while suf < (limit - pre) and a[n - 1 - suf] == b[m - 1 - suf]:
        suf += 1
    mid_a = a[pre : n - suf]
    mid_b = b[pre : m - suf]
    if not mid_a or not mid_b:
        return (2.0 * (pre + suf)) / (n + m)
    if len(mid_a) * len(mid_b) > MAX_PARAGRAPH_DIFF_PRODUCT:
        sa, sb = set(mid_a), set(mid_b)
        mid_sim = (2.0 * len(sa & sb)) / (len(sa) + len(sb))
        mid_matches = mid_sim * (len(mid_a) + len(mid_b)) / 2.0
    else:
        sm = SequenceMatcher(None, mid_a, mid_b, autojunk=False)
        mid_matches = sum(blk.size for blk in sm.get_matching_blocks())
    return (2.0 * (pre + suf + mid_matches)) / (n + m)


def _unique_exact_anchors(orig_texts: list[str], rev_texts: list[str]) -> list[tuple[int, int]]:
    """Find longest monotonic sequence of exact-match paragraphs unique on both sides (patience LIS)."""
    o_counts: dict[str, int] = {}
    r_counts: dict[str, int] = {}
    r_pos: dict[str, int] = {}
    for t in orig_texts:
        o_counts[t] = o_counts.get(t, 0) + 1
    for idx, t in enumerate(rev_texts):
        r_counts[t] = r_counts.get(t, 0) + 1
        r_pos[t] = idx

    candidates: list[tuple[int, int]] = []
    for i, t in enumerate(orig_texts):
        if o_counts[t] == 1 and r_counts.get(t, 0) == 1:
            candidates.append((i, r_pos[t]))
    if not candidates:
        return []

    # LIS on the rev index values
    tails_val: list[int] = []
    tails_idx: list[int] = []
    prev_ptr = [-1] * len(candidates)
    for k, (_, rj) in enumerate(candidates):
        pos = bisect_left(tails_val, rj)
        if pos == len(tails_val):
            tails_val.append(rj)
            tails_idx.append(k)
        else:
            tails_val[pos] = rj
            tails_idx[pos] = k
        if pos > 0:
            prev_ptr[k] = tails_idx[pos - 1]

    lis: list[tuple[int, int]] = []
    cur = tails_idx[-1]
    while cur >= 0:
        lis.append(candidates[cur])
        cur = prev_ptr[cur]
    lis.reverse()
    return lis


_RE_HEADING_PREFIX = re.compile(
    r"^\s*(?:[一二三四五六七八九十百]+[、.．]|[（(][一二三四五六七八九十0-9]+[）)]|"
    r"[0-9]+(?:\.[0-9]+)*[、.．]|第[一二三四五六七八九十百0-9]+[条部分章节])"
)


def _heading_prefix(text: str) -> str | None:
    s = text.strip()
    if not s or len(s) > 64:
        return None
    m = _RE_HEADING_PREFIX.match(s)
    return m.group(0).strip() if m else None


def _align_window_dp(
    orig_texts: list[str],
    rev_texts: list[str],
    editable: list[bool],
    orig_offset: int,
    rev_offset: int,
) -> list[tuple[str, int | None, int | None]]:
    n, m = len(orig_texts), len(rev_texts)
    if n == 0:
        return [("insert", None, rev_offset + j) for j in range(m)]
    if m == 0:
        return [("delete", orig_offset + i, None) for i in range(n)]
    if n * m > MAX_ALIGN_CELLS:
        raise TrackChangesError(
            f"Paragraph alignment window ({n}x{m}) exceeds limit ({MAX_ALIGN_CELLS}); use --edits-json or split the document."
        )
    char_work = sum(len(x) for x in orig_texts) * sum(len(x) for x in rev_texts)
    if char_work > MAX_ALIGN_CHAR_WORK:
        raise TrackChangesError(
            f"Text alignment character work budget exceeded ({char_work} > {MAX_ALIGN_CHAR_WORK}); "
            "use --edits-json or split the document."
        )

    gap_penalty = -0.15
    non_editable_del_penalty = -0.25

    dp = [[0.0] * (m + 1) for _ in range(n + 1)]
    bt = [[""] * (m + 1) for _ in range(n + 1)]
    for i in range(1, n + 1):
        dp[i][0] = dp[i - 1][0] + (gap_penalty if editable[i - 1] else non_editable_del_penalty)
        bt[i][0] = "del"
    for j in range(1, m + 1):
        dp[0][j] = j * gap_penalty
        bt[0][j] = "ins"

    orig_prefixes = [_heading_prefix(t) for t in orig_texts]
    rev_prefixes = [_heading_prefix(t) for t in rev_texts]

    for i in range(1, n + 1):
        del_cost = gap_penalty if editable[i - 1] else non_editable_del_penalty
        opref = orig_prefixes[i - 1]
        for j in range(1, m + 1):
            sim = _paragraph_similarity(orig_texts[i - 1], rev_texts[j - 1])
            if opref and opref == rev_prefixes[j - 1]:
                sim = min(1.0, sim + 0.30)
            pair_score = dp[i - 1][j - 1] + (sim if sim >= 0.18 else sim - 0.50)
            del_score = dp[i - 1][j] + del_cost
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
            ops.append(("pair", orig_offset + i - 1, rev_offset + j - 1))
            i -= 1
            j -= 1
        elif move == "del":
            ops.append(("delete", orig_offset + i - 1, None))
            i -= 1
        else:
            ops.append(("insert", None, rev_offset + j - 1))
            j -= 1
    ops.reverse()
    return ops


def _align_exact_bounded(
    orig: list[str], rev: list[str], offset: int, max_edits: int = 128,
) -> list[tuple[str, int | None, int | None]] | None:
    n, m = len(orig), len(rev)
    if abs(n - m) > max_edits:
        return None
    frontier = {1: 0}
    trace = []
    for distance in range(max_edits + 1):
        trace.append(frontier)
        next_frontier = {}
        for k in range(-distance, distance + 1, 2):
            insertion = k == -distance or (k != distance and frontier[k - 1] < frontier[k + 1])
            x = frontier[k + 1] if insertion else frontier[k - 1] + 1
            y = x - k
            while x < n and y < m and orig[x] == rev[y]:
                x += 1
                y += 1
            next_frontier[k] = x
            if x == n and y == m:
                rows: list[tuple[str, int | None, int | None]] = []
                for d in range(distance, 0, -1):
                    prev = trace[d]
                    diag = x - y
                    insert = diag == -d or (diag != d and prev[diag - 1] < prev[diag + 1])
                    prev_diag = diag + 1 if insert else diag - 1
                    px = prev[prev_diag]
                    py = px - prev_diag
                    while x > px and y > py:
                        x -= 1
                        y -= 1
                        rows.append(("pair", offset + x, offset + y))
                    if insert:
                        y -= 1
                        rows.append(("insert", None, offset + y))
                    else:
                        x -= 1
                        rows.append(("delete", offset + x, None))
                rows.extend(("pair", offset + i, offset + i) for i in range(x - 1, -1, -1))
                return rows[::-1]
        frontier = next_frontier
    return None


def _align_exact_gaps(
    rows: list[tuple[str, int | None, int | None]],
    orig: list[str],
    rev: list[str],
    editable: list[bool],
    start: int,
    orig_end: int,
    rev_end: int,
) -> list[tuple[str, int | None, int | None]]:
    out: list[tuple[str, int | None, int | None]] = []
    oi = rj = start
    gap_start = 0
    for k, (kind, i, j) in enumerate([*rows, ("pair", orig_end, rev_end)]):
        if kind != "pair" or i is None or j is None:
            continue
        if oi < i and rj < j:
            try:
                out.extend(_align_window_dp(orig[oi:i], rev[rj:j], editable[oi:i], oi, rj))
            except TrackChangesError:
                out.extend(rows[gap_start:k])
        else:
            out.extend(rows[gap_start:k])
        if k < len(rows):
            out.append(rows[k])
        oi, rj, gap_start = i + 1, j + 1, k + 1
    return out


def align_nonempty_paragraphs(
    orig_texts: list[str],
    rev_texts: list[str],
    editable_flags: list[bool] | None = None,
) -> list[tuple[str, int | None, int | None]]:
    """Align non-empty paragraphs: fast-path identical sequences, anchor exact matches, DP only on gaps."""
    n, m = len(orig_texts), len(rev_texts)
    if orig_texts == rev_texts:
        return [("pair", i, i) for i in range(n)]

    editable = editable_flags if editable_flags is not None else [True] * n

    # Trim common exact prefix & suffix
    pre = 0
    while pre < n and pre < m and orig_texts[pre] == rev_texts[pre]:
        pre += 1
    suf = 0
    while suf < (n - pre) and suf < (m - pre) and orig_texts[n - 1 - suf] == rev_texts[m - 1 - suf]:
        suf += 1

    ops: list[tuple[str, int | None, int | None]] = [("pair", k, k) for k in range(pre)]
    mid_orig = orig_texts[pre : n - suf]
    mid_rev = rev_texts[pre : m - suf]
    mid_edit = editable[pre : n - suf]

    # When the entire trimmed window fits inside DP budgets, run optimal DP directly so
    # forced unique anchors never split across repeated identical paragraphs (fixes A1).
    mid_cells = len(mid_orig) * len(mid_rev)
    mid_work = sum(len(x) for x in mid_orig) * sum(len(x) for x in mid_rev)
    if mid_cells <= MAX_ALIGN_CELLS and mid_work <= MAX_ALIGN_CHAR_WORK:
        if mid_orig or mid_rev:
            ops.extend(_align_window_dp(mid_orig, mid_rev, mid_edit, pre, pre))
    else:
        shared = Counter(mid_orig) & Counter(mid_rev)
        repeated = {text: count for text, count in shared.items() if count > 1}
        exact = _align_exact_bounded(mid_orig, mid_rev, pre) if repeated else None
        if exact is not None:
            exact = _align_exact_gaps(exact, orig_texts, rev_texts, editable, pre, n - suf, m - suf)
        if exact is not None and all(
            i is None or editable[i] or (j is not None and orig_texts[i] == rev_texts[j])
            for _, i, j in exact
        ):
            ops.extend(exact)
            ops.extend(("pair", n - suf + k, m - suf + k) for k in range(suf))
            return ops
        anchors = _unique_exact_anchors(mid_orig, mid_rev)
        prev_oi = 0
        prev_rj = 0
        for ai, aj in anchors:
            if ai > prev_oi or aj > prev_rj:
                ops.extend(
                    _align_window_dp(
                        mid_orig[prev_oi:ai],
                        mid_rev[prev_rj:aj],
                        mid_edit[prev_oi:ai],
                        pre + prev_oi,
                        pre + prev_rj,
                    )
                )
            ops.append(("pair", pre + ai, pre + aj))
            prev_oi = ai + 1
            prev_rj = aj + 1

        if prev_oi < len(mid_orig) or prev_rj < len(mid_rev):
            ops.extend(
                _align_window_dp(
                    mid_orig[prev_oi:],
                    mid_rev[prev_rj:],
                    mid_edit[prev_oi:],
                    pre + prev_oi,
                    pre + prev_rj,
                )
            )
        paired = Counter(orig_texts[i] for typ, i, j in ops[pre:]
                         if typ == "pair" and i is not None and j is not None and orig_texts[i] == rev_texts[j])
        if any(paired[text] < count for text, count in repeated.items()):
            raise TrackChangesError("Cannot safely align repeated paragraphs within the budget; use --edits-json or split the document.")

    for k in range(suf):
        ops.append(("pair", n - suf + k, m - suf + k))
    return ops


# ---------------------------------------------------------------------------
# Verification engine (Track Changes + Comments + Revised-input parity)
# ---------------------------------------------------------------------------


def verify_redline_docx(
    original_docx: Path,
    redline_docx: Path,
    expected_accepted_paragraphs: list[str],
    clean_docx: Path | None = None,
    expected_comment_ids: list[int] | None = None,
    comments_part: str = "word/comments.xml",
    expected_revised_scope: list[str] | None = None,
    include_tables: bool = False,
    has_unapplied_edits: bool = False,
) -> dict:
    """Verify OOXML structural health, numeric ID uniqueness, comments & rels MIME integrity, and round-trip text."""
    orig_rejected_paras = extract_document_paragraphs(original_docx, mode="reject_all")
    rejected_paras = extract_document_paragraphs(redline_docx, mode="reject_all")
    accepted_paras = extract_document_paragraphs(redline_docx, mode="accept_all")

    with _open_zip_bounded(redline_docx) as zf:
        opc_map = _opc_name_map(zf)
        root = _parse_xml(_read_zip_member_bounded(zf, "word/document.xml"), label="word/document.xml")
        resolved_cpart = _resolve_internal_comments_part(zf)
        active_cpart = resolved_cpart or comments_part
        comments_root = (
            _parse_xml(_read_zip_member_bounded(zf, active_cpart), label=active_cpart)
            if active_cpart.lower() in opc_map
            else None
        )
        ct_root = (
            _parse_xml(_read_zip_member_bounded(zf, "[Content_Types].xml"), label="[Content_Types].xml")
            if "[content_types].xml" in opc_map
            else None
        )

    rev_ids: list[int] = []
    xml_errors: list[str] = []
    ins_count = 0
    del_count = 0
    for elem in root.iter():
        if elem.tag in REVISION_ID_TAGS:
            if elem.tag == f"{W}ins":
                ins_count += 1
                if elem.find(f".//{W}delText") is not None:
                    xml_errors.append("Found <w:delText> inside <w:ins>")
            elif elem.tag == f"{W}del":
                del_count += 1
                if elem.find(f".//{W}t") is not None:
                    xml_errors.append("Found <w:t> inside <w:del>")
            raw_rid = elem.get(f"{W}id")
            rid = _decimal_id(raw_rid)
            if rid is None:
                xml_errors.append(f"Missing or non-decimal w:id={raw_rid!r} on {elem.tag}")
            else:
                rev_ids.append(rid)
            if elem.tag in (f"{W}ins", f"{W}del"):
                if not elem.get(f"{W}author"):
                    xml_errors.append(f"Missing w:author on id={raw_rid}")
                if not elem.get(f"{W}date"):
                    xml_errors.append(f"Missing w:date on id={raw_rid}")

    duplicate_rev_ids = sorted({x for x in rev_ids if rev_ids.count(x) > 1})
    if duplicate_rev_ids:
        xml_errors.append(f"Duplicate numeric revision w:id values: {duplicate_rev_ids}")

    exp_cids = expected_comment_ids or []
    comments_verified = True
    if exp_cids:
        if resolved_cpart is None or resolved_cpart.lower() != comments_part.lower():
            xml_errors.append(f"Comments relationship does not resolve to {comments_part} (got {resolved_cpart!r})")
            comments_verified = False
        if comments_root is None:
            xml_errors.append(f"Missing comments part {comments_part} despite added comments")
            comments_verified = False
        else:
            defined_cids = [_decimal_id(c.get(f"{W}id")) for c in comments_root.findall(f"{W}comment")]
            if any(x is None for x in defined_cids):
                xml_errors.append("Found non-decimal w:id in comments part")
                comments_verified = False
            dup_cids = sorted({x for x in defined_cids if x is not None and defined_cids.count(x) > 1})
            if dup_cids:
                xml_errors.append(f"Duplicate numeric comment w:id values: {dup_cids}")
                comments_verified = False

            starts = [_decimal_id(e.get(f"{W}id")) for e in root.iter(f"{W}commentRangeStart")]
            ends = [_decimal_id(e.get(f"{W}id")) for e in root.iter(f"{W}commentRangeEnd")]
            refs = [_decimal_id(e.get(f"{W}id")) for e in root.iter(f"{W}commentReference")]
            for cid in exp_cids:
                if defined_cids.count(cid) != 1:
                    xml_errors.append(f"Comment id={cid} definition count != 1 in {comments_part}")
                    comments_verified = False
                if starts.count(cid) != 1 or ends.count(cid) != 1 or refs.count(cid) != 1:
                    xml_errors.append(f"Comment id={cid} anchor mismatch (start/end/ref)")
                    comments_verified = False
        has_ct = ct_root is not None and _effective_content_type(ct_root, comments_part) == COMMENTS_CONTENT_TYPE
        if not has_ct:
            xml_errors.append(f"Missing effective comments ContentType for /{comments_part} in [Content_Types].xml")
            comments_verified = False
        has_rels_ct = (
            ct_root is not None
            and _effective_content_type(ct_root, "word/_rels/document.xml.rels") == RELS_CONTENT_TYPE
        )
        if not has_rels_ct:
            xml_errors.append("Missing effective relationships ContentType for /word/_rels/document.xml.rels")
            comments_verified = False

    reject_matches_original = rejected_paras == orig_rejected_paras
    accept_matches_expected = accepted_paras == expected_accepted_paragraphs
    clean_matches_accept = True
    if clean_docx is not None:
        clean_paras = extract_document_paragraphs(clean_docx, mode="current")
        clean_matches_accept = clean_paras == accepted_paras

    accept_matches_revised_input: bool | None = None
    if expected_revised_scope is not None:
        accepted_scope = _accepted_in_alignment_scope(root, include_tables=include_tables)
        accept_matches_revised_input = accepted_scope == expected_revised_scope

    structural_ok = (
        not xml_errors
        and comments_verified
        and reject_matches_original
        and accept_matches_expected
        and clean_matches_accept
    )
    if not structural_ok:
        status = "failed"
    elif accept_matches_revised_input is False or has_unapplied_edits:
        status = "partial"
    else:
        status = "ok"

    res = {
        "status": status,
        "ins_elements": ins_count,
        "del_elements": del_count,
        "unique_revision_ids": len(set(rev_ids)),
        "comments_part": comments_part if exp_cids else None,
        "comments_added": len(exp_cids),
        "comments_verified": comments_verified,
        "reject_matches_original": reject_matches_original,
        "accept_matches_expected": accept_matches_expected,
        "clean_matches_accept": clean_matches_accept,
        "xml_errors": xml_errors,
    }
    if accept_matches_revised_input is not None:
        res["accept_matches_revised_input"] = accept_matches_revised_input
    return res


def _load_or_init_comments(zf: zipfile.ZipFile) -> tuple[str, etree._Element | None, etree._Element]:
    opc_map = _opc_name_map(zf)
    resolved = _resolve_internal_comments_part(zf)
    if resolved is not None:
        actual = opc_map.get(resolved.lower())
        if actual is not None:
            existing = _parse_xml(_read_zip_member_bounded(zf, actual), label=actual)
            return actual, existing, deepcopy(existing)
        return resolved, None, etree.Element(f"{W}comments", nsmap={"w": W_URI})

    # No existing comments relationship: pick default unless occupied case-insensitively by another part
    candidate = "word/comments.xml"
    if candidate.lower() in opc_map:
        n = 2
        while f"word/comments-{n}.xml".lower() in opc_map:
            n += 1
        candidate = f"word/comments-{n}.xml"
    return candidate, None, etree.Element(f"{W}comments", nsmap={"w": W_URI})


def _make_sibling_temp(target: Path) -> Path:
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent))
        os.close(fd)
        return Path(tmp_name)
    except OSError as exc:
        raise TrackChangesError(f"Failed creating staging temp file for {target}: {exc}") from exc


def _publish_outputs_atomically(pairs: list[tuple[Path, Path]]) -> None:
    """Publish one or two staged temp files; preserve backup on failed rollback & convert OSError."""
    if not pairs:
        return
    if len(pairs) == 1:
        tmp0, dst0 = pairs[0]
        try:
            os.replace(tmp0, dst0)
        except OSError as exc:
            raise TrackChangesError(f"Failed publishing output {dst0}: {exc}") from exc
        return

    tmp0, dst0 = pairs[0]
    tmp1, dst1 = pairs[1]
    bak0: Path | None = None
    first_replaced = False
    try:
        if dst0.exists():
            bak0 = _make_sibling_temp(dst0)
            try:
                shutil.copy2(dst0, bak0)
            except OSError as exc:
                bak0.unlink(missing_ok=True)
                bak0 = None
                raise TrackChangesError(f"Failed backing up existing output {dst0}: {exc}") from exc
        try:
            os.replace(tmp0, dst0)
        except OSError as exc:
            if bak0 is not None:
                bak0.unlink(missing_ok=True)
            raise TrackChangesError(f"Failed publishing output {dst0}: {exc}") from exc
        first_replaced = True
        os.replace(tmp1, dst1)
    except TrackChangesError:
        raise
    except OSError as exc:
        if first_replaced:
            if bak0 is not None and bak0.exists():
                try:
                    os.replace(bak0, dst0)
                except OSError as rb_exc:
                    # Preserve intact backup on disk instead of risky in-place truncation (fixes S-F2/A4)
                    raise TrackChangesError(
                        f"Failed publishing {dst1} ({exc}); rollback of {dst0} also failed ({rb_exc}); "
                        f"intact backup preserved at: {bak0}"
                    ) from exc
                raise TrackChangesError(
                    f"Failed publishing {dst1} ({exc}); rolled back {dst0} to previous file."
                ) from exc
            try:
                dst0.unlink(missing_ok=True)
            except OSError as rb_exc:
                raise TrackChangesError(
                    f"Failed publishing {dst1} ({exc}); rollback removal of new {dst0} also failed ({rb_exc})."
                ) from exc
            raise TrackChangesError(
                f"Failed publishing {dst1} ({exc}); rolled back newly published {dst0}."
            ) from exc
        if bak0 is not None:
            bak0.unlink(missing_ok=True)
        raise TrackChangesError(f"Failed publishing outputs: {exc}") from exc
    if bak0 is not None:
        bak0.unlink(missing_ok=True)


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
    """Apply explicit paragraph edits (`[{"paragraph_index": int, "revised_text": str|None, "note"?: ...}]`)."""
    _validate_io_paths([original_docx], [output_docx, clean_output_docx])
    stamp = iso_date or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    with _open_zip_bounded(original_docx) as zf:
        xml_bytes = _read_zip_member_bounded(zf, "word/document.xml")
        comments_part, existing_comments_root, comments_root = _load_or_init_comments(zf)

    redline_root = _parse_xml(xml_bytes, label="word/document.xml")
    clean_root = _parse_xml(xml_bytes, label="word/document.xml") if clean_output_docx else None

    redline_paras = iter_editable_paragraphs(redline_root)
    clean_paras = iter_editable_paragraphs(clean_root) if clean_root is not None else None
    id_counter = [_next_global_id(redline_root, existing_comments_root)]

    edit_map: dict[int, str | None] = {}
    note_items: list[tuple[int, dict | str]] = []
    for item in edits:
        if not isinstance(item, dict) or "paragraph_index" not in item:
            raise TrackChangesError(f"Invalid edit entry: {item!r}")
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

    # Pre-check whole-cell & sectPr paragraph deletions BEFORE mutating or writing any file
    planned_delete_elems: set[etree._Element] = set()
    for idx, new_text in edit_map.items():
        if new_text is None:
            p, _ = redline_paras[idx]
            if not paragraph_unsafe_reasons(p):
                planned_delete_elems.add(p)
    _validate_no_empty_cells(planned_delete_elems)
    _validate_no_sectpr_deletions(planned_delete_elems)

    modified = 0
    deleted = 0
    skipped: list[dict] = []

    for idx, new_text in sorted(edit_map.items()):
        p, loc = redline_paras[idx]
        reasons = paragraph_unsafe_reasons(p)
        if reasons:
            if new_text is None or extract_paragraph_text(p, mode="current") != new_text:
                skipped.append({"paragraph_index": idx, "location": loc, "reasons": reasons})
            continue
        if new_text is None:
            deleted_style_templates[eidx] = deepcopy(p)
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

    added_cids: list[int] = []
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

    tmp_redline: Path | None = None
    tmp_clean: Path | None = None
    try:
        tmp_redline = _make_sibling_temp(output_docx)
        tmp_clean = _make_sibling_temp(clean_output_docx) if clean_output_docx else None
        _write_modified_docx_to_path(
            original_docx, tmp_redline, redline_bytes, comments_part=comments_part, comments_xml=comments_bytes
        )
        if tmp_clean is not None and clean_root is not None:
            clean_bytes = etree.tostring(clean_root, xml_declaration=True, encoding="UTF-8", standalone=True)
            _write_modified_docx_to_path(original_docx, tmp_clean, clean_bytes)

        expected_from_orig = _compute_expected_accepted_for_edits(
            original_docx, edit_map, {s["paragraph_index"] for s in skipped}
        )
        verification = verify_redline_docx(
            original_docx,
            tmp_redline,
            expected_from_orig,
            tmp_clean,
            expected_comment_ids=added_cids,
            comments_part=comments_part,
            has_unapplied_edits=bool(skipped),
        )
        if verification["status"] == "failed":
            raise TrackChangesError(f"Redline verification failed: {verification}")

        pub_pairs = [(tmp_redline, output_docx)]
        if tmp_clean is not None and clean_output_docx is not None:
            pub_pairs.append((tmp_clean, clean_output_docx))
        _publish_outputs_atomically(pub_pairs)
    except Exception:
        if tmp_redline is not None:
            tmp_redline.unlink(missing_ok=True)
        if tmp_clean is not None:
            tmp_clean.unlink(missing_ok=True)
        raise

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
    with _open_zip_bounded(original_docx) as zf:
        root = _parse_xml(_read_zip_member_bounded(zf, "word/document.xml"), label="word/document.xml")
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
    _validate_io_paths([original_docx, revised_input], [output_docx, clean_output_docx])
    stamp = iso_date or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    rev_paras = _read_revised_paragraphs(
        revised_input, strip_sections=strip_sections, include_tables=include_tables
    )
    if not rev_paras:
        raise TrackChangesError("Revised input contains no non-empty paragraphs.")

    with _open_zip_bounded(original_docx) as zf:
        xml_bytes = _read_zip_member_bounded(zf, "word/document.xml")
        comments_part, existing_comments_root, comments_root = _load_or_init_comments(zf)

    redline_root = _parse_xml(xml_bytes, label="word/document.xml")
    clean_root = _parse_xml(xml_bytes, label="word/document.xml") if clean_output_docx else None

    redline_editable = iter_editable_paragraphs(redline_root)
    clean_editable = iter_editable_paragraphs(clean_root) if clean_root is not None else None
    id_counter = [_next_global_id(redline_root, existing_comments_root)]

    nonempty_indices: list[int] = []
    nonempty_texts: list[str] = []
    nonempty_editable: list[bool] = []
    for idx, (p, loc) in enumerate(redline_editable):
        if not include_tables and loc != "body":
            continue
        t = extract_paragraph_text(p, mode="current").strip()
        if t:
            nonempty_indices.append(idx)
            nonempty_texts.append(t)
            nonempty_editable.append(not bool(paragraph_unsafe_reasons(p)))

    if not nonempty_indices:
        raise TrackChangesError("Original .docx has no non-empty paragraphs to align.")

    ops = align_nonempty_paragraphs(nonempty_texts, rev_paras, editable_flags=nonempty_editable)

    # Pre-check whole-cell & sectPr paragraph deletions BEFORE mutation
    planned_delete_elems: set[etree._Element] = set()
    for kind, oi, _ in ops:
        if kind == "delete" and oi is not None:
            eidx = nonempty_indices[oi]
            p, _ = redline_editable[eidx]
            if not paragraph_unsafe_reasons(p):
                planned_delete_elems.add(p)
    _validate_no_empty_cells(planned_delete_elems)
    _validate_no_sectpr_deletions(planned_delete_elems)

    modified = 0
    deleted = 0
    inserted = 0
    skipped: list[dict] = []

    last_anchor_idx = nonempty_indices[0]
    pending_inserts_after: dict[int, list[tuple[str, int | None]]] = {}
    pending_inserts_before_first: list[tuple[str, int | None]] = []
    expected_by_edit_idx: dict[int, str | None] = {}
    deleted_clean_indices: list[int] = []
    deleted_style_templates: dict[int, etree._Element] = {}

    # Pair adjacent delete/insert runs 1-to-1 so replaced paragraphs keep their original
    # heading/body formatting and any attached comment stays on the live replacement paragraph.
    insert_replaced_eidx: dict[int, int] = {}
    idx_op = 0
    while idx_op < len(ops):
        if ops[idx_op][0] not in ("delete", "insert"):
            idx_op += 1
            continue
        run_start = idx_op
        dels_in_run: list[int] = []
        ins_in_run: list[int] = []
        while idx_op < len(ops) and ops[idx_op][0] in ("delete", "insert"):
            if ops[idx_op][0] == "delete" and ops[idx_op][1] is not None:
                dels_in_run.append(nonempty_indices[ops[idx_op][1]])
            elif ops[idx_op][0] == "insert":
                ins_in_run.append(idx_op)
            idx_op += 1
        for d_eidx, ins_op_pos in zip(dels_in_run, ins_in_run):
            insert_replaced_eidx[ins_op_pos] = d_eidx

    for op_pos, (kind, oi, rj) in enumerate(ops):
        if kind == "pair":
            assert oi is not None and rj is not None
            eidx = nonempty_indices[oi]
            last_anchor_idx = eidx
            p, loc = redline_editable[eidx]
            reasons = paragraph_unsafe_reasons(p)
            if reasons:
                if extract_paragraph_text(p, mode="current").strip() != rev_paras[rj]:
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
            deleted_style_templates[eidx] = deepcopy(p)
            _mark_paragraph_deleted(p, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=False)
            deleted_clean_indices.append(eidx)
            expected_by_edit_idx[eidx] = None
            deleted += 1
        elif kind == "insert":
            assert rj is not None
            rep_eidx = insert_replaced_eidx.get(op_pos)
            if oi is None and last_anchor_idx == nonempty_indices[0] and not expected_by_edit_idx and not skipped:
                pending_inserts_before_first.append((rev_paras[rj], rep_eidx))
            else:
                pending_inserts_after.setdefault(last_anchor_idx, []).append((rev_paras[rj], rep_eidx))
            inserted += 1

    def insert_paragraphs(
        root_editable: list[tuple[etree._Element, str]], clean_mode: bool
    ) -> dict[int, etree._Element]:
        repl_map: dict[int, etree._Element] = {}
        if pending_inserts_before_first:
            first_p = root_editable[nonempty_indices[0]][0]
            parent = first_p.getparent()
            assert parent is not None
            pos = list(parent).index(first_p)
            for offset, (text, rep_eidx) in enumerate(pending_inserts_before_first):
                if rep_eidx is not None:
                    style_p = deleted_style_templates.get(rep_eidx, root_editable[rep_eidx][0])
                else:
                    style_p = first_p
                np = _make_inserted_paragraph(
                    style_p, text, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=clean_mode
                )
                parent.insert(pos + offset, np)
                if rep_eidx is not None:
                    repl_map[rep_eidx] = np
        for anchor_idx, items in pending_inserts_after.items():
            anchor_p = root_editable[anchor_idx][0]
            parent = anchor_p.getparent()
            assert parent is not None
            pos = list(parent).index(anchor_p) + 1
            for offset, (text, rep_eidx) in enumerate(items):
                if rep_eidx is not None:
                    style_p = deleted_style_templates.get(rep_eidx, root_editable[rep_eidx][0])
                else:
                    style_p = anchor_p
                np = _make_inserted_paragraph(
                    style_p, text, author=author, iso_date=stamp, id_counter=id_counter, clean_mode=clean_mode
                )
                parent.insert(pos + offset, np)
                if rep_eidx is not None:
                    repl_map[rep_eidx] = np
        return repl_map

    replacement_para_by_deleted_idx = insert_paragraphs(redline_editable, clean_mode=False)
    if clean_editable is not None:
        insert_paragraphs(clean_editable, clean_mode=True)
        for eidx in deleted_clean_indices:
            _mark_paragraph_deleted(
                clean_editable[eidx][0], author=author, iso_date=stamp, id_counter=[0], clean_mode=True
            )

    added_cids: list[int] = []
    for nitem in notes or []:
        idx = nitem["paragraph_index"]
        if not isinstance(idx, int) or idx < 0 or idx >= len(redline_editable):
            raise TrackChangesError(f"Invalid note paragraph_index: {idx} (total editable: {len(redline_editable)})")
        p = replacement_para_by_deleted_idx.get(idx, redline_editable[idx][0])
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

    tmp_redline: Path | None = None
    tmp_clean: Path | None = None
    try:
        tmp_redline = _make_sibling_temp(output_docx)
        tmp_clean = _make_sibling_temp(clean_output_docx) if clean_output_docx else None
        _write_modified_docx_to_path(
            original_docx, tmp_redline, redline_bytes, comments_part=comments_part, comments_xml=comments_bytes
        )
        if tmp_clean is not None and clean_root is not None:
            clean_bytes = etree.tostring(clean_root, xml_declaration=True, encoding="UTF-8", standalone=True)
            _write_modified_docx_to_path(original_docx, tmp_clean, clean_bytes)

        expected_accepted = _compute_expected_accepted_for_alignment(
            original_docx,
            expected_by_edit_idx,
            [t for t, _ in pending_inserts_before_first],
            {k: [t for t, _ in v] for k, v in pending_inserts_after.items()},
            nonempty_indices[0],
        )
        verification = verify_redline_docx(
            original_docx,
            tmp_redline,
            expected_accepted,
            tmp_clean,
            expected_comment_ids=added_cids,
            comments_part=comments_part,
            expected_revised_scope=rev_paras,
            include_tables=include_tables,
            has_unapplied_edits=bool(skipped),
        )
        if verification["status"] == "failed":
            raise TrackChangesError(f"Redline verification failed: {verification}")

        pub_pairs = [(tmp_redline, output_docx)]
        if tmp_clean is not None and clean_output_docx is not None:
            pub_pairs.append((tmp_clean, clean_output_docx))
        _publish_outputs_atomically(pub_pairs)
    except Exception:
        if tmp_redline is not None:
            tmp_redline.unlink(missing_ok=True)
        if tmp_clean is not None:
            tmp_clean.unlink(missing_ok=True)
        raise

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
    with _open_zip_bounded(original_docx) as zf:
        root = _parse_xml(_read_zip_member_bounded(zf, "word/document.xml"), label="word/document.xml")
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
    if out_path is not None:
        _validate_io_paths([original_docx], [out_path])
    with _open_zip_bounded(original_docx) as zf:
        root = _parse_xml(_read_zip_member_bounded(zf, "word/document.xml"), label="word/document.xml")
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
        _atomic_write_text(out_path, json.dumps(records, ensure_ascii=False, indent=2) + "\n")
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
    parser.add_argument(
        "--allow-partial",
        action="store_true",
        help="Return exit code 0 instead of 3 when verification status is 'partial'.",
    )
    parser.add_argument("--verify-json", type=Path, help="Optional path to write verification report JSON.")
    args = parser.parse_args(argv)

    try:
        all_inputs = [args.original, args.revised, args.edits_json, args.notes_json]
        all_outputs = [args.output, args.clean_output, args.verify_json, args.dump_paragraphs]
        _validate_io_paths(all_inputs, all_outputs)

        if args.dump_paragraphs:
            records = dump_paragraphs_json(args.original, args.dump_paragraphs)
            print(f"Dumped {len(records)} paragraphs to {args.dump_paragraphs}")
            return 0

        if not args.output:
            raise TrackChangesError("--output is required unless --dump-paragraphs is specified")

        notes = None
        if args.notes_json:
            try:
                notes = json.loads(args.notes_json.read_text(encoding="utf-8-sig"))
            except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
                raise TrackChangesError(f"Failed to read notes JSON {args.notes_json}: {exc}") from exc

        if args.edits_json:
            try:
                edits = json.loads(args.edits_json.read_text(encoding="utf-8-sig"))
            except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
                raise TrackChangesError(f"Failed to read edits JSON {args.edits_json}: {exc}") from exc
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
            raise TrackChangesError("Provide either a revised file path or --edits-json")

        if args.verify_json:
            _atomic_write_text(args.verify_json, json.dumps(report, ensure_ascii=False, indent=2) + "\n")

        print(json.dumps(report, ensure_ascii=False, indent=2))
        if report["verification"]["status"] == "partial" and not args.allow_partial:
            return 3
        return 0
    except TrackChangesError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
