from __future__ import annotations

import importlib.util
from pathlib import Path
import sys
import zipfile

from docx import Document
from lxml import etree
import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "skills" / "legal-writing-deai" / "scripts" / "docx_track_changes.py"
W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_URI}}}"


def load_tc_module():
    spec = importlib.util.spec_from_file_location("docx_track_changes", SCRIPT)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    sys.modules["docx_track_changes"] = mod
    spec.loader.exec_module(mod)
    return mod


tc = load_tc_module()


def _make_sample_docx(path: Path, paragraphs: list[str], *, with_table: bool = False) -> Path:
    doc = Document()
    for idx, text in enumerate(paragraphs):
        p = doc.add_paragraph()
        r = p.add_run(text)
        if idx == 0:
            r.bold = True
    if with_table:
        tbl = doc.add_table(rows=1, cols=2)
        tbl.cell(0, 0).text = "证据1"
        tbl.cell(0, 1).text = "充分证明了原告的履约诚意"
    doc.save(path)
    return path


def test_edits_json_redline_comments_and_clean_bidirectional(tmp_path: Path):
    src = _make_sample_docx(
        tmp_path / "orig.docx",
        [
            "代理词",
            "在当前背景下，被告星澜测科公司严重违约，应当赔付人民币100,000元。",
            "综上所述，恳请依法支持原告全部诉请。",
        ],
        with_table=True,
    )
    redline = tmp_path / "redline.docx"
    clean = tmp_path / "clean.docx"

    edits = [
        {
            "paragraph_index": 1,
            "revised_text": "被告星澜测科公司构成违约，应赔付人民币100,000元。",
            "note": {
                "change_type": "限缩/删除",
                "reason": "删去“严重”空修饰，如主张惩罚性赔偿需保留。",
                "suggestion": "请主办律师确认。",
            },
        },
        {"paragraph_index": 4, "revised_text": "证明原告已按约付款"},
    ]
    report = tc.generate_redline_from_edits(
        src,
        edits,
        redline,
        clean_output_docx=clean,
        author="TestLawyer",
        iso_date="2026-06-18T00:00:00Z",
    )
    assert report["verification"]["status"] == "ok"
    assert report["modified_paragraphs"] == 2
    assert report["comments_added"] == 1
    assert report["verification"]["comments_verified"] is True
    assert report["verification"]["reject_matches_original"] is True
    assert report["verification"]["accept_matches_expected"] is True
    assert report["verification"]["clean_matches_accept"] is True

    with zipfile.ZipFile(redline, "r") as zf:
        assert "word/comments.xml" in zf.namelist()
        c_xml = zf.read("word/comments.xml").decode("utf-8")
        assert "【改动性质】限缩/删除" in c_xml
        assert "【建议】请主办律师确认。" in c_xml
        root = etree.fromstring(zf.read("word/document.xml"))
    p0 = root.find(f".//{W}body/{W}p")
    assert p0 is not None and p0.find(f".//{W}b") is not None


def test_appends_comments_without_clobbering_existing_comments(tmp_path: Path):
    src = _make_sample_docx(
        tmp_path / "orig.docx",
        ["第一段原稿。", "第二段原稿，显而易见违约。"],
    )
    step1 = tmp_path / "step1.docx"
    tc.generate_redline_from_edits(
        src,
        [{"paragraph_index": 0, "revised_text": "第一段原稿。", "note": "既有批注一"}],
        step1,
        iso_date="2026-06-18T00:00:00Z",
    )
    step2 = tmp_path / "step2.docx"
    rep2 = tc.generate_redline_from_edits(
        step1,
        [
            {
                "paragraph_index": 1,
                "revised_text": "第二段原稿，构成违约。",
                "note": "新增批注二",
            }
        ],
        step2,
        iso_date="2026-06-19T00:00:00Z",
    )
    assert rep2["verification"]["status"] == "ok"
    with zipfile.ZipFile(step2, "r") as zf:
        c_root = etree.fromstring(zf.read("word/comments.xml"))
    comments = c_root.findall(f"{W}comment")
    assert len(comments) == 2
    ids = [c.get(f"{W}id") for c in comments]
    assert len(set(ids)) == 2
    full_c_text = "".join(c_root.itertext())
    assert "既有批注一" in full_c_text
    assert "新增批注二" in full_c_text


def test_semantic_diff_cleanup_reduces_fragmented_redlines(tmp_path: Path):
    orig_line = "在当前的商业背景下，被告的违约行为给原告的正常业务带来了极其恶劣的影响。"
    rev_line = "被告违约行为导致原告业务受损。"
    src = _make_sample_docx(tmp_path / "frag.docx", [orig_line])

    raw_out = tmp_path / "raw.docx"
    clean_diff_out = tmp_path / "semantic.docx"
    rep_raw = tc.generate_redline_from_edits(
        src, [{"paragraph_index": 0, "revised_text": rev_line}], raw_out, semantic_cleanup=False
    )
    rep_sem = tc.generate_redline_from_edits(
        src, [{"paragraph_index": 0, "revised_text": rev_line}], clean_diff_out, semantic_cleanup=True
    )
    assert rep_raw["verification"]["status"] == "ok"
    assert rep_sem["verification"]["status"] == "ok"
    raw_ops = rep_raw["verification"]["ins_elements"] + rep_raw["verification"]["del_elements"]
    sem_ops = rep_sem["verification"]["ins_elements"] + rep_sem["verification"]["del_elements"]
    assert sem_ops < raw_ops


def test_merged_cell_elements_table_redline_preserves_gridspan(tmp_path: Path):
    src = tmp_path / "elements.docx"
    doc = Document()
    doc.add_paragraph("要素式起诉状")
    tbl = doc.add_table(rows=2, cols=3)
    tbl.cell(0, 0).merge(tbl.cell(0, 2)).text = "事实与理由"
    tbl.cell(1, 0).text = "违约经过"
    tbl.cell(1, 1).merge(tbl.cell(1, 2)).text = "被告恶意拖欠人民币100,000元，显系公然违约！"
    doc.save(src)

    records = tc.dump_paragraphs_json(src)
    target = [r for r in records if "公然违约" in r["text"]][0]
    assert target["location"] == "table_cell"
    assert target["editable"] is True

    redline = tmp_path / "elements-redline.docx"
    clean = tmp_path / "elements-clean.docx"
    rep = tc.generate_redline_from_edits(
        src,
        [
            {
                "paragraph_index": target["paragraph_index"],
                "revised_text": "被告逾期未付人民币100,000元，构成违约。",
            }
        ],
        redline,
        clean_output_docx=clean,
    )
    assert rep["verification"]["status"] == "ok"
    with zipfile.ZipFile(redline, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    grid_spans = root.findall(f".//{W}gridSpan")
    assert len(grid_spans) >= 2


def test_text_alignment_supports_modify_delete_and_insert(tmp_path: Path):
    src = _make_sample_docx(
        tmp_path / "orig.docx",
        [
            "民事代理词",
            "随着数字经济蓬勃发展，本案具有极其重要的示范意义。",
            "2026年1月10日，双方签订《购销合同》，约定货款人民币200,000元（见证据1）。",
            "综上所述，被告显而易见应当承担违约责任。",
        ],
    )
    rev_txt = tmp_path / "rev.md"
    rev_txt.write_text(
        "\n\n".join(
            [
                "民事代理词",
                "2026年1月10日，双方签订《购销合同》，约定货款人民币200,000元（见证据1）。",
                "2026年2月1日，原告已依约履行全部义务。",
                "综上所述，被告应承担违约责任。",
            ]
        ),
        encoding="utf-8",
    )
    redline = tmp_path / "redline.docx"
    clean = tmp_path / "clean.docx"
    report = tc.generate_redline_from_text(
        src,
        rev_txt,
        redline,
        clean_output_docx=clean,
        iso_date="2026-06-18T00:00:00Z",
    )
    assert report["verification"]["status"] == "ok"
    assert report["deleted_paragraphs"] == 1
    assert report["inserted_paragraphs"] == 1
    assert report["modified_paragraphs"] >= 1


def test_refuses_in_place_overwrite(tmp_path: Path):
    src = _make_sample_docx(tmp_path / "orig.docx", ["测试段落。"])
    with pytest.raises(tc.TrackChangesError):
        tc.generate_redline_from_edits(
            src, [{"paragraph_index": 0, "revised_text": "修改后。"}], src
        )


def test_skips_paragraph_with_existing_track_changes_safely(tmp_path: Path):
    src = _make_sample_docx(tmp_path / "orig.docx", ["普通段落。", "将被改写。"])
    first_redline = tmp_path / "first.docx"
    tc.generate_redline_from_edits(
        src,
        [{"paragraph_index": 1, "revised_text": "已含修订。"}],
        first_redline,
        iso_date="2026-06-18T00:00:00Z",
    )
    second_redline = tmp_path / "second.docx"
    report = tc.generate_redline_from_edits(
        first_redline,
        [
            {"paragraph_index": 0, "revised_text": "普通段落已改。"},
            {"paragraph_index": 1, "revised_text": "尝试覆盖已有修订。"},
        ],
        second_redline,
        iso_date="2026-06-19T00:00:00Z",
    )
    assert report["modified_paragraphs"] == 1
    assert len(report["skipped_paragraphs"]) == 1
    assert report["skipped_paragraphs"][0]["paragraph_index"] == 1


def test_rejects_emptying_table_cell_before_writing(tmp_path: Path):
    src = _make_sample_docx(tmp_path / "tbl.docx", ["标题"], with_table=True)
    records = tc.dump_paragraphs_json(src)
    cell_para = [r for r in records if r["location"] == "table_cell"][0]
    out = tmp_path / "should_not_exist.docx"
    with pytest.raises(tc.TrackChangesError, match="table cell"):
        tc.generate_redline_from_edits(
            src,
            [{"paragraph_index": cell_para["paragraph_index"], "revised_text": None}],
            out,
        )
    assert not out.exists()


def test_signed_numeric_comment_id_normalization_and_collision_detection(tmp_path: Path):
    src = _make_sample_docx(tmp_path / "signed.docx", ["第一段。", "第二段。"])
    step1 = tmp_path / "step1.docx"
    tc.generate_redline_from_edits(
        src,
        [{"paragraph_index": 0, "revised_text": "第一段。", "note": "初始批注"}],
        step1,
        iso_date="2026-06-18T00:00:00Z",
    )
    # Rewrite comment w:id from "1" to "+1" inside step1
    signed_src = tmp_path / "signed_src.docx"
    with zipfile.ZipFile(step1, "r") as zin, zipfile.ZipFile(signed_src, "w") as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename in ("word/document.xml", "word/comments.xml"):
                raw = raw.replace(b'w:id="1"', b'w:id="+1"')
            zout.writestr(item, raw)

    step2 = tmp_path / "step2.docx"
    rep = tc.generate_redline_from_edits(
        signed_src,
        [{"paragraph_index": 1, "revised_text": "第二段已改。", "note": "新增批注"}],
        step2,
        iso_date="2026-06-19T00:00:00Z",
    )
    assert rep["verification"]["status"] == "ok"
    with zipfile.ZipFile(step2, "r") as zf:
        c_root = etree.fromstring(zf.read("word/comments.xml"))
    ids = [tc._decimal_id(c.get(f"{W}id")) for c in c_root.findall(f"{W}comment")]
    assert len(ids) == 2 and len(set(ids)) == 2


def test_creates_missing_document_rels_and_supports_non_default_comments_part(tmp_path: Path):
    # Minimal .docx with NO word/_rels/document.xml.rels
    no_rels = tmp_path / "no_rels.docx"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body><w:p><w:r><w:t>测试段落。</w:t></w:r></w:p></w:body></w:document>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(no_rels, "w") as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", doc_xml)

    out1 = tmp_path / "out_created_rels.docx"
    rep1 = tc.generate_redline_from_edits(
        no_rels,
        [{"paragraph_index": 0, "revised_text": "测试段落修改。", "note": "补建关系批注"}],
        out1,
    )
    assert rep1["verification"]["status"] == "ok"
    with zipfile.ZipFile(out1, "r") as zf:
        assert "word/_rels/document.xml.rels" in zf.namelist()
        assert "word/comments.xml" in zf.namelist()

    # Non-default comments target: word/alt-comments.xml
    alt_src = tmp_path / "alt_comments_src.docx"
    with zipfile.ZipFile(out1, "r") as zin, zipfile.ZipFile(alt_src, "w") as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "word/comments.xml":
                zout.writestr("word/alt-comments.xml", raw)
            elif item.filename == "word/_rels/document.xml.rels":
                zout.writestr(item.filename, raw.replace(b'Target="comments.xml"', b'Target="alt-comments.xml"'))
            elif item.filename == "[Content_Types].xml":
                zout.writestr(item.filename, raw.replace(b"/word/comments.xml", b"/word/alt-comments.xml"))
            else:
                zout.writestr(item, raw)

    # Add a fresh paragraph to alt_src without existing track changes so we can append a second comment
    alt_out = tmp_path / "alt_out.docx"
    rep2 = tc.generate_redline_from_edits(
        alt_src,
        [{"paragraph_index": 0, "revised_text": "测试段落。", "note": "追加到alt"}],
        alt_out,
    )
    # Paragraph 0 already has track changes so edit is skipped, verify non-default part resolution still works cleanly
    with zipfile.ZipFile(alt_out, "r") as zf:
        assert "word/alt-comments.xml" in zf.namelist()
        assert "word/comments.xml" not in zf.namelist()


def test_inserted_paragraph_strips_sectpr_and_orders_ppr(tmp_path: Path):
    src = tmp_path / "sect.docx"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>"
        "<w:p><w:pPr><w:jc w:val=\"left\"/><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:pPr>"
        "<w:r><w:t>第一段含分节符。</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>尾段。</w:t></w:r></w:p>"
        "</w:body></w:document>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", doc_xml)

    rev_md = tmp_path / "sect_rev.md"
    rev_md.write_text("第一段含分节符。\n\n新插段落。\n\n尾段。", encoding="utf-8")
    out = tmp_path / "sect_out.docx"
    rep = tc.generate_redline_from_text(src, rev_md, out)
    assert rep["verification"]["status"] == "ok"
    with zipfile.ZipFile(out, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    paras = root.findall(f".//{W}body/{W}p")
    assert len(paras) == 3
    # Inserted paragraph (index 1) must NOT carry cloned w:sectPr
    assert paras[1].find(f"{W}pPr/{W}sectPr") is None
    assert paras[0].find(f"{W}pPr/{W}sectPr") is not None

    # Deleting paragraph 0 (which has w:sectPr) must place w:rPr BEFORE w:sectPr
    del_out = tmp_path / "sect_del.docx"
    rep_del = tc.generate_redline_from_edits(
        src, [{"paragraph_index": 0, "revised_text": None}], del_out
    )
    assert rep_del["verification"]["status"] == "ok"
    with zipfile.ZipFile(del_out, "r") as zf:
        del_root = etree.fromstring(zf.read("word/document.xml"))
    ppr0 = del_root.find(f".//{W}body/{W}p/{W}pPr")
    tags = [c.tag for c in ppr0]
    assert tags.index(f"{W}rPr") < tags.index(f"{W}sectPr")


def test_partial_status_when_alignment_skips_preexisting_tracked_paragraph(tmp_path: Path):
    src = _make_sample_docx(tmp_path / "p.docx", ["第一段不变。", "第二段原文。"])
    step1 = tmp_path / "step1.docx"
    tc.generate_redline_from_edits(
        src, [{"paragraph_index": 1, "revised_text": "第二段已有修订。"}], step1
    )
    rev_md = tmp_path / "rev.md"
    rev_md.write_text("第一段改后。\n\n第二段目标改稿。", encoding="utf-8")
    step2 = tmp_path / "step2.docx"
    rep = tc.generate_redline_from_text(step1, rev_md, step2)
    assert rep["skipped_paragraphs"]
    assert rep["verification"]["accept_matches_revised_input"] is False
    assert rep["verification"]["status"] == "partial"


def test_semantic_cleanup_preserves_bold_protected_modal_word(tmp_path: Path):
    src = tmp_path / "styled.docx"
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("在当前背景下甲方")
    r_modal = p.add_run("不得")
    r_modal.bold = True
    p.add_run("以任何极端理由拖延付款。")
    doc.save(src)

    out = tmp_path / "styled_out.docx"
    rep = tc.generate_redline_from_edits(
        src,
        [{"paragraph_index": 0, "revised_text": "甲方不得逾期付款。"}],
        out,
        semantic_cleanup=True,
    )
    assert rep["verification"]["status"] == "ok"
    with zipfile.ZipFile(out, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    # Unchanged bold run "不得" must remain outside w:del/w:ins with bold formatting intact
    bold_runs = [
        "".join(r.itertext())
        for r in root.findall(f".//{W}body/{W}p/{W}r")
        if r.find(f"{W}rPr/{W}b") is not None
    ]
    assert any("不得" in txt for txt in bold_runs)


def test_io_path_collisions_and_cli_controlled_errors(tmp_path: Path, monkeypatch):
    src = _make_sample_docx(tmp_path / "src.docx", ["原稿。"])
    out = tmp_path / "out.docx"
    with pytest.raises(tc.TrackChangesError):
        tc.generate_redline_from_edits(
            src, [{"paragraph_index": 0, "revised_text": "改稿。"}], out, clean_output_docx=out
        )
    edits_json = tmp_path / "edits.json"
    edits_json.write_text('[{"paragraph_index": 0, "revised_text": "改稿。"}]', encoding="utf-8")
    assert (
        tc.main([str(src), "--edits-json", str(edits_json), "-o", str(out), "--verify-json", str(src)])
        == 2
    )
    assert (
        tc.main([str(src), "--edits-json", str(edits_json), "-o", str(out), "--verify-json", str(out)])
        == 2
    )

    # Malformed ZIP in CLI dump mode exits cleanly with code 2
    broken = tmp_path / "broken.docx"
    broken.write_bytes(b"corrupt")
    assert tc.main([str(broken), "--dump-paragraphs", str(tmp_path / "dump.json")]) == 2

    # Bounded XML size check
    monkeypatch.setattr(tc, "MAX_DOCX_XML_BYTES", 64)
    with pytest.raises(tc.TrackChangesError):
        tc.dump_paragraphs_json(src)


def test_long_paragraph_middle_edit_trimmed_before_diff_budget():
    prefix = "甲" * 900
    suffix = "乙" * 900
    ops = tc._compute_bounded_opcodes(prefix + "旧表述" + suffix, prefix + "新表述" + suffix)
    # Must keep prefix & suffix equal rather than whole-paragraph replace
    assert ops[0][0] == "equal" and ops[0][2] - ops[0][1] >= 900
    assert ops[-1][0] == "equal" and ops[-1][2] - ops[-1][1] >= 900
