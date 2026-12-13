from __future__ import annotations

import importlib.util
from pathlib import Path
import sys
import zipfile

from docx import Document
from docx.oxml import OxmlElement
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


def test_overbudget_crossed_unique_anchors_preserve_repeated_formatting(tmp_path):
    repeated = ["双方须按约履行。"] * 499
    original = ["甲项", *repeated, "乙项"]
    revised = ["乙项", *repeated, "甲项"]
    src = _make_sample_docx(tmp_path / "orig.docx", original)
    doc = Document(src)
    doc.paragraphs[2].runs[0].bold = True
    doc.save(src)
    text = tmp_path / "rev.txt"
    text.write_text("\n".join(revised), encoding="utf-8")
    red, clean = tmp_path / "red.docx", tmp_path / "clean.docx"
    assert tc.main([str(src), str(text), "-o", str(red), "--clean-output", str(clean)]) == 0
    result = Document(clean)
    assert [p.text for p in result.paragraphs] == revised
    assert result.paragraphs[2].runs[0].bold is True


def test_overbudget_repeated_paragraphs_pair_an_edit_in_a_single_cell(tmp_path):
    repeated = "双方须按约履行。"
    original = "被告应于三日内提交书面意见。"
    revised = "被告应于五日内提交书面意见。"
    doc = Document()
    for _ in range(250):
        doc.add_paragraph(repeated)
    doc.add_table(rows=1, cols=1).cell(0, 0).text = original
    for _ in range(249):
        doc.add_paragraph(repeated)
    doc.add_paragraph("原结语")
    src = tmp_path / "original.docx"
    doc.save(src)
    text, red, clean = (tmp_path / name for name in ("revised.txt", "red.docx", "clean.docx"))
    text.write_text("\n".join(["新导语", *([repeated] * 250), revised, *([repeated] * 249), "新结语"]), encoding="utf-8")

    assert tc.main([str(src), str(text), "--include-tables", "-o", str(red), "--clean-output", str(clean)]) == 0
    assert Document(clean).tables[0].cell(0, 0).text == revised
    with zipfile.ZipFile(red) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    assert root.findtext(f".//{W}tc/{W}p/{W}del/{W}r/{W}delText") == "三"
    assert root.findtext(f".//{W}tc/{W}p/{W}ins/{W}r/{W}t") == "五"


def test_overbudget_exact_alignment_preserves_an_unchanged_hyperlink(tmp_path):
    protected = "请参阅本合同附件一"
    pad = ["双方须按约履行。"] * 251
    shared = ["固定甲", *pad, "中间固定段", *pad]
    original = ["重复条款", "补充四", "补充二", protected, "补充三", *shared, "原结语"]
    revised = [protected, "重复条款", "补充二", "补充四", "补充一", "重复条款", "请参阅本合同附件二", *shared, "新结语"]
    doc = Document()
    for clause in original:
        para = doc.add_paragraph(clause)
        if clause == protected:
            link = OxmlElement("w:hyperlink")
            link.append(para.runs[0]._r)
            para._p.append(link)
    src, text, red, clean = (tmp_path / name for name in ("orig.docx", "rev.txt", "red.docx", "clean.docx"))
    doc.save(src)
    text.write_text("\n".join(revised), encoding="utf-8")

    assert tc.main([str(src), str(text), "-o", str(red), "--clean-output", str(clean)]) == 0
    with zipfile.ZipFile(clean) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    assert [tc.extract_paragraph_text(p) for p in root.findall(f"{W}body/{W}p")] == revised
    assert root.findtext(f".//{W}hyperlink/{W}r/{W}t") == protected


def test_bad_local_zip_offset_is_a_controlled_input_error(tmp_path, monkeypatch, capsys):
    src = _make_sample_docx(tmp_path / "orig.docx", ["安全对照"])
    original = zipfile.ZipFile.infolist

    def bad_offset(zf):
        infos = original(zf)
        infos[0].header_offset = -1
        return infos

    monkeypatch.setattr(zipfile.ZipFile, "infolist", bad_offset)
    assert tc.main([str(src), "--dump-paragraphs", str(tmp_path / "dump.json")]) == 2
    stderr = capsys.readouterr().err
    assert "local-header offset" in stderr and "Traceback" not in stderr


@pytest.mark.parametrize("part", ["word/a b.bin", "word/a%2Fb.bin", "word/a."])
def test_review_rejects_noncanonical_opc_parts(tmp_path, part):
    src = _make_sample_docx(tmp_path / "orig.docx", ["对照"])
    with zipfile.ZipFile(src, "a") as zf:
        zf.writestr(part, b"")
    assert tc.main([str(src), "--dump-paragraphs", str(tmp_path / "dump.json")]) == 2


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


def test_semantic_diff_cleanup_reduces_fragmented_redlines_and_protects_legal_words(tmp_path: Path):
    # Filler / single-char accidental bridge ("成", "的") collapses cleanly
    orig_line = "被告的行为构成了对原告合法权益的严重侵害。"
    rev_line = "被告行为造成原告权益受损。"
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

    # R7: 2-char legal content words like "自认" must NOT be swallowed into del+ins
    src_r7 = _make_sample_docx(tmp_path / "r7.docx", ["原告自认属实"])
    out_r7 = tmp_path / "r7_out.docx"
    rep_r7 = tc.generate_redline_from_edits(
        src_r7, [{"paragraph_index": 0, "revised_text": "对方自认无效"}], out_r7, semantic_cleanup=True
    )
    assert rep_r7["verification"]["status"] == "ok"
    with zipfile.ZipFile(out_r7, "r") as zf:
        root_r7 = etree.fromstring(zf.read("word/document.xml"))
    plain_runs = ["".join(r.itertext()) for r in root_r7.findall(f".//{W}body/{W}p/{W}r")]
    assert "自认" in "".join(plain_runs)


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

    # R5: Deleting paragraph 0 (which carries w:sectPr) must be REJECTED to preserve sections
    del_out = tmp_path / "sect_del.docx"
    with pytest.raises(tc.TrackChangesError, match="sectPr"):
        tc.generate_redline_from_edits(
            src, [{"paragraph_index": 0, "revised_text": None}], del_out
        )
    assert not del_out.exists()

    # Clearing its text (revised_text="") succeeds and preserves the section break
    clear_out = tmp_path / "sect_clear.docx"
    rep_clear = tc.generate_redline_from_edits(
        src, [{"paragraph_index": 0, "revised_text": ""}], clear_out
    )
    assert rep_clear["verification"]["status"] == "ok"
    with zipfile.ZipFile(clear_out, "r") as zf:
        clear_root = etree.fromstring(zf.read("word/document.xml"))
    assert clear_root.find(f".//{W}body/{W}p/{W}pPr/{W}sectPr") is not None

    # _ensure_ppr_rpr_ordered places w:rPr BEFORE w:sectPr / w:pPrChange
    ppr_sample = etree.fromstring(
        f'<w:pPr xmlns:w="{W_URI}"><w:jc w:val="left"/><w:sectPr/></w:pPr>'
    )
    tc._ensure_ppr_rpr_ordered(ppr_sample)
    tags = [c.tag for c in ppr_sample]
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


def test_r1_bookmark_in_table_cell_still_blocks_empty_cell_deletion(tmp_path: Path):
    src = tmp_path / "bm_cell.docx"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_URI}"><w:body>'
        "<w:p><w:r><w:t>标题</w:t></w:r></w:p>"
        "<w:tbl><w:tr><w:tc><w:tcPr/>"
        '<w:bookmarkStart w:id="0" w:name="bm1"/>'
        "<w:p><w:r><w:t>唯一表格段</w:t></w:r></w:p>"
        '<w:bookmarkEnd w:id="0"/>'
        "</w:tc></w:tr></w:tbl>"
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

    # JSON mode must reject deleting the cell's sole paragraph even with bookmarks present
    out_json = tmp_path / "bm_out.docx"
    with pytest.raises(tc.TrackChangesError, match="table cell"):
        tc.generate_redline_from_edits(src, [{"paragraph_index": 1, "revised_text": None}], out_json)
    assert not out_json.exists()

    # Text alignment mode with --include-tables must also reject
    rev_md = tmp_path / "bm_rev.md"
    rev_md.write_text("标题", encoding="utf-8")
    out_txt = tmp_path / "bm_txt.docx"
    with pytest.raises(tc.TrackChangesError, match="table cell"):
        tc.generate_redline_from_text(src, rev_md, out_txt, include_tables=True)
    assert not out_txt.exists()


def test_r2_identical_docx_with_table_zero_insertions_both_scopes(tmp_path: Path):
    src = _make_sample_docx(tmp_path / "orig_tbl.docx", ["第一段正文。", "第二段正文。"], with_table=True)
    copy_rev = tmp_path / "rev_tbl.docx"
    copy_rev.write_bytes(src.read_bytes())

    out_default = tmp_path / "out_default.docx"
    rep_def = tc.generate_redline_from_text(src, copy_rev, out_default, include_tables=False)
    assert rep_def["verification"]["status"] == "ok"
    assert rep_def["inserted_paragraphs"] == 0
    assert rep_def["modified_paragraphs"] == 0
    assert rep_def["deleted_paragraphs"] == 0

    out_inc = tmp_path / "out_inc.docx"
    rep_inc = tc.generate_redline_from_text(src, copy_rev, out_inc, include_tables=True)
    assert rep_inc["verification"]["status"] == "ok"
    assert rep_inc["inserted_paragraphs"] == 0
    assert rep_inc["modified_paragraphs"] == 0


def test_r3_r4_opc_case_collision_and_rels_override_only_content_types(tmp_path: Path):
    # R3: existing non-comments word/COMMENTS.XML -> allocates word/comments-2.xml without OPC collision
    # R4: [Content_Types].xml has ONLY Override for /_rels/.rels (no Default for .rels)
    src = tmp_path / "opc_edge.docx"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_URI}"><w:body><w:p><w:r><w:t>测试正文。</w:t></w:r></w:p></w:body></w:document>'
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/_rels/.rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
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
        zf.writestr("word/COMMENTS.XML", b"<custom/>")

    out = tmp_path / "opc_out.docx"
    rep = tc.generate_redline_from_edits(
        src, [{"paragraph_index": 0, "revised_text": "测试正文已改。", "note": "安全批注"}], out
    )
    assert rep["verification"]["status"] == "ok"
    assert rep["verification"]["comments_part"] == "word/comments-2.xml"
    with zipfile.ZipFile(out, "r") as zf:
        low_names = [n.lower() for n in zf.namelist()]
        assert len(low_names) == len(set(low_names))
        assert "word/comments-2.xml" in low_names
        ct_root = etree.fromstring(zf.read("[Content_Types].xml"))
        assert tc._effective_content_type(ct_root, "word/_rels/document.xml.rels") == tc.RELS_CONTENT_TYPE


def test_r6_json_partial_status_and_cli_exit_code_3_and_allow_partial(tmp_path: Path):
    # Paragraph containing a hyperlink is unsafe; explicitly requesting an edit must report partial + exit 3
    src = tmp_path / "link.docx"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_URI}"><w:body>'
        '<w:p><w:hyperlink><w:r><w:t>点击链接原文</w:t></w:r></w:hyperlink></w:p>'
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

    edits_file = tmp_path / "edits.json"
    edits_file.write_text('[{"paragraph_index": 0, "revised_text": "试图改动超链接"}]', encoding="utf-8")
    out1 = tmp_path / "out1.docx"
    vjson = tmp_path / "v.json"
    rc_default = tc.main([str(src), "--edits-json", str(edits_file), "-o", str(out1), "--verify-json", str(vjson)])
    assert rc_default == 3
    import json

    rep = json.loads(vjson.read_text(encoding="utf-8"))
    assert rep["verification"]["status"] == "partial"
    assert rep["skipped_paragraphs"][0]["paragraph_index"] == 0

    out2 = tmp_path / "out2.docx"
    rc_allow = tc.main([str(src), "--edits-json", str(edits_file), "-o", str(out2), "--allow-partial"])
    assert rc_allow == 0


def test_r8_inserted_paragraph_strips_pprchange_and_rprchange(tmp_path: Path):
    src = tmp_path / "hist.docx"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_URI}"><w:body>'
        '<w:p><w:pPr><w:jc w:val="left"/>'
        '<w:pPrChange w:id="19" w:author="Original Author" w:date="2026-01-01T00:00:00Z"><w:pPr/></w:pPrChange>'
        "</w:pPr><w:r><w:rPr><w:b/>"
        '<w:rPrChange w:id="20" w:author="Original Author" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange>'
        "</w:rPr><w:t>锚点段。</w:t></w:r></w:p>"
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

    rev_md = tmp_path / "hist_rev.md"
    rev_md.write_text("锚点段。\n\n新插入段落。", encoding="utf-8")
    out = tmp_path / "hist_out.docx"
    clean = tmp_path / "hist_clean.docx"
    rep = tc.generate_redline_from_text(src, rev_md, out, clean_output_docx=clean)
    assert rep["verification"]["status"] == "ok"
    for target in (out, clean):
        with zipfile.ZipFile(target, "r") as zf:
            root = etree.fromstring(zf.read("word/document.xml"))
        ppr_changes = root.findall(f".//{W}pPrChange")
        rpr_changes = root.findall(f".//{W}rPrChange")
        assert len(ppr_changes) == 1
        assert len(rpr_changes) == 1


def test_r9_long_identical_and_single_edit_doc_fast_anchored(tmp_path: Path):
    paras = [f"第{i:03d}段：原告于2026年1月{(i % 28) + 1:02d}日向被告交付编号{i:04d}号产品并留存签收单据。" for i in range(1, 202)]
    src = _make_sample_docx(tmp_path / "long201.docx", paras)
    rev_same = tmp_path / "same.md"
    rev_same.write_text("\n\n".join(paras), encoding="utf-8")
    out_same = tmp_path / "out_same.docx"
    rep_same = tc.generate_redline_from_text(src, rev_same, out_same)
    assert rep_same["verification"]["status"] == "ok"
    assert rep_same["modified_paragraphs"] == 0

    paras_mod = list(paras)
    paras_mod[100] = paras_mod[100].replace("留存签收单据", "完成签收确认")
    rev_mod = tmp_path / "mod.md"
    rev_mod.write_text("\n\n".join(paras_mod), encoding="utf-8")
    out_mod = tmp_path / "out_mod.docx"
    rep_mod = tc.generate_redline_from_text(src, rev_mod, out_mod)
    assert rep_mod["verification"]["status"] == "ok"
    assert rep_mod["modified_paragraphs"] == 1


def test_new_p1_1_2_3_encrypted_media_rollback_and_dup_zip(tmp_path: Path, monkeypatch):
    # NEW-P1-1: encrypted pass-through media member exits cleanly with code 2 (no traceback)
    src = _make_sample_docx(tmp_path / "enc_base.docx", ["测试原稿。"])
    enc_docx = tmp_path / "enc.docx"
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(enc_docx, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("word/media/asset.bin", b"secret-bytes")
    # Flip general-purpose bit 0 (encrypted flag) on local & central header for word/media/asset.bin
    raw = bytearray(enc_docx.read_bytes())
    target_name = b"word/media/asset.bin"
    lh_pos = raw.find(target_name) - 30
    assert lh_pos >= 0 and raw[lh_pos : lh_pos + 4] == b"PK\x03\x04"
    raw[lh_pos + 6] |= 0x01
    cd_pos = raw.rfind(target_name) - 46
    assert cd_pos >= 0 and raw[cd_pos : cd_pos + 4] == b"PK\x01\x02"
    raw[cd_pos + 8] |= 0x01
    enc_docx.write_bytes(bytes(raw))

    edits_json = tmp_path / "e.json"
    edits_json.write_text('[{"paragraph_index": 0, "revised_text": "改稿。"}]', encoding="utf-8")
    out_enc = tmp_path / "enc_out.docx"
    assert tc.main([str(enc_docx), "--edits-json", str(edits_json), "-o", str(out_enc)]) == 2
    assert not out_enc.exists()

    # NEW-P1-2: dual-output publish rolls back first replace if second replace fails
    dst_red = tmp_path / "existing_red.docx"
    dst_cln = tmp_path / "existing_cln.docx"
    dst_red.write_bytes(b"OLD_REDLINE_SENTINEL")
    dst_cln.write_bytes(b"OLD_CLEAN_SENTINEL")
    real_replace = tc.os.replace
    calls = {"n": 0}

    def fail_on_second(a, b):
        calls["n"] += 1
        if calls["n"] == 2:
            raise OSError("Simulated disk full on second replace")
        return real_replace(a, b)

    monkeypatch.setattr(tc.os, "replace", fail_on_second)
    with pytest.raises(tc.TrackChangesError, match="rolled back"):
        tc.generate_redline_from_edits(
            src,
            [{"paragraph_index": 0, "revised_text": "新改稿。"}],
            dst_red,
            clean_output_docx=dst_cln,
        )
    assert dst_red.read_bytes() == b"OLD_REDLINE_SENTINEL"
    assert dst_cln.read_bytes() == b"OLD_CLEAN_SENTINEL"
    assert not list(tmp_path.glob("*.tmp"))

    # NEW-P1-3: duplicate ZIP entry name rejected cleanly
    dup_docx = tmp_path / "dup.docx"
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dup_docx, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("word/document.xml", zin.read("word/document.xml"))
    with pytest.raises(tc.TrackChangesError, match="duplicate"):
        tc.dump_paragraphs_json(dup_docx)


def test_a1_repeated_clauses_preserve_bold_and_w_f8_single_char_ying(tmp_path: Path):
    """Verify A1 (in-budget window skips forced LIS split across repeated clauses) & W-F8 (protect '应')."""
    # A1: 12 paragraphs with 8 identical repeated clauses flanked by swapped short paragraphs; para 5 bold
    orig_paras = ["导语。"] + ["甲项。"] + ["相同条款内容保持不变。"] * 8 + ["乙项。"] + ["落款。"]
    rev_paras = ["导语。"] + ["乙项。"] + ["相同条款内容保持不变。"] * 8 + ["甲项。"] + ["落款。"]

    src = tmp_path / "a1_src.docx"
    doc = Document()
    for idx, text in enumerate(orig_paras):
        p = doc.add_paragraph()
        run = p.add_run(text)
        if idx == 5:
            run.bold = True
    doc.save(src)

    rev_md = tmp_path / "a1_rev.md"
    rev_md.write_text("\n\n".join(rev_paras), encoding="utf-8")
    out_red = tmp_path / "a1_red.docx"
    out_cln = tmp_path / "a1_cln.docx"
    res = tc.generate_redline_from_text(src, rev_md, out_red, clean_output_docx=out_cln)
    assert res["verification"]["status"] == "ok"
    assert res["deleted_paragraphs"] == 0 and res["inserted_paragraphs"] == 0
    cln_doc = Document(out_cln)
    assert any(r.bold for r in cln_doc.paragraphs[5].runs), "Bold formatting on repeated para 5 must be preserved!"

    # W-F8: single-character obligation modal '应' stays equal under semantic cleanup
    y_src = _make_sample_docx(tmp_path / "ying_src.docx", ["甲应离席"])
    y_out = tmp_path / "ying_red.docx"
    tc.generate_redline_from_edits(y_src, [{"paragraph_index": 0, "revised_text": "乙应开庭"}], y_out)
    with zipfile.ZipFile(y_out, "r") as zf:
        y_root = etree.fromstring(zf.read("word/document.xml"))
    plain_texts = [el.text for el in y_root.findall(f".//{W}p/{W}r/{W}t")]
    assert "应" in plain_texts


def test_s_f1_s_f2_s_f6_s_f7_corrupt_deflate_double_rollback_temp_cleanup_and_opc(tmp_path: Path, monkeypatch):
    src = _make_sample_docx(tmp_path / "base.docx", ["测试原稿内容。"])
    edits_json = tmp_path / "e.json"
    edits_json.write_text('[{"paragraph_index": 0, "revised_text": "修改后内容。"}]', encoding="utf-8")

    # S-F1: corrupted DEFLATE pass-through media -> controlled CLI exit 2, no traceback, no output
    bad_media = tmp_path / "bad_media.docx"
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(bad_media, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("word/media/corrupt.bin", b"ABCD" * 100)
    raw = bytearray(bad_media.read_bytes())
    mpos = raw.find(b"word/media/corrupt.bin")
    assert mpos > 0
    dpos = mpos + len(b"word/media/corrupt.bin")
    raw[dpos] = (raw[dpos] & 0xF9) | 0x06
    bad_media.write_bytes(bytes(raw))
    out_bad = tmp_path / "out_bad.docx"
    assert tc.main([str(bad_media), "--edits-json", str(edits_json), "-o", str(out_bad)]) == 2
    assert not out_bad.exists()

    # S-F2: double failure (second publish fails AND restore rename fails) preserves intact backup on disk
    dst_red = tmp_path / "double_red.docx"
    dst_cln = tmp_path / "double_cln.docx"
    dst_red.write_bytes(b"ORIGINAL_REDLINE_DATA")
    dst_cln.write_bytes(b"ORIGINAL_CLEAN_DATA")
    real_replace = tc.os.replace
    step = {"n": 0}

    def fail_second_and_restore(a, b):
        step["n"] += 1
        if step["n"] == 2:
            raise OSError("disk full on clean publish")
        if step["n"] == 3:
            raise PermissionError("sharing violation on restore")
        return real_replace(a, b)

    monkeypatch.setattr(tc.os, "replace", fail_second_and_restore)
    with pytest.raises(tc.TrackChangesError, match="intact backup preserved at:") as exc_info:
        tc.generate_redline_from_edits(
            src,
            [{"paragraph_index": 0, "revised_text": "新改稿。"}],
            dst_red,
            clean_output_docx=dst_cln,
        )
    bak_path_str = str(exc_info.value).split("intact backup preserved at:", 1)[1].strip()
    bak_path = Path(bak_path_str)
    assert bak_path.exists() and bak_path.read_bytes() == b"ORIGINAL_REDLINE_DATA"
    bak_path.unlink(missing_ok=True)
    monkeypatch.setattr(tc.os, "replace", real_replace)

    # S-F2 CLI with directory as --clean-output returns controlled exit 2 and rolls back redline
    dir_target = tmp_path / "as_dir"
    dir_target.mkdir()
    dst_red2 = tmp_path / "cli_red.docx"
    dst_red2.write_bytes(b"KEEP_ME")
    assert tc.main([str(src), "--edits-json", str(edits_json), "-o", str(dst_red2), "--clean-output", str(dir_target)]) == 2
    assert dst_red2.read_bytes() == b"KEEP_ME"

    # S-F6: failure creating second temp cleans up first sibling temp (no leaked .tmp files)
    blocker = tmp_path / "blocker_file"
    blocker.write_text("not a dir", encoding="utf-8")
    t_dir = tmp_path / "sf6_dir"
    t_dir.mkdir()
    with pytest.raises(tc.TrackChangesError):
        tc.generate_redline_from_edits(
            src,
            [{"paragraph_index": 0, "revised_text": "新改稿。"}],
            t_dir / "red.docx",
            clean_output_docx=blocker / "clean.docx",
        )
    assert not list(t_dir.glob("*.tmp"))

    # S-F7: invalid OPC names rejected, valid percent-escaped UTF-8 accepted
    good_pct = tmp_path / "good_pct.docx"
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(good_pct, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("word/media/%E6%B5%8B.bin", b"ok")
    assert len(tc.dump_paragraphs_json(good_pct)) >= 1

    for tag, bad_name in (("lead_slash", "/word/x.bin"), ("pct_unres", "word/%41.bin"), ("non_ascii", "word/Ä.bin")):
        bad_opc = tmp_path / f"opc_{tag}.docx"
        with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(bad_opc, "w") as zout:
            for item in zin.infolist():
                zout.writestr(item, zin.read(item.filename))
            zout.writestr(bad_name, b"x")
        with pytest.raises(tc.TrackChangesError):
            tc.dump_paragraphs_json(bad_opc)

    bad_bs = tmp_path / "opc_bslash.docx"
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(bad_bs, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("word/bsx.bin", b"x")
    bad_bs.write_bytes(bad_bs.read_bytes().replace(b"word/bsx.bin", b"word\\bsx.bin"))
    with pytest.raises(tc.TrackChangesError):
        tc.dump_paragraphs_json(bad_bs)


def test_v035_heading_prefix_in_place_pairing_and_replaced_comment_rebinding(tmp_path: Path):
    # 1. Heading with shared Chinese prefix ("四、") pairs in-place, preserving bold style & live comment anchor
    src = tmp_path / "heading.docx"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_URI}"><w:body>'
        '<w:p><w:r><w:t>一、基本事实</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>普通正文段落。</w:t></w:r></w:p>'
        '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>四、捍卫契约精神，共筑法治化营商环境。</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>尾部段落。</w:t></w:r></w:p>'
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

    rev_md = tmp_path / "rev.md"
    rev_md.write_text("一、基本事实\n\n普通正文段落。\n\n四、代理结论\n\n尾部段落。\n", encoding="utf-8")
    out_red = tmp_path / "red.docx"
    out_cln = tmp_path / "cln.docx"
    rep = tc.generate_redline_from_text(
        src,
        rev_md,
        out_red,
        clean_output_docx=out_cln,
        notes=[{"paragraph_index": 2, "change_type": "改写标题", "reason": "去口号化"}],
    )
    assert rep["verification"]["status"] == "ok"
    assert rep["deleted_paragraphs"] == 0
    assert rep["inserted_paragraphs"] == 0
    with zipfile.ZipFile(out_cln, "r") as zf:
        croot = etree.fromstring(zf.read("word/document.xml"))
        ps = croot.findall(f".//{W}p")
        assert tc.extract_paragraph_text(ps[2], mode="current") == "四、代理结论"
        assert ps[2].find(f".//{W}rPr/{W}b") is not None

    # 2. Completely unrelated paragraph replacement rebinds comment to LIVE inserted paragraph & preserves bold style
    rev_md2 = tmp_path / "rev2.md"
    rev_md2.write_text("一、基本事实\n\n普通正文段落。\n\n完全不相关的全新总结行\n\n尾部段落。\n", encoding="utf-8")
    out_red2 = tmp_path / "red2.docx"
    out_cln2 = tmp_path / "cln2.docx"
    rep2 = tc.generate_redline_from_text(
        src,
        rev_md2,
        out_red2,
        clean_output_docx=out_cln2,
        notes=[{"paragraph_index": 2, "change_type": "整段替换", "reason": "检查批注锚点"}],
    )
    assert rep2["verification"]["status"] == "ok"
    with zipfile.ZipFile(out_red2, "r") as zf:
        rroot = etree.fromstring(zf.read("word/document.xml"))
        comment_starts = rroot.findall(f".//{W}commentRangeStart")
        assert len(comment_starts) == 1
        comment_p = comment_starts[0].getparent()
        # Comment must be anchored on the LIVE inserted paragraph, NOT on a purely deleted paragraph
        assert tc.extract_paragraph_text(comment_p, mode="accept_all") == "完全不相关的全新总结行"
        assert comment_p.find(f".//{W}rPr/{W}b") is not None
