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
