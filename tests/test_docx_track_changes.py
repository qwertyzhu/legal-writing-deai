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


def test_edits_json_redline_and_clean_bidirectional(tmp_path: Path):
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
        {"paragraph_index": 1, "revised_text": "被告星澜测科公司构成违约，应赔付人民币100,000元。"},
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
    assert report["verification"]["reject_matches_original"] is True
    assert report["verification"]["accept_matches_expected"] is True
    assert report["verification"]["clean_matches_accept"] is True
    assert report["verification"]["ins_elements"] >= 2
    assert report["verification"]["del_elements"] >= 2

    # Confirm original bold styling on paragraph 0 was untouched
    with zipfile.ZipFile(redline, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    p0 = root.find(f".//{W}body/{W}p")
    assert p0 is not None and p0.find(f".//{W}b") is not None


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
    assert report["verification"]["reject_matches_original"] is True
    assert report["verification"]["accept_matches_expected"] is True
    assert report["verification"]["clean_matches_accept"] is True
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
    assert "del" in report["skipped_paragraphs"][0]["reasons"] or "ins" in report["skipped_paragraphs"][0]["reasons"]
