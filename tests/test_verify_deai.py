from __future__ import annotations

import importlib.util
from pathlib import Path
import sys
import zipfile

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "skills" / "legal-writing-deai" / "scripts" / "verify_deai.py"


def load_verify_module():
    spec = importlib.util.spec_from_file_location("verify_deai", SCRIPT)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    sys.modules["verify_deai"] = mod
    spec.loader.exec_module(mod)
    return mod


vmod = load_verify_module()


def _cats(report: dict, severity: str | None = None) -> set[str]:
    return {
        i["category"]
        for i in report["issues"]
        if severity is None or i["severity"] == severity
    }


def test_clean_revision_passes_zero_fail():
    orig = (
        "在当前数字经济背景下，被告[公司主体A]于2026年1月10日向原告支付人民币50,000元（见证据1）。"
        "合同第3条约定：“乙方应在10个工作日内完成交付。”"
        "根据《民法典》第五百七十七条，综上所述，被告应当承担违约责任。"
    )
    rev = (
        "2026年1月10日，被告[公司主体A]向原告支付人民币50,000元（见证据1）。"
        "合同第3条约定：“乙方应在10个工作日内完成交付。”"
        "依据《民法典》第五百七十七条，综上所述，被告应承担违约责任。"
    )
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "PASS"
    assert report["summary"]["fail_count"] == 0
    assert report["summary"]["warn_count"] == 0


def test_detects_missing_placeholder_as_fail():
    orig = "原告[公司主体A]与被告[当事人甲]于2026年2月1日签约。"
    rev = "原告某公司与被告[当事人甲]于2026年2月1日签约。"
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "FAIL"
    assert "placeholders" in _cats(report, "FAIL")


def test_detects_hallucinated_case_and_statute_as_fail():
    orig = "被告逾期付款，依据《民法典》第五百七十七条应承担违约责任。"
    rev = (
        "被告逾期付款，依据《民法典》第五百七十七条、第五百八十五条"
        "及（2025）京0105民初9999号判决，应承担违约责任。"
    )
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "FAIL"
    assert "case_numbers" in _cats(report, "FAIL")
    assert "statute_citations" in _cats(report, "FAIL")


def test_statute_numeral_style_shift_is_warn_not_fail():
    orig = "依据《民法典》第五百七十七条主张违约责任。"
    rev = "依据《民法典》第577条主张违约责任。"
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "WARN"
    assert "statute_citations" not in _cats(report, "FAIL")
    assert "statute_citations" in _cats(report, "WARN")


def test_detects_modified_quote_evidence_and_money_as_fail():
    orig = (
        "双方约定：“乙方逾期交付超过30日的，甲方有权解除合同。”（见证据5-3）。"
        "违约金为人民币100,000元（大写：人民币壹拾万元整），利率按20%计算。"
    )
    rev = (
        "双方约定：“乙方逾期超过30日，甲方可解除合同。”（见证据5-2）。"
        "违约金为人民币10,000元（大写：人民币壹万元整），利率按15%计算。"
    )
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "FAIL"
    fails = _cats(report, "FAIL")
    assert {"direct_quotes", "evidence_ids", "monetary_amounts", "ratios"}.issubset(fails)


def test_detects_lazy_omission_as_fail():
    orig = "第一项事实：2026年3月1日交货。第二项事实：2026年3月10日验收。"
    rev = "第一项事实：2026年3月1日交货。第二项事实：同上，此处省略。"
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "FAIL"
    assert "lazy_omission" in _cats(report, "FAIL")


def test_warns_on_dropped_procedural_phrase_and_ai_residue():
    orig = "代理人认为，综上所述，被告应当退还货款人民币50,000元。"
    rev = "- **核心赋能**：显而易见，被告应当退还货款人民币50,000元。"
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "WARN"
    warns = _cats(report, "WARN")
    assert "procedural_phrases" in warns
    assert "ai_residue" in warns


def test_warns_on_proof_standard_and_shrinkage():
    orig = (
        "原告提交的证据足以认定被告存在违约行为，被告应承担连带责任。"
        + "本案背景事实详见双方多轮邮件往来与项目进度会议记录，各节点均有经办人员签字确认。" * 8
    )
    rev = "现有证据可以推定被告违约，被告应承担按份责任。"
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "WARN"
    warns = _cats(report, "WARN")
    assert "proof_and_liability" in warns
    assert "length_shrinkage" in warns


def test_extract_first_section_and_example_demo():
    orig = (ROOT / "examples" / "civil-brief-ai-draft.md").read_text(encoding="utf-8")
    rev_full = (ROOT / "examples" / "civil-brief-revised.md").read_text(encoding="utf-8")
    part1 = vmod.extract_first_section(rev_full)
    assert "第二部分" not in part1
    assert "综上所述" in part1
    report = vmod.verify_texts(orig, part1)
    assert report["summary"]["fail_count"] == 0


def test_exception_chu_does_not_false_positive_on_jiechu():
    orig = "被告逾期交付，原告有权解除合同。除双方另有书面约定外，违约方应赔偿损失。"
    rev_ok = "被告逾期交付，原告有权解除涉案合同，合同依法解除。除双方另有书面约定外，违约方应赔偿损失。"
    rep_ok = vmod.verify_texts(orig, rev_ok)
    assert "negation_limiters" not in _cats(rep_ok)

    rev_drop = "被告逾期交付，原告有权解除合同。违约方应赔偿损失。"
    rep_drop = vmod.verify_texts(orig, rev_drop)
    assert "negation_limiters" in _cats(rep_drop, "WARN")


def test_stdlib_docx_reader(tmp_path: Path):
    minimal_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>"
        "<w:p><w:r><w:t>2026年1月1日签署合同（见证据1）。</w:t></w:r>"
        "<w:del><w:r><w:delText>已删旧字</w:delText></w:r></w:del></w:p>"
        "</w:body></w:document>"
    )
    p = tmp_path / "sample.docx"
    with zipfile.ZipFile(p, "w") as zf:
        zf.writestr("word/document.xml", minimal_xml.encode("utf-8"))
    extracted = vmod.extract_docx_text(p)
    assert "2026年1月1日签署合同（见证据1）。" in extracted
    assert "已删旧字" not in extracted
