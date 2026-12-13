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


def test_review_zip_names_and_bad_local_offset(tmp_path, monkeypatch, capsys):
    xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>'
    docx = tmp_path / "source.docx"
    for member in ("word/a b.bin", "word/a%2Fb.bin", "word/a.", "word/a%20b.bin"):
        with zipfile.ZipFile(docx, "w") as zf:
            zf.writestr("word/document.xml", xml)
            zf.writestr(member, b"")
        assert vmod.main([str(docx), "--audit-only"]) == (0 if "%20" in member else 3)
    capsys.readouterr()
    original = zipfile.ZipFile.infolist

    def bad_offset(zf):
        infos = original(zf)
        infos[0].header_offset = -1
        return infos

    monkeypatch.setattr(zipfile.ZipFile, "infolist", bad_offset)
    assert vmod.main([str(docx), "--audit-only"]) == 3
    stderr = capsys.readouterr().err
    assert "local-header offset" in stderr and "Traceback" not in stderr


def _cats(report: dict, severity: str | None = None) -> set[str]:
    return {
        i["category"]
        for i in report["issues"]
        if severity is None or i["severity"] == severity
    }


def test_clean_revision_passes_zero_fail():
    orig = (
        "在当前数字经济背景下，被告[公司主体A]于2026年1月10日向原告支付人民币50,000元（见证据1）。"
        "《购销合同》第3条约定：“乙方应当在10个工作日内完成交付。”"
        "根据《民法典》第五百七十七条，综上所述，被告应当承担违约责任。"
    )
    rev = (
        "2026年1月10日，被告[公司主体A]向原告支付人民币50,000元（见证据1）。"
        "《购销合同》第3条约定：“乙方应当在10个工作日内完成交付。”"
        "依据《民法典》第五百七十七条，综上所述，被告应当承担违约责任。"
    )
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "PASS"
    assert report["summary"]["fail_count"] == 0
    assert report["summary"]["warn_count"] == 0
    assert report["summary"]["original_ai_hits"] >= 1
    assert report["summary"]["revised_ai_hits"] == 0
    assert report["summary"]["ai_cleanup_rate"] == 1.0


def test_pre_edit_audit_only_scans_fingerprints_and_locks():
    draft = (
        "案号：（2026）测0105民初0001号\n"
        "在当前背景下，被告[公司主体A]于2026年3月1日签订《年度采购框架协议》，"
        "根据司法实践通说，其公然无视合同约定，应当在十五日内支付人民币50万元！\n"
        "合同约定：“甲方可以解除合同。”"
    )
    audit = vmod.audit_draft(draft)
    assert audit["mode"] == "audit_only"
    assert audit["summary"]["ai_total_hits"] >= 4
    locked = audit["locked_elements"]
    assert "[公司主体A]" in locked["placeholders"]
    assert "（2026）测0105民初0001号" in locked["case_numbers"]
    assert "《年度采购框架协议》" in locked["book_titles"]
    assert "十五日" in locked["durations"]
    assert "应当" in locked["legal_modal_verbs"]
    assert "可以" in locked["legal_modal_verbs"]


def test_detects_missing_placeholder_as_fail():
    orig = "原告[公司主体A]与被告[当事人甲]于2026年2月1日签约。"
    rev = "原告某公司与被告[当事人甲]于2026年2月1日签约。"
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "FAIL"
    assert "placeholders" in _cats(report, "FAIL")


def test_detects_hallucinated_case_and_statute_as_fail():
    orig = "被告逾期付款，依据《民法典》第五百七十七条应当承担违约责任。"
    rev = (
        "被告逾期付款，依据《民法典》第五百七十七条、第五百八十五条"
        "及（2025）京0105民初9999号判决，应当承担违约责任。"
    )
    report = vmod.verify_texts(orig, rev)
    assert report["status"] == "FAIL"
    assert "case_numbers" in _cats(report, "FAIL")
    assert "statute_citations" in _cats(report, "FAIL")


def test_book_titles_conservation_fail_vs_prc_prefix_warn():
    orig = "依据《中华人民共和国民法典》及双方签订的《软件定制开发补充协议（二）》，被告违约。"
    rev_drop = "依据《中华人民共和国民法典》及双方签订的《补充协议》，被告违约。"
    rep_drop = vmod.verify_texts(orig, rev_drop)
    assert rep_drop["status"] == "FAIL"
    assert "book_titles" in _cats(rep_drop, "FAIL")

    rev_prefix = "依据《民法典》及双方签订的《软件定制开发补充协议（二）》，被告违约。"
    rep_prefix = vmod.verify_texts(orig, rev_prefix)
    assert "book_titles" not in _cats(rep_prefix, "FAIL")
    assert "book_titles" in _cats(rep_prefix, "WARN")


def test_chinese_durations_and_date_masking():
    orig = "2026年4月10日签收通知，被告须在十五日内完成整改，保修期为六个月。"
    rev_same_value = "2026年4月10日签收通知，被告须在15日内完成整改，保修期为6个月。"
    rep_same = vmod.verify_texts(orig, rev_same_value)
    assert "durations" not in _cats(rep_same)

    rev_changed = "2026年4月10日签收通知，被告须在十日内完成整改，保修期为六个月。"
    rep_changed = vmod.verify_texts(orig, rev_changed)
    assert "durations" in _cats(rep_changed, "WARN")


def test_legal_modal_verbs_and_statutory_term_abbreviation_guard():
    orig = "被告侵害原告信息网络传播权，应当停止侵害并支付违约金人民币50,000元。"
    rev = "被告侵害原告信网权，可以停止侵害并支付罚金人民币50,000元。"
    report = vmod.verify_texts(orig, rev)
    warns = _cats(report, "WARN")
    assert "legal_modal_verbs" in warns
    assert "statutory_terms" in warns


def test_expanded_ai_fingerprints_ignore_verbatim_quotes():
    orig = "合同原话：“本项目旨在实现全链路赋能！”\n除此之外，被告未付款。"
    rev = "合同原话：“本项目旨在实现全链路赋能！”\n被告未付款。"
    rep = vmod.verify_texts(orig, rev)
    assert "ai_residue" not in _cats(rep)

    bad_rev = (
        "此外，被告显系公然违约；同时，结合司法实践通说，更重要的是，被告完全站不住脚！(见证据1)\n"
        "事实层面如此，法律层面亦如此。"
    )
    bad_hits = vmod.scan_ai_fingerprints(bad_rev)
    labels = {h["label"] for h in bad_hits}
    assert "伪权威空背书" in labels
    assert "空泛修饰与宣判腔" in labels
    assert "正文感叹号滥用" in labels
    assert "连环过渡词堆砌" in labels
    assert "对称层面排比腔" in labels
    assert "半角括号混排" in labels


def test_custom_allow_terms_and_extra_ai_words():
    orig = "原告主张被告违约，需赔偿损失。"
    rev = "原告主张被告违约，强力赋能赔偿损失。"
    rep1 = vmod.verify_texts(orig, rev, extra_ai_words=["强力赋能"])
    assert "ai_residue" in _cats(rep1, "WARN")

    rep2 = vmod.verify_texts(orig, rev, allow_terms={"赋能", "强力赋能"}, extra_ai_words=["强力赋能"])
    assert "ai_residue" not in _cats(rep2)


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


def test_exception_chu_does_not_false_positive_on_jiechu():
    orig = "被告逾期交付，原告有权解除合同。除双方另有书面约定外，违约方应赔偿损失。"
    rev_ok = "被告逾期交付，原告有权解除涉案合同，合同依法解除。除双方另有书面约定外，违约方应赔偿损失。"
    rep_ok = vmod.verify_texts(orig, rev_ok)
    assert "negation_limiters" not in _cats(rep_ok)

    rev_drop = "被告逾期交付，原告有权解除合同。违约方应赔偿损失。"
    rep_drop = vmod.verify_texts(orig, rev_drop)
    assert "negation_limiters" in _cats(rep_drop, "WARN")


def test_extract_first_section_and_example_demo():
    orig = (ROOT / "examples" / "civil-brief-ai-draft.md").read_text(encoding="utf-8")
    rev_full = (ROOT / "examples" / "civil-brief-revised.md").read_text(encoding="utf-8")
    part1 = vmod.extract_first_section(rev_full)
    assert "第二部分" not in part1
    assert "综上所述" in part1
    report = vmod.verify_texts(orig, part1)
    assert report["summary"]["fail_count"] == 0
    assert report["summary"]["ai_cleanup_rate"] == 1.0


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


def test_uppercase_rmb_hundred_and_fullwidth_and_cjk_boundaries():
    orig = (
        "于２０２６-０１-１０签署，[公司主体１]支付人民币壹佰元整（小写１００元），"
        "利率５％，期限３日，哈希e3b0c44298fc1c149afbf4c8996fb924值。"
    )
    rev_ok = (
        "于2026-01-10签署，[公司主体1]支付人民币壹佰元整（小写100元），"
        "利率5%，期限3日，哈希e3b0c44298fc1c149afbf4c8996fb924值。"
    )
    rep_ok = vmod.verify_texts(orig, rev_ok)
    assert rep_ok["status"] == "PASS"

    rev_drop_upper = (
        "于2026-01-10签署，[公司主体1]支付小写100元，"
        "利率5%，期限3日，哈希e3b0c44298fc1c149afbf4c8996fb924值。"
    )
    rep_drop = vmod.verify_texts(orig, rev_drop_upper)
    assert rep_drop["status"] == "FAIL"
    assert "monetary_amounts" in _cats(rep_drop, "FAIL")
    assert any("人民币壹佰元整" in i["items"] for i in rep_drop["issues"] if i["severity"] == "FAIL")

    rev_drop_hash_date = (
        "于2026-01-11签署，[公司主体1]支付人民币壹佰元整（小写100元），"
        "利率5%，期限3日，哈希00000000000000000000000000000000值。"
    )
    rep_hd = vmod.verify_texts(orig, rev_drop_hash_date)
    assert {"dates", "evidence_ids"}.issubset(_cats(rep_hd, "FAIL"))


def test_ellipsis_lazy_omission_and_cr_newlines_and_unrounded_ratio():
    orig = "第一段事实。\r第二段事实。" + ("测试事实经过" * 40)
    rev_lazy = "第一段事实。\r……略"
    rep = vmod.verify_texts(orig, rev_lazy)
    assert rep["status"] == "FAIL"
    assert "lazy_omission" in _cats(rep, "FAIL")

    # 200 chars -> 109 chars => raw ratio 0.545 (< 0.55), must trigger shrinkage
    orig_200 = "甲" * 200
    rev_109 = "甲" * 109
    rep_ratio = vmod.verify_texts(orig_200, rev_109)
    assert "length_shrinkage" in _cats(rep_ratio, "WARN")


def test_bounded_docx_limits_and_controlled_cli_errors(tmp_path: Path, monkeypatch):
    import pytest

    # 1. Non-ZIP .docx returns controlled exit code 3 (no traceback)
    bad_zip = tmp_path / "broken.docx"
    bad_zip.write_bytes(b"not a zip at all")
    with pytest.raises(vmod.DeaiInputError):
        vmod.extract_docx_text(bad_zip)
    assert vmod.main(["--audit-only", str(bad_zip)]) == 3

    # 2. Malformed XML inside ZIP returns controlled exit code 3
    bad_xml = tmp_path / "badxml.docx"
    with zipfile.ZipFile(bad_xml, "w") as zf:
        zf.writestr("word/document.xml", b"<w:document><unclosed>")
    assert vmod.main(["--audit-only", str(bad_xml)]) == 3

    # 3. Inflated XML size cap enforcement
    big_docx = tmp_path / "big.docx"
    xml_body = (
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body><w:p><w:r><w:t>{'测' * 500}</w:t></w:r></w:p></w:body></w:document>"
    )
    with zipfile.ZipFile(big_docx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", xml_body.encode("utf-8"))
    monkeypatch.setattr(vmod, "MAX_DOCX_XML_BYTES", 256)
    with pytest.raises(vmod.DeaiInputError):
        vmod.extract_docx_text(big_docx)


def test_json_output_collision_guard(tmp_path: Path):
    orig = tmp_path / "orig.txt"
    rev = tmp_path / "rev.txt"
    orig.write_text("原告主张违约。", encoding="utf-8")
    rev.write_text("原告主张违约。", encoding="utf-8")

    rc = vmod.main([str(orig), str(rev), "--json", str(orig)])
    assert rc == 3
    assert orig.read_text(encoding="utf-8") == "原告主张违约。"

    rc2 = vmod.main([str(orig), str(rev), "--json", str(rev)])
    assert rc2 == 3
    assert rev.read_text(encoding="utf-8") == "原告主张违约。"


def test_uppercase_rmb_single_yuan_and_jiao_fen_and_duplicate_zip_rejection(tmp_path: Path):
    # N-P1-2: single-digit yuan & jiao/fen changes must FAIL
    rep1 = vmod.verify_texts("违约金为壹元。", "违约金为贰元。")
    assert rep1["status"] == "FAIL"
    assert "monetary_amounts" in _cats(rep1, "FAIL")

    rep2 = vmod.verify_texts("货款人民币壹佰元伍角。", "货款人民币壹佰元陆角。")
    assert rep2["status"] == "FAIL"
    assert "monetary_amounts" in _cats(rep2, "FAIL")

    # Non-uppercase 50万元 must not falsely trigger uppercase_amounts
    rep_plain = vmod.verify_texts("支付50万元。", "支付50万元。")
    assert rep_plain["status"] == "PASS"

    # NEW-P1-3: duplicate ZIP entry name rejected cleanly
    dup = tmp_path / "dup.docx"
    xml1 = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>FIRST</w:t></w:r></w:p></w:body></w:document>'
    xml2 = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>LAST</w:t></w:r></w:p></w:body></w:document>'
    with zipfile.ZipFile(dup, "w") as zf:
        zf.writestr("word/document.xml", xml1.encode("utf-8"))
        zf.writestr("word/document.xml", xml2.encode("utf-8"))
    assert vmod.main(["--audit-only", str(dup)]) == 3


def test_corrupt_deflate_case_variant_and_opc_name_validation(tmp_path: Path):
    xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>大小写合规测试</w:t></w:r></w:p></w:body></w:document>'

    # S-F4: single uppercase WORD/DOCUMENT.XML reads identically to lowercase
    upper = tmp_path / "upper.docx"
    with zipfile.ZipFile(upper, "w") as zf:
        zf.writestr("WORD/DOCUMENT.XML", xml.encode("utf-8"))
        zf.writestr("word/media/%E6%B5%8B.bin", b"ok")  # valid percent-escaped UTF-8 allowed (S-F7)
    assert vmod.extract_docx_text(upper) == "大小写合规测试"

    # S-F1: corrupted DEFLATE stream in word/document.xml returns controlled exit 3 (no zlib.error traceback)
    bad_deflate = tmp_path / "bad_deflate.docx"
    with zipfile.ZipFile(bad_deflate, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", (xml * 5).encode("utf-8"))
    raw = bytearray(bad_deflate.read_bytes())
    idx = raw.find(b"word/document.xml")
    assert idx > 0
    data_off = idx + len(b"word/document.xml")
    # Set invalid DEFLATE block type (bits 1..2 = 0b11 -> 0x06) on first payload byte
    raw[data_off] = (raw[data_off] & 0xF9) | 0x06
    bad_deflate.write_bytes(bytes(raw))
    assert vmod.main(["--audit-only", str(bad_deflate)]) == 3

    # S-F7: reject leading slash, backslash, percent-encoded unreserved ASCII, and raw non-ASCII
    for tag, bad_name in (
        ("lead_slash", "/word/extra.xml"),
        ("pct_unreserved", "word/%41.xml"),
        ("non_ascii", "word/Ä.bin"),
    ):
        p = tmp_path / f"opc_{tag}.docx"
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr("word/document.xml", xml.encode("utf-8"))
            zf.writestr(bad_name, b"x")
        assert vmod.main(["--audit-only", str(p)]) == 3, f"Expected exit 3 for invalid OPC name {bad_name}"

    p_bs = tmp_path / "opc_backslash.docx"
    with zipfile.ZipFile(p_bs, "w") as zf:
        zf.writestr("word/document.xml", xml.encode("utf-8"))
        zf.writestr("word/bslash.xml", b"x")
    p_bs.write_bytes(p_bs.read_bytes().replace(b"word/bslash.xml", b"word\\bslash.xml"))
    assert vmod.main(["--audit-only", str(p_bs)]) == 3


def test_v035_volume_page_contract_clause_and_yearless_month_day_detection():
    base = (
        "2025年3月18日签订合同，同年5月12日交付，5月20日验收合格后30日内付款。"
        "依据合同第7.2条及《对账单》（证据1至证据4，卷宗第12–28页），乙公司应付款。"
    )
    pre = vmod.audit_draft(base)
    assert "卷宗第12–28页" in pre["locked_elements"]["evidence_ids"]
    assert "第7.2条" in pre["locked_elements"]["statute_articles"]
    assert "5月12日" in pre["locked_elements"]["dates"]
    assert "5月20日" in pre["locked_elements"]["dates"]
    # 12日 / 20日 inside month-day dates must NOT leak into durations; 30日 stays
    assert pre["locked_elements"]["durations"] == ["30日"]

    # All 4 real tamper cases must trigger FAIL
    cases = [
        (base.replace("卷宗第12–28页", "卷宗第13–29页"), "evidence_ids"),
        (base.replace("第7.2条", "第7.3条"), "statute_citations"),
        (base.replace("同年5月12日", "同年6月12日"), "dates"),
        (base.replace("5月20日", "6月20日"), "dates"),
    ]
    for tampered, expected_cat in cases:
        rep = vmod.verify_texts(base, tampered)
        assert rep["status"] == "FAIL", f"Expected FAIL for {expected_cat}, got {rep}"
        assert expected_cat in _cats(rep, "FAIL")
