#!/usr/bin/env python3
"""Deterministic audit gate for Chinese legal writing De-AI revisions.

Zero third-party dependencies (Python 3.10+ stdlib only). Supports `.txt`, `.md`,
and `.docx` inputs (reading `.docx` via stdlib `zipfile` + `xml.etree.ElementTree`).

Checks performed:
  1. Redaction placeholder conservation (FAIL)
  2. PRC court case-number conservation & anti-hallucination (FAIL)
  3. Statutory / judicial-interpretation citation conservation (FAIL / WARN on numeral style)
  4. Evidence ID / notarization / volume page / hash conservation (FAIL)
  5. Key numbers: dates, monetary figures, uppercase RMB, ratios (FAIL); durations (WARN)
  6. Direct quotation fidelity for substantive Chinese quotes (FAIL)
  7. Lazy omission detection ("同上", "此处省略", etc. newly introduced -> FAIL)
  8. Negation / limiter / proof-standard / liability-form shift audit (WARN)
  9. Procedural structure phrase protection & AI-residue / shrinkage scan (WARN)

Exit codes:
  0 = PASS (or WARN when `--strict` is not set)
  1 = WARN (only with `--strict`)
  2 = FAIL (must fix or explicitly confirm before delivery)
"""

from __future__ import annotations

import argparse
from collections import Counter
from dataclasses import dataclass, asdict
import json
from pathlib import Path
import re
import sys
import xml.etree.ElementTree as ET
import zipfile


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ---------------------------------------------------------------------------
# Patterns
# ---------------------------------------------------------------------------

RE_PLACEHOLDER_BRACKET = re.compile(
    r"\[(?:"
    r"(?:当事人|公司主体|公司|原告|被告|第三人|案外人|委托人|被申请人|申请人|控告人|被害人|"
    r"身份证号?|证件号|统一社会?信用代码|信用代码|银行账号?|账号|联系电话|电话|手机|电子邮箱|邮箱|"
    r"关联案号|案号|详细地址|地址|涉密主体|行政机关|法院|作品名|平台|机构|姓名|金额)"
    r"[^\]\n]{0,24}"
    r"|[A-Za-z0-9_\u4e00-\u9fff]{1,10}(?:[A-Z]|[甲乙丙丁戊己庚辛壬癸]|\d+)"
    r")\](?!\()"
)
RE_PLACEHOLDER_BRACE = re.compile(r"\{\{[^{}\n]{1,32}\}\}")

RE_CASE_NO = re.compile(
    r"[（(]\d{4}[）)][\u4e00-\u9fff]{1,8}\d{0,4}[\u4e00-\u9fff]{1,8}\d+号"
)

RE_JUDICIAL_DOC_NO = re.compile(
    r"[\u4e00-\u9fff]{1,8}[〔\[（(]\d{4}[〕\]）)]\d+号"
)

RE_STATUTE_ARTICLE = re.compile(
    r"第[零一二三四五六七八九十百千两0-9]+条"
    r"(?:第[一二三四五六七八九十0-9]+款)?"
    r"(?:第[一二三四五六七八九十0-9]+项)?"
)

RE_EVIDENCE_ID = re.compile(
    r"(?:原告|被告|第三人|申请人|被申请人|控告人|辩护人|反诉原告|反诉被告)?证据"
    r"[一二三四五六七八九十0-9]+(?:[-—.、][0-9]+)?"
)
RE_VOLUME_PAGE = re.compile(
    r"(?:侦查|诉讼|补充侦查|证据)?卷[一二三四五六七八九十0-9]+第\d+(?:[-—至]\d+)?页"
)
RE_NOTARY_NO = re.compile(
    r"[（(]\d{4}[）)][\u4e00-\u9fff]{1,12}证[民经刑内外]?字第\d+号"
)
RE_HASH = re.compile(r"\b[a-fA-F0-9]{32,64}\b")

RE_DATE_CN = re.compile(r"\d{4}年\d{1,2}月(?:\d{1,2}日)?")
RE_DATE_ISO = re.compile(r"\b\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\b")

RE_MONEY_NUM = re.compile(
    r"(?:(?:人民币|美元|港币|欧元|￥|¥)\s*)?"
    r"(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"\s*(?:万元|亿元|元)"
)
RE_MONEY_UPPER = re.compile(
    r"(?:人民币)?[壹贰叁肆伍陆柒捌玖拾佰仟万亿零整正]{3,}[元圆角分整正]*"
)
RE_RATIO = re.compile(
    r"(?:\d+(?:\.\d+)?%|(?:万分之|千分之|百分之)[零一二三四五六七八九十百千万点0-9.]+|"
    r"LPR\s*\d+(?:\.\d+)?倍)"
)
RE_DURATION = re.compile(
    r"\d+\s*(?:个工作日|工作日|天|个月|周年|年)(?![0-9月日])"
)

RE_DIRECT_QUOTE = re.compile(r"“([^”\n]{6,})”")

LAZY_OMISSION_PATTERNS = [
    ("同上省略", re.compile(r"(?:内容|事实|理由|证据|详见)?同上")),
    ("此处省略", re.compile(r"此处(?:省略|略去|从略)")),
    ("以下略", re.compile(r"(?:以下|下文|后文)(?:省略|略|从略)")),
    ("详见原文", re.compile(r"详见(?:原文|初稿|前文原稿)")),
    ("省略号截断", re.compile(r"……\s*(?:略|省略)")),
]

AI_RESIDUE_PATTERNS = [
    ("时代背景开头", re.compile(r"(?:随着[^，。；\n]{2,18}的(?:不断)?发展|在当前[^，。；\n]{2,18}背景下)")),
    ("报告元话语", re.compile(r"(?:本文将|笔者拟从|下面分述如下|以下将逐一剖析|本部分旨在探讨)")),
    ("空应酬语", re.compile(r"(?:众所周知|值得一提的是|不可否认的是)")),
    ("空泛绝对化修饰", re.compile(r"(?:毋庸置疑|不言自明|确凿无疑|铁证如山|严重践踏|极其恶劣)")),
    ("互联网/咨询黑话", re.compile(r"(?:赋能|抓手|闭环|底层逻辑|颗粒度|组合拳|顶层设计|多维度|全方位)")),
    ("翻译腔动词化", re.compile(r"(?:进行了[^，。；\n]{1,10}的处理|基于[^，。；\n]{1,12}的考量|对于[^，。；\n]{1,12}而言)")),
    ("Markdown加粗清单腔", re.compile(r"(?m)^\s*[-*•]\s*\*\*[^*\n]{2,18}\*\*[：:]")),
]

PROCEDURAL_PHRASES = [
    "综上所述",
    "综上",
    "据上",
    "为此",
    "特此",
    "鉴此",
    "代理人认为",
    "辩护人认为",
    "原告主张",
    "答辩人意见",
    "答辩人认为",
    "申请人认为",
    "经审理查明",
    "本院认为",
    "本院查明",
    "特此函告",
]

PROOF_AND_LIABILITY_TERMS = [
    "足以认定",
    "高度盖然性",
    "可以推定",
    "初步证据",
    "证据确实充分",
    "排除合理怀疑",
    "举证不能",
    "未能举证",
    "事实不清",
    "证据不足",
    "连带责任",
    "连带赔偿",
    "连带",
    "补充责任",
    "按份责任",
    "惩罚性赔偿",
    "直接损失",
    "间接损失",
    "另案主张",
    "保留权利",
    "不排除",
]

NEGATION_LIMITERS = ["不", "未", "无", "非", "但", "仅", "均"]
RE_EXCEPTION_CHU = re.compile(r"除非|除外|除了|除另有|除[^，。；\n]{1,12}外")

CN_DIGITS = {
    "零": 0,
    "〇": 0,
    "一": 1,
    "二": 2,
    "两": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
}
CN_UNITS = {"十": 10, "百": 100, "千": 1000}


@dataclass
class Issue:
    severity: str  # "FAIL" | "WARN"
    category: str
    message: str
    items: list[str]


# ---------------------------------------------------------------------------
# Readers & helpers
# ---------------------------------------------------------------------------


def read_text_file(path: Path) -> str:
    if path.suffix.lower() == ".docx":
        return extract_docx_text(path)
    return path.read_text(encoding="utf-8-sig")


def extract_docx_text(path: Path) -> str:
    """Extract paragraph text from a .docx using stdlib only (accepting current/inserted text)."""
    with zipfile.ZipFile(path, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    paragraphs: list[str] = []

    def walk_paragraph(elem: ET.Element, buf: list[str]) -> None:
        tag = elem.tag
        if tag == f"{W_NS}del":
            return
        if tag == f"{W_NS}t" and elem.text:
            buf.append(elem.text)
            return
        if tag == f"{W_NS}tab":
            buf.append("\t")
            return
        if tag == f"{W_NS}br":
            buf.append("\n")
            return
        for child in elem:
            walk_paragraph(child, buf)

    for p in root.iter(f"{W_NS}p"):
        buf: list[str] = []
        walk_paragraph(p, buf)
        text = "".join(buf)
        if text.strip():
            paragraphs.append(text)
    return "\n".join(paragraphs)


def extract_first_section(text: str) -> str:
    """If text follows the skill's 3-part delivery format, isolate Part 1 (revised document)."""
    part1 = re.search(
        r"(?m)^\s*(?:#{1,4}\s*|\*\*)?第一部分[：:\s]*修改后的完整文书[^\n]*\n",
        text,
    )
    part2 = re.search(
        r"(?m)^\s*(?:#{1,4}\s*|\*\*)?第二部分[：:\s]*可能影响法律含义的修改[^\n]*",
        text,
    )
    if part1 and part2 and part2.start() > part1.end():
        return text[part1.end() : part2.start()].strip()
    if part1:
        return text[part1.end() :].strip()
    if part2:
        return text[: part2.start()].strip()
    return text


def cn_or_arabic_to_int(token: str) -> int | None:
    if token.isdigit():
        return int(token)
    total = 0
    current = 0
    saw_any = False
    for ch in token:
        if ch in CN_DIGITS:
            current = CN_DIGITS[ch]
            saw_any = True
        elif ch in CN_UNITS:
            unit = CN_UNITS[ch]
            if current == 0 and unit == 10 and not saw_any:
                current = 1
            total += current * unit
            current = 0
            saw_any = True
        else:
            return None
    return total + current if saw_any else None


def normalize_statute_citation(raw: str) -> str:
    """Normalize 第五百七十七条第一款 -> 第577条第1款 for semantic equivalence detection."""
    def repl(match: re.Match[str]) -> str:
        num = cn_or_arabic_to_int(match.group(1))
        suffix = match.group(2)
        return f"第{num}{suffix}" if num is not None else match.group(0)

    return re.sub(r"第([零一二三四五六七八九十百千两0-9]+)([条款项])", repl, raw)


def normalize_money(raw: str) -> str:
    cleaned = re.sub(r"\s+", "", raw)
    cleaned = cleaned.replace(",", "")
    for prefix in ("人民币", "￥", "¥"):
        if cleaned.startswith(prefix):
            cleaned = cleaned[len(prefix) :]
    # Normalize trailing .00
    m = re.match(r"^(\d+)(?:\.(\d+))?(万元|亿元|元)$", cleaned)
    if m:
        int_part, frac, unit = m.groups()
        if frac is not None:
            frac = frac.rstrip("0")
        return f"{int_part}.{frac}{unit}" if frac else f"{int_part}{unit}"
    return cleaned


def normalize_date(raw: str) -> str:
    m_cn = re.match(r"^(\d{4})年(\d{1,2})月(?:(\d{1,2})日)?$", raw)
    if m_cn:
        y, mo, d = m_cn.groups()
        return f"{int(y):04d}-{int(mo):02d}-{int(d):02d}" if d else f"{int(y):04d}-{int(mo):02d}"
    m_iso = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$", raw)
    if m_iso:
        y, mo, d = m_iso.groups()
        return f"{int(y):04d}-{int(mo):02d}-{int(d):02d}"
    return raw


def extract_placeholders(text: str) -> Counter[str]:
    found = RE_PLACEHOLDER_BRACKET.findall(text) + RE_PLACEHOLDER_BRACE.findall(text)
    return Counter(found)


def extract_substantive_quotes(text: str) -> list[str]:
    quotes: list[str] = []
    for m in RE_DIRECT_QUOTE.finditer(text):
        q = m.group(1)
        # Skip short alias definitions like 以下简称“星澜测科公司”
        prefix = text[max(0, m.start() - 8) : m.start()]
        if any(k in prefix for k in ("简称", "下称", "称作")):
            continue
        quotes.append(q)
    return quotes


def _compact_len(text: str) -> int:
    return len(re.sub(r"\s+", "", text))


# ---------------------------------------------------------------------------
# Core verification engine
# ---------------------------------------------------------------------------


def verify_texts(
    original: str,
    revised: str,
    *,
    min_length_ratio: float = 0.55,
    max_length_ratio: float = 1.45,
) -> dict:
    issues: list[Issue] = []

    # 1. Redaction placeholders (FAIL)
    orig_ph = extract_placeholders(original)
    rev_ph = extract_placeholders(revised)
    missing_ph = sorted((orig_ph - rev_ph).elements())
    added_ph = sorted((rev_ph - orig_ph).elements())
    if missing_ph:
        issues.append(
            Issue(
                "FAIL",
                "placeholders",
                "改稿丢失或改动了原文脱敏占位符，可能导致本地还原失败。",
                missing_ph,
            )
        )
    if added_ph:
        issues.append(
            Issue(
                "FAIL",
                "placeholders",
                "改稿出现了原文不存在的脱敏占位符。",
                added_ph,
            )
        )

    # 2. Case numbers (FAIL)
    orig_cases = set(RE_CASE_NO.findall(original))
    rev_cases = set(RE_CASE_NO.findall(revised))
    missing_cases = sorted(orig_cases - rev_cases)
    added_cases = sorted(rev_cases - orig_cases)
    if missing_cases:
        issues.append(Issue("FAIL", "case_numbers", "改稿丢失或改动了原文案号。", missing_cases))
    if added_cases:
        issues.append(
            Issue(
                "FAIL",
                "case_numbers",
                "改稿新增了原文未出现的案号（严禁编造或自行补充未核实案号）。",
                added_cases,
            )
        )

    # 3. Statutory citations & judicial doc numbers (FAIL / WARN)
    orig_jdoc = set(RE_JUDICIAL_DOC_NO.findall(original)) - orig_cases
    rev_jdoc = set(RE_JUDICIAL_DOC_NO.findall(revised)) - rev_cases
    if orig_jdoc - rev_jdoc:
        issues.append(
            Issue(
                "FAIL",
                "statute_citations",
                "改稿丢失或改动了原文司法解释/规范性文件文号。",
                sorted(orig_jdoc - rev_jdoc),
            )
        )
    if rev_jdoc - orig_jdoc:
        issues.append(
            Issue(
                "FAIL",
                "statute_citations",
                "改稿新增了原文未出现的司法解释/规范性文件文号。",
                sorted(rev_jdoc - orig_jdoc),
            )
        )

    orig_art_raw = set(RE_STATUTE_ARTICLE.findall(original))
    rev_art_raw = set(RE_STATUTE_ARTICLE.findall(revised))
    orig_art_norm = {normalize_statute_citation(x): x for x in orig_art_raw}
    rev_art_norm = {normalize_statute_citation(x): x for x in rev_art_raw}
    missing_art_norm = sorted(set(orig_art_norm) - set(rev_art_norm))
    added_art_norm = sorted(set(rev_art_norm) - set(orig_art_norm))
    if missing_art_norm:
        issues.append(
            Issue(
                "FAIL",
                "statute_citations",
                "改稿丢失或改动了原文法条条款式项。",
                [orig_art_norm[k] for k in missing_art_norm],
            )
        )
    if added_art_norm:
        issues.append(
            Issue(
                "FAIL",
                "statute_citations",
                "改稿新增了原文未出现的法条条号（严禁自行补充未经核实的法律依据）。",
                [rev_art_norm[k] for k in added_art_norm],
            )
        )
    style_changed_art = [
        f"{orig_art_norm[k]} -> {rev_art_norm[k]}"
        for k in sorted(set(orig_art_norm) & set(rev_art_norm))
        if orig_art_norm[k] != rev_art_norm[k]
    ]
    if style_changed_art:
        issues.append(
            Issue(
                "WARN",
                "statute_citations",
                "法条条号的中文/阿拉伯数字写法发生变化，请确认是否符合法院文书体例。",
                style_changed_art,
            )
        )

    # 4. Evidence IDs, volume pages, notary numbers, hashes (FAIL)
    def collect_ev(t: str) -> set[str]:
        return (
            set(RE_EVIDENCE_ID.findall(t))
            | set(RE_VOLUME_PAGE.findall(t))
            | set(RE_NOTARY_NO.findall(t))
            | set(RE_HASH.findall(t))
        )

    orig_ev = collect_ev(original)
    rev_ev = collect_ev(revised)
    if orig_ev - rev_ev:
        issues.append(
            Issue(
                "FAIL",
                "evidence_ids",
                "改稿丢失或改动了原文证据编号、卷宗页码、公证书号或哈希值。",
                sorted(orig_ev - rev_ev),
            )
        )
    if rev_ev - orig_ev:
        issues.append(
            Issue(
                "FAIL",
                "evidence_ids",
                "改稿新增了原文未出现的证据编号、卷宗页码、公证书号或哈希值。",
                sorted(rev_ev - orig_ev),
            )
        )

    # 5. Key numbers: dates, money, uppercase RMB, ratios (FAIL); durations (WARN)
    orig_dates = {normalize_date(x): x for x in RE_DATE_CN.findall(original) + RE_DATE_ISO.findall(original)}
    rev_dates = {normalize_date(x): x for x in RE_DATE_CN.findall(revised) + RE_DATE_ISO.findall(revised)}
    if set(orig_dates) - set(rev_dates):
        issues.append(
            Issue(
                "FAIL",
                "dates",
                "改稿丢失或改动了原文日期。",
                [orig_dates[k] for k in sorted(set(orig_dates) - set(rev_dates))],
            )
        )
    if set(rev_dates) - set(orig_dates):
        issues.append(
            Issue(
                "FAIL",
                "dates",
                "改稿新增了原文未出现的日期（请确认是否存在编造）。",
                [rev_dates[k] for k in sorted(set(rev_dates) - set(orig_dates))],
            )
        )

    orig_money = {normalize_money(x): x for x in RE_MONEY_NUM.findall(original)}
    rev_money = {normalize_money(x): x for x in RE_MONEY_NUM.findall(revised)}
    if set(orig_money) - set(rev_money):
        issues.append(
            Issue(
                "FAIL",
                "monetary_amounts",
                "改稿丢失或改动了原文金额数字。",
                [orig_money[k] for k in sorted(set(orig_money) - set(rev_money))],
            )
        )
    if set(rev_money) - set(orig_money):
        issues.append(
            Issue(
                "FAIL",
                "monetary_amounts",
                "改稿新增了原文未出现的金额数字。",
                [rev_money[k] for k in sorted(set(rev_money) - set(orig_money))],
            )
        )

    orig_upper = {
        x for x in RE_MONEY_UPPER.findall(original) if any(d in x for d in "壹贰叁肆伍陆柒捌玖")
    }
    rev_upper = {
        x for x in RE_MONEY_UPPER.findall(revised) if any(d in x for d in "壹贰叁肆伍陆柒捌玖")
    }
    if orig_upper - rev_upper:
        issues.append(
            Issue(
                "FAIL",
                "monetary_amounts",
                "改稿丢失或改动了原文人民币大写金额。",
                sorted(orig_upper - rev_upper),
            )
        )
    if rev_upper - orig_upper:
        issues.append(
            Issue(
                "FAIL",
                "monetary_amounts",
                "改稿新增了原文未出现的人民币大写金额。",
                sorted(rev_upper - orig_upper),
            )
        )

    orig_ratios = set(RE_RATIO.findall(original))
    rev_ratios = set(RE_RATIO.findall(revised))
    if orig_ratios - rev_ratios:
        issues.append(
            Issue("FAIL", "ratios", "改稿丢失或改动了原文比例/利率表述。", sorted(orig_ratios - rev_ratios))
        )
    if rev_ratios - orig_ratios:
        issues.append(
            Issue("FAIL", "ratios", "改稿新增了原文未出现的比例/利率表述。", sorted(rev_ratios - orig_ratios))
        )

    orig_dur = {re.sub(r"\s+", "", x) for x in RE_DURATION.findall(original)}
    rev_dur = {re.sub(r"\s+", "", x) for x in RE_DURATION.findall(revised)}
    dur_diff = sorted((orig_dur - rev_dur) | (rev_dur - orig_dur))
    if dur_diff:
        issues.append(
            Issue(
                "WARN",
                "durations",
                "期限数字表述发生变化，请核对是否影响法定/约定期限口径。",
                dur_diff,
            )
        )

    # 6. Direct quotes fidelity (FAIL)
    orig_quotes = extract_substantive_quotes(original)
    broken_quotes = [q for q in orig_quotes if f"“{q}”" not in revised]
    if broken_quotes:
        issues.append(
            Issue(
                "FAIL",
                "direct_quotes",
                "原文双引号内的直接引文在改稿中被改动或删去（直接引文应逐字逐标点保留）。",
                [f"“{q}”" for q in broken_quotes],
            )
        )

    # 7. Lazy omission patterns newly introduced (FAIL)
    lazy_hits: list[str] = []
    for label, pat in LAZY_OMISSION_PATTERNS:
        orig_n = len(pat.findall(original))
        rev_matches = pat.findall(revised)
        if len(rev_matches) > orig_n:
            lazy_hits.append(f"{label}: {rev_matches[0]}")
    if lazy_hits:
        issues.append(
            Issue(
                "FAIL",
                "lazy_omission",
                "改稿新出现了“同上/此处省略/详见原文”等偷懒省略写法，违反完整文书交付要求。",
                lazy_hits,
            )
        )

    # 8. Negation / limiter / proof-standard / liability-form shift (WARN)
    proof_shifts: list[str] = []
    for term in PROOF_AND_LIABILITY_TERMS:
        c0 = original.count(term)
        c1 = revised.count(term)
        if c0 != c1:
            proof_shifts.append(f"{term}: 原{c0}次 -> 改{c1}次")
    if proof_shifts:
        issues.append(
            Issue(
                "WARN",
                "proof_and_liability",
                "证明程度、举证责任或责任形态关键词出现次数变化，请确认是否已列入第二部分核对表。",
                proof_shifts,
            )
        )

    neg_shifts: list[str] = []
    for ch in NEGATION_LIMITERS:
        c0 = original.count(ch)
        c1 = revised.count(ch)
        if c0 != c1 and (abs(c1 - c0) >= 2 or c0 == 0 or c1 == 0):
            neg_shifts.append(f"“{ch}”: 原{c0}次 -> 改{c1}次")
    exc0 = len(RE_EXCEPTION_CHU.findall(original))
    exc1 = len(RE_EXCEPTION_CHU.findall(revised))
    if exc0 != exc1:
        neg_shifts.append(f"“除……外/除非”: 原{exc0}次 -> 改{exc1}次")
    if neg_shifts:
        issues.append(
            Issue(
                "WARN",
                "negation_limiters",
                "否定词或限定词频次有较明显变化，请逐句复核未改变否定/但书含义。",
                neg_shifts,
            )
        )

    # 9. Procedural phrases protection (WARN)
    dropped_proc: list[str] = []
    for phrase in PROCEDURAL_PHRASES:
        c0 = original.count(phrase)
        c1 = revised.count(phrase)
        if c1 < c0:
            dropped_proc.append(f"“{phrase}”: 原{c0}次 -> 改{c1}次")
    if dropped_proc:
        issues.append(
            Issue(
                "WARN",
                "procedural_phrases",
                "固定程序性表述或司法引述语减少；除非属无前文承接的孤立套语，否则应一字不动。",
                dropped_proc,
            )
        )

    # 10. AI residue & length ratio check (WARN)
    residue_hits: list[str] = []
    for label, pat in AI_RESIDUE_PATTERNS:
        matches = pat.findall(revised)
        if matches:
            sample = matches[0] if isinstance(matches[0], str) else str(matches[0])
            residue_hits.append(f"{label} ({len(matches)}处，如：{sample.strip()[:24]})")
    if residue_hits:
        issues.append(
            Issue(
                "WARN",
                "ai_residue",
                "改稿中仍检出疑似 AI 词汇腔、互联网黑话或加粗清单排版腔。",
                residue_hits,
            )
        )

    orig_len = _compact_len(original)
    rev_len = _compact_len(revised)
    ratio = round(rev_len / orig_len, 3) if orig_len > 0 else 1.0
    if orig_len >= 200 and ratio < min_length_ratio:
        issues.append(
            Issue(
                "WARN",
                "length_shrinkage",
                f"改稿非空白字数缩水明显（原文 {orig_len} 字 -> 改稿 {rev_len} 字，比例 {ratio:.1%} < {min_length_ratio:.0%}），请核对是否存在摘要化删减事实。",
                [f"ratio={ratio}"],
            )
        )
    elif orig_len >= 200 and ratio > max_length_ratio:
        issues.append(
            Issue(
                "WARN",
                "length_expansion",
                f"改稿非空白字数异常膨胀（原文 {orig_len} 字 -> 改稿 {rev_len} 字，比例 {ratio:.1%} > {max_length_ratio:.0%}），请核对是否擅自扩写事实或依据。",
                [f"ratio={ratio}"],
            )
        )

    fail_count = sum(1 for i in issues if i.severity == "FAIL")
    warn_count = sum(1 for i in issues if i.severity == "WARN")
    status = "FAIL" if fail_count > 0 else ("WARN" if warn_count > 0 else "PASS")

    return {
        "status": status,
        "summary": {
            "original_chars": orig_len,
            "revised_chars": rev_len,
            "length_ratio": ratio,
            "fail_count": fail_count,
            "warn_count": warn_count,
        },
        "issues": [asdict(i) for i in issues],
    }


def format_report_text(report: dict) -> str:
    s = report["summary"]
    lines = [
        f"STATUS: {report['status']}",
        (
            f"Chars: original={s['original_chars']}, revised={s['revised_chars']}, "
            f"ratio={s['length_ratio']:.1%} | FAIL={s['fail_count']}, WARN={s['warn_count']}"
        ),
    ]
    if not report["issues"]:
        lines.append("All deterministic checks passed with zero warnings.")
        return "\n".join(lines)
    for idx, issue in enumerate(report["issues"], 1):
        lines.append(f"\n[{issue['severity']}] #{idx} ({issue['category']}): {issue['message']}")
        for item in issue["items"]:
            lines.append(f"  - {item}")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description="Deterministic verification gate for Chinese legal writing De-AI revisions (stdlib only)."
    )
    parser.add_argument("original", type=Path, help="Original draft (.txt, .md, or .docx)")
    parser.add_argument("revised", type=Path, help="Revised draft (.txt, .md, or .docx)")
    parser.add_argument(
        "--strip-sections",
        action="store_true",
        help="Auto-extract Part 1 (修改后的完整文书) from revised input if it includes the 3-part template.",
    )
    parser.add_argument(
        "--min-ratio",
        type=float,
        default=0.55,
        help="Minimum revised/original non-whitespace character ratio before shrinkage WARN (default: 0.55).",
    )
    parser.add_argument(
        "--max-ratio",
        type=float,
        default=1.45,
        help="Maximum revised/original non-whitespace character ratio before expansion WARN (default: 1.45).",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Return exit code 1 when status is WARN (FAIL always returns 2).",
    )
    parser.add_argument("--json", dest="json_out", type=Path, help="Optional path to write JSON report.")
    args = parser.parse_args(argv)

    orig_text = read_text_file(args.original)
    rev_text = read_text_file(args.revised)
    if args.strip_sections:
        rev_text = extract_first_section(rev_text)

    report = verify_texts(
        orig_text,
        rev_text,
        min_length_ratio=args.min_ratio,
        max_length_ratio=args.max_ratio,
    )

    if args.json_out:
        args.json_out.parent.mkdir(parents=True, exist_ok=True)
        args.json_out.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print(format_report_text(report))
    if report["status"] == "FAIL":
        return 2
    if report["status"] == "WARN" and args.strict:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
