#!/usr/bin/env python3
"""Deterministic pre-edit audit & post-edit verification gate for Chinese legal De-AI.

Zero third-party dependencies (Python 3.10+ stdlib only). Supports `.txt`, `.md`,
and `.docx` inputs (reading `.docx` via stdlib `zipfile` + `xml.etree.ElementTree`).

Modes:
  1. Pre-edit audit (`--audit-only draft.docx`):
     Scans a draft before editing, locates AI-ism fingerprints with line numbers,
     and extracts all Step-0 locked sensitive elements (placeholders, case numbers,
     statutes, evidence IDs, dates, amounts, titles in 《...》, durations, quotes,
     procedural phrases, modal verbs).
  2. Post-edit comparison (`verify_deai.py original revised`):
     Runs 12 deterministic conservation & quality checks:
       - FAIL: placeholders, case numbers, statutory/judicial doc numbers, evidence IDs,
               dates, monetary figures & uppercase RMB, ratios, book/contract/law titles
               《...》, verbatim direct quotes, newly introduced lazy omissions.
       - WARN: statute numeral style shifts, numeric/Chinese durations, legal modal verbs
               (应当/必须/不得/禁止/可以/有权), proof-standard/liability terms, negation
               limiters & exception clauses (除……外/除非), procedural structure phrases,
               abbreviated statutory terms, AI-ism residue & cleanup rate, length ratio.

Exit codes:
  0 = PASS (or WARN when `--strict` is not set; `--audit-only` always returns 0)
  1 = WARN (only with `--strict`)
  2 = FAIL (must fix or explicitly confirm before delivery)
"""

from __future__ import annotations

import argparse
from collections import Counter
from dataclasses import asdict, dataclass
import json
from pathlib import Path
import re
import sys
import xml.etree.ElementTree as ET
import zipfile


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ---------------------------------------------------------------------------
# Entity & legal element patterns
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
RE_BOOK_TITLE = re.compile(r"《([^》\n]{2,48})》")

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
RE_DATE_CN_WORDS = re.compile(r"[二〇零一三四五六七八九]{4}年[一二三四五六七八九十]{1,2}月(?:[一二三四五六七八九十]{1,3}日)?")
RE_DATE_ISO = re.compile(r"\b\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\b")

RE_MONEY_NUM = re.compile(
    r"(?:(?:人民币|美元|港币|欧元|￥|¥)\s*)?"
    r"(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"\s*(?:万元|亿元|元|万(?![分之]))"
)
RE_MONEY_UPPER = re.compile(
    r"(?:人民币)?[壹贰叁肆伍陆柒捌玖拾佰仟万亿零整正]{3,}[元圆角分整正]*"
)
RE_RATIO = re.compile(
    r"(?:\d+(?:\.\d+)?%|(?:万分之|千分之|百分之)[零一二三四五六七八九十百千万点0-9.]+|"
    r"LPR\s*(?:的)?\s*\d+(?:\.\d+)?倍)"
)
RE_DURATION_NUM = re.compile(
    r"(?<![0-9.])(\d+)\s*(个工作日|工作日|日|天|个月|周年|年)(?![0-9月日])"
)
RE_DURATION_CN = re.compile(
    r"(?<![第零〇一二两三四五六七八九十百千])([一二两三四五六七八九十百]{1,4})\s*(个工作日|工作日|日|天|个月|周年|年)(?![零〇一二三四五六七八九十月日])"
)

RE_DIRECT_QUOTE = re.compile(r"“([^”\n]{6,})”")
RE_DIRECT_QUOTE_CORNER = re.compile(r"「([^」\n]{6,})」")

LAZY_OMISSION_PATTERNS = [
    ("同上省略", re.compile(r"(?:内容|事实|理由|证据|详见)?同上")),
    ("此处省略", re.compile(r"此处(?:省略|略去|从略)")),
    ("以下略", re.compile(r"(?:以下|下文|后文)(?:省略|略|从略)")),
    ("详见原文", re.compile(r"详见(?:原文|初稿|前文原稿)")),
    ("省略号截断", re.compile(r"……\s*(?:略|省略)")),
]

AI_RESIDUE_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    ("时代背景开头", re.compile(r"(?:随着[^，。；\n]{1,18}的(?:不断|日益)?(?:发展|普及)|在当前[^，。；\n]{0,18}背景下|(?:^|[，。；\n])近年来[，,])")),
    ("报告元话语", re.compile(r"(?:本文将|笔者拟从|下面分述如下|以下将逐一剖析|本部分旨在探讨|拟从[^，。；\n]{2,20}展开)")),
    ("伪权威空背书", re.compile(r"(?:司法实践通说|最高人民法院相关指导精神|业内普遍共识|法学界公认|彰显了司法公正|维护社会公平正义)")),
    ("空应酬语", re.compile(r"(?:众所周知|值得一提的是|不可否认的是|换言之)")),
    (
        "空泛修饰与宣判腔",
        re.compile(
            r"(?:毋庸置疑|不言自明|确凿无疑|铁证如山|严重践踏|极其恶劣|"
            r"公然无视|肆意践踏|悍然违约|恶意逃避|完全站不住脚|纯属无稽之谈)"
        ),
    ),
    ("互联网/咨询黑话", re.compile(r"(?:赋能|抓手|闭环|底层逻辑|颗粒度|组合拳|顶层设计|多维度|全方位)")),
    (
        "翻译腔与官僚冗句",
        re.compile(
            r"(?:进行了[^，。；\n]{1,10}的处理|作出了[^，。；\n]{1,10}的回应|"
            r"基于[^，。；\n]{1,12}的考量|对于[^，。；\n]{1,12}而言|"
            r"系[^，。；\n]{1,12}的直接体现|构成了对[^，。；\n]{1,12}的|"
            r"从某种意义上(?:说|讲|来看)?|在很大程度上|不可小觑|不容忽视|"
            r"显系|实属|理应得到[^，。；\n]{0,8}(?:严惩|支持)|彰显了)"
        ),
    ),
    ("Markdown加粗清单腔", re.compile(r"(?m)^\s*[-*•]\s*\*\*[^*\n]{2,20}\*\*[：:]")),
    ("正文感叹号滥用", re.compile(r"[！!]")),
]

SYMMETRIC_LAYER_TERMS = ("事实层面", "法律层面", "情理层面", "主观层面", "客观层面", "社会效果层面")
TRANSITION_STACK_TERMS = ("此外", "同时", "更重要的是", "不仅如此", "换句话说", "由此可见", "总而言之")
RE_HALFWIDTH_EVIDENCE_PAREN = re.compile(r"\((?:见?证据|以下简称|大写)")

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
    "被告辩称",
    "答辩人意见",
    "答辩人认为",
    "申请人认为",
    "经审理查明",
    "本院认为",
    "本院查明",
    "特此函告",
]

LEGAL_MODAL_VERBS = ["应当", "必须", "不得", "禁止", "可以", "有权"]

STATUTORY_TERM_ABBREV_GUARD: dict[str, tuple[str, ...]] = {
    "信息网络传播权": ("信网权",),
    "反不正当竞争法": ("反法",),
    "惩罚性赔偿": ("惩赔",),
    "著作权集体管理组织": ("著管组织",),
    "违约金": ("罚金", "罚款"),
    "行政复议": ("行复",),
}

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
# Readers & normalization helpers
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
    if cleaned.endswith("万"):
        cleaned += "元"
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


def normalize_book_title(title: str) -> str:
    if title.startswith("中华人民共和国") and len(title) > 7:
        return title[7:]
    return title


def _mask_dates(text: str) -> str:
    masked = RE_DATE_CN.sub(" ", text)
    masked = RE_DATE_CN_WORDS.sub(" ", masked)
    masked = RE_DATE_ISO.sub(" ", masked)
    return masked


def _strip_direct_quotes(text: str) -> str:
    stripped = RE_DIRECT_QUOTE.sub("“”", text)
    stripped = RE_DIRECT_QUOTE_CORNER.sub("「」", stripped)
    return stripped


def extract_durations(text: str) -> dict[tuple[int, str], str]:
    """Extract numeric and Chinese durations after masking dates; map (value, unit) -> raw."""
    masked = _mask_dates(text)
    unit_map = {"天": "日", "个工作日": "工作日", "周年": "年"}
    result: dict[tuple[int, str], str] = {}
    for pat in (RE_DURATION_NUM, RE_DURATION_CN):
        for m in pat.finditer(masked):
            val = cn_or_arabic_to_int(m.group(1))
            if val is None or val <= 0:
                continue
            unit = unit_map.get(m.group(2), m.group(2))
            key = (val, unit)
            result.setdefault(key, re.sub(r"\s+", "", m.group(0)))
    return result


def extract_placeholders(text: str) -> Counter[str]:
    found = RE_PLACEHOLDER_BRACKET.findall(text) + RE_PLACEHOLDER_BRACE.findall(text)
    return Counter(found)


def extract_substantive_quotes(text: str) -> list[tuple[str, str]]:
    """Return list of (open_quote+body+close_quote, body) excluding short alias definitions."""
    quotes: list[tuple[str, str]] = []
    for pat, left, right in ((RE_DIRECT_QUOTE, "“", "”"), (RE_DIRECT_QUOTE_CORNER, "「", "」")):
        for m in pat.finditer(text):
            body = m.group(1)
            prefix = text[max(0, m.start() - 8) : m.start()]
            if any(k in prefix for k in ("简称", "下称", "称作")):
                continue
            quotes.append((f"{left}{body}{right}", body))
    return quotes


def _compact_len(text: str) -> int:
    return len(re.sub(r"\s+", "", text))


def scan_ai_fingerprints(
    text: str,
    *,
    allow_terms: set[str] | None = None,
    extra_ai_words: list[str] | None = None,
) -> list[dict]:
    """Scan text (excluding verbatim quotes) for AI-ism fingerprints with line locations."""
    allowed = allow_terms or set()
    hits: list[dict] = []
    lines = text.splitlines()

    patterns = list(AI_RESIDUE_PATTERNS)
    if extra_ai_words:
        escaped = [re.escape(w) for w in extra_ai_words if w.strip()]
        if escaped:
            patterns.append(("自定义禁用词", re.compile("|".join(escaped))))

    for label, pat in patterns:
        matched_entries: list[str] = []
        for lineno, raw_line in enumerate(lines, 1):
            # Ignore content inside verbatim quotes when scanning AI residue
            check_line = _strip_direct_quotes(raw_line)
            for m in pat.finditer(check_line):
                snippet = m.group(0).strip()
                if snippet in allowed or any(a and a in snippet for a in allowed):
                    continue
                matched_entries.append(f"L{lineno}:{snippet[:24]}")
        if matched_entries:
            hits.append(
                {
                    "label": label,
                    "count": len(matched_entries),
                    "samples": matched_entries[:6],
                }
            )

    # Structural check: symmetric layer headings (e.g. 事实层面 + 法律层面)
    clean_full = _strip_direct_quotes(text)
    found_layers = [t for t in SYMMETRIC_LAYER_TERMS if t in clean_full and t not in allowed]
    if len(found_layers) >= 2:
        hits.append(
            {
                "label": "对称层面排比腔",
                "count": len(found_layers),
                "samples": found_layers,
            }
        )

    # Structural check: stacked mechanical transition words in one paragraph
    stacked_paras: list[str] = []
    for lineno, raw_line in enumerate(lines, 1):
        check_line = _strip_direct_quotes(raw_line)
        present = [t for t in TRANSITION_STACK_TERMS if t in check_line and t not in allowed]
        if len(present) >= 3:
            stacked_paras.append(f"L{lineno}:{'+'.join(present[:4])}")
    if stacked_paras:
        hits.append(
            {
                "label": "连环过渡词堆砌",
                "count": len(stacked_paras),
                "samples": stacked_paras[:5],
            }
        )

    # Punctuation hygiene: half-width parentheses around Chinese legal notes
    hw_matches: list[str] = []
    for lineno, raw_line in enumerate(lines, 1):
        check_line = _strip_direct_quotes(raw_line)
        for m in RE_HALFWIDTH_EVIDENCE_PAREN.finditer(check_line):
            hw_matches.append(f"L{lineno}:{m.group(0)}")
    if hw_matches:
        hits.append(
            {
                "label": "半角括号混排",
                "count": len(hw_matches),
                "samples": hw_matches[:5],
            }
        )

    return hits


# ---------------------------------------------------------------------------
# Mode 1: Pre-edit single-file audit (--audit-only)
# ---------------------------------------------------------------------------


def audit_draft(
    text: str,
    *,
    allow_terms: set[str] | None = None,
    extra_ai_words: list[str] | None = None,
) -> dict:
    """Pre-edit Step-0 scanner: returns AI fingerprints + locked sensitive elements."""
    ai_hits = scan_ai_fingerprints(text, allow_terms=allow_terms, extra_ai_words=extra_ai_words)
    total_ai = sum(h["count"] for h in ai_hits)
    cases = sorted(set(RE_CASE_NO.findall(text)))
    jdocs = sorted(set(RE_JUDICIAL_DOC_NO.findall(text)) - set(cases))
    titles = sorted(set(RE_BOOK_TITLE.findall(text)))
    ev_ids = sorted(
        set(RE_EVIDENCE_ID.findall(text))
        | set(RE_VOLUME_PAGE.findall(text))
        | set(RE_NOTARY_NO.findall(text))
        | set(RE_HASH.findall(text))
    )
    dates = sorted(set(RE_DATE_CN.findall(text) + RE_DATE_CN_WORDS.findall(text) + RE_DATE_ISO.findall(text)))
    money = sorted(set(RE_MONEY_NUM.findall(text)))
    upper_money = sorted(
        {x for x in RE_MONEY_UPPER.findall(text) if any(d in x for d in "壹贰叁肆伍陆柒捌玖")}
    )
    ratios = sorted(set(RE_RATIO.findall(text)))
    durations = sorted(set(extract_durations(text).values()))
    quotes = [full for full, _ in extract_substantive_quotes(text)]
    proc = {p: text.count(p) for p in PROCEDURAL_PHRASES if text.count(p) > 0}
    modals = {m: text.count(m) for m in LEGAL_MODAL_VERBS if text.count(m) > 0}
    proof_liab = {t: text.count(t) for t in PROOF_AND_LIABILITY_TERMS if text.count(t) > 0}

    return {
        "mode": "audit_only",
        "summary": {
            "chars": _compact_len(text),
            "ai_hit_categories": len(ai_hits),
            "ai_total_hits": total_ai,
        },
        "ai_hits": ai_hits,
        "locked_elements": {
            "placeholders": sorted(extract_placeholders(text).elements()),
            "case_numbers": cases,
            "judicial_doc_numbers": jdocs,
            "statute_articles": sorted(set(RE_STATUTE_ARTICLE.findall(text))),
            "book_titles": [f"《{t}》" for t in titles],
            "evidence_ids": ev_ids,
            "dates": dates,
            "monetary_amounts": money,
            "uppercase_amounts": upper_money,
            "ratios": ratios,
            "durations": durations,
            "direct_quotes": quotes,
            "procedural_phrases": proc,
            "legal_modal_verbs": modals,
            "proof_and_liability_terms": proof_liab,
        },
    }


def format_audit_text(report: dict) -> str:
    s = report["summary"]
    lines = [
        "MODE: PRE-EDIT AUDIT (Step 0)",
        f"Chars: {s['chars']} | AI fingerprints: {s['ai_total_hits']} hits across {s['ai_hit_categories']} categories",
    ]
    if report["ai_hits"]:
        lines.append("\n[AI Fingerprints Detected]")
        for h in report["ai_hits"]:
            lines.append(f"  - {h['label']} ({h['count']}处): {', '.join(h['samples'])}")
    else:
        lines.append("\n[AI Fingerprints Detected]\n  None")

    lines.append("\n[Step-0 Locked Sensitive Elements]")
    locked = report["locked_elements"]
    for key, val in locked.items():
        if not val:
            continue
        if isinstance(val, dict):
            rendered = ", ".join(f"{k}×{v}" for k, v in val.items())
        else:
            rendered = ", ".join(val[:12]) + (f" ... (+{len(val)-12})" if len(val) > 12 else "")
        lines.append(f"  - {key}: {rendered}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Mode 2: Post-edit comparison verification
# ---------------------------------------------------------------------------


def verify_texts(
    original: str,
    revised: str,
    *,
    min_length_ratio: float = 0.55,
    max_length_ratio: float = 1.45,
    allow_terms: set[str] | None = None,
    extra_ai_words: list[str] | None = None,
) -> dict:
    issues: list[Issue] = []
    allowed = allow_terms or set()

    # 1. Redaction placeholders (FAIL)
    orig_ph = extract_placeholders(original)
    rev_ph = extract_placeholders(revised)
    missing_ph = sorted((orig_ph - rev_ph).elements())
    added_ph = sorted((rev_ph - orig_ph).elements())
    if missing_ph:
        issues.append(
            Issue("FAIL", "placeholders", "改稿丢失或改动了原文脱敏占位符，可能导致本地还原失败。", missing_ph)
        )
    if added_ph:
        issues.append(Issue("FAIL", "placeholders", "改稿出现了原文不存在的脱敏占位符。", added_ph))

    # 2. Case numbers (FAIL)
    orig_cases = set(RE_CASE_NO.findall(original))
    rev_cases = set(RE_CASE_NO.findall(revised))
    if orig_cases - rev_cases:
        issues.append(Issue("FAIL", "case_numbers", "改稿丢失或改动了原文案号。", sorted(orig_cases - rev_cases)))
    if rev_cases - orig_cases:
        issues.append(
            Issue(
                "FAIL",
                "case_numbers",
                "改稿新增了原文未出现的案号（严禁编造或自行补充未核实案号）。",
                sorted(rev_cases - orig_cases),
            )
        )

    # 3. Statutory citations & judicial doc numbers (FAIL / WARN on numeral style)
    orig_jdoc = set(RE_JUDICIAL_DOC_NO.findall(original)) - orig_cases
    rev_jdoc = set(RE_JUDICIAL_DOC_NO.findall(revised)) - rev_cases
    if orig_jdoc - rev_jdoc:
        issues.append(
            Issue("FAIL", "statute_citations", "改稿丢失或改动了原文司法解释/规范性文件文号。", sorted(orig_jdoc - rev_jdoc))
        )
    if rev_jdoc - orig_jdoc:
        issues.append(
            Issue("FAIL", "statute_citations", "改稿新增了原文未出现的司法解释/规范性文件文号。", sorted(rev_jdoc - orig_jdoc))
        )

    orig_art_raw = set(RE_STATUTE_ARTICLE.findall(original))
    rev_art_raw = set(RE_STATUTE_ARTICLE.findall(revised))
    orig_art_norm = {normalize_statute_citation(x): x for x in orig_art_raw}
    rev_art_norm = {normalize_statute_citation(x): x for x in rev_art_raw}
    if set(orig_art_norm) - set(rev_art_norm):
        issues.append(
            Issue(
                "FAIL",
                "statute_citations",
                "改稿丢失或改动了原文法条条款式项。",
                [orig_art_norm[k] for k in sorted(set(orig_art_norm) - set(rev_art_norm))],
            )
        )
    if set(rev_art_norm) - set(orig_art_norm):
        issues.append(
            Issue(
                "FAIL",
                "statute_citations",
                "改稿新增了原文未出现的法条条号（严禁自行补充未经核实的法律依据）。",
                [rev_art_norm[k] for k in sorted(set(rev_art_norm) - set(orig_art_norm))],
            )
        )
    style_changed_art = [
        f"{orig_art_norm[k]} -> {rev_art_norm[k]}"
        for k in sorted(set(orig_art_norm) & set(rev_art_norm))
        if orig_art_norm[k] != rev_art_norm[k]
    ]
    if style_changed_art:
        issues.append(
            Issue("WARN", "statute_citations", "法条条号的中文/阿拉伯数字写法发生变化，请确认是否符合法院文书体例。", style_changed_art)
        )

    # 4. Book / contract / work / statute titles 《...》 (FAIL, with WARN for 中华人民共和国 prefix only)
    orig_titles_raw = set(RE_BOOK_TITLE.findall(original))
    rev_titles_raw = set(RE_BOOK_TITLE.findall(revised))
    orig_titles_norm = {normalize_book_title(t): t for t in orig_titles_raw}
    rev_titles_norm = {normalize_book_title(t): t for t in rev_titles_raw}
    missing_titles = sorted(set(orig_titles_norm) - set(rev_titles_norm))
    added_titles = sorted(set(rev_titles_norm) - set(orig_titles_norm))
    if missing_titles:
        issues.append(
            Issue(
                "FAIL",
                "book_titles",
                "改稿丢失或改动了原文书名号全称（合同名、作品名、法规或决定书名称不得随意删改或简写）。",
                [f"《{orig_titles_norm[k]}》" for k in missing_titles],
            )
        )
    if added_titles:
        issues.append(
            Issue(
                "FAIL",
                "book_titles",
                "改稿新增了原文未出现的书名号名称（请核对是否擅自增补合同名或法名）。",
                [f"《{rev_titles_norm[k]}》" for k in added_titles],
            )
        )
    prefix_shifted_titles = [
        f"《{orig_titles_norm[k]}》 -> 《{rev_titles_norm[k]}》"
        for k in sorted(set(orig_titles_norm) & set(rev_titles_norm))
        if orig_titles_norm[k] != rev_titles_norm[k]
    ]
    if prefix_shifted_titles:
        issues.append(
            Issue("WARN", "book_titles", "法律全称“中华人民共和国”前缀写法发生变化，正式提交法院建议保持原文全称。", prefix_shifted_titles)
        )

    # 5. Evidence IDs, volume pages, notary numbers, hashes (FAIL)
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
            Issue("FAIL", "evidence_ids", "改稿丢失或改动了原文证据编号、卷宗页码、公证书号或哈希值。", sorted(orig_ev - rev_ev))
        )
    if rev_ev - orig_ev:
        issues.append(
            Issue("FAIL", "evidence_ids", "改稿新增了原文未出现的证据编号、卷宗页码、公证书号或哈希值。", sorted(rev_ev - orig_ev))
        )

    # 6. Key numbers: dates, money, uppercase RMB, ratios (FAIL); durations (WARN)
    orig_dates = {
        normalize_date(x): x
        for x in RE_DATE_CN.findall(original) + RE_DATE_CN_WORDS.findall(original) + RE_DATE_ISO.findall(original)
    }
    rev_dates = {
        normalize_date(x): x
        for x in RE_DATE_CN.findall(revised) + RE_DATE_CN_WORDS.findall(revised) + RE_DATE_ISO.findall(revised)
    }
    if set(orig_dates) - set(rev_dates):
        issues.append(
            Issue("FAIL", "dates", "改稿丢失或改动了原文日期。", [orig_dates[k] for k in sorted(set(orig_dates) - set(rev_dates))])
        )
    if set(rev_dates) - set(orig_dates):
        issues.append(
            Issue("FAIL", "dates", "改稿新增了原文未出现的日期（请确认是否存在编造）。", [rev_dates[k] for k in sorted(set(rev_dates) - set(orig_dates))])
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

    orig_upper = {x for x in RE_MONEY_UPPER.findall(original) if any(d in x for d in "壹贰叁肆伍陆柒捌玖")}
    rev_upper = {x for x in RE_MONEY_UPPER.findall(revised) if any(d in x for d in "壹贰叁肆伍陆柒捌玖")}
    if orig_upper - rev_upper:
        issues.append(Issue("FAIL", "monetary_amounts", "改稿丢失或改动了原文人民币大写金额。", sorted(orig_upper - rev_upper)))
    if rev_upper - orig_upper:
        issues.append(Issue("FAIL", "monetary_amounts", "改稿新增了原文未出现的人民币大写金额。", sorted(rev_upper - orig_upper)))

    orig_ratios = set(RE_RATIO.findall(original))
    rev_ratios = set(RE_RATIO.findall(revised))
    if orig_ratios - rev_ratios:
        issues.append(Issue("FAIL", "ratios", "改稿丢失或改动了原文比例/利率表述。", sorted(orig_ratios - rev_ratios)))
    if rev_ratios - orig_ratios:
        issues.append(Issue("FAIL", "ratios", "改稿新增了原文未出现的比例/利率表述。", sorted(rev_ratios - orig_ratios)))

    # Durations (both Arabic & Chinese numerals, dates masked out)
    orig_dur = extract_durations(original)
    rev_dur = extract_durations(revised)
    missing_dur = [orig_dur[k] for k in sorted(set(orig_dur) - set(rev_dur))]
    added_dur = [rev_dur[k] for k in sorted(set(rev_dur) - set(orig_dur))]
    if missing_dur or added_dur:
        diff_items = [f"丢失:{x}" for x in missing_dur] + [f"新增:{x}" for x in added_dur]
        issues.append(
            Issue("WARN", "durations", "阿拉伯或中文数字期限表述发生变化，请核对是否影响法定/约定期限口径。", diff_items)
        )

    # 7. Direct quotes fidelity (FAIL)
    orig_quotes = extract_substantive_quotes(original)
    broken_quotes = [full for full, _ in orig_quotes if full not in revised]
    if broken_quotes:
        issues.append(
            Issue("FAIL", "direct_quotes", "原文引号内的直接引文在改稿中被改动或删去（直接引文应逐字逐标点保留）。", broken_quotes)
        )

    # 8. Lazy omission patterns newly introduced (FAIL)
    lazy_hits: list[str] = []
    for label, pat in LAZY_OMISSION_PATTERNS:
        orig_n = len(pat.findall(original))
        rev_matches = pat.findall(revised)
        if len(rev_matches) > orig_n:
            lazy_hits.append(f"{label}: {rev_matches[0]}")
    if lazy_hits:
        issues.append(
            Issue("FAIL", "lazy_omission", "改稿新出现了“同上/此处省略/详见原文”等偷懒省略写法，违反完整文书交付要求。", lazy_hits)
        )

    # 9. Legal modal verbs audit (WARN)
    modal_shifts: list[str] = []
    for mv in LEGAL_MODAL_VERBS:
        if mv in allowed:
            continue
        c0 = original.count(mv)
        c1 = revised.count(mv)
        if c0 != c1:
            modal_shifts.append(f"“{mv}”: 原{c0}次 -> 改{c1}次")
    if modal_shifts:
        issues.append(
            Issue(
                "WARN",
                "legal_modal_verbs",
                "法定模态词（应当/必须/不得/禁止/可以/有权）频次变化，请确认未软化法定义务或误改权利边界。",
                modal_shifts,
            )
        )

    # 10. Statutory term abbreviation / cross-domain misuse guard (WARN)
    abbrev_hits: list[str] = []
    for full_term, bad_variants in STATUTORY_TERM_ABBREV_GUARD.items():
        if full_term in allowed:
            continue
        if original.count(full_term) > revised.count(full_term):
            for bad in bad_variants:
                if bad in allowed:
                    continue
                if revised.count(bad) > original.count(bad):
                    abbrev_hits.append(f"“{full_term}”减少且新出现“{bad}”")
    if abbrev_hits:
        issues.append(
            Issue("WARN", "statutory_terms", "疑似将法定规范术语简写或替换为跨部门法非规范用语。", abbrev_hits)
        )

    # 11. Proof-standard / liability / negation limiters & exception clauses (WARN)
    proof_shifts: list[str] = []
    for term in PROOF_AND_LIABILITY_TERMS:
        if term in allowed:
            continue
        c0 = original.count(term)
        c1 = revised.count(term)
        if c0 != c1:
            proof_shifts.append(f"{term}: 原{c0}次 -> 改{c1}次")
    if proof_shifts:
        issues.append(
            Issue("WARN", "proof_and_liability", "证明程度、举证责任或责任形态关键词出现次数变化，请确认是否已列入第二部分核对表。", proof_shifts)
        )

    neg_shifts: list[str] = []
    for ch in NEGATION_LIMITERS:
        if ch in allowed:
            continue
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
            Issue("WARN", "negation_limiters", "否定词、限定词或例外条件频次有变化，请逐句复核未改变否定/但书含义。", neg_shifts)
        )

    # 12. Procedural phrases protection (WARN)
    dropped_proc: list[str] = []
    for phrase in PROCEDURAL_PHRASES:
        if phrase in allowed:
            continue
        c0 = original.count(phrase)
        c1 = revised.count(phrase)
        if c1 < c0:
            dropped_proc.append(f"“{phrase}”: 原{c0}次 -> 改{c1}次")
    if dropped_proc:
        issues.append(
            Issue("WARN", "procedural_phrases", "固定程序性表述或司法引述语减少；除非属无前文承接的孤立套语，否则应一字不动。", dropped_proc)
        )

    # 13. AI residue scan & cleanup rate + length ratio (WARN)
    orig_ai = scan_ai_fingerprints(original, allow_terms=allowed, extra_ai_words=extra_ai_words)
    rev_ai = scan_ai_fingerprints(revised, allow_terms=allowed, extra_ai_words=extra_ai_words)
    orig_ai_total = sum(h["count"] for h in orig_ai)
    rev_ai_total = sum(h["count"] for h in rev_ai)
    if orig_ai_total > 0:
        cleanup_rate = round(max(0.0, (orig_ai_total - rev_ai_total) / orig_ai_total), 3)
    else:
        cleanup_rate = 1.0 if rev_ai_total == 0 else 0.0

    if rev_ai:
        residue_items = [f"{h['label']} ({h['count']}处: {', '.join(h['samples'][:3])})" for h in rev_ai]
        issues.append(
            Issue("WARN", "ai_residue", "改稿中仍检出疑似 AI 词汇腔、逻辑背书、标点混排或加粗清单排版腔。", residue_items)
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
        "mode": "compare",
        "status": status,
        "summary": {
            "original_chars": orig_len,
            "revised_chars": rev_len,
            "length_ratio": ratio,
            "original_ai_hits": orig_ai_total,
            "revised_ai_hits": rev_ai_total,
            "ai_cleanup_rate": cleanup_rate,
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
            f"ratio={s['length_ratio']:.1%} | "
            f"AI hits: {s['original_ai_hits']} -> {s['revised_ai_hits']} (cleanup {s['ai_cleanup_rate']:.1%}) | "
            f"FAIL={s['fail_count']}, WARN={s['warn_count']}"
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


def _load_config(path: Path | None) -> dict:
    if path is None:
        return {}
    return json.loads(path.read_text(encoding="utf-8-sig"))


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description="Pre-edit audit & post-edit deterministic verification gate for Chinese legal De-AI (stdlib only)."
    )
    parser.add_argument("original", type=Path, help="Original draft (.txt, .md, or .docx).")
    parser.add_argument(
        "revised",
        type=Path,
        nargs="?",
        help="Revised draft (.txt, .md, or .docx). Omit when using --audit-only.",
    )
    parser.add_argument(
        "--audit-only",
        action="store_true",
        help="Run Step-0 pre-edit audit on a single draft (AI fingerprints + locked sensitive elements).",
    )
    parser.add_argument(
        "--strip-sections",
        action="store_true",
        help="Auto-extract Part 1 (修改后的完整文书) from revised input if it includes the 3-part template.",
    )
    parser.add_argument("--min-ratio", type=float, default=None, help="Minimum length ratio before shrinkage WARN.")
    parser.add_argument("--max-ratio", type=float, default=None, help="Maximum length ratio before expansion WARN.")
    parser.add_argument(
        "--allow-term",
        action="append",
        default=[],
        help="Whitelist a term from AI-residue / modal / abbreviation warnings (repeatable).",
    )
    parser.add_argument(
        "--extra-ai-word",
        action="append",
        default=[],
        help="Add a custom team-banned AI phrase to scan for (repeatable).",
    )
    parser.add_argument("--config", type=Path, help="Optional JSON config (allow_terms, extra_ai_words, ratios).")
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Return exit code 1 when status is WARN (FAIL always returns 2).",
    )
    parser.add_argument("--json", dest="json_out", type=Path, help="Optional path to write JSON report.")
    args = parser.parse_args(argv)

    cfg = _load_config(args.config)
    allow_terms = set(cfg.get("allow_terms", [])) | set(args.allow_term)
    extra_ai_words = list(cfg.get("extra_ai_words", [])) + list(args.extra_ai_word)
    min_ratio = args.min_ratio if args.min_ratio is not None else float(cfg.get("min_length_ratio", 0.55))
    max_ratio = args.max_ratio if args.max_ratio is not None else float(cfg.get("max_length_ratio", 1.45))

    orig_text = read_text_file(args.original)

    if args.audit_only:
        report = audit_draft(orig_text, allow_terms=allow_terms, extra_ai_words=extra_ai_words)
        if args.json_out:
            args.json_out.parent.mkdir(parents=True, exist_ok=True)
            args.json_out.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(format_audit_text(report))
        return 0

    if args.revised is None:
        parser.error("revised file path is required unless --audit-only is specified")

    rev_text = read_text_file(args.revised)
    if args.strip_sections:
        rev_text = extract_first_section(rev_text)

    report = verify_texts(
        orig_text,
        rev_text,
        min_length_ratio=min_ratio,
        max_length_ratio=max_ratio,
        allow_terms=allow_terms,
        extra_ai_words=extra_ai_words,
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
