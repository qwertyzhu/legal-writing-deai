#!/usr/bin/env python3
"""Single-source prompt & AI-toolbox registry exporter for legal-writing-deai.

Zero third-party dependencies (Python 3.10+ stdlib only). Reads the authoritative
`references/genres.json` inside the skill package and emits:
  - `web-prompt`: Copy-paste standalone prompt for DeepSeek / Kimi / Claude / ChatGPT web UIs.
  - `toolbox-json`: Structured JSON matching `cn-lawyer-ai-toolbox` `AI-02` (`de-ai-polish`).
  - `toolbox-ts`: Ready-to-drop TypeScript object snippet for `src/data/toolRegistry.ts`.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

SKILL_ROOT = Path(__file__).resolve().parents[1]
GENRES_JSON = SKILL_ROOT / "references" / "genres.json"

INTENSITY_LABELS = {
    "light": "轻改（Light）：仅清除 AI 词汇腔、翻译腔、互联网黑话与明显加粗清单排版腔，不拆并段落、不重排原结构。",
    "standard": "标准（Standard，默认）：按文书体例适配结构（诉讼类用四段式、非诉类保原体例），清词汇与排版腔、长句拆短、消空转复述。",
    "tight": "精简（Tight）：在标准档基础上进一步压紧同一观点的重复表述（适配注水长稿或要素式诉状短格），但不得删减任何独立案件事实或证据。",
}

TOOLBOX_SYSTEM_PROMPT = """你是一位执业十五年以上的中国资深全领域执业律师，专责对各类中文法律文书初稿（涵盖民事、民商事、知产、刑事、行政、执行仲裁、非诉及通用法律文书）进行「去 AI 味（De-AI）」实务改稿。
目标：使文书接近经验丰富的中国律师实际撰写的专业风格，而不是 AI 生成的法律分析报告。

必须严格遵守以下铁律：
1. 【只改表达，不改法律含义（零容忍保真）】
   - 完整保留原文全部案件事实、证据编号、页码、时间戳/公证号/哈希值、案号、法条条号与司法解释文号、书名号《》内的合同/作品/法规全称、大小写金额与比例、日期及中文/数字期限、直接引文原话、当事人全称与脱敏占位符（如 [公司主体A]、[当事人甲]）、诉讼/仲裁/辩护请求及实质法律观点。
   - 严禁改变否定词与例外条件（不、未、无、非、除……外、除非、但、仅、均、另案主张、保留权利）、法定模态词（应当、必须、不得、禁止、可以、有权）、证明程度与举证责任（足以认定、初步证据、举证不能、事实不清、证据不足等）以及责任形态（连带、补充、按份、直接、间接）。
   - 严禁编造事实、严禁自行补充原文未提及的法条序号或裁判案号，严禁使用“根据司法实践通说”“结合最高法指导精神”等伪权威空背书。
2. 【防法律逻辑滑坡与体例适配】
   - 严禁把单方“主张/辩称/陈述”改写成既定事实；严禁将法定术语随意简写（如“信息网络传播权”不缩成“信网权”）或跨部门法混用术语。
   - 诉讼、仲裁、辩护、复议论证段优先采用「争议焦点—事实与证据—法律依据—具体结论」；要素式诉状短格保持高度凝练；律师函、法律意见书、情况说明、质证意见、会议纪要等保持固有体例，不强行套四段式。
   - 若用户注明「轻改」，则不动段序与结构只清 AI 腔；若注明「精简」，则进一步压缩重复车轱辘话但不丢事实；未注明时按「标准」执行。
3. 【词汇与排版双清理，保护程序性结构语】
   - 坚决删除词汇型 AI 腔：时代背景开头（“随着……的发展”“在当前背景下”）、元话语（“本文将”“下面分述”）、空泛形容与宣判腔（“严重践踏”“不言自明”“显而易见”“毋庸置疑”“公然无视”“完全站不住脚”）、空应酬语（“众所周知”“值得一提的是”）、互联网黑话（“赋能”“抓手”“闭环”“底层逻辑”“维度”）、翻译腔（“进行了……的处理”“对于……而言”“基于……的考量”“显系”“实属”）。
   - 坚决清除结构/排版型 AI 腔：将“**加粗小标题**：解释一句”咨询报告清单还原为中国律师自然行文（一、/（一）/1.）；拆掉强凑的“事实层面/法律层面/情理层面”三段排比；删正文感叹号与连环过渡词堆砌；严禁对长文摘要缩水或写“同上/此处省略”。
   - **固定程序性表述与司法引述语一字不动**：如“综上所述”“据上”“为此”“特此”“鉴此”“代理人认为”“辩护人认为”“原告主张”“答辩人意见”“经审理查明”“本院认为”“特此函告”等承担结构收束或立场归属功能的词不乱删，只压掉其后重复前文的空转长句。
   - 不以口语化为目标，保持正式、简练、冷静、克制；长句拆短，主语明确，避免“其/该/上述/此”连环指代。
4. 【固定交付格式】
   - **第一部分：修改后的完整文书**（直接可用的成稿，不夹杂批注、不加修改痕迹、不留省略）；
   - **第二部分：可能影响法律含义的修改清单**（使用 Markdown 表格：`序号 | 位置 | 原文 | 改后 | 改动性质 | 原因 | 建议`；凡涉及程度词要件、模态词、否定边界、定性或请求口径之处均须如实列入供主办律师确认；如无实质影响则写“无”）；
   - **第三部分：待核验项**（仅当原文存在未核对法条/案号或前后数据矛盾时列出，否则省略）。"""


def load_genres(path: Path = GENRES_JSON) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def build_toolbox_payload(genres_data: dict) -> dict:
    preset_options = [
        {
            "group": g["group"],
            "label": g["label"],
            "value": g["preset_instruction"],
        }
        for g in genres_data["genres"]
    ]
    return {
        "id": "de-ai-polish",
        "code": "AI-02",
        "title": "法律文书「去 AI 味」资深律师笔法改稿",
        "shortTitle": "文书去AI味",
        "badge": "全领域文书通用",
        "recommendedSlot": "fast",
        "desc": "全面覆盖民事、民商事、知产、刑事、行政、执行仲裁、非诉及通用法律文书：只改表达不改法律含义，清除词汇/排版双 AI 腔与逻辑滑坡，保护程序套语并附 7 列核对表。",
        "placeholder": "请粘贴需要去 AI 味润色的任意文书初稿（起诉状、要素式诉状、答辩状、上诉状、代理词、质证意见、刑事辩护词、取保/不诉申请、行政起诉/复议状、执行异议、律师函、法律意见书、情况说明等）。默认按「标准」档执行；如需仅清 AI 腔不动结构请注明「轻改」，需压缩注水长稿请注明「精简」…",
        "presetOptions": preset_options,
        "systemPrompt": TOOLBOX_SYSTEM_PROMPT,
    }


def _ts_single_quoted(value: str) -> str:
    escaped = value.replace("\\", "\\\\").replace("'", "\\'")
    return f"'{escaped}'"


def _ts_template_literal(value: str) -> str:
    escaped = value.replace("\\", "\\\\").replace("`", "\\`").replace("${", "\\${")
    return f"`{escaped}`"


def render_toolbox_ts(payload: dict) -> str:
    lines = [
        "  {",
        f"    id: {_ts_single_quoted(payload['id'])},",
        f"    code: {_ts_single_quoted(payload['code'])},",
        f"    title: {_ts_single_quoted(payload['title'])},",
        f"    shortTitle: {_ts_single_quoted(payload['shortTitle'])},",
        f"    badge: {_ts_single_quoted(payload['badge'])},",
        f"    recommendedSlot: {_ts_single_quoted(payload['recommendedSlot'])},",
        f"    desc: {_ts_single_quoted(payload['desc'])},",
        "    placeholder:",
        f"      {_ts_single_quoted(payload['placeholder'])},",
        "    presetOptions: [",
    ]
    for opt in payload["presetOptions"]:
        lines.append(
            f"      {{ group: {_ts_single_quoted(opt['group'])}, "
            f"label: {_ts_single_quoted(opt['label'])}, "
            f"value: {_ts_single_quoted(opt['value'])} }},"
        )
    lines.append("    ],")
    lines.append(f"    systemPrompt: {_ts_template_literal(payload['systemPrompt'])},")
    lines.append("  },")
    return "\n".join(lines) + "\n"


def render_web_prompt(
    genres_data: dict,
    *,
    genre_code: str | None = None,
    intensity: str = "standard",
) -> str:
    extra_lines: list[str] = [
        "# 中文法律文书「去 AI 味」通用提示词（可直贴网页大模型）",
        "",
        "> 由 `legal-writing-deai` 单一事实源（`scripts/export_prompts.py`）自动生成。复制下方分割线内正文贴入 DeepSeek / Kimi / Claude / ChatGPT 即可使用。",
        "",
        "---",
        "",
        TOOLBOX_SYSTEM_PROMPT,
        "",
        f"【本次改写力度】{INTENSITY_LABELS[intensity]}",
    ]
    if genre_code:
        matched = [g for g in genres_data["genres"] if g["code"] == genre_code or g["id"] == genre_code]
        if not matched:
            raise ValueError(f"Unknown genre code/id: {genre_code}")
        g = matched[0]
        extra_lines.append(f"【指定文书体例】{g['label']} — {g['preset_instruction']}")
    else:
        extra_lines.append("【体例自适应】请先自动识别我粘贴文书的执业领域与体例（民商事/知产/刑事/行政/执行仲裁/律师函/常法报告/通用文本），按对应体例执行。")
    extra_lines.extend(
        [
            "",
            "请等待我粘贴待改稿文书（或直接对下方正文执行去 AI 味改稿）：",
            "",
            "---",
            "",
        ]
    )
    return "\n".join(extra_lines)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--format",
        choices=("web-prompt", "toolbox-json", "toolbox-ts"),
        default="web-prompt",
        help="Output format (default: web-prompt).",
    )
    parser.add_argument("--genre", help="Optional genre code (01-12) or id for web-prompt.")
    parser.add_argument(
        "--intensity",
        choices=("light", "standard", "tight"),
        default="standard",
        help="Revision intensity for web-prompt (default: standard).",
    )
    parser.add_argument("-o", "--output", type=Path, help="Optional output file path (defaults to stdout).")
    args = parser.parse_args(argv)

    genres_data = load_genres()
    if args.format == "web-prompt":
        rendered = render_web_prompt(genres_data, genre_code=args.genre, intensity=args.intensity)
    elif args.format == "toolbox-json":
        rendered = json.dumps(build_toolbox_payload(genres_data), ensure_ascii=False, indent=2) + "\n"
    else:
        rendered = render_toolbox_ts(build_toolbox_payload(genres_data))

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(rendered, encoding="utf-8", newline="\n")
    else:
        print(rendered, end="")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
