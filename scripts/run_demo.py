#!/usr/bin/env python3
"""Run a reproducible end-to-end fictional demo for legal-writing-deai v0.2.0.

Steps:
  1. Ensure `examples/civil-brief-ai-draft.docx` exists with realistic PRC court typography.
  2. Run `verify_deai.py --audit-only` (Step-0 pre-edit AI scan + locked element extraction).
  3. Run `verify_deai.py` on Markdown original vs. revised (Part 1) and record AI cleanup rate.
  4. Run `docx_track_changes.py` with `--notes-json` to emit:
       - `demo-output/civil-brief-redline.docx` (native Track Changes + native Word Comments)
       - `demo-output/civil-brief-clean.docx` (clean print-ready revised DOCX)
       - `demo-output/redline_verify.json` (bidirectional accept/reject + comments OOXML check)
  5. Run `verify_deai.py` directly on `.docx` vs. `.docx` (pure stdlib DOCX reader).
  6. Build & redline a fictional merged-cell standardized pleading table (要素式起诉状表格)
     to verify safe table-cell Track Changes without disturbing `gridSpan`/`vMerge`.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
SKILL_SCRIPTS = ROOT / "skills" / "legal-writing-deai" / "scripts"
EXAMPLES = ROOT / "examples"
DEMO_OUT = ROOT / "demo-output"


def build_fictional_docx(md_path: Path, docx_path: Path) -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(3.0)

    normal = doc.styles["Normal"]
    normal.font.name = "FangSong"
    normal.font.size = Pt(12)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), "仿宋")

    lines = [ln.strip() for ln in md_path.read_text(encoding="utf-8").splitlines() if ln.strip()]
    for idx, line in enumerate(lines):
        p = doc.add_paragraph()
        run = p.add_run(line)
        run.font.name = "FangSong"
        run._element.get_or_add_rPr()
        if idx == 0:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run.bold = True
            run.font.size = Pt(16)
        elif line.startswith("案号："):
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run.font.size = Pt(11)
        elif line.startswith(("一、", "二、", "三、")):
            run.bold = True
            run.font.size = Pt(12)
        elif line in ("此致", "虚构测试区人民法院", "代理人：郝测一") or line.endswith("日"):
            if line in ("虚构测试区人民法院", "代理人：郝测一") or line.endswith("日"):
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run.font.size = Pt(12)
        else:
            p.paragraph_format.first_line_indent = Pt(24)
            run.font.size = Pt(12)

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(docx_path)


def build_fictional_elements_table_docx(docx_path: Path) -> None:
    """Create a small fictional merged-cell table mimicking an SPC standardized pleading form."""
    from docx import Document

    doc = Document()
    doc.add_paragraph("民事起诉状（虚构要素式表格样例）")
    tbl = doc.add_table(rows=3, cols=3)
    # Merge row 0 across cols 0..2 as section header
    header_cell = tbl.cell(0, 0).merge(tbl.cell(0, 2))
    header_cell.text = "事实与理由（要素表）"
    tbl.cell(1, 0).text = "合同签订情况"
    val_cell_1 = tbl.cell(1, 1).merge(tbl.cell(1, 2))
    val_cell_1.text = (
        "近年来，双方基于良好合作基础，于2026年1月10日签订《年度采购框架协议》，"
        "不仅明确了货款总额人民币150,000元，而且作出了详尽的结算安排。"
    )
    tbl.cell(2, 0).text = "违约事实"
    val_cell_2 = tbl.cell(2, 1).merge(tbl.cell(2, 2))
    val_cell_2.text = (
        "原告依约完成供货，充分彰显了履约诚意；反观被告，恶意拖欠尾款人民币150,000元长达90日，显系公然违约！"
    )
    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(docx_path)


def run_step(cmd: list[str]) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    if proc.returncode != 0:
        raise RuntimeError(
            f"Command failed (exit={proc.returncode}): {' '.join(cmd)}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--clean", action="store_true", help="Clean demo-output/ before running.")
    parser.add_argument(
        "--rebuild-example",
        action="store_true",
        help="Regenerate examples/civil-brief-ai-draft.docx from markdown.",
    )
    args = parser.parse_args()

    if args.clean and DEMO_OUT.exists():
        shutil.rmtree(DEMO_OUT)
    DEMO_OUT.mkdir(parents=True, exist_ok=True)

    draft_md = EXAMPLES / "civil-brief-ai-draft.md"
    revised_md = EXAMPLES / "civil-brief-revised.md"
    draft_docx = EXAMPLES / "civil-brief-ai-draft.docx"
    notes_json = EXAMPLES / "civil-brief-notes.json"

    if args.rebuild_example or not draft_docx.exists():
        build_fictional_docx(draft_md, draft_docx)

    # 1. Pre-edit Step-0 audit
    pre_audit_json = DEMO_OUT / "pre_audit.json"
    run_step(
        [
            sys.executable,
            str(SKILL_SCRIPTS / "verify_deai.py"),
            "--audit-only",
            str(draft_docx),
            "--json",
            str(pre_audit_json),
        ]
    )

    # 2. Post-edit Markdown audit
    verify_json = DEMO_OUT / "verify_deai.json"
    run_step(
        [
            sys.executable,
            str(SKILL_SCRIPTS / "verify_deai.py"),
            str(draft_md),
            str(revised_md),
            "--strip-sections",
            "--json",
            str(verify_json),
        ]
    )

    # 3. DOCX Track Changes + native Word Comments + Clean output
    redline_docx = DEMO_OUT / "civil-brief-redline.docx"
    clean_docx = DEMO_OUT / "civil-brief-clean.docx"
    redline_verify_json = DEMO_OUT / "redline_verify.json"
    run_step(
        [
            sys.executable,
            str(SKILL_SCRIPTS / "docx_track_changes.py"),
            str(draft_docx),
            str(revised_md),
            "--strip-sections",
            "--notes-json",
            str(notes_json),
            "--output",
            str(redline_docx),
            "--clean-output",
            str(clean_docx),
            "--author",
            "Legal-DeAI",
            "--date",
            "2026-06-18T00:00:00Z",
            "--verify-json",
            str(redline_verify_json),
        ]
    )

    # 4. Pure stdlib DOCX -> DOCX audit
    docx_verify_json = DEMO_OUT / "verify_deai_docx.json"
    run_step(
        [
            sys.executable,
            str(SKILL_SCRIPTS / "verify_deai.py"),
            str(draft_docx),
            str(clean_docx),
            "--json",
            str(docx_verify_json),
        ]
    )

    # 5. Merged-cell elements pleading table DOCX redline
    tbl_src = DEMO_OUT / "elements-table-draft.docx"
    tbl_redline = DEMO_OUT / "elements-table-redline.docx"
    tbl_clean = DEMO_OUT / "elements-table-clean.docx"
    tbl_edits = DEMO_OUT / "elements-table-edits.json"
    tbl_verify = DEMO_OUT / "elements-table-verify.json"
    build_fictional_elements_table_docx(tbl_src)
    tbl_edits.write_text(
        json.dumps(
            [
                {
                    "paragraph_index": 3,
                    "revised_text": "2026年1月10日，双方签订《年度采购框架协议》，约定货款总额人民币150,000元及结算方式。",
                },
                {
                    "paragraph_index": 5,
                    "revised_text": "原告已按约供货，被告逾期90日未付尾款人民币150,000元，构成违约。",
                    "note": {
                        "change_type": "删除情绪修饰",
                        "reason": "删去“恶意拖欠”“公然违约”等情绪化宣判词及感叹号，保留90日逾期与150,000元金额事实。",
                        "suggestion": "采用改稿。",
                    },
                },
            ],
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    run_step(
        [
            sys.executable,
            str(SKILL_SCRIPTS / "docx_track_changes.py"),
            str(tbl_src),
            "--edits-json",
            str(tbl_edits),
            "--output",
            str(tbl_redline),
            "--clean-output",
            str(tbl_clean),
            "--date",
            "2026-06-18T00:00:00Z",
            "--verify-json",
            str(tbl_verify),
        ]
    )

    v0 = json.loads(pre_audit_json.read_text(encoding="utf-8"))
    v1 = json.loads(verify_json.read_text(encoding="utf-8"))
    v2 = json.loads(redline_verify_json.read_text(encoding="utf-8"))
    v3 = json.loads(docx_verify_json.read_text(encoding="utf-8"))
    v4 = json.loads(tbl_verify.read_text(encoding="utf-8"))

    print("Demo v0.2.0 completed successfully:")
    print(f"  - Pre-edit audit: ai_hits={v0['summary']['ai_total_hits']} across {v0['summary']['ai_hit_categories']} categories")
    print(
        f"  - Markdown De-AI audit: status={v1['status']}, fails={v1['summary']['fail_count']}, "
        f"warns={v1['summary']['warn_count']}, ai_cleanup={v1['summary']['ai_cleanup_rate']:.1%}"
    )
    print(
        f"  - DOCX redline + comments: status={v2['verification']['status']}, "
        f"modified={v2['modified_paragraphs']}, ins={v2['verification']['ins_elements']}, "
        f"del={v2['verification']['del_elements']}, comments={v2['comments_added']}"
    )
    print(f"  - DOCX->DOCX De-AI audit: status={v3['status']}, fails={v3['summary']['fail_count']}")
    print(
        f"  - Merged-cell table redline: status={v4['verification']['status']}, "
        f"modified={v4['modified_paragraphs']}, comments={v4['comments_added']}"
    )
    print(f"  - Outputs in: {DEMO_OUT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
