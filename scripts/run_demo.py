#!/usr/bin/env python3
"""Run a reproducible end-to-end fictional demo for legal-writing-deai.

Steps:
  1. Ensure `examples/civil-brief-ai-draft.docx` exists (generated from `civil-brief-ai-draft.md`
     with realistic PRC court-brief typography).
  2. Run `verify_deai.py` against the fictional draft and revised markdown (extracting Part 1).
  3. Run `docx_track_changes.py` to generate native Microsoft Word Track Changes
     (`demo-output/civil-brief-redline.docx`) and clean revised copy
     (`demo-output/civil-brief-clean.docx`), verifying bidirectional accept/reject integrity.
  4. Run `verify_deai.py` directly on `.docx` vs `.docx` (pure stdlib DOCX reader path).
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
        from docx.oxml import OxmlElement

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

    if args.rebuild_example or not draft_docx.exists():
        build_fictional_docx(draft_md, draft_docx)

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

    v1 = json.loads(verify_json.read_text(encoding="utf-8"))
    v2 = json.loads(redline_verify_json.read_text(encoding="utf-8"))
    v3 = json.loads(docx_verify_json.read_text(encoding="utf-8"))

    print("Demo completed successfully:")
    print(f"  - Markdown De-AI audit: status={v1['status']}, fails={v1['summary']['fail_count']}, warns={v1['summary']['warn_count']}")
    print(
        f"  - DOCX redline: status={v2['verification']['status']}, "
        f"modified={v2['modified_paragraphs']}, deleted={v2['deleted_paragraphs']}, "
        f"inserted={v2['inserted_paragraphs']}, ins={v2['verification']['ins_elements']}, del={v2['verification']['del_elements']}"
    )
    print(f"  - DOCX->DOCX De-AI audit: status={v3['status']}, fails={v3['summary']['fail_count']}, warns={v3['summary']['warn_count']}")
    print(f"  - Outputs in: {DEMO_OUT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
