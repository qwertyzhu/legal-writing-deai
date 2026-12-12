#!/usr/bin/env python3
"""Build the zero-CDN standalone single-file HTML tool from the single source of truth.

Reads:
  - `web/template.html`
  - `skills/legal-writing-deai/references/genres.json`
  - `skills/legal-writing-deai/scripts/export_prompts.py` (TOOLBOX_SYSTEM_PROMPT, INTENSITY_LABELS)
  - `examples/civil-brief-ai-draft.md` & `examples/civil-brief-revised.md`
  - `pyproject.toml` version

Writes identical standalone HTML copies to:
  - `docs/index.html` (GitHub Pages online experience)
  - `skills/legal-writing-deai/assets/legal-writing-deai.html` (bundled inside `.skill` & SkillHub ZIP)
"""

from __future__ import annotations

import argparse
import importlib.util
import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "web" / "template.html"
GENRES_JSON = ROOT / "skills" / "legal-writing-deai" / "references" / "genres.json"
EXPORT_SCRIPT = ROOT / "skills" / "legal-writing-deai" / "scripts" / "export_prompts.py"
DOCS_HTML = ROOT / "docs" / "index.html"
ASSET_HTML = ROOT / "skills" / "legal-writing-deai" / "assets" / "legal-writing-deai.html"


def _project_version() -> str:
    in_project = False
    for line in (ROOT / "pyproject.toml").read_text(encoding="utf-8").splitlines():
        s = line.strip()
        if s.startswith("[") and s.endswith("]"):
            in_project = s == "[project]"
            continue
        if in_project and s.startswith("version") and "=" in s:
            return s.split("=", 1)[1].strip().strip('"').strip("'")
    raise RuntimeError("Missing version in pyproject.toml")


def _load_export_module():
    spec = importlib.util.spec_from_file_location("export_prompts_build", EXPORT_SCRIPT)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    sys.modules["export_prompts_build"] = mod
    spec.loader.exec_module(mod)
    return mod


def render_standalone_html() -> str:
    version = _project_version()
    exp = _load_export_module()
    genres_data = json.loads(GENRES_JSON.read_text(encoding="utf-8"))
    demo_draft = (ROOT / "examples" / "civil-brief-ai-draft.md").read_text(encoding="utf-8").replace("\r\n", "\n").replace("\r", "\n").strip()
    demo_revised = (ROOT / "examples" / "civil-brief-revised.md").read_text(encoding="utf-8").replace("\r\n", "\n").replace("\r", "\n").strip()

    bundle = {
        "version": version,
        "genres": genres_data["genres"],
        "intensities": exp.INTENSITY_LABELS,
        "systemPrompt": exp.TOOLBOX_SYSTEM_PROMPT,
        "demoDraft": demo_draft,
        "demoRevised": demo_revised,
    }
    # Escape closing script tag defensively before embedding into inline <script>
    json_blob = json.dumps(bundle, ensure_ascii=False).replace("</script>", "<\\/script>")
    inject_js = f"window.__DEAI_BUNDLE__ = {json_blob};"

    tpl = TEMPLATE.read_text(encoding="utf-8").replace("\r\n", "\n").replace("\r", "\n")
    if "/*__INJECT_DATA__*/" not in tpl:
        raise RuntimeError("web/template.html is missing /*__INJECT_DATA__*/ placeholder")
    return tpl.replace("__VERSION__", version).replace("/*__INJECT_DATA__*/", inject_js)


def build_web_tool(outputs: list[Path] | None = None) -> list[Path]:
    html = render_standalone_html()
    targets = outputs or [DOCS_HTML, ASSET_HTML]
    for path in targets:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(html, encoding="utf-8", newline="\n")
    return targets


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="Fail if committed HTML files are out of date.")
    args = parser.parse_args()
    expected = render_standalone_html()
    if args.check:
        for path in (DOCS_HTML, ASSET_HTML):
            if not path.is_file() or path.read_text(encoding="utf-8", newline="") != expected:
                print(f"OUT OF SYNC (or non-LF line endings): {path}", file=sys.stderr)
                return 1
        print("Standalone HTML outputs are in sync.")
        return 0
    written = build_web_tool()
    for p in written:
        print(f"Built {p} ({p.stat().st_size} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
