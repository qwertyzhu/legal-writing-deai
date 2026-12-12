from __future__ import annotations

import importlib.util
import json
from pathlib import Path
import re
import sys
import zipfile

ROOT = Path(__file__).resolve().parents[1]
SKILL_DIR = ROOT / "skills" / "legal-writing-deai"
PACK_SCRIPT = ROOT / "scripts" / "pack_skill.py"
BUILD_WEB_SCRIPT = ROOT / "scripts" / "build_web_tool.py"
EXPORT_SCRIPT = SKILL_DIR / "scripts" / "export_prompts.py"

ORIGINAL_SEVEN_RULES = [
    "目标：使文书接近经验丰富的中国诉讼律师实际撰写的风格，而不是AI生成的法律分析报告。",
    "1. 删除空话、套话、宣传性表达、机械排比及无意义的总结。",
    '2. 优先采用"争议焦点—事实与证据—法律依据—具体结论"的论证方式。',
    "3. 保留全部案件事实、证据编号、法条、案例、引文、诉讼请求及实质法律观点。",
    "4. 不得改变否定、限制条件、证明程度、举证责任或法律责任的表述。",
    "5. 不得编造事实、补充未经核实的法律依据。",
    "6. 不以口语化为目标，保持正式、简练、专业、克制。",
    "7. 默认只修改表达；涉及实质修改的地方，单独列明原因，供我确认。",
    "先输出修改后的完整文书，再列出可能影响法律含义的修改。",
]

FORBIDDEN_PRIVATE_PATTERNS = [
    re.compile(r"C:\\Users\\zhusi", re.I),
    re.compile(r"/Users/zsh", re.I),
    re.compile(r"~/.claude/legal-ops"),
    re.compile(r"~/.dsh/scripts"),
    re.compile(r"浙江天冉"),
    re.compile(r"\b1[3-9]\d{9}\b"),
    re.compile(r"\b\d{17}[\dXx]\b"),
]


def _load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def test_skill_preserves_original_seven_rules_verbatim():
    text = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
    for line in ORIGINAL_SEVEN_RULES:
        assert line in text, f"Missing verbatim core rule: {line}"


def test_skill_frontmatter_is_skillhub_and_agentskills_compatible():
    """Verify SkillHub CLI's no-PyYAML single-line frontmatter contract."""
    pack = _load_module("pack_skill_fm", PACK_SCRIPT)
    fm = pack.parse_skill_frontmatter((SKILL_DIR / "SKILL.md").read_text(encoding="utf-8"))
    assert fm["name"] == "legal-writing-deai"
    assert fm["slug"] == "legal-writing-deai"
    assert re.match(r"^[a-z0-9](?:[a-z0-9-]*[a-z0-9])?$", fm["slug"])
    assert re.match(r"^\d+\.\d+\.\d+(?:[-+][0-9A-Za-z.-]+)?$", fm["version"])
    assert fm["version"] == pack.project_version(ROOT)
    assert fm.get("displayName"), "SkillHub requires displayName"
    assert fm.get("summary"), "SkillHub summary should be populated"
    assert fm.get("description") and fm["description"] not in (">-", "|", ">", "|-")
    assert len(fm["description"]) >= 40
    assert fm.get("tags", "").startswith("[") and fm.get("tags", "").endswith("]")
    assert fm.get("license") == "Apache-2.0"


def test_skill_markdown_relative_links_exist():
    text = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
    for target in re.findall(r"\]\((references/[^)]+|scripts/[^)]+|assets/[^)]+)\)", text):
        assert (SKILL_DIR / target).is_file(), f"Broken skill link: {target}"


def test_genres_json_has_twelve_complete_genres():
    data = json.loads((SKILL_DIR / "references" / "genres.json").read_text(encoding="utf-8"))
    genres = data["genres"]
    assert len(genres) == 12
    codes = [g["code"] for g in genres]
    assert codes == [f"{i:02d}" for i in range(1, 13)]
    for g in genres:
        assert g["group"] and g["label"] and g["preset_instruction"]
        assert g["structure_mode"] in ("four_stage", "preserve_genre")


def test_export_prompts_single_source_and_standalone_sync():
    exp = _load_module("export_prompts", EXPORT_SCRIPT)
    genres = exp.load_genres()
    payload = exp.build_toolbox_payload(genres)
    assert payload["id"] == "de-ai-polish"
    assert payload["code"] == "AI-02"
    assert len(payload["presetOptions"]) == 12
    assert "法定模态词" in payload["systemPrompt"]
    assert "加粗小标题" in payload["systemPrompt"]

    ts_code = exp.render_toolbox_ts(payload)
    assert "id: 'de-ai-polish'" in ts_code
    assert "presetOptions: [" in ts_code
    assert "systemPrompt: `" in ts_code

    rendered_web = exp.render_web_prompt(genres)
    committed_web = (ROOT / "prompts" / "standalone-web-prompt.md").read_text(encoding="utf-8")
    assert rendered_web == committed_web, "prompts/standalone-web-prompt.md is out of sync with export_prompts.py"


def test_standalone_html_in_sync_and_zero_external_cdn():
    builder = _load_module("build_web_tool", BUILD_WEB_SCRIPT)
    expected = builder.render_standalone_html()
    docs_html = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    asset_html = (SKILL_DIR / "assets" / "legal-writing-deai.html").read_text(encoding="utf-8")
    assert docs_html == expected, "docs/index.html is out of sync with build_web_tool.py"
    assert asset_html == expected, "assets/legal-writing-deai.html is out of sync with build_web_tool.py"
    # Guard zero external CDN runtime dependencies
    assert not re.search(r"<script[^>]+src=", expected, re.I)
    assert not re.search(r'<link[^>]+rel=["\']stylesheet["\'][^>]+href=["\']https?://', expected, re.I)
    assert "window.__DEAI_BUNDLE__" in expected
    assert "buildLegalDocxBlob" in expected


def test_public_repo_privacy_guard():
    scan_exts = {".md", ".py", ".json", ".yaml", ".yml", ".toml", ".txt", ".html"}
    skip_dirs = {".git", "__pycache__", "demo-output", "dist", ".pytest_cache"}
    for path in ROOT.rglob("*"):
        if not path.is_file() or path.suffix.lower() not in scan_exts:
            continue
        if any(part in skip_dirs for part in path.parts):
            continue
        if path.resolve() == Path(__file__).resolve():
            continue
        content = path.read_text(encoding="utf-8")
        for pat in FORBIDDEN_PRIVATE_PATTERNS:
            assert not pat.search(content), f"Privacy/private-path leak ({pat.pattern}) in {path}"


def test_pack_skill_reproducible_and_skillhub_zip(tmp_path: Path):
    mod = _load_module("pack_skill", PACK_SCRIPT)
    out1 = tmp_path / "run1"
    out2 = tmp_path / "run2"
    a1 = mod.pack_skills(ROOT, out1)
    a2 = mod.pack_skills(ROOT, out2)
    assert len(a1) == 3  # .skill, -skillhub.zip, .html
    for p1, p2 in zip(a1, a2):
        assert p1.name == p2.name
        assert p1.read_bytes() == p2.read_bytes()

    skill_zip = out1 / "legal-writing-deai.skill"
    skillhub_zip = out1 / "legal-writing-deai-skillhub.zip"
    assert skillhub_zip.stat().st_size < 10 * 1024 * 1024

    with zipfile.ZipFile(skill_zip, "r") as zf:
        names = set(zf.namelist())
    assert "legal-writing-deai/SKILL.md" in names
    assert "legal-writing-deai/assets/legal-writing-deai.html" in names
    assert "legal-writing-deai/references/genres.json" in names
    assert "legal-writing-deai/scripts/export_prompts.py" in names
    assert all("/evals/" not in n for n in names)

    with zipfile.ZipFile(skillhub_zip, "r") as zf:
        sh_names = set(zf.namelist())
    assert "SKILL.md" in sh_names
    assert "assets/legal-writing-deai.html" in sh_names
    assert "scripts/verify_deai.py" in sh_names
