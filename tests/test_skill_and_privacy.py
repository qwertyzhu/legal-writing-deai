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


def test_skill_markdown_relative_links_exist():
    text = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
    for target in re.findall(r"\]\((references/[^)]+|scripts/[^)]+)\)", text):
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


def test_public_repo_privacy_guard():
    scan_exts = {".md", ".py", ".json", ".yaml", ".yml", ".toml", ".txt"}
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


def test_pack_skill_reproducible(tmp_path: Path):
    mod = _load_module("pack_skill", PACK_SCRIPT)
    out1 = tmp_path / "run1"
    out2 = tmp_path / "run2"
    a1 = mod.pack_skills(ROOT, out1)
    a2 = mod.pack_skills(ROOT, out2)
    assert len(a1) == 1
    assert a1[0].read_bytes() == a2[0].read_bytes()

    with zipfile.ZipFile(a1[0], "r") as zf:
        names = set(zf.namelist())
    assert "legal-writing-deai/SKILL.md" in names
    assert "legal-writing-deai/references/genres.json" in names
    assert "legal-writing-deai/references/genres.md" in names
    assert "legal-writing-deai/references/patterns.md" in names
    assert "legal-writing-deai/references/examples.md" in names
    assert "legal-writing-deai/scripts/verify_deai.py" in names
    assert "legal-writing-deai/scripts/docx_track_changes.py" in names
    assert "legal-writing-deai/scripts/export_prompts.py" in names
    assert all("/evals/" not in n for n in names)
