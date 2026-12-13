from __future__ import annotations

import importlib.util
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import zipfile

import pytest

ROOT = Path(__file__).resolve().parents[1]
SKILL_DIR = ROOT / "skills" / "legal-writing-deai"
PACK_SCRIPT = ROOT / "scripts" / "pack_skill.py"
BUILD_WEB_SCRIPT = ROOT / "scripts" / "build_web_tool.py"
EXPORT_SCRIPT = SKILL_DIR / "scripts" / "export_prompts.py"


def test_release_rechecks_asset_inventory_after_publication(tmp_path):
    bash = shutil.which("bash")
    if not bash:
        pytest.skip("Bash is needed to exercise the release workflow")
    workflow = (ROOT / ".github/workflows/verify-release.yml").read_text(encoding="utf-8")
    assert "types: [published, edited]" in workflow
    assert re.search(r"^  schedule:", workflow, re.M)
    inventory = workflow.split("          expected=", 1)[1].split("          mkdir -p published", 1)[0]
    script = (
        'gh() { printf "%s\\n" "$@">/dev/null; printf "%s\\n" "$FIXTURE_ASSETS"; }\n'
        "          expected=" + inventory
    )
    names = ["legal-writing-deai.html", "legal-writing-deai.skill", "legal-writing-deai-skillhub.zip", "SHA256SUMS.txt"]
    for listed, expected in ((names, 0), (names + ["extra.zip"], 1), (names[:-1], 1)):
        result = subprocess.run(
            [bash, "-c", script], cwd=tmp_path,
            env={"FIXTURE_ASSETS": "\n".join(listed), "TAG": "v0.3.4", "GITHUB_REPOSITORY": "test/repo"},
            capture_output=True, text=True, check=False,
        )
        assert result.returncode == expected, result.stderr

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

# Generic privacy & local-path patterns (no hardcoded personal names or usernames)
FORBIDDEN_PRIVATE_PATTERNS = [
    re.compile(r"[A-Za-z]:\\Users\\[^\\\s\"'<>]+", re.I),
    re.compile(r"/Users/[^/\s\"'<>]+"),
    re.compile(r"/home/[^/\s\"'<>]+"),
    re.compile(r"~/\.(?:claude|dsh)/"),
    re.compile(r"(?<![0-9])1[3-9]\d{9}(?![0-9])"),
    re.compile(r"(?<![0-9])[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?![0-9A-Za-z])"),
]

ALLOWED_AGENT_SKILL_TOP_KEYS = {
    "name",
    "description",
    "license",
    "allowed-tools",
    "metadata",
    "compatibility",
}


def _load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _tracked_repo_files() -> list[Path]:
    try:
        res = subprocess.run(
            ["git", "ls-files", "-z"],
            cwd=ROOT,
            capture_output=True,
            check=True,
        )
        rels = [p for p in res.stdout.decode("utf-8").split("\x00") if p]
        return [ROOT / r for r in rels if (ROOT / r).is_file()]
    except Exception:
        skip_dirs = {".git", "__pycache__", "demo-output", "dist", ".pytest_cache"}
        return [
            p
            for p in ROOT.rglob("*")
            if p.is_file() and not any(part in skip_dirs for part in p.parts)
        ]


def test_skill_preserves_original_seven_rules_verbatim():
    text = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
    for line in ORIGINAL_SEVEN_RULES:
        assert line in text, f"Missing verbatim core rule: {line}"


def test_skill_frontmatter_is_agentskills_spec_compliant():
    """SKILL.md itself stays strictly within Agent Skills allowed top-level frontmatter keys."""
    pack = _load_module("pack_skill_fm", PACK_SCRIPT)
    top, meta, _ = pack.parse_skill_document((SKILL_DIR / "SKILL.md").read_text(encoding="utf-8"))
    assert set(top).issubset(ALLOWED_AGENT_SKILL_TOP_KEYS), f"Unexpected top keys: {set(top) - ALLOWED_AGENT_SKILL_TOP_KEYS}"
    assert top["name"] == "legal-writing-deai"
    assert top.get("license") == "Apache-2.0"
    assert top.get("description") and top["description"] not in (">-", "|", ">", "|-")
    assert 40 <= len(top["description"]) <= 1024
    assert "<" not in top["description"] and ">" not in top["description"]

    assert meta["slug"] == "legal-writing-deai"
    assert re.match(r"^[a-z0-9](?:[a-z0-9-]*[a-z0-9])?$", meta["slug"])
    assert re.match(r"^\d+\.\d+\.\d+(?:[-+][0-9A-Za-z.-]+)?$", meta["version"])
    assert meta["version"] == pack.project_version(ROOT)
    assert meta.get("displayName")
    assert meta.get("summary")
    assert meta.get("tags")


def test_skill_markdown_relative_links_exist():
    text = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
    for target in re.findall(r"\]\((references/[^)]+|scripts/[^)]+|assets/[^)]+)\)", text):
        assert (SKILL_DIR / target).is_file(), f"Broken skill link: {target}"


def test_genres_json_has_twelve_complete_genres_and_matching_version():
    pack = _load_module("pack_skill_gv", PACK_SCRIPT)
    data = json.loads((SKILL_DIR / "references" / "genres.json").read_text(encoding="utf-8"))
    assert data["version"] == pack.project_version(ROOT)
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
    assert "轻改" in payload["placeholder"] and "精简" in payload["placeholder"]

    ts_code = exp.render_toolbox_ts(payload)
    assert "id: 'de-ai-polish'" in ts_code
    assert "presetOptions: [" in ts_code
    assert "systemPrompt: `" in ts_code

    rendered_web = exp.render_web_prompt(genres)
    committed_web = (ROOT / "prompts" / "standalone-web-prompt.md").read_bytes().decode("utf-8")
    assert rendered_web == committed_web, "prompts/standalone-web-prompt.md is out of sync or has CRLF"


def test_standalone_html_in_sync_lf_only_and_zero_external_cdn():
    builder = _load_module("build_web_tool", BUILD_WEB_SCRIPT)
    expected = builder.render_standalone_html()
    assert "\r\n" not in expected
    docs_html = (ROOT / "docs" / "index.html").read_bytes().decode("utf-8")
    asset_html = (SKILL_DIR / "assets" / "legal-writing-deai.html").read_bytes().decode("utf-8")
    assert docs_html == expected, "docs/index.html is out of sync or has non-LF line endings"
    assert asset_html == expected, "assets/legal-writing-deai.html is out of sync or has non-LF line endings"
    assert not re.search(r"<script[^>]+src=", expected, re.I)
    assert not re.search(r'<link[^>]+rel=["\']stylesheet["\'][^>]+href=["\']https?://', expected, re.I)
    assert "window.__DEAI_BUNDLE__" in expected
    assert "buildLegalDocxBlob" in expected


def test_public_repo_privacy_guard_tracked_text_and_docx():
    scan_exts = {".md", ".py", ".json", ".yaml", ".yml", ".toml", ".txt", ".html"}
    for path in _tracked_repo_files():
        if path.resolve() == Path(__file__).resolve():
            continue
        suffix = path.suffix.lower()
        if suffix in scan_exts:
            content = path.read_text(encoding="utf-8")
            for pat in FORBIDDEN_PRIVATE_PATTERNS:
                assert not pat.search(content), f"Privacy/private-path leak ({pat.pattern}) in {path}"
        elif suffix == ".docx":
            with zipfile.ZipFile(path, "r") as zf:
                for name in zf.namelist():
                    if name.endswith((".xml", ".rels")):
                        xml_txt = zf.read(name).decode("utf-8", errors="ignore")
                        assert 'TargetMode="External"' not in xml_txt, f"External rel in {path}:{name}"
                        for pat in FORBIDDEN_PRIVATE_PATTERNS:
                            assert not pat.search(xml_txt), f"Privacy leak in {path}:{name}"


def test_pack_skill_reproducible_skillhub_frontmatter_and_evals_parent_path(tmp_path: Path):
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
    assert b"\r\n" not in (out1 / "SHA256SUMS.txt").read_bytes()

    # Standard .skill preserves pure Agent Skills SKILL.md and uses ZIP_STORED for cross-OS reproducibility
    with zipfile.ZipFile(skill_zip, "r") as zf:
        names = set(zf.namelist())
        assert all(info.compress_type == zipfile.ZIP_STORED for info in zf.infolist())
        skill_md_in_dot_skill = zf.read("legal-writing-deai/SKILL.md").decode("utf-8")
    assert "legal-writing-deai/SKILL.md" in names
    assert "legal-writing-deai/assets/legal-writing-deai.html" in names
    assert "legal-writing-deai/references/genres.json" in names
    assert "legal-writing-deai/scripts/export_prompts.py" in names
    assert all("/evals/" not in n for n in names)
    top_std, _, _ = mod.parse_skill_document(skill_md_in_dot_skill)
    assert set(top_std).issubset(ALLOWED_AGENT_SKILL_TOP_KEYS)

    # SkillHub ZIP synthesizes single-line top-level frontmatter required by SkillHub CLI and uses ZIP_STORED
    with zipfile.ZipFile(skillhub_zip, "r") as zf:
        sh_names = set(zf.namelist())
        assert all(info.compress_type == zipfile.ZIP_STORED for info in zf.infolist())
        sh_md = zf.read("SKILL.md").decode("utf-8")
    assert "SKILL.md" in sh_names
    assert "assets/legal-writing-deai.html" in sh_names
    assert "scripts/verify_deai.py" in sh_names
    assert "\r\n" not in sh_md
    top_sh, _, _ = mod.parse_skill_document(sh_md)
    assert top_sh["slug"] == "legal-writing-deai"
    assert top_sh["displayName"]
    assert top_sh["version"] == mod.project_version(ROOT)
    assert top_sh["summary"]
    assert top_sh["tags"].startswith("[") and top_sh["tags"].endswith("]")

    # Regression for P1-16: checking out under an ancestor directory named `evals/` must NOT drop runtime files!
    evals_repo = tmp_path / "evals" / "repo"
    shutil.copytree(SKILL_DIR, evals_repo / "skills" / "legal-writing-deai")
    for fn in ("pyproject.toml", "CHANGELOG.md"):
        shutil.copy2(ROOT / fn, evals_repo / fn)
    shutil.copytree(ROOT / ".codex-plugin", evals_repo / ".codex-plugin")
    (evals_repo / "docs").mkdir(parents=True, exist_ok=True)
    shutil.copy2(ROOT / "docs" / "index.html", evals_repo / "docs" / "index.html")
    evals_out = tmp_path / "evals_out"
    mod.pack_skills(evals_repo, evals_out)
    with zipfile.ZipFile(evals_out / "legal-writing-deai.skill", "r") as zf:
        ev_names = set(zf.namelist())
    assert "legal-writing-deai/scripts/verify_deai.py" in ev_names
    assert "legal-writing-deai/references/genres.json" in ev_names
    assert "legal-writing-deai/assets/legal-writing-deai.html" in ev_names
    assert all("/evals/" not in n for n in ev_names)

    # Regression for P1-15: CRLF inside skill text files is refused
    crlf_file = evals_repo / "skills" / "legal-writing-deai" / "references" / "genres.md"
    crlf_file.write_bytes(crlf_file.read_bytes().replace(b"\n", b"\r\n"))
    with pytest.raises(mod.PackError, match="CRLF"):
        mod.pack_skills(evals_repo, tmp_path / "crlf_out")
