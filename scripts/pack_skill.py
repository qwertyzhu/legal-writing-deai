#!/usr/bin/env python3
"""Build reproducible `.skill` archive, SHA256SUMS.txt, and RELEASE_NOTES.md."""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
from typing import Iterable
import zipfile

ROOT = Path(__file__).resolve().parents[1]
RUNTIME_DIRECTORIES = ("scripts", "references", "agents")
SKIP_DIRECTORY_NAMES = {"__pycache__", "evals", ".git"}
SKIP_FILE_NAMES = {".DS_Store", "Thumbs.db"}
SKIP_SUFFIXES = {".pyc", ".pyo"}
ZIP_TIMESTAMP = (2026, 1, 1, 0, 0, 0)
UNIX_FILE_ATTR = 0o644 << 16
SAFETY_BOUNDARIES = (
    "- 只改表达，不改法律含义；涉及实质判断的修改一律单列 7 列表格交律师确认。",
    "- 本地优先：确定性核验（纯标准库）与 Word 原生修订生成均在本机运行，不上传案件材料。",
    "- 原样保护脱敏占位符、案号、法条条号、证据编号、日期金额与引号内直接引文。",
    "- 公开样例均为虚构。脚本校验通过不替代执业律师人工复核。",
)


class PackError(ValueError):
    """Raised when a skill archive cannot be built safely."""


def project_version(root: Path) -> str:
    in_project = False
    for line in (root / "pyproject.toml").read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if stripped.startswith("[") and stripped.endswith("]"):
            in_project = stripped == "[project]"
            continue
        if in_project and stripped.startswith("version") and "=" in stripped:
            return stripped.split("=", 1)[1].strip().strip('"').strip("'")
    raise PackError("pyproject.toml is missing project.version")


def plugin_version(root: Path) -> str:
    payload = json.loads((root / ".codex-plugin" / "plugin.json").read_text(encoding="utf-8"))
    version = payload.get("version")
    if not isinstance(version, str) or not version:
        raise PackError(".codex-plugin/plugin.json is missing version")
    return version


def skill_frontmatter_name(text: str) -> str:
    if not text.startswith("---"):
        raise PackError("SKILL.md is missing YAML frontmatter")
    closing = text.find("\n---", 3)
    if closing < 0:
        raise PackError("SKILL.md frontmatter is not closed")
    for line in text[4:closing].splitlines():
        stripped = line.strip()
        if stripped.startswith("name:"):
            return stripped.split(":", 1)[1].strip().strip('"').strip("'")
    raise PackError("SKILL.md frontmatter is missing name")


def excluded(path: Path) -> bool:
    if path.name in SKIP_FILE_NAMES or path.suffix in SKIP_SUFFIXES:
        return True
    return any(part in SKIP_DIRECTORY_NAMES for part in path.parts)


def iter_skill_files(skill_dir: Path) -> list[Path]:
    skill_md = skill_dir / "SKILL.md"
    if not skill_md.is_file():
        raise PackError(f"{skill_dir.name} is missing SKILL.md")
    name = skill_frontmatter_name(skill_md.read_text(encoding="utf-8"))
    if name != skill_dir.name:
        raise PackError(f"{skill_dir.name}/SKILL.md name {name!r} does not match directory")

    files = [skill_md]
    for directory_name in RUNTIME_DIRECTORIES:
        runtime_dir = skill_dir / directory_name
        if not runtime_dir.is_dir():
            continue
        for path in sorted(runtime_dir.rglob("*")):
            if path.is_file() and not excluded(path):
                files.append(path)
    return files


def write_zip(skill_dir: Path, destination: Path) -> None:
    files = iter_skill_files(skill_dir)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(destination, "w") as archive:
        for path in files:
            rel = path.relative_to(skill_dir.parent).as_posix()
            info = zipfile.ZipInfo(rel, date_time=ZIP_TIMESTAMP)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.create_system = 3
            info.external_attr = UNIX_FILE_ATTR
            if not rel.isascii():
                info.flag_bits |= 0x800
            archive.writestr(info, path.read_bytes())


def write_sha256sums(output_dir: Path, filenames: Iterable[str]) -> Path:
    lines = []
    for filename in filenames:
        digest = hashlib.sha256((output_dir / filename).read_bytes()).hexdigest().upper()
        lines.append(f"{digest}  {filename}")
    checksums = output_dir / "SHA256SUMS.txt"
    checksums.write_text("\n".join(lines) + "\n", encoding="ascii")
    return checksums


def changelog_section(changelog: str, version: str) -> str:
    lines = changelog.splitlines()
    start = None
    heading = f"## {version}"
    for idx, line in enumerate(lines):
        if line == heading or line.startswith(heading + " "):
            start = idx
            break
    if start is None:
        raise PackError(f"CHANGELOG.md is missing a {version} section")
    stop = len(lines)
    for idx in range(start + 1, len(lines)):
        if lines[idx].startswith("## "):
            stop = idx
            break
    body = "\n".join(lines[start:stop]).strip()
    if not body:
        raise PackError(f"CHANGELOG.md section {version} is empty")
    return body


def pack_skills(root: Path, output_dir: Path, expect_version: str | None = None) -> list[Path]:
    version = project_version(root)
    plugged = plugin_version(root)
    if version != plugged:
        raise PackError(f"version mismatch: pyproject.toml={version!r}, plugin.json={plugged!r}")
    if expect_version is not None and expect_version != version:
        raise PackError(f"version mismatch: expected={expect_version!r}, actual={version!r}")

    output_dir.mkdir(parents=True, exist_ok=True)
    archives: list[Path] = []
    for skill_dir in sorted((root / "skills").iterdir()):
        if skill_dir.is_dir() and (skill_dir / "SKILL.md").is_file():
            archive = output_dir / f"{skill_dir.name}.skill"
            write_zip(skill_dir, archive)
            archives.append(archive)
    if not archives:
        raise PackError("no skills found under skills/")

    write_sha256sums(output_dir, [a.name for a in archives])
    changelog = (root / "CHANGELOG.md").read_text(encoding="utf-8")
    notes = (
        f"legal-writing-deai {version}\n\n"
        f"{changelog_section(changelog, version)}\n\n"
        f"## 安全边界\n\n" + "\n".join(SAFETY_BOUNDARIES) + "\n"
    )
    (output_dir / "RELEASE_NOTES.md").write_text(notes, encoding="utf-8")
    return archives


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=ROOT / "dist")
    parser.add_argument("--expect-version")
    args = parser.parse_args()
    try:
        archives = pack_skills(ROOT, args.output_dir, args.expect_version)
    except PackError as exc:
        parser.error(str(exc))
    for a in archives:
        print(a)
    print(args.output_dir / "SHA256SUMS.txt")
    print(args.output_dir / "RELEASE_NOTES.md")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
