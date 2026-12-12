#!/usr/bin/env python3
"""Build reproducible `.skill` archive, SkillHub `.zip`, standalone `.html`, SHA256SUMS, and RELEASE_NOTES."""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import shutil
from typing import Iterable
import zipfile

ROOT = Path(__file__).resolve().parents[1]
RUNTIME_DIRECTORIES = ("scripts", "references", "agents", "assets")
REQUIRED_NONEMPTY_DIRECTORIES = ("scripts", "references", "assets")
SKIP_DIRECTORY_NAMES = {"__pycache__", "evals", ".git"}
SKIP_FILE_NAMES = {".DS_Store", "Thumbs.db"}
SKIP_SUFFIXES = {".pyc", ".pyo"}
TEXT_SUFFIXES = {".md", ".py", ".json", ".yaml", ".yml", ".html", ".txt", ".toml"}
ALLOWED_AGENT_SKILL_TOP_KEYS = {
    "name",
    "description",
    "license",
    "allowed-tools",
    "metadata",
    "compatibility",
}
ZIP_TIMESTAMP = (2026, 1, 1, 0, 0, 0)
UNIX_FILE_ATTR = 0o644 << 16
SAFETY_BOUNDARIES = (
    "- 只改表达，不改法律含义；涉及实质判断的修改一律单列 7 列表格交律师确认。",
    "- 默认离线优先：确定性核验（纯标准库）、Word 原生修订、本地隐私脱敏与单文件 HTML 小工具均在本地运行；仅在用户主动配置 BYOK 模型密钥并点击直连时，由浏览器将（可先本地脱敏的）文本直发所选服务商，不经过作者中转服务器。",
    "- 原样保护脱敏占位符、案号、法条条号、书名号全称、证据编号、日期金额与引号内直接引文。",
    "- 公开样例均为虚构。脚本校验通过不替代执业律师人工复核。",
)


class PackError(ValueError):
    """Raised when a skill archive cannot be built safely."""


def _unquote(val: str) -> str:
    val = val.strip()
    if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
        return val[1:-1]
    return val


def _yaml_double_quote(val: str) -> str:
    escaped = val.replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ")
    return f'"{escaped}"'


def project_version(root: Path) -> str:
    in_project = False
    for line in (root / "pyproject.toml").read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if stripped.startswith("[") and stripped.endswith("]"):
            in_project = stripped == "[project]"
            continue
        if in_project and stripped.startswith("version") and "=" in stripped:
            return _unquote(stripped.split("=", 1)[1])
    raise PackError("pyproject.toml is missing project.version")


def plugin_version(root: Path) -> str:
    payload = json.loads((root / ".codex-plugin" / "plugin.json").read_text(encoding="utf-8"))
    version = payload.get("version")
    if not isinstance(version, str) or not version:
        raise PackError(".codex-plugin/plugin.json is missing version")
    return version


def genres_version(skill_dir: Path) -> str | None:
    genres_path = skill_dir / "references" / "genres.json"
    if not genres_path.is_file():
        return None
    payload = json.loads(genres_path.read_text(encoding="utf-8"))
    version = payload.get("version")
    if not isinstance(version, str) or not version:
        raise PackError(f"{genres_path} is missing version")
    return version


def parse_skill_document(text: str) -> tuple[dict[str, str], dict[str, str], str]:
    """Parse SKILL.md YAML frontmatter into (top_level, metadata, markdown_body)."""
    norm = text.replace("\r\n", "\n").replace("\r", "\n")
    if not norm.startswith("---\n"):
        raise PackError("SKILL.md is missing YAML frontmatter")
    closing = norm.find("\n---\n", 4)
    if closing < 0:
        if norm.endswith("\n---"):
            closing = len(norm) - 4
            body = ""
        else:
            raise PackError("SKILL.md frontmatter is not closed")
    else:
        body = norm[closing + 5 :]

    top: dict[str, str] = {}
    meta: dict[str, str] = {}
    in_metadata = False
    for raw_line in norm[4:closing].splitlines():
        if not raw_line.strip() or raw_line.lstrip().startswith("#"):
            continue
        is_indented = raw_line.startswith((" ", "\t"))
        stripped = raw_line.strip()
        if not is_indented:
            in_metadata = False
            if ":" not in stripped:
                raise PackError(f"Malformed frontmatter line: {raw_line!r}")
            k, _, v = stripped.partition(":")
            key = k.strip()
            val = v.strip()
            if key == "metadata" and not val:
                in_metadata = True
                top[key] = ""
            else:
                top[key] = _unquote(val)
        elif in_metadata:
            if ":" not in stripped:
                raise PackError(f"Malformed metadata line: {raw_line!r}")
            k, _, v = stripped.partition(":")
            meta[k.strip()] = _unquote(v)
        else:
            raise PackError(f"Unexpected indented frontmatter line outside metadata: {raw_line!r}")
    return top, meta, body


def render_skillhub_skill_md(text: str, *, expected_version: str) -> bytes:
    """Transform standard Agent Skills SKILL.md into SkillHub single-line top-level frontmatter."""
    top, meta, body = parse_skill_document(text)
    name = top.get("name", "")
    slug = meta.get("slug") or top.get("slug") or name
    display_name = meta.get("displayName") or top.get("displayName") or name
    version = meta.get("version") or top.get("version") or expected_version
    summary = meta.get("summary") or top.get("summary") or ""
    description = top.get("description", "")
    license_id = top.get("license", "Apache-2.0")
    homepage = meta.get("homepage") or top.get("homepage") or ""
    raw_tags = meta.get("tags") or top.get("tags") or ""
    tags_list = [t.strip() for t in raw_tags.strip("[]").split(",") if t.strip()]

    if not slug or not display_name or not version or not description:
        raise PackError("SKILL.md is missing required fields for SkillHub export (slug/displayName/version/description)")

    fm_lines = [
        "---",
        f"name: {name}",
        f"slug: {slug}",
        f"displayName: {_yaml_double_quote(display_name)}",
        f"version: {_yaml_double_quote(version)}",
    ]
    if summary:
        fm_lines.append(f"summary: {_yaml_double_quote(summary)}")
    fm_lines.append(f"description: {_yaml_double_quote(description)}")
    if tags_list:
        fm_lines.append(f"tags: [{', '.join(tags_list)}]")
    if license_id:
        fm_lines.append(f"license: {_yaml_double_quote(license_id)}")
    if homepage:
        fm_lines.append(f"homepage: {_yaml_double_quote(homepage)}")
    fm_lines.append("---")
    rendered = "\n".join(fm_lines) + "\n" + body
    return rendered.encode("utf-8")


def excluded(rel_path: Path) -> bool:
    """Check exclusion strictly against paths relative to skill_dir (never ancestor checkout paths)."""
    if rel_path.name in SKIP_FILE_NAMES or rel_path.suffix in SKIP_SUFFIXES:
        return True
    return any(part in SKIP_DIRECTORY_NAMES for part in rel_path.parts)


def iter_skill_files(skill_dir: Path, *, expected_version: str | None = None) -> list[Path]:
    skill_md = skill_dir / "SKILL.md"
    if not skill_md.is_file():
        raise PackError(f"{skill_dir.name} is missing SKILL.md")
    raw_skill_md = skill_md.read_bytes().decode("utf-8")
    top, meta, _ = parse_skill_document(raw_skill_md)

    extra_keys = set(top) - ALLOWED_AGENT_SKILL_TOP_KEYS
    if extra_keys:
        raise PackError(
            f"{skill_dir.name}/SKILL.md has non-standard top-level frontmatter keys {sorted(extra_keys)}; "
            "move platform-specific fields under metadata:"
        )
    name = top.get("name", "")
    slug = meta.get("slug", "")
    skill_ver = meta.get("version") or top.get("version") or ""
    if name != skill_dir.name:
        raise PackError(f"{skill_dir.name}/SKILL.md name {name!r} does not match directory")
    if slug and slug != skill_dir.name:
        raise PackError(f"{skill_dir.name}/SKILL.md metadata.slug {slug!r} does not match directory")
    if expected_version is not None and skill_ver != expected_version:
        raise PackError(
            f"{skill_dir.name}/SKILL.md metadata.version {skill_ver!r} != expected {expected_version!r}"
        )

    g_ver = genres_version(skill_dir)
    if expected_version is not None and g_ver is not None and g_ver != expected_version:
        raise PackError(
            f"{skill_dir.name}/references/genres.json version {g_ver!r} != expected {expected_version!r}"
        )

    files = [skill_md]
    dir_counts: dict[str, int] = {}
    for directory_name in RUNTIME_DIRECTORIES:
        runtime_dir = skill_dir / directory_name
        if not runtime_dir.is_dir():
            dir_counts[directory_name] = 0
            continue
        count = 0
        for path in sorted(runtime_dir.rglob("*")):
            if not path.is_file():
                continue
            rel = path.relative_to(skill_dir)
            if not excluded(rel):
                files.append(path)
                count += 1
        dir_counts[directory_name] = count

    for req_dir in REQUIRED_NONEMPTY_DIRECTORIES:
        if dir_counts.get(req_dir, 0) == 0:
            raise PackError(
                f"{skill_dir.name}/{req_dir} yielded 0 packable files (check checkout/exclusion rules)"
            )
    return files


def _read_checked_bytes(path: Path) -> bytes:
    data = path.read_bytes()
    if path.suffix.lower() in TEXT_SUFFIXES and b"\r\n" in data:
        raise PackError(
            f"CRLF line endings detected in {path}; normalize to LF for cross-platform reproducible builds"
        )
    return data


def write_zip(
    skill_dir: Path,
    destination: Path,
    *,
    include_root_folder: bool = True,
    skillhub_frontmatter: bool = False,
    expected_version: str = "",
) -> None:
    files = iter_skill_files(skill_dir, expected_version=expected_version or None)
    destination.parent.mkdir(parents=True, exist_ok=True)
    base = skill_dir.parent if include_root_folder else skill_dir
    skill_md_path = skill_dir / "SKILL.md"
    with zipfile.ZipFile(destination, "w") as archive:
        for path in files:
            rel = path.relative_to(base).as_posix()
            info = zipfile.ZipInfo(rel, date_time=ZIP_TIMESTAMP)
            # ZIP_STORED guarantees bit-identical SHA-256 across all OS/Python/zlib-ng toolchains (~330 KB << 10 MB limit)
            info.compress_type = zipfile.ZIP_STORED
            info.create_system = 3
            info.external_attr = UNIX_FILE_ATTR
            if not rel.isascii():
                info.flag_bits |= 0x800
            raw_bytes = _read_checked_bytes(path)
            if skillhub_frontmatter and path == skill_md_path:
                payload = render_skillhub_skill_md(raw_bytes.decode("utf-8"), expected_version=expected_version)
            else:
                payload = raw_bytes
            archive.writestr(info, payload)


def write_sha256sums(output_dir: Path, filenames: Iterable[str]) -> Path:
    lines = []
    for filename in filenames:
        digest = hashlib.sha256((output_dir / filename).read_bytes()).hexdigest().upper()
        lines.append(f"{digest}  {filename}")
    checksums = output_dir / "SHA256SUMS.txt"
    checksums.write_text("\n".join(lines) + "\n", encoding="ascii", newline="\n")
    return checksums


def changelog_section(changelog: str, version: str) -> str:
    lines = changelog.replace("\r\n", "\n").replace("\r", "\n").splitlines()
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
    artifacts: list[Path] = []
    for skill_dir in sorted((root / "skills").iterdir()):
        if skill_dir.is_dir() and (skill_dir / "SKILL.md").is_file():
            # Standard Agent Skills archive (pure spec SKILL.md inside <skill>/ folder)
            skill_archive = output_dir / f"{skill_dir.name}.skill"
            write_zip(
                skill_dir,
                skill_archive,
                include_root_folder=True,
                skillhub_frontmatter=False,
                expected_version=version,
            )
            artifacts.append(skill_archive)

            # SkillHub-ready .zip (synthesized single-line top-level frontmatter at archive root)
            skillhub_zip = output_dir / f"{skill_dir.name}-skillhub.zip"
            write_zip(
                skill_dir,
                skillhub_zip,
                include_root_folder=False,
                skillhub_frontmatter=True,
                expected_version=version,
            )
            artifacts.append(skillhub_zip)

    if not artifacts:
        raise PackError("no skills found under skills/")

    standalone_html = root / "docs" / "index.html"
    if standalone_html.is_file():
        _read_checked_bytes(standalone_html)
        dst_html = output_dir / "legal-writing-deai.html"
        shutil.copy2(standalone_html, dst_html)
        artifacts.append(dst_html)

    write_sha256sums(output_dir, [a.name for a in artifacts])
    changelog = (root / "CHANGELOG.md").read_text(encoding="utf-8")
    notes = (
        f"legal-writing-deai {version}\n\n"
        f"{changelog_section(changelog, version)}\n\n"
        f"## 安全边界\n\n" + "\n".join(SAFETY_BOUNDARIES) + "\n"
    )
    (output_dir / "RELEASE_NOTES.md").write_text(notes, encoding="utf-8", newline="\n")
    return artifacts


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=ROOT / "dist")
    parser.add_argument("--expect-version")
    args = parser.parse_args()
    try:
        artifacts = pack_skills(ROOT, args.output_dir, args.expect_version)
    except PackError as exc:
        parser.error(str(exc))
    for a in artifacts:
        print(a)
    print(args.output_dir / "SHA256SUMS.txt")
    print(args.output_dir / "RELEASE_NOTES.md")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
