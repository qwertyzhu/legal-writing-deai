[简体中文](README.md) | [English](README.en.md)

# legal-writing-deai

**Local-first Agent Skill for de-AI-ifying Chinese legal documents: 12-genre PRC legal drafting guidelines + zero-dependency deterministic audit gate + Microsoft Word (`.docx`) native Track Changes generator.**

Rewrites AI-sounding legal analysis drafts into crisp, restrained, practitioner-grade PRC legal writing while preserving legal meaning, procedural phrases, citations, numbers, quotes, and redaction placeholders.

> Early preview. Efficiency aid for legal professionals — deterministic verification does not replace qualified attorney review.

## Quick Start

```bash
git clone https://github.com/qwertyzhu/legal-writing-deai.git
cd legal-writing-deai

# Zero-dependency deterministic check (Python 3.10+ stdlib only)
python skills/legal-writing-deai/scripts/verify_deai.py \
  examples/civil-brief-ai-draft.md \
  examples/civil-brief-revised.md \
  --strip-sections

# Full test suite & DOCX Track Changes demo
python -m pip install -e ".[dev]"
python -m pytest
python scripts/run_demo.py --clean
```

## Components

- [`skills/legal-writing-deai/SKILL.md`](skills/legal-writing-deai/SKILL.md): Core skill workflow, 3 revision intensities (`Light` / `Standard` / `Tight`), 4-step procedure, legal logic-slip guardrails, 7-column substantive-change review table, and 3 non-negotiable guardrails.
- [`references/genres.md`](skills/legal-writing-deai/references/genres.md) & [`references/genres.json`](skills/legal-writing-deai/references/genres.json): Single-source routing rules across 12 PRC practice genres.
- [`references/patterns.md`](skills/legal-writing-deai/references/patterns.md) & [`references/examples.md`](skills/legal-writing-deai/references/examples.md): Lexical, formatting & logic-slip denylist, protected procedural allowlist, and 8 fictional before/after examples.
- [`scripts/verify_deai.py`](skills/legal-writing-deai/scripts/verify_deai.py): Stdlib-only pre-edit scanner (`--audit-only`) and post-edit verification gate checking placeholders, case numbers, statutory citations, book/contract titles `《...》`, evidence IDs, dates/amounts/ratios, Arabic/Chinese durations, legal modal verbs, statutory term abbreviations, verbatim quotes, lazy omissions, AI fingerprints & cleanup rate.
- [`scripts/docx_track_changes.py`](skills/legal-writing-deai/scripts/docx_track_changes.py): Native OOXML `<w:del>` / `<w:ins>` redline + `word/comments.xml` review comment writer with Chinese semantic diff cleanup, merged-cell table support, and bidirectional verification.
- [`docs/index.html`](docs/index.html) / [`skills/legal-writing-deai/assets/legal-writing-deai.html`](skills/legal-writing-deai/assets/legal-writing-deai.html): Zero-CDN standalone offline HTML tool for desktop and mobile browsers (built from the single source of truth via `scripts/build_web_tool.py`) with local privacy redaction, BYOK / no-key copy dual workflow, offline Step-0 audit & post-edit verification, inline redline diff, and pure-JS `.docx` import & native Track Changes export.
- **Agent Skills + SkillHub dual-format packaging**: `skills/legal-writing-deai/SKILL.md` stays strictly compliant with the Agent Skills frontmatter spec (`name`, `description`, `license`, `metadata`), while `scripts/pack_skill.py` emits both `.skill` and a SkillHub-ready `legal-writing-deai-skillhub.zip` with synthesized single-line top-level frontmatter (`slug`, `displayName`, `version`, `summary`, `tags`) that passes `skillhub publish --dry-run`.
- [`scripts/export_prompts.py`](skills/legal-writing-deai/scripts/export_prompts.py) & [`prompts/standalone-web-prompt.md`](prompts/standalone-web-prompt.md): Single-source exporter for standalone web chat prompts and `cn-lawyer-ai-toolbox` `AI-02` registry snippets.

## License

Apache License 2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
