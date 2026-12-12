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

- [`skills/legal-writing-deai/SKILL.md`](skills/legal-writing-deai/SKILL.md): Core skill workflow, 3 revision intensities (`Light` / `Standard` / `Tight`), 4-step procedure, 7-column substantive-change review table, and 3 non-negotiable guardrails.
- [`references/genres.md`](skills/legal-writing-deai/references/genres.md): Routing rules across 12 PRC practice genres (civil/commercial, IP, criminal defense/procedure/complaint, administrative, enforcement/arbitration, demand letters, corporate advisory, general legal text).
- [`references/patterns.md`](skills/legal-writing-deai/references/patterns.md): Lexical & formatting AI-isms denylist vs. protected procedural phrases allowlist.
- [`scripts/verify_deai.py`](skills/legal-writing-deai/scripts/verify_deai.py): Stdlib-only verification gate checking placeholders, case numbers, statutory citations, evidence IDs, dates/amounts/ratios, verbatim quotes, lazy omissions, negation/modality shifts, procedural phrases, AI residue, and shrinkage.
- [`scripts/docx_track_changes.py`](skills/legal-writing-deai/scripts/docx_track_changes.py): Native OOXML `<w:del>` / `<w:ins>` redline writer with bidirectional verification (`reject_all == original` and `accept_all == revised == clean`).

## License

Apache License 2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
