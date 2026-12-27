# OfficePilot Agent Operating Contract

OfficePilot (`officepilot`) compiles Excel financial models (`.xlsx`) into editable PowerPoint decks (`.pptx`) with cell-level provenance, accounting tie-out validation, and a standalone HTML audit report. It exposes this pipeline cross-platform through MCP so analysts and coding agents can audit every number on every slide back to its exact worksheet and cell address.

## Phase-to-Skill Activation Matrix

Read the applicable `SKILL.md` files under `.agents/skills/` before editing code, slides, templates, or docs for any phase.

| Phase | Required Skills |
| --- | --- |
| Every phase (0–4) | `testing-and-tdd`, `anti-ai-code-slop`, `security-hardening`, `loophole-hunter` (mandatory pre-completion audit) |
| Phase 2 (PPTX Compiler) | All above + `design-anti-slop`, `humanize-copy` |
| Phase 3 (HTML Audit Report & MCP Server) | All above + `design-anti-slop`, `humanize-copy` |
| Phase 4 (README & Launch Kit) | All above + `humanize-copy`, `design-anti-slop`, `readme-contract` |

## Skill Directory

- [design-anti-slop](.agents/skills/design-anti-slop/SKILL.md) — Institutional slide grid, neutral palette, tabular numerals, HTML audit polish.
- [humanize-copy](.agents/skills/humanize-copy/SKILL.md) — Concrete finance/engineering prose; bans AI cliché phrasing.
- [security-hardening](.agents/skills/security-hardening/SKILL.md) — Path sandboxing, ZIP-bomb & XXE limits, XSS/formula injection defense, prompt-injection boundary.
- [testing-and-tdd](.agents/skills/testing-and-tdd/SKILL.md) — Red-green-refactor, real `.xlsx`/`.pptx` fixtures, hypothesis property tests, fresh gate logs.
- [loophole-hunter](.agents/skills/loophole-hunter/SKILL.md) — Pre-completion adversarial audit for stale caches, silent zeros, unit drift, formula overrides, and atomic writes.
- [anti-ai-code-slop](.agents/skills/anti-ai-code-slop/SKILL.md) — Minimal v0.1 scope, typed errors, verified library APIs, strict mypy, zero fake fallbacks.
- [readme-contract](.agents/skills/readme-contract/SKILL.md) — 20 product, accuracy, DX, and verification rules for creating or updating `README.md`.

## Mandatory Verification Gate

Before reporting any phase complete, run all four gates and share the fresh command output:

```bash
uv run pytest -v
uv run ruff check src tests
uv run mypy src
uv run bandit -r src
```

## Repository Boundaries

- `.references/` holds shallow clones of upstream code and skill repos for local inspection only. It is gitignored and must never be committed or imported at runtime.
- `.agents/skills/`, `AGENTS.md`, `CLAUDE.md`, and `THIRD_PARTY_NOTICES.md` are tracked in git.
- Do not add speculative abstractions (A2A, UTCP, Word, Power BI, COM automation) unless explicitly scoped for the current phase.
