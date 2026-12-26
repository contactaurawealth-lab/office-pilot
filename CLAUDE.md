# CLAUDE.md

Follow [AGENTS.md](AGENTS.md) as the single operating contract for this repository.

Quick summary:
- Activate `.agents/skills/testing-and-tdd/SKILL.md`, `anti-ai-code-slop/SKILL.md`, `security-hardening/SKILL.md`, and `loophole-hunter/SKILL.md` on every phase.
- Also activate `design-anti-slop/SKILL.md` and `humanize-copy/SKILL.md` for Phase 2 (PPTX compiler), Phase 3 (HTML audit report & MCP tool copy), and Phase 4 (docs/launch kit).
- Never report a phase done without fresh green output from:
  - `uv run pytest -v`
  - `uv run ruff check src tests`
  - `uv run mypy src`
  - `uv run bandit -r src`
- Never commit `.references/`. Check `git status` before committing.
