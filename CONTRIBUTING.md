# Contributing to OfficePilot

Thanks for contributing. OfficePilot keeps v0.1 focused on `.xlsx -> validated model -> editable .pptx + HTML/JSON audit` over MCP.

## Local Setup

```bash
uv sync --all-extras
uv run officepilot demo --output-dir tmp_demo/local_check
```

## Required Verification Gates

Run all four checks before opening a pull request:

```bash
uv run pytest -v
uv run ruff check src tests samples
uv run mypy src
uv run bandit -r src
```

## Adding a New Financial Validation Check

1. Write a failing test first against a real `openpyxl` fixture (no mocked workbooks) under `tests/test_validator.py`.
2. Implement the check in `src/officepilot/validate/engine.py` with exact `affected_cells`, `expected_value`, `actual_value`, and a concise remediation message.
3. Never coerce `None`, empty strings, or text into `0.0`.
4. Confirm both `acme_q3_2026_clean.xlsx` (0 blockers) and `acme_q3_2026_broken.xlsx` behave accurately.

## Adding or Adjusting Slide Templates

- Keep charts native and editable via `python-pptx` (never PNG substitutes for standard bar/column/line charts).
- Follow the warm alabaster/charcoal/navy grid in `.agents/skills/design-anti-slop/SKILL.md`.
- Every displayed figure must append a `SlideLineageEntry` citing its exact `Sheet!Cell`.
- Verify zero overlaps, out-of-bounds shapes, or text overflows with `audit_presentation_layout()`.

## Repository Boundaries

- `.references/` is gitignored for local inspection only. Do not commit it or import from it in `src/officepilot/`.
- Avoid speculative abstractions (A2A, UTCP, Word, Power BI) outside scoped roadmap items.
