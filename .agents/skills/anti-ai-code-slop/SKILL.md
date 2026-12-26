---
name: anti-ai-code-slop
description: Keep OfficePilot Python code lean, typed, grounded in verified library APIs, and free of speculative abstractions or fake fallbacks.
---

# Anti-AI Code Slop

Write minimal, direct Python 3.11+ code that matches the current phase scope.

## Hard Rules

1. **No speculative frameworks.** Do not introduce empty abstract base classes, plugin registries, event buses, or abstractions for future A2A, UTCP, Word, Power BI, or COM features in v0.1. Add indirection only when two real call sites require it.
2. **No broad exception swallowing.** Never write `except Exception: pass` or catch errors only to return `None`/`0.0`/`{}`. Define small, typed domain exceptions carrying actionable context (file, sheet, cell reference).
3. **No hallucinated library APIs.** Before calling an unfamiliar method on `mcp`, `openpyxl`, `python-pptx`, `xlcalculator`, or `pydantic`, confirm it against the installed package (`python -c "import ...; help(...)"`) or `.references/repos/`.
4. **No fake fallbacks or hardcoded sample numbers.** Production code under `src/officepilot/` must never contain canned financial values or dummy slide data just to satisfy a test.
5. **Strict typing, zero dead code.** Pass `uv run mypy src` with `strict = true`. Remove unused imports, dead branches, and speculative parameters.
6. **High-signal comments only.** Do not restate the line of code below (`# increment counter`). Comment only non-obvious invariants, OOXML quirks, accounting rules, or security constraints.
7. **Focused functions.** Keep functions readable and cohesive, using `pathlib.Path`, dataclasses/Pydantic v2 models, and `Decimal` where precision matters.
8. **Respect `pyproject.toml` gates.** Run `uv run ruff check src tests` (rules `E, F, I, UP, B, S, SIM`) and fix findings cleanly without blanket `# noqa` ignores.
