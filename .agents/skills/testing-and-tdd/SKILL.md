---
name: testing-and-tdd
description: Enforce Red-Green-Refactor TDD, systematic root-cause debugging, real Excel/PPTX fixtures, hypothesis property tests, and fresh verification-gate output for OfficePilot.
---

# Testing and TDD

Synthesized from `obra/superpowers` (`test-driven-development`, `systematic-debugging`, `verification-before-completion`) for OfficePilot.

## 1. Red-Green-Refactor (No Production Code Without a Failing Test First)

- **RED:** Write one minimal test for the next validator, parser, compiler rule, or MCP tool contract. Run it and confirm it fails *for the expected reason* (not an import typo).
- **GREEN:** Write the minimal production code required to pass that test.
- **REFACTOR:** Clean up duplication and tighten types while staying green.
- **Regression tests:** When fixing a bug, write a failing test reproducing the exact symptom before changing production code.

## 2. No Mock Theatre

- Test ingestion and validation against real `.xlsx` files built via `openpyxl` covering both `clean` models and `broken` models (stale cache, formula error, hardcoded override, merged header, hidden sheet, unit mismatch).
- Test slide compilation by reopening the generated `.pptx` with `python-pptx` and inspecting real slide shapes, native chart series/data, text frames, margins, and provenance footers.
- Test the HTML audit report by inspecting rendered HTML (including escaping of malicious `<script>` cell payloads) and MCP tools via the SDK's in-memory client.
- Reserve mocks strictly for unreachable external boundaries (never mock the parser or validator you are testing).

## 3. Property-Based Testing with Hypothesis

Use `hypothesis` for pure mathematical and parsing logic:
- A1 cell-reference and range parsing / formatting round-trips
- Unit scaling (`$K`, `$M`, `%`) and sign conversions
- `Decimal` rounding and accounting tie-out tolerance invariants

## 4. Systematic Debugging

Before proposing any fix for a test failure or unexpected output:
1. Read the full error message, traceback, and line numbers.
2. Reproduce reliably with the smallest failing input.
3. Trace the data flow across boundaries (`.xlsx` XML -> ingest model -> validator -> compiler -> `.pptx`/HTML) to isolate where the bad value originated.
4. Fix at the root cause, never by widening tolerances or swallowing exceptions.

## 5. Verification Before Completion

**No completion claims without fresh verification output in the current turn.**

Never say "should pass", "looks good", or "phase complete" based on memory or partial runs. Execute and read full output + exit codes for:

```bash
uv run pytest -v
uv run ruff check src tests
uv run mypy src
uv run bandit -r src
```

Report actual pass/fail counts and any skipped checks plainly.
