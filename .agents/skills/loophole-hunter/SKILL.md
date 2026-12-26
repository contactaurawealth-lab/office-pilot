---
name: loophole-hunter
description: Mandatory pre-completion adversarial audit checklist for financial reporting accuracy, formula provenance, edge cases, and atomic artifact writes in OfficePilot.
---

# Loophole Hunter

Run this adversarial audit before signing off on Phases 1, 2, 3, and 4. Assume the input workbook is messy, subtly broken, or actively misleading. For every item below, cite the code path or test that blocks the failure mode—or fix the gap before completion.

## Financial & Provenance Loopholes

1. **Stale XML cached values vs. recalculated values**
   - `openpyxl(..., data_only=True)` returns the last saved Excel cache, which may be stale or `None` (especially when written by openpyxl/scripts).
   - Never label an unverified cached value as `FORMULA_VERIFIED`. Distinguish `CACHED_ONLY`, `RECALCULATED`, `HARDCODED`, and `UNAVAILABLE`.
2. **Silent `None`, blank, or text coercion to `0.0`**
   - Missing cells, `"N/A"`, `"-"`, or `"TBD"` must never silently become `0.0` in a KPI, chart, or tie-out. Flag or raise explicitly with the cell reference.
3. **Hidden sheets, hidden rows/columns, and merged cells**
   - Check `sheet_state != "visible"`, `row_dimensions[r].hidden`, `column_dimensions[c].hidden`, and `ws.merged_cells.ranges`.
   - Ensure merged-cell lookups do not shift column indices or read `None` for non-anchor cells without resolving the anchor.
4. **Unit-scale drift and sign conventions**
   - Detect mixed `$K` vs `$M`, `0.15` vs `15` for percentages, and inconsistent sign conventions (e.g., CapEx/expenses positive in one tab and negative in another).
   - Never blend scales without explicit normalization and unit labels on the slide and audit report.
5. **Floating-point rounding vs. accounting tie-out**
   - Avoid naive exact float equality (`==`) for penny tie-outs, and avoid overly loose tolerances that hide real errors.
   - Use `Decimal` or explicit accounting tolerance (e.g., `1e-2` in reported units, documented in the finding) and flag rounding plugs.
6. **Formula-row inconsistency**
   - Detect hardcoded numeric overrides sitting inside a row of formulas (`=SUM(...)`, `=B5-B6`).
   - Detect shrunk or shifted `SUM` ranges (e.g., `=SUM(B2:B10)` missing row 11 next to siblings summing `B2:B11`).
7. **Spreadsheet errors and external links slipping onto slides**
   - Catch `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`, and external workbook references (`[Other.xlsx]Sheet1!A1`) during validation. None may silently render on a slide.
8. **Partial or corrupt output writes**
   - If `.pptx` or `.html` compilation raises mid-way, no truncated artifact may remain at the target path. Write to a temp file in the destination directory and atomically replace via `os.replace()`.

## Reporting Format

At phase sign-off, list each applicable checklist item as `PASS` (with test/file evidence), `N/A` (with reason why this phase does not touch it), or `FIXED` (with summary of what broke and the regression test added).
