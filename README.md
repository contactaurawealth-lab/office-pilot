# OfficePilot

[![MIT License](https://img.shields.io/badge/license-MIT-1B365D.svg?style=flat-square)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-1B365D.svg?style=flat-square)](pyproject.toml)
[![Live Audit Demo](https://img.shields.io/badge/live_demo-GitHub_Pages-1E6F4E.svg?style=flat-square)](https://contactaurawealth-lab.github.io/office-pilot/)

OfficePilot reads Excel financial models (`.xlsx`), runs fail-closed validation against independent recalculation, compiles an editable PowerPoint board deck (`.pptx`) with native charts and paginated KPI/lineage slides, and writes offline HTML/JSON provenance reports.

Browser demo: **[Live Audit Demo on GitHub Pages](https://contactaurawealth-lab.github.io/office-pilot/)** (passing clean sample and blocked broken sample).

## Requirements

- Python `3.11+`
- [`uv`](https://docs.astral.sh/uv/) for source installs and running tests
- Optional: LibreOffice (`soffice`) for PDF preview export, or Windows + Microsoft Excel (`uv sync --extra windows-com`) for Excel COM recalculation

## Installation

```bash
git clone https://github.com/contactaurawealth-lab/office-pilot.git
cd office-pilot
uv sync --all-extras
```

## Quick start

Run the bundled clean vs. broken demo from any directory:

```bash
uv run officepilot demo --output-dir ./officepilot_demo
```

Compile your own workbook with an optional user-edited JSON mapping file:

```bash
uv run officepilot compile path/to/model.xlsx \
  --mapping path/to/mapping.json \
  --output-dir ./out \
  --title "FY27E Board Review"
```

Pass `--allow-blocked --override-reason "..."` only when you intentionally need a watermarked draft. Overrides stamp a crimson warning banner across every slide, persist `override_applied: true` and `override_reason` in `_audit.json`, and display an override alert banner in `_audit.html`.

## What is checked (fail closed)

Checks that cannot run block compilation instead of passing silently.

| Check | Category | Behavior |
| --- | --- | --- |
| Required statement tabs | `ACCOUNTING_TIEOUT` | Resolves `IS`, `BS`, `CF`, and `KPI_Summary` via `sheet_roles` mapping or unambiguous aliases (e.g., `Balance Sheet`, `P&L`, `Cash Flows`). Blocks missing or ambiguous statements. |
| Balance Sheet tie-out | `ACCOUNTING_TIEOUT` | Checks `Total Assets == Total Liabilities + Total Equity` (tolerance `0.01`) per period. Blocks missing or unmatched row labels and non-numeric cells. |
| CF-to-BS cash tie-out | `ACCOUNTING_TIEOUT` | Joins CF Ending Cash and BS Cash strictly by canonical period key (never column position). Blocks missing rows, unmatched periods, and zero overlap. |
| Cross-statement period alignment | `ACCOUNTING_TIEOUT` | Flags any period present on one statement (`IS`/`BS`/`CF`) but missing on another as a blocker. |
| KPI summary reconciliation | `ACCOUNTING_TIEOUT` | Reconciles every `KPI_Summary` metric against `IS`/`BS`/`CF` per period by label match or intra-workbook statement formula. Blocks mismatches and untraceable KPIs. |
| Formula recalculation & cache | `CACHE_FRESHNESS` | Compares XML cached values against `xlcalculator` (or optional `libreoffice`/`excel_com`). Blocks stale caches AND blocks unverified formulas by default (`allow_unverified_formulas: false`). |
| Formula row integrity | `FORMULA_INTEGRITY` | Detects hardcoded numeric overrides in formula rows with `>= 2` periods and peer-pattern drift (such as shrunk `SUM` ranges) with `>= 3` periods. Warns explicitly when `< 3` periods prevent peer-pattern checks. |
| Spreadsheet error cells | `ERROR_CELLS` | Blocks `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`, `#SPILL!`, and `#CALC!`. |
| External workbook links | `EXTERNAL_LINKS` | Scans XML relationships (`defusedxml`) and formulas for `[Other.xlsx]` references and blocks them. |
| Currency, scale & percent units | `UNIT_CONSISTENCY` | Requires explicit, non-conflicting currency (`USD`, `INR`, `EUR`) and scale (`RAW`, `THOUSANDS`, `LAKHS`, `MILLIONS`, `CRORES`). Uses Excel `%` number format to distinguish real `250%` growth (`2.5` formatted `0.0%`) from unformatted whole numbers (`24.5`). |
| Mapping confirmation | `MAPPING_COMPLETENESS` | Blocks locking or compiling when auto-drafted guesses (`guessed_fields`) have not been confirmed (`confirmed: true`). |
| Hidden sources | `HIDDEN_DATA` | Warns when mapped KPIs read from hidden sheets, rows, or columns. |

## What is NOT checked

- **Audit assurance / GAAP/IFRS compliance:** OfficePilot verifies arithmetic consistency and formula provenance inside the workbook, not accounting policy judgment, revenue recognition, or external bank balances.
- **Excel dynamic array / newer functions:** `xlcalculator` cannot evaluate `XLOOKUP`, `LET`, `LAMBDA`, `FILTER`, `UNIQUE`, `SORT`, or `SEQUENCE`. Those cells stay `CACHED_UNVERIFIED` and block by default unless recalculated via LibreOffice or Excel COM.
- **Multi-sheet visual/PDF fidelity on Linux:** Geometry overlap and text-overflow checks run deterministically in Python, but LibreOffice PDF rendering is optional and skipped when `soffice` is not installed.
- **Macros or encrypted workbooks:** `.xlsm`, `.xlsb`, `.xltm`, embedded `vbaProject.bin`, and password-protected files are rejected outright.

## Supported layouts and formats

- **Statement tabs:** Standard names (`KPI_Summary`, `IS`, `BS`, `CF`), common aliases (`Income Statement`, `P&L`, `Profit & Loss`, `Balance Sheet`, `Statement of Financial Position`, `Cash Flow`, `Cash Flows`, `Summary`), or any custom tab declared in `mapping.json` (`sheet_roles`).
- **Row labels:** Canonical labels (including `Total Shareholder Equity` / `Total Stockholders' Equity`) or custom row names declared in `mapping.json` (`row_labels`).
- **Period headers (ordered chronologically and joined by canonical key):** `Q3 2026`, `Q3-26`, `2026 Q3`, `Q3FY26`, `Sep-26`, `September 2026`, `2026-09`, `FY26A`, `FY27E`, `FY2026`, `2026`, and real Excel date cells.
- **Currencies & scales:** `USD` (`$`), `INR` (`₹`), `EUR` (`€`) in `RAW`, `THOUSANDS`, `LAKHS`, `MILLIONS`, or `CRORES`. Never assumes USD millions.
- **Pagination:** Any number of KPIs and periods. KPI scorecards paginate at 9 cards/slide, statement tables at 6 periods/slide, and lineage ledgers at 10 rows/slide with dynamic `i / total` page counts.

## MCP setup

OfficePilot exposes 4 tools over `stdio`:

| Tool | Purpose |
| --- | --- |
| `inspect_workbook` | Security-checks and reads an `.xlsx`, hashes SHA-256, runs initial validation, and returns a draft `KpiMappingManifest` (with `guessed_fields` and `confirmed`). |
| `lock_kpi_mapping` | Verifies SHA-256, duplicate IDs, and confirmation (`confirm_guesses=true` or `confirmed: true`) before locking. |
| `validate_workbook` | Runs all checks above with exact cell coordinates and expected vs. actual values. |
| `compile_board_deck` | Re-ingests and re-validates, compiles the editable `.pptx`, emits `_audit.json` and `_audit.html` (recording `override_reason` when overridden), and runs layout QA. |

```json
{
  "mcpServers": {
    "officepilot": {
      "command": "uv",
      "args": [
        "--directory",
        "/absolute/path/to/office-pilot",
        "run",
        "officepilot",
        "serve",
        "--allowed-root",
        "/absolute/path/to/workbooks"
      ]
    }
  }
}
```

## Verification gates

```bash
uv run pytest -v
uv run ruff check src tests samples
uv run mypy src
uv run bandit -r src
```

## Security

- **Local execution:** Zero cloud uploads, telemetry, or external CDNs.
- **Archive & XML defense:** Rejects `.xlsm`/`.xlsb`, embedded `vbaProject.bin`, ZIP bombs (ratio, entry count, total bytes), file-size cap violations, path traversal, symlinks outside `--allowed-root`, and XXE via `defusedxml`.
- **XSS-safe offline HTML:** Jinja2 autoescaping with `default-src 'none'` CSP and zero `| safe` workbook interpolation.

See [SECURITY.md](SECURITY.md), [CHANGELOG.md](CHANGELOG.md), [CONTRIBUTING.md](CONTRIBUTING.md), and [LICENSE](LICENSE).
