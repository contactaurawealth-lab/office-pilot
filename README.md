# OfficePilot: Excel to PowerPoint Financial Report Compiler & MCP Server

[![MIT License](https://img.shields.io/badge/license-MIT-1B365D.svg?style=flat-square)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-1B365D.svg?style=flat-square)](pyproject.toml)
[![Live Audit Demo](https://img.shields.io/badge/live_demo-GitHub_Pages-1E6F4E.svg?style=flat-square)](https://contactaurawealth-lab.github.io/office-pilot/)

OfficePilot is a local-first Python 3.11+ CLI and MCP server that compiles Excel financial models (`.xlsx`) into editable PowerPoint board decks (`.pptx`) with cell-level provenance, fail-closed accounting tie-out validation, and offline HTML/JSON audit reports.

Live browser demo: [GitHub Pages Audit Demo](https://contactaurawealth-lab.github.io/office-pilot/).

## Requirements

- Python `3.11+`
- [`uv`](https://docs.astral.sh/uv/)
- Optional: LibreOffice (`soffice`) for PDF preview export, or Windows + Microsoft Excel (`uv sync --extra windows-com`) for Excel COM recalculation

## Installation

```bash
git clone https://github.com/contactaurawealth-lab/office-pilot.git
cd office-pilot
uv sync --all-extras
```

## Configuration

OfficePilot requires no API keys or cloud accounts. To sandbox MCP workbook reads and artifact writes, set `OFFICEPILOT_ALLOWED_ROOT` or pass `--allowed-root <dir>`. Custom tab names, row labels, currencies, and scales live in a user-edited JSON mapping file passed via `--mapping <file>`.

## Quick start

Run the bundled clean vs. broken demo:

```bash
uv run officepilot demo --output-dir ./officepilot_demo
```

Compile your own model:

```bash
uv run officepilot compile model.xlsx --mapping mapping.json --output-dir ./out
```

Workbooks with validation blockers refuse compilation unless you pass `--allow-blocked --override-reason "..."`, which stamps a crimson draft banner on every slide and records the override in `_audit.json` and `_audit.html`.

## What is checked

Checks that cannot run block compilation instead of passing silently.

| Check | Behavior |
| --- | --- |
| Statement tabs & rows | Resolves `IS`, `BS`, `CF`, `KPI_Summary` via `sheet_roles` or aliases (`Balance Sheet`, `P&L`, `Cash Flows`). Missing/ambiguous tabs or labels block. |
| Accounting tie-outs | Verifies `Total Assets == Total Liabilities + Total Equity`, CF-to-BS cash tie-out, and cross-statement period alignment (`0.01` tolerance). |
| KPI summary reconciliation | Reconciles every `KPI_Summary` metric to `IS`/`BS`/`CF` per period. Mismatches and untraceable KPIs block. |
| Recalculation & cache | Checks XML caches against `xlcalculator` (or optional `libreoffice`/`excel_com`). Stale caches and unverified formulas block by default. |
| Formula integrity | Blocks hardcoded overrides in formula rows (`>= 2` periods) and peer-pattern drift (`>= 3` periods); warns when `< 3` periods skip drift checks. |
| Errors & external links | Blocks `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`, `#SPILL!`, `#CALC!`, and `[Other.xlsx]` links. |
| Units, periods & mapping | Requires explicit `USD`/`INR`/`EUR` and `RAW`/`THOUSANDS`/`LAKHS`/`MILLIONS`/`CRORES`; parses `Q3-26`, `Sep-26`, `FY26A`, `FY27E`, and Excel dates chronologically; uses `%` number format for scale (`250%` passes when formatted); blocks unconfirmed guesses. |

KPI scorecards paginate at 9 cards/slide, statement tables at 6 periods/slide, and lineage ledgers at 10 rows/slide with dynamic `i / total` page counts.

## What is not checked

- Accounting policy compliance (GAAP/IFRS) or external bank balances.
- Excel dynamic array functions (`XLOOKUP`, `LET`, `LAMBDA`, `FILTER`, `UNIQUE`, `SORT`, `SEQUENCE`); `xlcalculator` leaves them unverified and blocks unless recalculated via LibreOffice or Excel COM.
- Macros (`.xlsm`/`.xlsb`, `vbaProject.bin`) or encrypted workbooks, which are rejected on ingest.

## MCP server setup

Exposes 4 `stdio` tools: `inspect_workbook`, `lock_kpi_mapping`, `validate_workbook`, and `compile_board_deck`.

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

## Testing

```bash
uv run pytest -v
uv run ruff check src tests samples
uv run mypy src
uv run bandit -r src
```

## Security

Local execution only, with zero telemetry or external CDNs. Ingest blocks path traversal, symlinks outside `--allowed-root`, ZIP bombs, embedded VBA, and XXE via `defusedxml`. HTML reports use Jinja2 autoescaping and a `default-src 'none'` CSP. See [SECURITY.md](SECURITY.md).

## Changelog

See [CHANGELOG.md](CHANGELOG.md).

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

MIT License. See [LICENSE](LICENSE) and [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
