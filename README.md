# OfficePilot

[![MIT License](https://img.shields.io/badge/license-MIT-1B365D.svg?style=flat-square)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-1B365D.svg?style=flat-square)](pyproject.toml)
[![Live Audit Demo](https://img.shields.io/badge/live_demo-GitHub_Pages-1E6F4E.svg?style=flat-square)](https://contactaurawealth-lab.github.io/office-pilot/)

*AI made the deck. OfficePilot proves where the numbers came from.*

OfficePilot is a local-first MCP server and CLI for Python 3.11+. It reads Excel financial models (`.xlsx`), verifies formulas and accounting tie-outs independently, compiles an editable 5-slide PowerPoint board deck (`.pptx`) with native charts, and writes an offline HTML/JSON provenance ledger.

Try the interactive output in your browser: **[Live Audit Demo on GitHub Pages](https://contactaurawealth-lab.github.io/office-pilot/)** (includes both the passing clean report and the blocked broken-model report).

## Requirements

- Python `3.11+`
- [`uv`](https://docs.astral.sh/uv/) (for local source installs and running the test suite)
- Optional: LibreOffice (`soffice`) for PDF preview rendering or Windows + Microsoft Excel (`uv sync --extra windows-com`) for desktop COM recalculation

## Installation

```bash
git clone https://github.com/contactaurawealth-lab/office-pilot.git
cd office-pilot
uv sync --all-extras
```

## Configuration

OfficePilot runs with zero external API keys or network calls. To sandbox workbook reads and artifact writes under MCP, pass `--allowed-root <dir>` or set the `OFFICEPILOT_ALLOWED_ROOT` environment variable.

## Quick start

Run the demo from any directory (both sample workbooks are bundled inside the package):

```bash
uv run officepilot demo --output-dir ./officepilot_demo
```

Generated artifacts:

- `./officepilot_demo/clean/acme_q3_2026_board_deck.pptx`: 5-slide editable board deck with native charts, hairline tables, and cell-lineage footers.
- `./officepilot_demo/clean/acme_q3_2026_board_deck_audit.html`: offline provenance dashboard with search, slide/origin filters, and click-to-copy citations.
- `./officepilot_demo/broken_override/acme_q3_2026_draft_override.pptx`: draft compiled with explicit override showing the crimson warning banner on every slide.

Compile your own workbook directly from the terminal:

```bash
uv run officepilot compile path/to/model.xlsx --output-dir ./out --title "Q3 2026 Board Pack"
```

## What it catches

`officepilot demo` checks `acme_q3_2026_clean.xlsx` (`0` blockers, `59` cell-lineage entries) and refuses `acme_q3_2026_broken.xlsx` (`7` blockers) unless override mode is requested:

| Check | Category | Example caught in `broken.xlsx` |
| --- | --- | --- |
| Balance Sheet imbalance | `ACCOUNTING_TIEOUT` | `BS!E10`: Assets `$200.50M` != Liab + Equity `$196.00M` (`+$4.50M`) |
| CF-to-BS cash tie-out break | `ACCOUNTING_TIEOUT` | `CF!E14` Ending Cash `$69.80M` != `BS!E5` Cash `$71.00M` (`-$1.20M`) |
| Stale XML cached value | `CACHE_FRESHNESS` | `IS!E7` formula `=E5-E6`: cached `87.0` vs. recalculated `85.0` |
| Hardcoded override in formula row | `FORMULA_INTEGRITY` | `IS!E14` literal `34.8` breaks peer formulas `B14:D14` |
| Formula error token | `ERROR_CELLS` | `IS!E20` and `KPI_Summary!B9` evaluate to `#DIV/0!` |
| External workbook link | `EXTERNAL_LINKS` | `KPI_Summary!B15` references `[ExternalBudget2026.xlsx]Sheet1!B4` |

It also flags formula-pattern drift (such as `=1/0` or shrunk `SUM` ranges), empty/text KPIs without coercing to `0.0`, `$K` vs. `$M` or percentage scale drift, and hidden sheets/rows/columns.

## MCP setup

OfficePilot exposes 4 tools over `stdio`:

| Tool | Purpose |
| --- | --- |
| `inspect_workbook` | Security-checks and reads an `.xlsx`, hashes SHA-256, runs initial validation, and proposes a draft `KpiMappingManifest`. |
| `lock_kpi_mapping` | Verifies workbook SHA-256 and duplicate IDs, returning a locked manifest required for compilation. |
| `validate_workbook` | Runs accounting tie-out, cache freshness, formula integrity, error, link, and unit checks with exact cell coordinates. |
| `compile_board_deck` | Re-ingests and re-validates, compiles the 5-slide editable `.pptx`, emits `_audit.json` and `_audit.html`, and runs layout QA. |

Standard config for Claude Desktop (`claude_desktop_config.json`), Claude Code (`.mcp.json`), and Cursor (`.cursor/mcp.json`):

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

On Windows with Microsoft Excel installed, opt into live desktop recalculation (`recalc_engine="excel_com"`) after installing `uv sync --extra windows-com`.

## Architecture

```text
.xlsx workbook
   -> Ingest & Security Gate (path sandbox, ZIP-bomb/VBA check, defusedxml scan, SHA-256)
   -> Dual-Pass Loader & Recalc (openpyxl formulas + caches vs. xlcalculator / soffice / excel_com)
   -> Financial Validator (tie-outs, stale cache, formula integrity, errors, links, units)
   -> Editable PPTX Compiler (5 slides, native charts/tables, lineage footers, layout guard)
   -> Standalone Audit Artifacts (_audit.json + offline CSP-locked _audit.html)
```

## Testing

```bash
uv run pytest -v
uv run ruff check src tests samples
uv run mypy src
uv run bandit -r src
```

## Security

- **Local execution:** Zero cloud uploads, telemetry, or external CDNs.
- **Macro and archive defense:** Blocks `.xlsm`/`.xlsb`, embedded `vbaProject.bin`, ZIP bombs, path traversal, and XXE via `defusedxml`.
- **Sandboxed MCP I/O:** Enforces `--allowed-root` / `OFFICEPILOT_ALLOWED_ROOT` across reads and writes and blocks `deck_filename` traversal.
- **XSS-safe offline HTML:** Jinja2 autoescaping enabled with `default-src 'none'` CSP and zero `| safe` workbook interpolation.

See [SECURITY.md](SECURITY.md) for the full threat model and reporting process.

## Changelog

See [CHANGELOG.md](CHANGELOG.md).

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

MIT License. See [LICENSE](LICENSE) and [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
