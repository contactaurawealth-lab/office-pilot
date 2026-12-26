# OfficePilot

*AI made the deck. OfficePilot proves where the numbers came from.*

OfficePilot is an open-source, local-first MCP financial reporting compiler. It reads Excel financial models (`.xlsx`), verifies formulas and accounting tie-outs independently, compiles an editable 5-slide PowerPoint board deck (`.pptx`) with native charts and tables, and writes a standalone offline HTML/JSON audit report linking every reported figure back to its exact worksheet and cell address.

## Why It Exists

Generic Office automation tools fail finance teams in three predictable ways:

- **Stale cached values pass silently:** `openpyxl(data_only=True)` returns whatever Excel last saved, not necessarily what the formula evaluates to today. OfficePilot recalculates independently and separates `FORMULA_VERIFIED` from `FORMULA_CACHE_MISMATCH` and `FORMULA_CACHED_UNVERIFIED`.
- **Last-minute manual overrides hide in formula rows:** A single hardcoded `34.8` sitting next to `=C12+C13` and `=D12+D13` breaks model auditability. OfficePilot flags both hardcoded overrides and shrunk `SUM` ranges as blockers.
- **Screenshots replace editable deliverables:** Finance reviewers need native PowerPoint charts and tables backed by cell-level citations, not flat images with no lineage.

## What It Catches Out of the Box

Running `officepilot demo` tests both `samples/acme_q3_2026_clean.xlsx` (passes with `0` blockers) and `samples/acme_q3_2026_broken.xlsx` (blocked by default with exact cell coordinates):

| Check | Category | Example Caught in `broken.xlsx` |
| --- | --- | --- |
| Balance Sheet imbalance | `ACCOUNTING_TIEOUT` | `BS!E10`: Assets `$200.50M` != Liab + Equity `$196.00M` (`+$4.50M`) |
| CF-to-BS cash tie-out break | `ACCOUNTING_TIEOUT` | `CF!E14` Ending Cash `$69.80M` != `BS!E5` Cash `$71.00M` (`-$1.20M`) |
| Stale XML cached value | `CACHE_FRESHNESS` | `IS!E7` formula `=E5-E6`: cached `87.0` vs. recalculated `85.0` |
| Hardcoded override in formula row | `FORMULA_INTEGRITY` | `IS!E14` literal `34.8` breaks peer formulas `B14`, `C14`, `D14` |
| Formula error token | `ERROR_CELLS` | `IS!E20` and `KPI_Summary!B9` evaluate to `#DIV/0!` |
| External workbook link | `EXTERNAL_LINKS` | `KPI_Summary!B15` references `[ExternalBudget2026.xlsx]Sheet1!B4` |

*(It also flags formula-pattern drift such as `=1/0` or shrunk `SUM` ranges, empty/text KPIs without coercing to `0.0`, `$K` vs. `$M` or percentage scale drift, and hidden sheets/rows/columns.)*

## 10-Second Quickstart

Requires Python `3.11+` and [`uv`](https://docs.astral.sh/uv/).

```bash
git clone https://github.com/contactaurawealth-lab/office-pilot.git
cd office-pilot
uv sync --all-extras
uv run officepilot demo --output-dir ./officepilot_demo
```

Open the generated files:

- `./officepilot_demo/clean/acme_q3_2026_board_deck.pptx` — 5-slide editable board deck with native charts, hairline tables, and cell-lineage footers
- `./officepilot_demo/clean/acme_q3_2026_board_deck_audit.html` — standalone offline provenance dashboard with search, slide/origin filters, and click-to-copy cell citations
- `./officepilot_demo/broken_override/acme_q3_2026_draft_override.pptx` — draft compiled with explicit override showing the crimson warning banner on every slide

To compile your own workbook directly from the terminal:

```bash
uv run officepilot compile path/to/model.xlsx --output-dir ./out --title "Q3 2026 Board Pack"
```

## Plug Into Your AI Agent (MCP Setup)

OfficePilot runs over `stdio` with 4 focused tools:

| Tool | Purpose |
| --- | --- |
| `inspect_workbook` | Security-checks and reads an `.xlsx`, hashes SHA-256, runs initial validation, and proposes a draft `KpiMappingManifest`. |
| `lock_kpi_mapping` | Verifies workbook SHA-256 and duplicate IDs, returning a locked manifest required for compilation. |
| `validate_workbook` | Runs all accounting tie-out, cache freshness, formula integrity, error, link, and unit checks with exact cell coordinates. |
| `compile_board_deck` | Re-ingests and re-validates, compiles the 5-slide editable `.pptx`, emits `_audit.json` / `_audit.html`, and runs layout QA. |

Add to **Claude Desktop** (`claude_desktop_config.json`), **Claude Code** (`.mcp.json`), or **Cursor** (`.cursor/mcp.json`):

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

### Optional Windows Excel COM Recalculation

On Windows with Microsoft Excel installed, you can opt into live desktop recalculation (`recalc_engine="excel_com"`):

```bash
uv sync --extra windows-com
```

Default headless mode uses `xlcalculator` cross-platform on macOS, Linux, and Windows (with optional LibreOffice `soffice` support).

## Architecture

```text
.xlsx workbook
   -> Ingest & Security Gate (path sandbox, ZIP-bomb/VBA check, defusedxml scan, SHA-256)
   -> Dual-Pass Loader & Recalc (openpyxl formulas + caches vs. xlcalculator / soffice / excel_com)
   -> Financial Validator (tie-outs, stale cache, formula integrity, errors, links, units)
   -> Editable PPTX Compiler (5 slides, native charts/tables, lineage footers, layout guard)
   -> Standalone Audit Artifacts (_audit.json + offline CSP-locked _audit.html)
```

## Security & Trust Boundaries

- **100% local execution:** Zero cloud uploads, telemetry, or external CDNs.
- **Macro & archive defense:** Blocks `.xlsm`/`.xlsb`, embedded `vbaProject.bin`, ZIP bombs, path traversal, and XXE via `defusedxml`.
- **Sandboxed MCP I/O:** Enforces `--allowed-root` / `OFFICEPILOT_ALLOWED_ROOT` across reads and writes and blocks `deck_filename` traversal.
- **XSS-safe offline audit HTML:** Jinja2 autoescaping enabled with `default-src 'none'` CSP and zero `| safe` workbook interpolation.

See [SECURITY.md](SECURITY.md) for the full threat model and reporting process.

## Credits & License

MIT License. See [LICENSE](LICENSE), [CONTRIBUTING.md](CONTRIBUTING.md), [CHANGELOG.md](CHANGELOG.md), and [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
