# OfficePilot: Excel to PowerPoint Financial Report Compiler & MCP Server

[![MIT License](https://img.shields.io/badge/license-MIT-1B365D.svg?style=flat-square)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-1B365D.svg?style=flat-square)](pyproject.toml)
[![Live Audit Demo](https://img.shields.io/badge/live_demo-GitHub_Pages-1E6F4E.svg?style=flat-square)](https://contactaurawealth-lab.github.io/office-pilot/)

Moving Excel financial models into board decks breaks silently when cached values go stale, formula rows get overwritten, or summary tabs drift from primary statements. OfficePilot builds editable PowerPoint decks from `.xlsx` models for finance analysts and developers, blocking compilation on failed checks and tracing every number back to its source cell.

**Live output demo:** [GitHub Pages Audit Demo](https://contactaurawealth-lab.github.io/office-pilot/) ([passing report](docs/demo/clean_audit.html) | [blocked report](docs/demo/broken_audit.html)).

## How OfficePilot works

OfficePilot reads each `.xlsx` workbook twice (formulas and saved XML cached values), runs an independent recalculation pass, validates accounting consistency and formula integrity fail-closed, and compiles an editable widescreen `.pptx` deck alongside standalone HTML and JSON audit artifacts.

```mermaid
flowchart LR
    A["Excel Model (.xlsx)"] --> B["Security & Archive Gate\n(path sandbox, ZIP limits,\nno VBA, defusedxml, SHA-256)"]
    B --> C["Dual-Pass Ingest\n(formulas + XML caches)"]
    C --> D["Independent Recalc\n(xlcalculator | libreoffice | excel_com)"]
    D --> E["Fail-Closed Validator\n(tie-outs, KPIs, periods, units)"]
    E -->|0 blockers| F["Editable PPTX Compiler\n(native charts, tables, pagination)"]
    E -->|Blockers, no override| G["Refused\n(CompilationBlockedError)"]
    E -->|Explicit override| H["Watermarked Draft PPTX\n(crimson banner + audit trail)"]
    F --> I["Audit Artifacts\n(_audit.json + offline _audit.html)"]
    H --> I
```

## Features and verified capabilities

- **Fail-closed financial validation:** Missing required statement tabs, unmatched row labels, misaligned periods, untraceable summary KPIs, and unverified formulas block compilation instead of passing silently.
- **Cell-level provenance:** Every rendered KPI, chart point, and statement table cell records its source worksheet, cell coordinate, raw formula, cached value, recalculated value, and verification origin (`FORMULA_VERIFIED`, `FORMULA_CACHED_UNVERIFIED`, `FORMULA_CACHE_MISMATCH`, `CONSTANT_HARDCODED`, `EXTERNAL_LINK`, `ERROR_CELL`, `EMPTY`).
- **Native editable PowerPoint output:** Generates editable `python-pptx` tables and native charts (never rasterized chart screenshots) with deterministic geometry checks for bounds, overlaps, and text overflow.
- **User-editable mapping manifest:** A JSON manifest (`--mapping mapping.json`) binds `sheet_roles`, `row_labels`, `period_header_rows`, `currency`, `scale`, `report_title`, KPIs, and charts. Validator and compiler share the same mapping. Auto-drafted guesses require explicit confirmation (`confirmed: true`) before locking or compiling.
- **Explicit units and period joining:** Supports `USD`, `INR`, and `EUR` across `RAW`, `THOUSANDS`, `LAKHS`, `MILLIONS`, and `CRORES`. Never assumes USD millions. Parses common period headers (`Q3 2026`, `Q3-26`, `2026 Q3`, `Q3FY26`, `Sep-26`, `September 2026`, `2026-09`, `FY26A`, `FY27E`, and Excel date cells), sorts chronologically, and joins sheets strictly by canonical period key.
- **Dynamic pagination:** Paginates KPI scorecards (9 cards/slide), statement tables (6 periods/slide), and lineage ledgers (10 rows/slide) with dynamic `i / total` page numbers. Does not silently truncate KPIs past the first 8 or 9.
- **Local MCP server and CLI:** Ships both a standalone CLI (`demo`, `compile`, `serve`) and a 4-tool FastMCP `stdio` server (`inspect_workbook`, `lock_kpi_mapping`, `validate_workbook`, `compile_board_deck`).

## Conventional vs. OfficePilot workflow

| Step | Manual copy/paste & static templates | Basic Excel-to-PPTX scripts | OfficePilot |
| --- | --- | --- | --- |
| Pull latest numbers | Copy/paste ranges across sheets and slides | Reads saved values blindly (trusts stale XML caches) | Dual-pass reads `.xlsx` formulas and saved XML caches directly |
| Catch broken model links | Spot-check totals by eye before meetings | Rarely checks accounting equations or row overrides | Blocks on BS imbalance, CF-to-BS cash break, KPI mismatch, stale cache, `#REF!`/`#DIV/0!`, and external links |
| Align periods across tabs | Eyeball column positions across IS, BS, and CF | Often indexes sheets by column number | Joins every statement strictly by canonical period key and blocks misaligned period sets |
| Document cell sources | Build footnotes by hand or omit citations | Usually drops provenance after export | Emits visible source footers on every slide plus searchable `_audit.html` and `_audit.json` |
| Regenerate after model edits | Re-paste tables, charts, and footnotes | Re-runs with no check against stale mappings | SHA-256 locks manifest to workbook; changes require re-locking |
| Draft with known errors | Informal verbal caveat or manual "DRAFT" label | Emits deck with wrong numbers looking finished | Refuses compilation by default; explicit override stamps a crimson banner on every slide and logs `override_reason` |

*OfficePilot does not publish unmeasured time-savings percentages; evaluate workflow speed on your own reporting models.*

## Sample input and output

Two synthetic 3-statement workbooks are bundled in both `samples/` and the installed package (`src/officepilot/samples/`), generated by [samples/generate_samples.py](samples/generate_samples.py):

- **`acme_q3_2026_clean.xlsx`:** Reconciled 4-period model (`KPI_Summary`, `IS`, `BS`, `CF`). Passes validation with `0` blockers and produces an editable 5-slide board deck with all 9 KPIs rendered and traced.
- **`acme_q3_2026_broken.xlsx`:** Same base model with 6 injected defects:
  1. Balance Sheet imbalance (`BS!E10` PP&E `+4.5M`)
  2. Stale XML cached value (`IS!E7` formula `=E5-E6` evaluates to `85.0`, cached `87.0`)
  3. Hardcoded override in formula row (`IS!E14` literal `34.8`)
  4. Formula error (`IS!E20` and `KPI_Summary!B9` evaluate to `#DIV/0!`)
  5. External workbook link (`KPI_Summary!B15` referencing `[ExternalBudget2026.xlsx]Sheet1!B4`)
  6. CF-to-BS cash tie-out break (`CF!E14` Ending Cash `69.8` vs. `BS!E5` Cash `71.0`)

## Installation requirements

- **Python:** `3.11+` (`3.11` and `3.12` targeted in [pyproject.toml](pyproject.toml))
- **Package manager:** [`uv`](https://docs.astral.sh/uv/) (for local source installs and tests)
- **Core runtime dependencies:** `defusedxml`, `jinja2`, `mcp[cli]`, `openpyxl`, `pydantic`, `python-pptx`, `xlcalculator`
- **Optional:**
  - LibreOffice (`soffice` on `PATH`) for `recalc_engine="libreoffice"` or PDF preview rendering
  - Windows + Microsoft Excel desktop + `uv sync --extra windows-com` (`pywin32`) for `recalc_engine="excel_com"`

## Quickstart guide

### 1. Install from source

```bash
git clone https://github.com/contactaurawealth-lab/office-pilot.git
cd office-pilot
uv sync --all-extras
```

### 2. Run the bundled clean vs. broken demo

```bash
uv run officepilot demo --output-dir ./officepilot_demo
```

Expected output directories:
- `./officepilot_demo/clean/`: `acme_q3_2026_board_deck.pptx`, `_audit.json`, `_audit.html`
- `./officepilot_demo/broken_override/`: `acme_q3_2026_draft_override.pptx` (crimson watermark on every slide), `_audit.json`, `_audit.html`

### 3. Compile your own workbook

```bash
uv run officepilot compile path/to/model.xlsx \
  --output-dir ./out \
  --deck-filename board_deck.pptx \
  --title "FY27E Financial Review"
```

With a user-edited mapping file:

```bash
uv run officepilot compile path/to/model.xlsx \
  --mapping path/to/mapping.json \
  --output-dir ./out
```

Force a watermarked draft when blockers exist (recorded in audit artifacts):

```bash
uv run officepilot compile path/to/model.xlsx \
  --output-dir ./out \
  --allow-blocked \
  --override-reason "Internal review draft approved by finance lead"
```

### 4. Configuration and environment variables

OfficePilot requires no API keys, cloud accounts, or network access.

| Variable / Flag | Purpose |
| --- | --- |
| `OFFICEPILOT_ALLOWED_ROOT` / `--allowed-root <dir>` | Sandboxes MCP workbook reads and artifact writes to the specified directory |
| `--mapping <file>` | Path to user-edited `KpiMappingManifest` JSON (shared by validator and compiler) |
| `--recalc-engine` | Recalculation backend: `xlcalculator` (default), `libreoffice`, `excel_com`, or `none` |
| `--allow-blocked` / `--override-reason` | Permits compiling a blocked workbook as a crimson-watermarked draft with recorded justification |

### 5. Connect as an MCP server

OfficePilot exposes 4 tools over `stdio`:

| Tool | Purpose |
| --- | --- |
| `inspect_workbook` | Runs security checks, hashes SHA-256, executes initial validation, and returns a draft `KpiMappingManifest` (with `guessed_fields` and `confirmed`). |
| `lock_kpi_mapping` | Verifies SHA-256, duplicate IDs, and confirmation (`confirm_guesses=true` or `confirmed: true`) before locking. |
| `validate_workbook` | Runs all financial integrity checks and returns exact cell coordinates and expected vs. actual values. |
| `compile_board_deck` | Re-ingests and re-validates, writes the editable `.pptx`, emits `_audit.json` and `_audit.html`, and runs geometry layout QA. |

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

## Generated PowerPoint and audit artifacts

For a standard 3-statement workbook (up to 9 KPIs and 6 periods), OfficePilot compiles a **5-slide 16:9 widescreen deck** (`13.333" × 7.5"`, `Calibri`, warm alabaster/charcoal/navy palette) and expands automatically via pagination when a model exceeds those counts:

1. **Cover & Validation Certificate:** Report title (derived from period unless overridden), SHA-256 fingerprint, recalculation engine, ingested sheets, and `PASSED` / `OVERRIDE` badge.
2. **Executive KPI Scorecard (9 cards/slide, paginated):** Headline action title built strictly from extracted figures, dynamic reconciliation subtitle (`reconciled` only when BS, CF-cash, and summary checks pass), origin badge, and source cell reference.
3. **Revenue & EBITDA Performance:** Native clustered column chart linked to `IS` ranges, profitability snapshot table, and computed period-delta takeaways.
4. **Financial Statements & Cash Flow Conversion (6 periods/slide, paginated):** Cross-statement summary table joined strictly by canonical period key (marks missing cells `MISSING`) plus native CFO/CapEx/FCF chart.
5. **Data Lineage & Financial Integrity Audit (10 rows/slide, paginated):** Status pills requiring explicit `PASS` checks (shows `FAIL` or `MISSING` if skipped/failed) and a full KPI provenance ledger.

Accompanying audit files written atomically in the output directory:
- **`<deck>_audit.json`:** Machine-readable `AuditManifest` (schema `0.1.0`) containing `workbook_sha256`, `override_applied`, `override_reason`, full `ValidationReport`, and every `SlideLineageEntry`.
- **`<deck>_audit.html`:** Self-contained offline provenance report with search, slide/origin filters, click-to-copy cell citations, layout QA summary, and a crimson override alert banner when `override_applied` is true.

## Financial validation explained

OfficePilot separates checks into distinct categories. Understanding what a `PASS` **does** and **does not** prove is critical for finance teams.

### What OfficePilot checks

| Category | What is verified | Failure behavior |
| --- | --- | --- |
| Statement & label resolution | Resolves `IS`, `BS`, `CF`, and `KPI_Summary` via `sheet_roles` or unambiguous aliases; resolves tie-out rows via `row_labels` or canonical synonyms (including `Total Shareholder Equity` / `Total Stockholders' Equity`). | Missing or ambiguous tabs/labels emit `BLOCKER`. |
| Accounting consistency | Checks `Total Assets == Total Liabilities + Total Equity` (`0.01` tolerance), CF Ending Cash == BS Cash per canonical period, and cross-statement period alignment. | Imbalances, non-numeric cells, missing periods, and zero overlap emit `BLOCKER`. |
| KPI summary reconciliation | Reconciles every `KPI_Summary` metric to `IS`/`BS`/`CF` per period by label match or intra-workbook statement formula. | Mismatches and untraceable summary KPIs emit `BLOCKER`. |
| Formula integrity | Checks hardcoded numeric overrides inside formula rows (`>= 2` periods) and horizontal peer-pattern drift such as shrunk `SUM` ranges (`>= 3` periods). | Overrides and pattern drift emit `BLOCKER`; `< 3` periods emit an explicit `WARNING`. |
| Cache freshness & recalculation | Compares saved XML cached values against independent recalculation (`xlcalculator`, `libreoffice`, or `excel_com`). | Stale caches and unverified formulas (`FORMULA_CACHED_UNVERIFIED`) emit `BLOCKER` by default. |
| Workbook integrity | Scans for Excel error tokens (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`, `#SPILL!`, `#CALC!`) and external workbook links (`[Other.xlsx]`, XML external relationships). | Any match emits `BLOCKER`. |
| Unit & percent consistency | Checks explicit currency (`USD`/`INR`/`EUR`) and scale (`RAW`/`THOUSANDS`/`LAKHS`/`MILLIONS`/`CRORES`), plus `%` number format (allows real `250%` growth when formatted `0.0%`). | Conflicting/unspecified currency or scale and unformatted whole-number percents emit `BLOCKER`. |
| Mapping completeness | Requires `confirmed: true` when auto-drafted fields were guessed. | Unconfirmed guessed mappings emit `BLOCKER`. |
| Hidden sources | Inspects sheet visibility and row/column hidden flags for mapped KPIs. | Emits `WARNING` (does not block). |

### What OfficePilot does NOT prove

- **Source-data accuracy:** OfficePilot cannot verify whether hardcoded inputs match ERP exports, general ledgers, or bank statements.
- **Forecasts, assumptions, or business logic:** A balanced Balance Sheet and clean formula audit do **not** establish that revenue assumptions, depreciation lives, tax rates, or accounting policies are reasonable.
- **GAAP / IFRS compliance or audit assurance:** OfficePilot performs automated internal consistency and provenance checks. It is not a substitute for professional accounting review or statutory audit.

## Security and local-first architecture

OfficePilot runs locally with zero telemetry, cloud uploads, or external CDN requests.

- **Path sandboxing:** Input and output paths resolve via `Path.resolve()`. When `--allowed-root` or `OFFICEPILOT_ALLOWED_ROOT` is set, traversal attempts and symlinks resolving outside that root are rejected. `deck_filename` rejects separators, `..`, and non-`.pptx` extensions.
- **Macro & binary rejection:** Rejects `.xlsm`, `.xltm`, `.xlam`, `.xlsb`, `.xls`, and any ZIP archive containing `vbaProject.bin` even if renamed to `.xlsx`.
- **Archive & XML limits:** Enforces `25 MB` max compressed file size, `500` max ZIP entries, `100 MB` max uncompressed bytes, and `100:1` max compression ratio (above a `256 KB` floor). Rejects encrypted ZIP entries and traversal member names. Parses raw OOXML with `defusedxml`.
- **HTML XSS & CSP:** Renders `_audit.html` with Jinja2 autoescaping (`default=True`, `StrictUndefined`), zero `| safe` workbook interpolation, and CSP header `default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data:;` (inline style/script are used strictly for the offline interactive table filters; no external network origins are allowed).
- **Optional Windows COM lockdown:** `recalc_engine="excel_com"` opens workbooks with `ReadOnly=True`, `UpdateLinks=0`, `DisplayAlerts=False`, `AskToUpdateLinks=False`, `Visible=False`, and `AutomationSecurity=3` (force-disable macros), with cleanup (`Close(SaveChanges=False)`, `Quit()`, `CoUninitialize()`) in `finally:`.
- **Atomic writes:** `.pptx`, `_audit.json`, and `_audit.html` write to temp files in the destination directory and swap via `os.replace()`.
- **Limitations:** Local privacy depends on the MCP host when used via an AI client (tool outputs returned to the host are sent to that client's configured model provider). Local filesystem TOCTOU races between path validation and file open remain outside Python's control.

See [SECURITY.md](SECURITY.md) for the full security policy and vulnerability reporting process.

## Supported workbook structures and calculation engines

### Workbook structures

- **Tab names:** Standard (`KPI_Summary`, `IS`, `BS`, `CF`), common aliases (`Income Statement`, `P&L`, `Profit & Loss`, `Statement of Operations`, `Balance Sheet`, `Statement of Financial Position`, `Cash Flow`, `Cash Flows`, `Statement of Cash Flows`, `Summary`, `KPIs`), or custom tab names via `sheet_roles` in `mapping.json`.
- **Row labels:** Canonical labels (including `Total Shareholder Equity` / `Total Stockholders' Equity`) or custom names via `row_labels` in `mapping.json`.
- **Periods:** `Q3 2026`, `Q3-26`, `2026 Q3`, `Q3FY26`, `Sep-26`, `September 2026`, `2026-09`, `FY26A`, `FY27E`, `FY2026`, `2026`, and Excel `date`/`datetime` cells.
- **Currencies & scales:** `USD` (`$`), `INR` (`₹`), `EUR` (`€`) in `RAW`, `THOUSANDS`, `LAKHS`, `MILLIONS`, or `CRORES`.

### Calculation engines

| Engine | Platform | Behavior & limitations |
| --- | --- | --- |
| `xlcalculator` (default) | Cross-platform | Pure-Python evaluator. Does **not** support `XLOOKUP`, `XMATCH`, `LET`, `LAMBDA`, `FILTER`, `UNIQUE`, `SORT`, or `SEQUENCE`; unsupported cells stay `FORMULA_CACHED_UNVERIFIED` and block by default. |
| `libreoffice` | Cross-platform (requires `soffice`) | Runs `soffice --headless --convert-to xlsx` into a temp directory (`30s` timeout). Handles broader Excel functions; raises `IngestionError` if `soffice` is not on `PATH`. |
| `excel_com` | Windows only (`--extra windows-com` + Excel desktop) | Lazy-imports `pywin32`, runs `CalculateFull()` read-only with macros/links disabled, and cleans up in `finally:`. Not tested on this Linux environment. |
| `none` | Cross-platform | Skips recalculation. Formula cells remain `FORMULA_CACHED_UNVERIFIED` and block validation unless `allow_unverified_formulas: true` is explicitly set in the manifest. |

*Different engines can yield minor floating-point or function-compatibility differences; validation tolerances are `0.01` for currency tie-outs and `1e-4` for percentage ratios.*

## Failure behavior

- **Malformed, macro-enabled, or unsafe archives:** Rejected on ingest with `SecurityError` or `IngestionError` before `openpyxl` opens the file.
- **Validation blockers (no override):** Compilation raises `CompilationBlockedError` and writes **no** `.pptx` file.
- **Explicit override (`--allow-blocked`):** Compiles a watermarked draft with a crimson banner on every slide, `override_applied: true`, and `override_reason` recorded in `_audit.json` and `_audit.html`.
- **Layout collisions or out-of-bounds shapes:** Strict layout guard raises `LayoutViolationError` before replacing the destination `.pptx`.
- **Unverified or failed recalculation:** Cells that `xlcalculator` cannot evaluate stay `FORMULA_CACHED_UNVERIFIED` and block by default unless `allow_unverified_formulas: true` is explicitly set in the manifest.

## Limitations and known constraints

- **No custom PowerPoint template/master loader:** Uses a fixed institutional 16:9 layout (`Calibri`, warm alabaster/navy theme). Slide count expands only via pagination for extra KPIs, periods, or ledger rows.
- **Optional engines untested on Linux:** `libreoffice` and `excel_com` paths exist with unit/guard tests, but live desktop recalculation requires `soffice` or Windows with Excel desktop installed.
- **CI workflow status:** `.github/workflows/ci.yml` exists locally in git history, but requires a GitHub token with the `workflow` OAuth scope to be pushed onto `origin/main`.
- **Single-workbook scope:** External workbook links are blocked rather than resolved offline.

<details>
<summary><strong>Project architecture</strong></summary>

```text
src/officepilot/
  contracts/     Pydantic v2 models (mapping, provenance, validation, audit)
  ingest/        Security gate, cell_ref, periods, sheet_roles, units, recalc,
                 optional win_com, dual-pass workbook loader, auto-draft mapper
  validate/      Fail-closed financial integrity engine
  compiler/      Theme, formatting, narrative, native charts/tables, paginated
                 slide builder, layout geometry guard, atomic PPTX writer
  audit/         Atomic JSON manifest, Jinja2 XSS-safe HTML report, visual QA
  mcp_server/    4-tool FastMCP stdio server & response models
  samples/       Bundled clean & broken sample .xlsx models
  cli.py         CLI entrypoint (serve, demo, compile)
```

</details>

## Testing and quality assurance

```bash
uv run pytest -v
uv run ruff check src tests samples
uv run mypy src
uv run bandit -r src
```

Coding standards configured in [pyproject.toml](pyproject.toml): Python `3.11+`, Ruff (`line-length = 100`, rules `E, F, I, UP, B, S, SIM`), strict `mypy` (`strict = true`), and Bandit (`src/`). Test suites include property-based tests (`hypothesis`), real `.xlsx`/`.pptx` round-trip inspections, adversarial security/XSS tests, layout stress tests, in-memory MCP `ClientSession` tests, and a **17-workbook messy corpus** (`tests/test_messy_corpus.py`) verifying zero false passes.

## Troubleshooting

| Issue | Resolution |
| --- | --- |
| `CompilationBlockedError` | Inspect the listed `check_id` and cell coordinates in the error or `_audit.html`; fix the workbook or pass `--allow-blocked --override-reason "..."` for a watermarked draft. |
| `MappingError: unconfirmed guessed field(s)` | Review `guessed_fields` in the draft JSON mapping, adjust any sheet/row/unit choices, set `"confirmed": true`, and re-run (or pass `confirm_guesses=true` in MCP `lock_kpi_mapping`). |
| `unit_scale_unspecified` / `unit_scale_ambiguous` | Declare explicit `currency` (`USD`/`INR`/`EUR`) and `scale` (`RAW`/`THOUSANDS`/`LAKHS`/`MILLIONS`/`CRORES`) in the workbook header or `mapping.json`. |
| `cache_unverified_formulas` | Re-run with `--recalc-engine libreoffice` (if installed) or `--recalc-engine excel_com` (Windows + Excel) for functions unsupported by `xlcalculator`. |
| `SecurityError: Path escapes allowed root` | Move the workbook inside `--allowed-root` / `OFFICEPILOT_ALLOWED_ROOT` and avoid symlinks pointing outside it. |
| `test_stdio_subprocess_emits_clean_jsonrpc_only` timeout | Cold Python import under constrained CPU/emulation can exceed `30s`; re-run after warmup or check host CPU load. |

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for setup guidelines and PR checks.

## Roadmap (planned, not yet implemented)

- Custom `.pptx` master template support
- Broader formula recalculation support for Excel dynamic array functions
- Automated live Windows Excel COM integration testing on Windows runners
- Pushing `.github/workflows/ci.yml` to `origin/main` via a `workflow`-scoped token

## License and acknowledgments

MIT License. See [LICENSE](LICENSE), [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md), and [CHANGELOG.md](CHANGELOG.md).
