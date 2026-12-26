# OfficePilot v0.1.0 Launch Kit

## 1. 35-Second LinkedIn Demo Shot List

| Timestamp | Visual on Screen | Caption / Voiceover |
| --- | --- | --- |
| `0:00–0:06` | Open `samples/acme_q3_2026_clean.xlsx` showing `IS`, `BS`, `CF`, and `KPI_Summary` tabs (briefly flash formulas vs. numbers). | "This 3-statement model has 4 tabs and dozens of links. Copying numbers into slides breaks auditability." |
| `0:06–0:15` | In Claude Code / Cursor (or terminal), run `uv run officepilot demo --output-dir ./officepilot_demo` (or prompt the MCP workflow). Show `inspect_workbook -> lock_kpi_mapping -> validate_workbook -> compile_board_deck`. | "OfficePilot reads the workbook locally over MCP, recalculates formulas independently, and checks tie-outs before drawing a single slide." |
| `0:15–0:24` | Open `acme_q3_2026_board_deck.pptx` in PowerPoint. Click the Slide 3 clustered column chart to prove it is native and editable, then zoom onto the `Source: acme_q3_2026_clean.xlsx | Ranges: IS!B5:E5...` footer. | "Five clean slides. Native editable PowerPoint charts, not PNG screenshots. Every number cites its exact cell." |
| `0:24–0:31` | Open `acme_q3_2026_board_deck_audit.html`, click a KPI row to copy its citation (`IS!E14 [Formula: Verified]`), then briefly show `broken.xlsx` blocked by the `$4.5M` BS tie-out error and stale cache mismatch. | "When a workbook is broken — stale cache, hardcoded override, or a $4.5M balance sheet break — compilation stops." |
| `0:31–0:35` | Title card: `OfficePilot v0.1.0` — `github.com/contactaurawealth-lab/office-pilot` (MIT, 100% local). | "AI made the deck. OfficePilot proves where the numbers came from." |

---

## 2. LinkedIn Launch Post Drafts

### Draft A — Finance & Audit Angle

Most AI slide tools treat Excel like text. In finance, that breaks fast.

Three bugs slip into board decks every quarter:
1. A stale XML cache where a formula reads `$87.0M` even though the inputs compute `$85.0M`.
2. A hardcoded `34.8` pasted inside a row of `=EBIT+D&A` formulas.
3. A Cash Flow ending balance that misses the Balance Sheet by `$1.2M`.

I built **OfficePilot** (open source, MIT, 100% local) to fix that workflow.

It connects to Claude Desktop, Claude Code, or Cursor over MCP and runs a strict pipeline:
- Reads `.xlsx` formulas and cached values independently (macros and external links blocked).
- Validates Balance Sheet tie-outs, CF-to-BS cash tie-outs, formula-row consistency, error tokens, and cache freshness.
- Compiles a 5-slide editable PowerPoint deck with native charts, hairline tables, and cell-level source footers — or refuses to compile when blockers exist.
- Outputs a standalone offline HTML audit report linking every KPI on every slide back to its exact `Sheet!Cell`.

Try the 10-second demo (clean model + rigged broken model): `uv run officepilot demo`

Repo: https://github.com/contactaurawealth-lab/office-pilot

#Finance #FPandA #FinancialModeling #Excel #OpenSource #MCP

### Draft B — Open-Source & MCP Builder Angle

I spent time looking at Office MCP servers and realized most of them are thin wrappers around clicking UI buttons or writing untyped dicts.

For financial reporting, I wanted a compiler with real invariants, so I built **OfficePilot** (`v0.1.0`, MIT, Python 3.11+).

Key engineering choices:
- **Dual-pass ingestion + independent recalc:** `openpyxl` loads formulas and cached XML values; `xlcalculator` (or optional LibreOffice / Windows COM) verifies them independently. Unverified formulas are never marked `FORMULA_VERIFIED`.
- **Hard security boundary:** Path sandboxing (`--allowed-root`), ZIP-bomb/ratio checks, `vbaProject.bin` rejection, `defusedxml` XML scanning, and CSP-locked offline HTML audit reports with strict Jinja2 autoescaping.
- **4-tool FastMCP `stdio` server:** `inspect_workbook`, `lock_kpi_mapping`, `validate_workbook`, `compile_board_deck`. Tested end-to-end with in-memory `ClientSession` and a real `stdio` JSON-RPC subprocess test.
- **Native OOXML output + geometry guard:** Emits editable `python-pptx` charts and runs a pure-Python overlap/bounds/text-overflow audit before atomically replacing the output file.

Runs cleanly on macOS, Linux, and Windows. Clone and run `uv run officepilot demo`.

Repo: https://github.com/contactaurawealth-lab/office-pilot

#Python #MCP #OpenSource #SoftwareEngineering #DevTools

---

## 3. Finance / FinTech CV Bullet Points

- Built **OfficePilot** (`v0.1.0`, Python 3.11, MIT), a local-first MCP financial reporting compiler converting 3-statement `.xlsx` models into editable `.pptx` board decks with cell-level provenance and accounting validation (`[X]` GitHub stars / `[X]` downloads).
- Engineered a dual-pass Excel ingestion and validation engine (`openpyxl`, `xlcalculator`, Pydantic v2) that detects Balance Sheet/Cash Flow tie-out breaks, stale XML caches, hardcoded formula-row overrides, shrunk `SUM` ranges, `#DIV/0!` errors, and external links across deterministic 3-statement fixtures.
- Hardened artifact generation with path sandboxing, ZIP-bomb/macro/XXE defenses (`defusedxml`), atomic writes, and a CSP-locked offline HTML audit report (`Jinja2` autoescape), backed by `mypy --strict`, `ruff`, `bandit`, `pip-audit`, and `[X]` automated tests including `hypothesis` property checks and live MCP `stdio` tests.
