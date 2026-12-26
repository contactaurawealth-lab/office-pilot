# Changelog

All notable changes to OfficePilot are documented in this file. The format follows Keep a Changelog and Semantic Versioning.

## [0.1.0] - 2026-12-26

### Added
- Strict Pydantic v2 contracts (`CellProvenance`, `WorkbookMetadata`, `KpiMappingManifest`, `ValidationReport`, `AuditManifest`, `SlideLineageEntry`) with `extra="forbid"` and zero-cycle A1 cell/range parser (`hypothesis`-tested).
- Deterministic 3-statement fixture generator (`samples/generate_samples.py`) producing `acme_q3_2026_clean.xlsx` and `acme_q3_2026_broken.xlsx` with populated XML `<v>` cached values.
- Hardened dual-pass Excel ingestion (`openpyxl`), SHA-256 fingerprinting, path sandboxing, ZIP-bomb/traversal/VBA blocking, and `defusedxml` external-link scanning.
- Independent formula recalculation via `xlcalculator`, optional headless LibreOffice (`soffice`), and optional lazy-imported Windows COM (`excel_com`, `--extra windows-com`) with macros and link updates forced off.
- Financial integrity validator covering accounting tie-outs (BS balance and CF-to-BS cash), stale XML cache mismatches, hardcoded overrides and shrunk `SUM` ranges in formula rows, Excel error cells, external workbook links, unit-scale drift, empty/text KPI coercion checks, and hidden-data warnings.
- Auto-draft KPI/chart mapper (`propose_kpi_mapping`) and SHA-256-verified locking (`lock_manifest`).
- 5-slide editable PowerPoint compiler (`python-pptx`) with native clustered column charts, hairline-ruled tables, humanized takeaways, cell-lineage footers, crimson override watermark mode, and atomic save-plus-reopen verification.
- Pure-Python layout guard (`audit_presentation_layout`) checking slide bounds, shape collisions, and text-overflow risk.
- Atomic JSON manifest writer, standalone offline CSP-locked HTML audit report (`audit_report.html.j2`) with interactive search/filter/copy-citation, and unified Visual QA reporter.
- FastMCP `stdio` server (`officepilot serve`) exposing 4 tools (`inspect_workbook`, `validate_workbook`, `lock_kpi_mapping`, `compile_board_deck`) verified with in-memory `ClientSession` and real `stdio` subprocess tests.
- Unified CLI (`officepilot demo`, `officepilot compile`, `officepilot serve`).
- GitHub Actions CI matrix (`ubuntu-latest`/`windows-latest`, Python 3.11/3.12) plus `pip-audit` job, `SECURITY.md`, `CONTRIBUTING.md`, and `docs/launch_kit.md`.
