"""Deterministic, fail-closed financial integrity validator producing ValidationReport."""

from __future__ import annotations

import math
import re
from collections import Counter

from officepilot.contracts.mapping import KpiMappingManifest, UnitScale
from officepilot.contracts.provenance import Currency, ScalarValue, Scale, ValueOrigin
from officepilot.contracts.validation import (
    CheckCategory,
    CheckSeverity,
    ValidationCheck,
    ValidationReport,
)
from officepilot.ingest.cell_ref import col_index_to_letter
from officepilot.ingest.periods import (
    ParsedPeriod,
    SheetPeriodHeader,
    find_sheet_periods,
)
from officepilot.ingest.recalc import EXCEL_ERROR_TOKENS
from officepilot.ingest.sheet_roles import (
    ROW_LABEL_ALIASES,
    StatementSheetResolution,
    find_row_by_role,
    resolve_statement_sheets,
)
from officepilot.ingest.units import (
    currency_and_scale_of,
    detect_sheet_unit,
    detect_workbook_unit,
    format_unit_label,
)
from officepilot.ingest.workbook import IngestedWorkbook

STATEMENT_SHEETS = ("KPI_Summary", "IS", "BS", "CF")
ACCOUNTING_TOLERANCE = 0.01
_SIMPLE_LINK_RE = re.compile(
    r"^\s*=\s*(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Za-z]+)\$?(\d+)\s*$"
)
_SHEET_REF_RE = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_]+))!\$?[A-Za-z]+\$?\d+")
_SUMMARY_ROLE_KEYS: tuple[tuple[str, str], ...] = (
    ("revenue", "income_statement"),
    ("gross_profit", "income_statement"),
    ("ebitda", "income_statement"),
    ("net_income", "income_statement"),
    ("gross_margin", "income_statement"),
    ("ebitda_margin", "income_statement"),
    ("total_assets", "balance_sheet"),
    ("total_liabilities", "balance_sheet"),
    ("total_equity", "balance_sheet"),
    ("cash", "balance_sheet"),
    ("cfo", "cash_flow"),
    ("capex", "cash_flow"),
    ("fcf", "cash_flow"),
    ("ending_cash", "cash_flow"),
)


def _is_numeric(value: ScalarValue) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and not math.isnan(value)


def _effective_numeric(ingested: IngestedWorkbook, sheet: str, cell: str) -> float | None:
    """Return numeric value preferring recalculated over cached; never coerce None/text to 0.0."""
    prov = ingested.get_cell_provenance(sheet, cell)
    if prov.origin == ValueOrigin.ERROR_CELL:
        return None
    if _is_numeric(prov.recalculated_value):
        return float(prov.recalculated_value)  # type: ignore[arg-type]
    if _is_numeric(prov.cached_value):
        return float(prov.cached_value)  # type: ignore[arg-type]
    return None


def _get_sheet_periods(
    ingested: IngestedWorkbook,
    sheet: str,
    manifest: KpiMappingManifest | None,
) -> SheetPeriodHeader | None:
    if sheet not in ingested.formula_wb.sheetnames:
        return None
    explicit_row = manifest.period_header_rows.get(sheet) if manifest else None
    return find_sheet_periods(ingested.formula_wb[sheet], explicit_header_row=explicit_row)


def _check_mapping_confirmation(manifest: KpiMappingManifest | None) -> list[ValidationCheck]:
    if manifest is None or not manifest.guessed_fields or manifest.confirmed:
        return []
    return [
        ValidationCheck(
            check_id="mapping_unconfirmed",
            category=CheckCategory.MAPPING_COMPLETENESS,
            severity=CheckSeverity.BLOCKER,
            message=(
                f"Mapping contains unconfirmed guessed field(s): "
                f"{', '.join(manifest.guessed_fields)}. Review and confirm the mapping before "
                "relying on validation results."
            ),
        )
    ]


def _check_statement_sheet_presence(
    resolution: StatementSheetResolution,
) -> list[ValidationCheck]:
    checks: list[ValidationCheck] = []
    for role in resolution.missing_required:
        checks.append(
            ValidationCheck(
                check_id=f"statement_sheet_missing_{role}",
                category=CheckCategory.ACCOUNTING_TIEOUT,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"Required statement sheet for role {role!r} could not be located. "
                    "Rename the tab or map it explicitly in sheet_roles."
                ),
            )
        )
    for role, matches in sorted(resolution.ambiguous.items()):
        checks.append(
            ValidationCheck(
                check_id=f"statement_sheet_ambiguous_{role}",
                category=CheckCategory.ACCOUNTING_TIEOUT,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"Multiple sheets match role {role!r}: {', '.join(matches)}. "
                    "Specify the exact tab in sheet_roles."
                ),
            )
        )
    return checks


def _check_error_cells(
    ingested: IngestedWorkbook,
    manifest: KpiMappingManifest | None,
    resolution: StatementSheetResolution,
) -> list[ValidationCheck]:
    target_sheets: set[str] = set(resolution.sheets.values())
    if manifest is not None:
        target_sheets.update(k.sheet for k in manifest.kpis if k.sheet in ingested.formula_wb)

    error_refs: list[str] = []
    for sheet in sorted(target_sheets):
        ws_f = ingested.formula_wb[sheet]
        ws_v = ingested.value_wb[sheet]
        for row in ws_f.iter_rows():
            for cell_f in row:
                coord = cell_f.coordinate
                val_f = cell_f.value
                val_v = ws_v[coord].value
                recalc_v = ingested.recalc.values.get(sheet, {}).get(coord)
                for candidate in (val_f, val_v, recalc_v):
                    if isinstance(candidate, str) and candidate.strip() in EXCEL_ERROR_TOKENS:
                        error_refs.append(f"{sheet}!{coord} ({candidate.strip()})")
                        break

    if error_refs:
        return [
            ValidationCheck(
                check_id="err_cells_present",
                category=CheckCategory.ERROR_CELLS,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"Detected {len(error_refs)} spreadsheet error cell(s): "
                    f"{', '.join(error_refs)}. Fix formula errors before compiling slides."
                ),
                affected_cells=[ref.split(" ", 1)[0] for ref in error_refs],
            )
        ]
    return [
        ValidationCheck(
            check_id="err_cells_clean",
            category=CheckCategory.ERROR_CELLS,
            severity=CheckSeverity.PASS,
            message="No spreadsheet error tokens found across statement or mapped sheets.",
        )
    ]


def _check_external_links(ingested: IngestedWorkbook) -> list[ValidationCheck]:
    xml_links = ingested.metadata.external_links
    formula_hits = ingested.iter_external_link_cells()
    if not xml_links and not formula_hits:
        return [
            ValidationCheck(
                check_id="ext_links_clean",
                category=CheckCategory.EXTERNAL_LINKS,
                severity=CheckSeverity.PASS,
                message="No external workbook links found in XML relationships or formulas.",
            )
        ]

    affected = [f"{sheet}!{coord}" for sheet, coord, _ in formula_hits]
    details: list[str] = []
    if xml_links:
        details.append(f"XML links: {', '.join(xml_links)}")
    if formula_hits:
        details.append(
            "Formula links: "
            + ", ".join(f"{sheet}!{coord}={formula}" for sheet, coord, formula in formula_hits)
        )
    return [
        ValidationCheck(
            check_id="ext_links_detected",
            category=CheckCategory.EXTERNAL_LINKS,
            severity=CheckSeverity.BLOCKER,
            message=f"External workbook dependency detected ({'; '.join(details)}).",
            affected_cells=affected,
        )
    ]


def _to_check_value(value: ScalarValue) -> float | str | None:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    if value is None:
        return None
    return str(value)


def _normalize_formula_pattern(formula: str, col_letter: str) -> str:
    """Replace the cell's own column references with {C} to compare horizontal row formulas."""
    pattern = re.compile(rf"(?<![A-Za-z0-9_])\$?{re.escape(col_letter)}(?=\$?\d+)", re.IGNORECASE)
    return pattern.sub("{C}", formula.upper().replace(" ", ""))


def _check_cache_freshness(
    ingested: IngestedWorkbook,
    *,
    allow_unverified_formulas: bool,
) -> list[ValidationCheck]:
    checks: list[ValidationCheck] = []
    mismatches: list[ValidationCheck] = []
    unverified_cells: list[str] = []

    for sheet, cells in sorted(ingested.formula_cells.items()):
        for coord in sorted(cells):
            prov = ingested.get_cell_provenance(sheet, coord)
            if prov.origin == ValueOrigin.FORMULA_CACHE_MISMATCH:
                mismatches.append(
                    ValidationCheck(
                        check_id=f"cache_mismatch_{sheet}_{coord}",
                        category=CheckCategory.CACHE_FRESHNESS,
                        severity=CheckSeverity.BLOCKER,
                        message=(
                            f"Stale XML cached value at {sheet}!{coord}: "
                            f"cached={prov.cached_value} vs "
                            f"recalculated={prov.recalculated_value}. Recalculate and save in "
                            "Excel or LibreOffice."
                        ),
                        affected_cells=[f"{sheet}!{coord}"],
                        expected_value=_to_check_value(prov.recalculated_value),
                        actual_value=_to_check_value(prov.cached_value),
                    )
                )
            elif prov.origin == ValueOrigin.FORMULA_CACHED_UNVERIFIED:
                unverified_cells.append(f"{sheet}!{coord}")

    checks.extend(mismatches)
    if unverified_cells:
        severity = (
            CheckSeverity.WARNING if allow_unverified_formulas else CheckSeverity.BLOCKER
        )
        checks.append(
            ValidationCheck(
                check_id="cache_unverified_formulas",
                category=CheckCategory.CACHE_FRESHNESS,
                severity=severity,
                message=(
                    f"{len(unverified_cells)} formula cell(s) could not be independently "
                    f"recalculated and remain CACHED_UNVERIFIED: "
                    f"{', '.join(unverified_cells[:10])}"
                ),
                affected_cells=unverified_cells,
            )
        )
    if not mismatches and not unverified_cells:
        checks.append(
            ValidationCheck(
                check_id="cache_freshness_verified",
                category=CheckCategory.CACHE_FRESHNESS,
                severity=CheckSeverity.PASS,
                message="All formula cells verified against independent recalculation.",
            )
        )
    return checks


def _check_formula_row_integrity(
    ingested: IngestedWorkbook,
    resolution: StatementSheetResolution,
    manifest: KpiMappingManifest | None,
) -> list[ValidationCheck]:
    overrides: list[ValidationCheck] = []
    short_sheets: list[str] = []

    for role in ("income_statement", "balance_sheet", "cash_flow"):
        sheet = resolution.sheets.get(role)
        if not sheet:
            continue
        hdr = _get_sheet_periods(ingested, sheet, manifest)
        if hdr is None or len(hdr.columns) < 2:
            short_sheets.append(sheet)
            continue
        periods = hdr.columns
        if len(periods) < 3:
            short_sheets.append(f"{sheet} ({len(periods)} periods)")

        ws = ingested.formula_wb[sheet]
        for row_idx in range(1, ws.max_row + 1):
            formula_cols: list[str] = []
            formula_patterns: list[tuple[str, str, str]] = []
            hardcoded_cols: list[tuple[str, float]] = []
            for col_idx, _ in periods:
                col_letter = col_index_to_letter(col_idx)
                val = ws.cell(row=row_idx, column=col_idx).value
                coord = f"{col_letter}{row_idx}"
                if isinstance(val, str) and val.startswith("="):
                    formula_cols.append(coord)
                    formula_patterns.append(
                        (coord, val, _normalize_formula_pattern(val, col_letter))
                    )
                elif isinstance(val, (int, float)) and not isinstance(val, bool):
                    hardcoded_cols.append((coord, float(val)))
            row_label = ws.cell(row=row_idx, column=1).value or f"Row {row_idx}"
            # Check formula-vs-hardcoded overrides whenever >=2 period columns exist.
            if formula_cols and hardcoded_cols and (len(formula_cols) >= 2 or len(periods) == 2):
                for coord, num in hardcoded_cols:
                    overrides.append(
                        ValidationCheck(
                            check_id=f"formula_override_{sheet}_{coord}",
                            category=CheckCategory.FORMULA_INTEGRITY,
                            severity=CheckSeverity.BLOCKER,
                            message=(
                                f"Hardcoded numeric override {num} at {sheet}!{coord} "
                                f"({row_label}) breaks formula row ({', '.join(formula_cols)})."
                            ),
                            affected_cells=[f"{sheet}!{coord}"],
                            actual_value=num,
                        )
                    )
            if len(formula_patterns) >= 3:
                counts = Counter(p for _, _, p in formula_patterns)
                dominant_pattern, dominant_count = counts.most_common(1)[0]
                if dominant_count >= 2:
                    for coord, raw_formula, pat in formula_patterns:
                        if pat != dominant_pattern:
                            overrides.append(
                                ValidationCheck(
                                    check_id=f"formula_pattern_drift_{sheet}_{coord}",
                                    category=CheckCategory.FORMULA_INTEGRITY,
                                    severity=CheckSeverity.BLOCKER,
                                    message=(
                                        f"Inconsistent formula at {sheet}!{coord} ({row_label}): "
                                        f"{raw_formula} does not match peer row pattern "
                                        f"({dominant_pattern})."
                                    ),
                                    affected_cells=[f"{sheet}!{coord}"],
                                    expected_value=dominant_pattern,
                                    actual_value=raw_formula,
                                )
                            )

    if short_sheets:
        overrides.append(
            ValidationCheck(
                check_id="formula_peer_pattern_skipped_short_history",
                category=CheckCategory.FORMULA_INTEGRITY,
                severity=CheckSeverity.WARNING,
                message=(
                    "Peer-pattern drift check requires >= 3 period columns; skipped for: "
                    f"{', '.join(short_sheets)}."
                ),
            )
        )

    if overrides:
        return overrides
    return [
        ValidationCheck(
            check_id="formula_integrity_clean",
            category=CheckCategory.FORMULA_INTEGRITY,
            severity=CheckSeverity.PASS,
            message="No hardcoded numeric overrides detected inside multi-period formula rows.",
        )
    ]


def _check_balance_sheet_tieout(
    ingested: IngestedWorkbook,
    resolution: StatementSheetResolution,
    manifest: KpiMappingManifest | None,
) -> list[ValidationCheck]:
    bs_sheet = resolution.sheets.get("balance_sheet")
    if bs_sheet is None:
        return []
    ws = ingested.formula_wb[bs_sheet]
    hdr = _get_sheet_periods(ingested, bs_sheet, manifest)
    explicit_labels = manifest.row_labels if manifest else None
    assets_row = find_row_by_role(ws, "total_assets", explicit_labels=explicit_labels)
    liab_row = find_row_by_role(ws, "total_liabilities", explicit_labels=explicit_labels)
    equity_row = find_row_by_role(ws, "total_equity", explicit_labels=explicit_labels)
    if hdr is None or assets_row is None or liab_row is None or equity_row is None:
        missing_parts: list[str] = []
        if hdr is None:
            missing_parts.append("period headers")
        if assets_row is None:
            missing_parts.append("Total Assets")
        if liab_row is None:
            missing_parts.append("Total Liabilities")
        if equity_row is None:
            missing_parts.append("Total Equity")
        return [
            ValidationCheck(
                check_id="bs_tieout_structure_missing",
                category=CheckCategory.ACCOUNTING_TIEOUT,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"Balance Sheet tie-out cannot run on {bs_sheet!r}; missing: "
                    f"{', '.join(missing_parts)}."
                ),
            )
        ]

    checks: list[ValidationCheck] = []
    for col_idx, parsed_period in hdr.columns:
        col = col_index_to_letter(col_idx)
        period = parsed_period.display_label
        assets = _effective_numeric(ingested, bs_sheet, f"{col}{assets_row}")
        liab = _effective_numeric(ingested, bs_sheet, f"{col}{liab_row}")
        equity = _effective_numeric(ingested, bs_sheet, f"{col}{equity_row}")
        affected = [
            f"{bs_sheet}!{col}{assets_row}",
            f"{bs_sheet}!{col}{liab_row}",
            f"{bs_sheet}!{col}{equity_row}",
        ]
        if assets is None or liab is None or equity is None:
            checks.append(
                ValidationCheck(
                    check_id=f"bs_tieout_missing_{col}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"Balance Sheet tie-out unavailable for {period}: missing or non-numeric "
                        f"value in {', '.join(affected)}."
                    ),
                    affected_cells=affected,
                )
            )
            continue
        rhs = liab + equity
        diff = round(assets - rhs, 6)
        if abs(diff) > ACCOUNTING_TOLERANCE:
            checks.append(
                ValidationCheck(
                    check_id=f"bs_tieout_fail_{col}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"Balance Sheet imbalance in {period} ({bs_sheet}!{col}{assets_row}): "
                        f"Assets {assets:.2f} != Liabilities + Equity {rhs:.2f} "
                        f"(delta {diff:+.2f}, tolerance {ACCOUNTING_TOLERANCE:.2f})."
                    ),
                    affected_cells=affected,
                    expected_value=round(rhs, 6),
                    actual_value=round(assets, 6),
                )
            )
        else:
            checks.append(
                ValidationCheck(
                    check_id=f"bs_tieout_pass_{col}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.PASS,
                    message=f"Balance Sheet ties in {period} (delta {diff:+.4f}).",
                    affected_cells=affected,
                    expected_value=round(rhs, 6),
                    actual_value=round(assets, 6),
                )
            )
    return checks


def _check_cross_statement_period_alignment(
    ingested: IngestedWorkbook,
    resolution: StatementSheetResolution,
    manifest: KpiMappingManifest | None,
) -> list[ValidationCheck]:
    role_keys: dict[str, set[str]] = {}
    role_labels: dict[str, dict[str, str]] = {}
    for role in ("income_statement", "balance_sheet", "cash_flow"):
        sheet = resolution.sheets.get(role)
        if not sheet:
            continue
        hdr = _get_sheet_periods(ingested, sheet, manifest)
        if hdr is None:
            continue
        role_keys[role] = {p.canonical_key for _, p in hdr.columns}
        role_labels[role] = {p.canonical_key: p.display_label for _, p in hdr.columns}

    if len(role_keys) < 2:
        return []

    union_keys = set().union(*role_keys.values())
    all_labels: dict[str, str] = {}
    for mapping in role_labels.values():
        all_labels.update(mapping)

    mismatches: list[ValidationCheck] = []
    for role, keys in sorted(role_keys.items()):
        missing = sorted(union_keys - keys)
        if missing:
            missing_names = [all_labels[k] for k in missing]
            mismatches.append(
                ValidationCheck(
                    check_id=f"period_alignment_mismatch_{role}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"Period mismatch on {resolution.sheets[role]!r} ({role}): missing "
                        f"period(s) {', '.join(missing_names)} present on peer statements."
                    ),
                )
            )
    return mismatches


def _check_cf_to_bs_cash_tieout(
    ingested: IngestedWorkbook,
    resolution: StatementSheetResolution,
    manifest: KpiMappingManifest | None,
) -> list[ValidationCheck]:
    cf_sheet = resolution.sheets.get("cash_flow")
    bs_sheet = resolution.sheets.get("balance_sheet")
    if cf_sheet is None or bs_sheet is None:
        return []
    cf_hdr = _get_sheet_periods(ingested, cf_sheet, manifest)
    bs_hdr = _get_sheet_periods(ingested, bs_sheet, manifest)
    explicit_labels = manifest.row_labels if manifest else None
    cf_end_row = find_row_by_role(
        ingested.formula_wb[cf_sheet], "ending_cash", explicit_labels=explicit_labels
    )
    bs_cash_row = find_row_by_role(
        ingested.formula_wb[bs_sheet], "cash", explicit_labels=explicit_labels
    )
    if cf_hdr is None or bs_hdr is None or cf_end_row is None or bs_cash_row is None:
        return [
            ValidationCheck(
                check_id="cf_bs_cash_structure_missing",
                category=CheckCategory.ACCOUNTING_TIEOUT,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"CF-to-BS cash tie-out cannot run: missing period headers or "
                    f"Ending Cash ({cf_sheet!r}) / Cash ({bs_sheet!r}) row."
                ),
            )
        ]

    bs_by_key = bs_hdr.by_canonical_key
    checks: list[ValidationCheck] = []
    matched_count = 0
    for cf_col_idx, cf_period in cf_hdr.columns:
        key = cf_period.canonical_key
        period = cf_period.display_label
        if key not in bs_by_key:
            checks.append(
                ValidationCheck(
                    check_id=f"cf_bs_cash_unmatched_period_{cf_col_idx}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"CF-to-BS cash tie-out cannot run for {period}: period missing on "
                        f"{bs_sheet!r}."
                    ),
                    affected_cells=[f"{cf_sheet}!{col_index_to_letter(cf_col_idx)}{cf_end_row}"],
                )
            )
            continue
        matched_count += 1
        bs_col_idx, _ = bs_by_key[key]
        cf_col = col_index_to_letter(cf_col_idx)
        bs_col = col_index_to_letter(bs_col_idx)
        cf_end = _effective_numeric(ingested, cf_sheet, f"{cf_col}{cf_end_row}")
        bs_cash = _effective_numeric(ingested, bs_sheet, f"{bs_col}{bs_cash_row}")
        affected = [f"{cf_sheet}!{cf_col}{cf_end_row}", f"{bs_sheet}!{bs_col}{bs_cash_row}"]
        if cf_end is None or bs_cash is None:
            checks.append(
                ValidationCheck(
                    check_id=f"cf_bs_cash_missing_{cf_col}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"CF-to-BS cash tie-out unavailable for {period}: missing or non-numeric "
                        f"value in {', '.join(affected)}."
                    ),
                    affected_cells=affected,
                )
            )
            continue
        diff = round(cf_end - bs_cash, 6)
        if abs(diff) > ACCOUNTING_TOLERANCE:
            checks.append(
                ValidationCheck(
                    check_id=f"cf_bs_cash_fail_{cf_col}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"CF-to-BS cash tie-out failed in {period}: {cf_sheet}!{cf_col}{cf_end_row}"
                        f" Ending Cash {cf_end:.2f} != {bs_sheet}!{bs_col}{bs_cash_row} Cash "
                        f"{bs_cash:.2f} (delta {diff:+.2f})."
                    ),
                    affected_cells=affected,
                    expected_value=round(bs_cash, 6),
                    actual_value=round(cf_end, 6),
                )
            )
        else:
            checks.append(
                ValidationCheck(
                    check_id=f"cf_bs_cash_pass_{cf_col}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.PASS,
                    message=f"CF Ending Cash ties to BS Cash in {period} (delta {diff:+.4f}).",
                    affected_cells=affected,
                    expected_value=round(bs_cash, 6),
                    actual_value=round(cf_end, 6),
                )
            )

    if matched_count == 0:
        checks.append(
            ValidationCheck(
                check_id="cf_bs_cash_no_overlapping_periods",
                category=CheckCategory.ACCOUNTING_TIEOUT,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"CF-to-BS cash tie-out cannot run: zero overlapping periods between "
                    f"{cf_sheet!r} and {bs_sheet!r}."
                ),
            )
        )
    return checks


def _match_statement_row_key(label: str) -> tuple[str, str] | None:
    low = re.sub(r"\s+", " ", label.strip().lower()).replace("\u2019", "'")
    for row_key, stmt_role in _SUMMARY_ROLE_KEYS:
        aliases = {a.lower() for a in ROW_LABEL_ALIASES.get(row_key, ())}
        if low in aliases:
            return row_key, stmt_role
    return None


def _check_kpi_summary_reconciliation(
    ingested: IngestedWorkbook,
    resolution: StatementSheetResolution,
    manifest: KpiMappingManifest | None,
) -> list[ValidationCheck]:
    """Reconcile every KPI_Summary metric against primary statement lines per period."""
    summary_sheet = resolution.sheets.get("kpi_summary")
    if not summary_sheet or summary_sheet not in ingested.formula_wb.sheetnames:
        return []

    ws_sum = ingested.formula_wb[summary_sheet]
    hdr_sum = _get_sheet_periods(ingested, summary_sheet, manifest)
    start_row = (hdr_sum.header_row + 1) if hdr_sum else 5
    period_cols: list[tuple[int, ParsedPeriod | None]] = (
        [(col, p) for col, p in hdr_sum.columns] if hdr_sum else [(2, None)]
    )

    statement_sheets = {
        resolution.sheets[r]
        for r in ("income_statement", "balance_sheet", "cash_flow")
        if r in resolution.sheets
    }
    explicit_labels = manifest.row_labels if manifest else None
    checks: list[ValidationCheck] = []

    for row_idx in range(start_row, ws_sum.max_row + 1):
        label_raw = ws_sum.cell(row=row_idx, column=1).value
        if not isinstance(label_raw, str) or not label_raw.strip():
            continue
        label = label_raw.strip()
        if "external" in label.lower():
            continue

        for col_idx, parsed_period in period_cols:
            col = col_index_to_letter(col_idx)
            coord = f"{col}{row_idx}"
            ref = f"{summary_sheet}!{coord}"
            prov = ingested.get_cell_provenance(summary_sheet, coord)
            if prov.origin == ValueOrigin.EMPTY:
                continue
            if prov.origin in (ValueOrigin.ERROR_CELL, ValueOrigin.EXTERNAL_LINK):
                continue

            sum_val = _effective_numeric(ingested, summary_sheet, coord)
            if sum_val is None:
                continue

            # Path A: Label matches a canonical primary statement line -> compare value!
            match_info = _match_statement_row_key(label)
            if match_info is not None:
                row_key, stmt_role = match_info
                stmt_sheet = resolution.sheets.get(stmt_role)
                if stmt_sheet and stmt_sheet in ingested.formula_wb.sheetnames:
                    ws_stmt = ingested.formula_wb[stmt_sheet]
                    stmt_row = find_row_by_role(ws_stmt, row_key, explicit_labels=explicit_labels)
                    stmt_hdr = _get_sheet_periods(ingested, stmt_sheet, manifest)
                    if stmt_row is not None and stmt_hdr is not None:
                        target_col_info = (
                            stmt_hdr.by_canonical_key.get(parsed_period.canonical_key)
                            if parsed_period is not None
                            else stmt_hdr.latest
                        )
                        if target_col_info is None:
                            checks.append(
                                ValidationCheck(
                                    check_id=f"kpi_reconcile_period_missing_{coord}",
                                    category=CheckCategory.ACCOUNTING_TIEOUT,
                                    severity=CheckSeverity.BLOCKER,
                                    message=(
                                        f"Summary KPI {label!r} at {ref} has no matching period "
                                        f"({parsed_period.display_label if parsed_period else '?'})"
                                        f" on {stmt_sheet!r}."
                                    ),
                                    affected_cells=[ref],
                                )
                            )
                            continue
                        stmt_col = col_index_to_letter(target_col_info[0])
                        stmt_ref = f"{stmt_sheet}!{stmt_col}{stmt_row}"
                        stmt_val = _effective_numeric(ingested, stmt_sheet, f"{stmt_col}{stmt_row}")
                        if stmt_val is None:
                            checks.append(
                                ValidationCheck(
                                    check_id=f"kpi_reconcile_source_missing_{coord}",
                                    category=CheckCategory.ACCOUNTING_TIEOUT,
                                    severity=CheckSeverity.BLOCKER,
                                    message=(
                                        f"Summary KPI {label!r} at {ref} cannot reconcile: "
                                        f"source {stmt_ref} is missing or non-numeric."
                                    ),
                                    affected_cells=[ref, stmt_ref],
                                )
                            )
                            continue
                        diff = round(sum_val - stmt_val, 6)
                        tol = 1e-4 if row_key.endswith("margin") else ACCOUNTING_TOLERANCE
                        if abs(diff) > tol:
                            checks.append(
                                ValidationCheck(
                                    check_id=f"kpi_reconcile_mismatch_{coord}",
                                    category=CheckCategory.ACCOUNTING_TIEOUT,
                                    severity=CheckSeverity.BLOCKER,
                                    message=(
                                        f"Summary KPI {label!r} mismatch: {ref}={sum_val:.4f} != "
                                        f"{stmt_ref}={stmt_val:.4f} (delta {diff:+.4f})."
                                    ),
                                    affected_cells=[ref, stmt_ref],
                                    expected_value=round(stmt_val, 6),
                                    actual_value=round(sum_val, 6),
                                )
                            )
                        else:
                            checks.append(
                                ValidationCheck(
                                    check_id=f"kpi_reconcile_pass_{coord}",
                                    category=CheckCategory.ACCOUNTING_TIEOUT,
                                    severity=CheckSeverity.PASS,
                                    message=(
                                        f"Summary KPI {label!r} at {ref} reconciles to "
                                        f"{stmt_ref} (delta {diff:+.4f})."
                                    ),
                                    affected_cells=[ref, stmt_ref],
                                    expected_value=round(stmt_val, 6),
                                    actual_value=round(sum_val, 6),
                                )
                            )
                        continue

            # Path B: Formula linking strictly to resolved primary statement sheets.
            raw_f = prov.raw_formula
            if raw_f:
                refs = [m.group(1) or m.group(2) for m in _SHEET_REF_RE.finditer(raw_f)]
                if refs and all(r in statement_sheets for r in refs):
                    checks.append(
                        ValidationCheck(
                            check_id=f"kpi_reconcile_formula_pass_{coord}",
                            category=CheckCategory.ACCOUNTING_TIEOUT,
                            severity=CheckSeverity.PASS,
                            message=(
                                f"Summary KPI {label!r} at {ref} links directly to primary "
                                f"statement(s): {', '.join(sorted(set(refs)))}."
                            ),
                            affected_cells=[ref],
                        )
                    )
                    continue

            # Path C: Neither matches statement line nor links to primary statements -> BLOCK!
            checks.append(
                ValidationCheck(
                    check_id=f"kpi_untraceable_{coord}",
                    category=CheckCategory.ACCOUNTING_TIEOUT,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"Summary KPI {label!r} at {ref} cannot be traced or reconciled to any "
                        "primary statement (IS/BS/CF)."
                    ),
                    affected_cells=[ref],
                    actual_value=round(sum_val, 6),
                )
            )
    return checks


def _check_currency_and_scale(
    ingested: IngestedWorkbook,
    resolution: StatementSheetResolution,
    manifest: KpiMappingManifest | None,
) -> list[ValidationCheck]:
    stmt_sheets = [
        ingested.formula_wb[s]
        for s in resolution.sheets.values()
        if s in ingested.formula_wb.sheetnames
    ]
    det = detect_workbook_unit(
        stmt_sheets,
        explicit_currency=manifest.currency if manifest else None,
        explicit_scale=manifest.scale if manifest else None,
    )
    if det.ambiguous:
        return [
            ValidationCheck(
                check_id="unit_scale_ambiguous",
                category=CheckCategory.UNIT_CONSISTENCY,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"Conflicting or ambiguous currency/scale detected ({'; '.join(det.evidence)})."
                    " Set explicit currency and scale in the mapping manifest."
                ),
            )
        ]
    if manifest is not None and not det.is_explicit:
        # Only block missing currency/scale when manifest has non-ratio/percent/count KPIs.
        has_money = any(
            k.expected_unit not in (UnitScale.PERCENT, UnitScale.RATIO, UnitScale.COUNT)
            for k in manifest.kpis
        )
        if has_money:
            return [
                ValidationCheck(
                    check_id="unit_scale_unspecified",
                    category=CheckCategory.UNIT_CONSISTENCY,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        "Currency and scale could not be determined unambiguously (never assuming "
                        "USD millions). Declare currency (USD/INR/EUR) and scale "
                        "(RAW/THOUSANDS/LAKHS/MILLIONS/CRORES) explicitly."
                    ),
                )
            ]
    return []


def _check_mapping_and_units(
    ingested: IngestedWorkbook,
    manifest: KpiMappingManifest | None,
) -> list[ValidationCheck]:
    if manifest is None:
        return []

    checks: list[ValidationCheck] = []
    for kpi in manifest.kpis:
        if kpi.sheet not in ingested.formula_wb.sheetnames:
            checks.append(
                ValidationCheck(
                    check_id=f"kpi_missing_sheet_{kpi.kpi_id}",
                    category=CheckCategory.MAPPING_COMPLETENESS,
                    severity=CheckSeverity.BLOCKER if kpi.required else CheckSeverity.WARNING,
                    message=f"KPI {kpi.display_name!r} targets missing sheet {kpi.sheet!r}.",
                    affected_cells=[f"{kpi.sheet}!{kpi.cell}"],
                )
            )
            continue

        prov = ingested.get_cell_provenance(kpi.sheet, kpi.cell, unit_scale=kpi.expected_unit)
        ref = f"{kpi.sheet}!{prov.cell}"

        if prov.is_hidden:
            checks.append(
                ValidationCheck(
                    check_id=f"hidden_kpi_{kpi.kpi_id}",
                    category=CheckCategory.HIDDEN_DATA,
                    severity=CheckSeverity.WARNING,
                    message=(
                        f"KPI {kpi.display_name!r} pulls from a hidden sheet, row, or column "
                        f"({ref}). Confirm the figure should be reported."
                    ),
                    affected_cells=[ref],
                )
            )

        if prov.origin == ValueOrigin.EMPTY:
            checks.append(
                ValidationCheck(
                    check_id=f"kpi_empty_{kpi.kpi_id}",
                    category=CheckCategory.MAPPING_COMPLETENESS,
                    severity=CheckSeverity.BLOCKER if kpi.required else CheckSeverity.WARNING,
                    message=(
                        f"Required KPI {kpi.display_name!r} cell {ref} is empty (never coerced "
                        "to 0.0)."
                    ),
                    affected_cells=[ref],
                )
            )
            continue

        if prov.origin == ValueOrigin.ERROR_CELL:
            continue

        effective: ScalarValue = (
            prov.recalculated_value if prov.recalculated_value is not None else prov.cached_value
        )
        if not _is_numeric(effective):
            checks.append(
                ValidationCheck(
                    check_id=f"kpi_non_numeric_{kpi.kpi_id}",
                    category=CheckCategory.UNIT_CONSISTENCY,
                    severity=CheckSeverity.BLOCKER if kpi.required else CheckSeverity.WARNING,
                    message=(
                        f"KPI {kpi.display_name!r} at {ref} has non-numeric value "
                        f"{effective!r}; refusing silent zero coercion."
                    ),
                    affected_cells=[ref],
                    actual_value=str(effective),
                )
            )
            continue

        num_val = float(effective)  # type: ignore[arg-type]
        if kpi.expected_unit == UnitScale.PERCENT:
            has_pct_fmt = bool(prov.number_format and "%" in prov.number_format)
            # Only block likely whole-number percents (e.g., 24.5 entered without % format).
            # Real >200% growth stored as decimal (e.g. 2.5 formatted 0.0%) passes cleanly!
            if not has_pct_fmt and abs(num_val) > 1.0:
                checks.append(
                    ValidationCheck(
                        check_id=f"kpi_percent_scale_{kpi.kpi_id}",
                        category=CheckCategory.UNIT_CONSISTENCY,
                        severity=CheckSeverity.BLOCKER,
                        message=(
                            f"KPI {kpi.display_name!r} at {ref} expects PERCENT with '%' "
                            f"number format or fractional scale (0.245 for 24.5%), got "
                            f"{num_val} with format {prov.number_format!r}."
                        ),
                        affected_cells=[ref],
                        actual_value=num_val,
                    )
                )

        # Explicit source_sheet/source_cell reconciliation when supplied on KpiSpec.
        if kpi.source_sheet and kpi.source_cell:
            if kpi.source_sheet not in ingested.formula_wb.sheetnames:
                checks.append(
                    ValidationCheck(
                        check_id=f"kpi_source_missing_{kpi.kpi_id}",
                        category=CheckCategory.ACCOUNTING_TIEOUT,
                        severity=CheckSeverity.BLOCKER,
                        message=(
                            f"KPI {kpi.display_name!r} source sheet {kpi.source_sheet!r} "
                            "does not exist."
                        ),
                        affected_cells=[ref],
                    )
                )
            else:
                src_val = _effective_numeric(ingested, kpi.source_sheet, kpi.source_cell)
                src_ref = f"{kpi.source_sheet}!{kpi.source_cell}"
                tol = 1e-4 if kpi.expected_unit == UnitScale.PERCENT else ACCOUNTING_TOLERANCE
                if src_val is None or abs(num_val - src_val) > tol:
                    checks.append(
                        ValidationCheck(
                            check_id=f"kpi_source_mismatch_{kpi.kpi_id}",
                            category=CheckCategory.ACCOUNTING_TIEOUT,
                            severity=CheckSeverity.BLOCKER,
                            message=(
                                f"KPI {kpi.display_name!r} mismatch: {ref}={num_val:.4f} != "
                                f"{src_ref}={src_val}."
                            ),
                            affected_cells=[ref, src_ref],
                            expected_value=src_val,
                            actual_value=num_val,
                        )
                    )

        kpi_cur, kpi_scale = currency_and_scale_of(kpi.expected_unit)
        if kpi_cur != Currency.UNKNOWN and kpi_scale != Scale.UNKNOWN:
            sheet_det = detect_sheet_unit(ingested.formula_wb[kpi.sheet])
            if sheet_det.is_explicit and (
                sheet_det.currency != kpi_cur or sheet_det.scale != kpi_scale
            ):
                checks.append(
                    ValidationCheck(
                        check_id=f"kpi_unit_drift_{kpi.kpi_id}",
                        category=CheckCategory.UNIT_CONSISTENCY,
                        severity=CheckSeverity.BLOCKER,
                        message=(
                            f"KPI {kpi.display_name!r} expects "
                            f"{format_unit_label(kpi_cur, kpi_scale)} but sheet {kpi.sheet!r} "
                            "header declares "
                            f"{format_unit_label(sheet_det.currency, sheet_det.scale)}."
                        ),
                        affected_cells=[ref],
                    )
                )

    return checks


def validate_workbook(
    ingested: IngestedWorkbook,
    manifest: KpiMappingManifest | None = None,
    *,
    allow_unverified_formulas: bool = False,
) -> ValidationReport:
    """Run all financial integrity checks and return a fail-closed ValidationReport."""
    explicit_roles = manifest.sheet_roles if manifest else None
    resolution = resolve_statement_sheets(
        ingested.formula_wb.sheetnames,
        explicit_roles=explicit_roles,
    )
    eff_allow_unverified = allow_unverified_formulas or bool(
        manifest.allow_unverified_formulas if manifest else False
    )

    checks: list[ValidationCheck] = []
    checks.extend(_check_mapping_confirmation(manifest))
    checks.extend(_check_statement_sheet_presence(resolution))
    checks.extend(_check_error_cells(ingested, manifest, resolution))
    checks.extend(_check_external_links(ingested))
    checks.extend(
        _check_cache_freshness(
            ingested, allow_unverified_formulas=eff_allow_unverified
        )
    )
    checks.extend(_check_formula_row_integrity(ingested, resolution, manifest))
    checks.extend(_check_cross_statement_period_alignment(ingested, resolution, manifest))
    checks.extend(_check_balance_sheet_tieout(ingested, resolution, manifest))
    checks.extend(_check_cf_to_bs_cash_tieout(ingested, resolution, manifest))
    checks.extend(_check_kpi_summary_reconciliation(ingested, resolution, manifest))
    checks.extend(_check_currency_and_scale(ingested, resolution, manifest))
    checks.extend(_check_mapping_and_units(ingested, manifest))

    return ValidationReport.from_checks(
        workbook_name=ingested.metadata.file_name,
        workbook_sha256=ingested.metadata.sha256,
        recalculation_engine=ingested.recalc.engine,
        checks=checks,
    )
