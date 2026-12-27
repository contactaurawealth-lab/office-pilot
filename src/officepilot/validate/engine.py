"""Deterministic financial integrity validator producing ValidationReport."""

from __future__ import annotations

import math
import re
from collections import Counter

from officepilot.contracts.mapping import KpiMappingManifest, UnitScale
from officepilot.contracts.provenance import ScalarValue, ValueOrigin
from officepilot.contracts.validation import (
    CheckCategory,
    CheckSeverity,
    ValidationCheck,
    ValidationReport,
)
from officepilot.ingest.cell_ref import col_index_to_letter
from officepilot.ingest.periods import find_sheet_periods
from officepilot.ingest.recalc import EXCEL_ERROR_TOKENS
from officepilot.ingest.sheet_roles import (
    StatementSheetResolution,
    find_row_by_role,
    resolve_statement_sheets,
)
from officepilot.ingest.workbook import IngestedWorkbook

STATEMENT_SHEETS = ("KPI_Summary", "IS", "BS", "CF")
ACCOUNTING_TOLERANCE = 0.01
_THOUSANDS_HEADER_RE = re.compile(r"(?:\$\s*k\b|\bin\s+thousands\b|\busd\s+thousands\b)", re.I)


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


def _find_period_columns(ingested: IngestedWorkbook, sheet: str) -> list[tuple[int, str]]:
    if sheet not in ingested.formula_wb.sheetnames:
        return []
    header = find_sheet_periods(ingested.formula_wb[sheet])
    if header is None:
        return []
    return [(col, p.display_label) for col, p in header.columns]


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
    # Only replace column letters matching this cell's own column token (not sheet names).
    pattern = re.compile(rf"(?<![A-Za-z0-9_])\$?{re.escape(col_letter)}(?=\$?\d+)", re.IGNORECASE)
    return pattern.sub("{C}", formula.upper().replace(" ", ""))


def _check_cache_freshness(ingested: IngestedWorkbook) -> list[ValidationCheck]:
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
        checks.append(
            ValidationCheck(
                check_id="cache_unverified_formulas",
                category=CheckCategory.CACHE_FRESHNESS,
                severity=CheckSeverity.WARNING,
                message=(
                    f"{len(unverified_cells)} formula cell(s) could not be independently "
                    f"recalculated and remain CACHED_UNVERIFIED: {', '.join(unverified_cells[:10])}"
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
    ingested: IngestedWorkbook, resolution: StatementSheetResolution
) -> list[ValidationCheck]:
    overrides: list[ValidationCheck] = []
    for role in ("income_statement", "balance_sheet", "cash_flow"):
        sheet = resolution.sheets.get(role)
        if not sheet:
            continue
        periods = _find_period_columns(ingested, sheet)
        if len(periods) < 3:
            continue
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
            if len(formula_cols) >= 2 and hardcoded_cols:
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
    ingested: IngestedWorkbook, resolution: StatementSheetResolution
) -> list[ValidationCheck]:
    bs_sheet = resolution.sheets.get("balance_sheet")
    if bs_sheet is None:
        return []
    ws = ingested.formula_wb[bs_sheet]
    periods = _find_period_columns(ingested, bs_sheet)
    assets_row = find_row_by_role(ws, "total_assets")
    liab_row = find_row_by_role(ws, "total_liabilities")
    equity_row = find_row_by_role(ws, "total_equity")
    if not periods or assets_row is None or liab_row is None or equity_row is None:
        return [
            ValidationCheck(
                check_id="bs_tieout_structure_missing",
                category=CheckCategory.ACCOUNTING_TIEOUT,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"Could not locate Total Assets, Total Liabilities, and Total Equity rows "
                    f"on {bs_sheet!r} for tie-out verification."
                ),
            )
        ]

    checks: list[ValidationCheck] = []
    for col_idx, period in periods:
        col = col_index_to_letter(col_idx)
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


def _check_cf_to_bs_cash_tieout(
    ingested: IngestedWorkbook, resolution: StatementSheetResolution
) -> list[ValidationCheck]:
    cf_sheet = resolution.sheets.get("cash_flow")
    bs_sheet = resolution.sheets.get("balance_sheet")
    if cf_sheet is None or bs_sheet is None:
        return []
    cf_periods = _find_period_columns(ingested, cf_sheet)
    bs_periods = {label: col_idx for col_idx, label in _find_period_columns(ingested, bs_sheet)}
    cf_end_row = find_row_by_role(ingested.formula_wb[cf_sheet], "ending_cash")
    bs_cash_row = find_row_by_role(ingested.formula_wb[bs_sheet], "cash")
    if not cf_periods or not bs_periods or cf_end_row is None or bs_cash_row is None:
        return [
            ValidationCheck(
                check_id="cf_bs_cash_structure_missing",
                category=CheckCategory.ACCOUNTING_TIEOUT,
                severity=CheckSeverity.BLOCKER,
                message=(
                    f"Could not locate {cf_sheet!r} Ending Cash and {bs_sheet!r} Cash rows "
                    "for tie-out."
                ),
            )
        ]

    checks: list[ValidationCheck] = []
    for cf_col_idx, period in cf_periods:
        if period not in bs_periods:
            continue
        cf_col = col_index_to_letter(cf_col_idx)
        bs_col = col_index_to_letter(bs_periods[period])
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
    return checks


def _sheet_declares_thousands(ingested: IngestedWorkbook, sheet: str) -> bool:
    ws = ingested.formula_wb[sheet]
    for row_idx in range(1, min(ws.max_row, 5) + 1):
        for col_idx in range(1, min(ws.max_column, 6) + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if isinstance(val, str) and _THOUSANDS_HEADER_RE.search(val):
                return True
    return False


def _check_mapping_and_units(
    ingested: IngestedWorkbook, manifest: KpiMappingManifest | None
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
            continue  # Already surfaced by ERROR_CELLS check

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
        if kpi.expected_unit == UnitScale.PERCENT and abs(num_val) > 2.0:
            checks.append(
                ValidationCheck(
                    check_id=f"kpi_percent_scale_{kpi.kpi_id}",
                    category=CheckCategory.UNIT_CONSISTENCY,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"KPI {kpi.display_name!r} at {ref} expects fractional PERCENT "
                        f"(e.g. 0.245 for 24.5%), got {num_val}."
                    ),
                    affected_cells=[ref],
                    actual_value=num_val,
                )
            )
        if kpi.expected_unit == UnitScale.USD_MILLIONS and _sheet_declares_thousands(
            ingested, kpi.sheet
        ):
            checks.append(
                ValidationCheck(
                    check_id=f"kpi_unit_drift_{kpi.kpi_id}",
                    category=CheckCategory.UNIT_CONSISTENCY,
                    severity=CheckSeverity.BLOCKER,
                    message=(
                        f"KPI {kpi.display_name!r} expects USD_MILLIONS but sheet {kpi.sheet!r} "
                        "header declares thousands ($K)."
                    ),
                    affected_cells=[ref],
                )
            )

    return checks


def validate_workbook(
    ingested: IngestedWorkbook,
    manifest: KpiMappingManifest | None = None,
) -> ValidationReport:
    """Run all financial integrity checks and return a ValidationReport (fail closed)."""
    resolution = resolve_statement_sheets(ingested.formula_wb.sheetnames)
    checks: list[ValidationCheck] = []
    checks.extend(_check_statement_sheet_presence(resolution))
    checks.extend(_check_error_cells(ingested, manifest, resolution))
    checks.extend(_check_external_links(ingested))
    checks.extend(_check_cache_freshness(ingested))
    checks.extend(_check_formula_row_integrity(ingested, resolution))
    checks.extend(_check_balance_sheet_tieout(ingested, resolution))
    checks.extend(_check_cf_to_bs_cash_tieout(ingested, resolution))
    checks.extend(_check_mapping_and_units(ingested, manifest))

    return ValidationReport.from_checks(
        workbook_name=ingested.metadata.file_name,
        workbook_sha256=ingested.metadata.sha256,
        recalculation_engine=ingested.recalc.engine,
        checks=checks,
    )
