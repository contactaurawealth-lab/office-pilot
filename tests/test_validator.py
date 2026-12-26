"""Tests for financial integrity validation engine on clean, broken, and edge-case workbooks."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from officepilot.contracts import (
    CheckCategory,
    CheckSeverity,
    KpiMappingManifest,
    KpiSpec,
    UnitScale,
)
from officepilot.ingest import load_workbook_ingested, propose_kpi_mapping
from officepilot.validate import validate_workbook

SAMPLES_DIR = Path(__file__).resolve().parent.parent / "samples"
CLEAN_PATH = SAMPLES_DIR / "acme_q3_2026_clean.xlsx"
BROKEN_PATH = SAMPLES_DIR / "acme_q3_2026_broken.xlsx"


def test_clean_workbook_passes_with_zero_blockers() -> None:
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        manifest = propose_kpi_mapping(wb)
        report = validate_workbook(wb, manifest)

    assert report.passed is True
    assert report.blocker_count == 0
    assert report.warning_count == 0


def test_broken_workbook_catches_all_six_flaws() -> None:
    with load_workbook_ingested(BROKEN_PATH, recalc_engine="xlcalculator") as wb:
        manifest = propose_kpi_mapping(wb)
        report = validate_workbook(wb, manifest)

    assert report.passed is False
    blockers = [c for c in report.checks if c.severity == CheckSeverity.BLOCKER]

    # 1. Balance sheet imbalance at BS!E10 / BS!E16 / BS!E19
    bs_fail = [
        c
        for c in blockers
        if c.category == CheckCategory.ACCOUNTING_TIEOUT and "BS!E10" in c.affected_cells
    ]
    assert bs_fail, f"Missing BS imbalance blocker in {blockers}"

    # 2. Stale XML cached value at IS!E7
    stale_fail = [
        c
        for c in blockers
        if c.category == CheckCategory.CACHE_FRESHNESS and "IS!E7" in c.affected_cells
    ]
    assert stale_fail, f"Missing stale cache blocker in {blockers}"

    # 3. Hardcoded override in formula row at IS!E14
    override_fail = [
        c
        for c in blockers
        if c.category == CheckCategory.FORMULA_INTEGRITY and "IS!E14" in c.affected_cells
    ]
    assert override_fail, f"Missing formula override blocker in {blockers}"

    # 4. Formula error #DIV/0! at IS!E20
    err_fail = [
        c
        for c in blockers
        if c.category == CheckCategory.ERROR_CELLS and "IS!E20" in c.affected_cells
    ]
    assert err_fail, f"Missing error cell blocker in {blockers}"

    # 5. External workbook link at KPI_Summary!B15
    ext_fail = [
        c
        for c in blockers
        if c.category == CheckCategory.EXTERNAL_LINKS and "KPI_Summary!B15" in c.affected_cells
    ]
    assert ext_fail, f"Missing external link blocker in {blockers}"

    # 6. CF-to-BS cash tie-out break at CF!E14 / BS!E5
    cf_fail = [
        c
        for c in blockers
        if c.category == CheckCategory.ACCOUNTING_TIEOUT and "CF!E14" in c.affected_cells
    ]
    assert cf_fail, f"Missing CF-to-BS cash tie-out blocker in {blockers}"


def test_empty_text_unit_drift_and_hidden_row_checks(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "edge_cases.xlsx"
    wb_out = openpyxl.Workbook()
    ws = wb_out.active
    assert ws is not None
    ws.title = "KPI_Summary"
    ws["A1"] = "Metrics ($K)"
    ws["A5"] = "Empty KPI"
    ws["B5"] = None
    ws["A6"] = "Text KPI"
    ws["B6"] = "N/A"
    ws["A7"] = "Bad Pct KPI"
    ws["B7"] = 24.5  # Should be 0.245
    ws["A8"] = "Hidden KPI"
    ws["B8"] = 500.0
    ws.row_dimensions[8].hidden = True
    wb_out.save(xlsx_path)

    with load_workbook_ingested(xlsx_path, recalc_engine="none") as wb:
        manifest = KpiMappingManifest(
            workbook_name=wb.metadata.file_name,
            workbook_sha256=wb.metadata.sha256,
            kpis=[
                KpiSpec(
                    kpi_id="empty_kpi",
                    display_name="Empty KPI",
                    sheet="KPI_Summary",
                    cell="B5",
                    expected_unit=UnitScale.USD_MILLIONS,
                    period_label="Q3 2026",
                    confidence=1.0,
                ),
                KpiSpec(
                    kpi_id="text_kpi",
                    display_name="Text KPI",
                    sheet="KPI_Summary",
                    cell="B6",
                    expected_unit=UnitScale.USD_MILLIONS,
                    period_label="Q3 2026",
                    confidence=1.0,
                ),
                KpiSpec(
                    kpi_id="pct_kpi",
                    display_name="Bad Pct KPI",
                    sheet="KPI_Summary",
                    cell="B7",
                    expected_unit=UnitScale.PERCENT,
                    period_label="Q3 2026",
                    confidence=1.0,
                ),
                KpiSpec(
                    kpi_id="hidden_kpi",
                    display_name="Hidden KPI",
                    sheet="KPI_Summary",
                    cell="B8",
                    expected_unit=UnitScale.USD_MILLIONS,
                    period_label="Q3 2026",
                    confidence=1.0,
                ),
            ],
            charts=[],
        )
        report = validate_workbook(wb, manifest)

    check_ids = {c.check_id for c in report.checks}
    assert "kpi_empty_empty_kpi" in check_ids
    assert "kpi_non_numeric_text_kpi" in check_ids
    assert "kpi_percent_scale_pct_kpi" in check_ids
    assert "kpi_unit_drift_hidden_kpi" in check_ids
    assert "hidden_kpi_hidden_kpi" in check_ids
    assert report.passed is False
    assert report.warning_count >= 1


def test_shrunk_sum_range_flagged_as_formula_integrity_blocker(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "shrunk_sum.xlsx"
    wb_out = openpyxl.Workbook()
    ws = wb_out.active
    assert ws is not None
    ws.title = "IS"
    ws["A4"] = "Line Item"
    for col, period in (("B", "Q3 2025"), ("C", "Q1 2026"), ("D", "Q2 2026"), ("E", "Q3 2026")):
        ws[f"{col}4"] = period
        ws[f"{col}5"] = 10.0
        ws[f"{col}6"] = 20.0
        ws[f"{col}7"] = 30.0
    ws["A8"] = "Total"
    ws["B8"] = "=SUM(B5:B7)"
    ws["C8"] = "=SUM(C5:C7)"
    ws["D8"] = "=SUM(D5:D7)"
    ws["E8"] = "=SUM(E5:E6)"  # Dropped row 7!
    wb_out.save(xlsx_path)

    with load_workbook_ingested(xlsx_path, recalc_engine="none") as wb:
        report = validate_workbook(wb)

    drift = [
        c
        for c in report.checks
        if c.category == CheckCategory.FORMULA_INTEGRITY
        and c.severity == CheckSeverity.BLOCKER
        and "IS!E8" in c.affected_cells
    ]
    assert drift, f"Expected shrunk SUM range blocker on IS!E8, got {report.checks}"
