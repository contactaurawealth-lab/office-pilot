"""Tests for Pydantic v2 contracts, strict validation, and JSON round-trips."""

from __future__ import annotations

import pytest
from pydantic import ValidationError as PydanticValidationError

from officepilot.contracts import (
    AuditManifest,
    CellProvenance,
    ChartSeriesSpec,
    CheckCategory,
    CheckSeverity,
    KpiMappingManifest,
    KpiSpec,
    SlideLineageEntry,
    UnitScale,
    ValidationCheck,
    ValidationReport,
    ValueOrigin,
)

SHA_A = "a" * 64


def test_cell_provenance_round_trip_and_citation_label() -> None:
    prov = CellProvenance(
        workbook_name="acme_q3_2026_clean.xlsx",
        sheet="IS",
        cell="$d$14",
        range_ref="b14:e14",
        raw_formula="=D12+D13",
        cached_value=28.5,
        recalculated_value=28.5,
        origin=ValueOrigin.FORMULA_VERIFIED,
        number_format="$#,##0.0",
        unit_scale=UnitScale.USD_MILLIONS,
    )
    assert prov.cell == "D14"
    assert prov.range_ref == "B14:E14"
    assert (
        prov.citation_label == "acme_q3_2026_clean.xlsx -> IS!D14 [Formula: Verified]"
    )

    unverified = prov.model_copy(update={"origin": ValueOrigin.FORMULA_CACHED_UNVERIFIED})
    assert "[Formula: Cached/Unverified]" in unverified.citation_label

    hardcoded = prov.model_copy(update={"origin": ValueOrigin.CONSTANT_HARDCODED})
    assert "[Hardcoded]" in hardcoded.citation_label

    raw_json = prov.model_dump_json()
    reloaded = CellProvenance.model_validate_json(raw_json)
    assert reloaded == prov


def test_cell_provenance_rejects_extra_fields_and_bad_a1() -> None:
    with pytest.raises(PydanticValidationError):
        CellProvenance(
            workbook_name="w.xlsx",
            sheet="IS",
            cell="D14",
            origin=ValueOrigin.EMPTY,
            unexpected_field="boom",  # type: ignore[call-arg]
        )

    for bad in ("", "14D", "A0", "AAAA1", "D14:E14", "IS!D14"):
        with pytest.raises(PydanticValidationError):
            CellProvenance(
                workbook_name="w.xlsx",
                sheet="IS",
                cell=bad,
                origin=ValueOrigin.EMPTY,
            )


def test_validation_report_invariants() -> None:
    blocker = ValidationCheck(
        check_id="b1",
        category=CheckCategory.ACCOUNTING_TIEOUT,
        severity=CheckSeverity.BLOCKER,
        message="Imbalance",
        affected_cells=["BS!E10"],
    )
    warning = ValidationCheck(
        check_id="w1",
        category=CheckCategory.HIDDEN_DATA,
        severity=CheckSeverity.WARNING,
        message="Hidden row",
    )

    ok_report = ValidationReport.from_checks(
        workbook_name="w.xlsx",
        workbook_sha256=SHA_A,
        recalculation_engine="xlcalculator",
        checks=[blocker, warning],
    )
    assert ok_report.blocker_count == 1
    assert ok_report.warning_count == 1
    assert ok_report.passed is False

    # Mismatched blocker count
    with pytest.raises(PydanticValidationError):
        ValidationReport(
            workbook_name="w.xlsx",
            workbook_sha256=SHA_A,
            recalculation_engine="xlcalculator",
            passed=True,
            blocker_count=0,
            warning_count=1,
            checks=[blocker, warning],
        )

    # Mismatched passed flag
    with pytest.raises(PydanticValidationError):
        ValidationReport(
            workbook_name="w.xlsx",
            workbook_sha256=SHA_A,
            recalculation_engine="xlcalculator",
            passed=True,
            blocker_count=1,
            warning_count=1,
            checks=[blocker, warning],
        )


def test_mapping_and_audit_manifest_round_trip() -> None:
    kpi = KpiSpec(
        kpi_id="revenue",
        display_name="Revenue",
        sheet="KPI_Summary",
        cell="b5",
        expected_unit=UnitScale.USD_MILLIONS,
        period_label="Q3 2026",
        confidence=1.0,
    )
    chart = ChartSeriesSpec(
        chart_id="rev_trend",
        title="Revenue",
        chart_type="column",
        category_sheet="IS",
        category_range="e4:b4",
        value_sheet="IS",
        value_range="b5:e5",
        unit_label="$M",
    )
    assert kpi.cell == "B5"
    assert chart.category_range == "B4:E4"

    manifest = KpiMappingManifest(
        workbook_name="w.xlsx",
        workbook_sha256=SHA_A,
        kpis=[kpi],
        charts=[chart],
    )
    assert KpiMappingManifest.model_validate_json(manifest.model_dump_json()) == manifest

    with pytest.raises(PydanticValidationError):
        KpiSpec(
            kpi_id="bad",
            display_name="Bad",
            sheet="IS",
            cell="B5",
            expected_unit=UnitScale.USD_MILLIONS,
            period_label="Q3 2026",
            confidence=1.5,
        )

    report = ValidationReport.from_checks(
        workbook_name="w.xlsx",
        workbook_sha256=SHA_A,
        recalculation_engine="xlcalculator",
        checks=[],
    )
    entry = SlideLineageEntry(
        slide_number=1,
        slide_title="Executive Summary",
        element_name="kpi_revenue",
        rendered_text="$125.0M",
        provenance=CellProvenance(
            workbook_name="w.xlsx",
            sheet="KPI_Summary",
            cell="B5",
            cached_value=125.0,
            recalculated_value=125.0,
            origin=ValueOrigin.FORMULA_VERIFIED,
            unit_scale=UnitScale.USD_MILLIONS,
        ),
    )
    audit = AuditManifest(
        generated_at_utc="2026-12-25T00:00:00Z",
        officepilot_version="0.1.0",
        workbook_name="w.xlsx",
        workbook_sha256=SHA_A,
        output_pptx_name="deck.pptx",
        validation_report=report,
        entries=[entry],
    )
    assert AuditManifest.model_validate_json(audit.model_dump_json()) == audit
