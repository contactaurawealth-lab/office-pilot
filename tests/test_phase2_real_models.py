"""Phase 2 tests: editable mappings, period formats, currencies/scales, >200% pct, pagination."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl
import pytest
from pptx import Presentation

from officepilot.compiler import CompileOptions, compile_deck
from officepilot.contracts import (
    CheckCategory,
    CheckSeverity,
    Currency,
    KpiMappingManifest,
    KpiSpec,
    Scale,
    UnitScale,
    load_mapping_file,
    save_mapping_file,
)
from officepilot.exceptions import CompilerError, MappingError
from officepilot.ingest import (
    load_workbook_ingested,
    lock_manifest,
    parse_period_header,
    propose_kpi_mapping,
    sort_periods_chronologically,
)
from officepilot.validate import validate_workbook


def test_period_parser_and_chronological_sort() -> None:
    samples = [
        ("FY27E", "FY2027E"),
        ("Q3-26", "Q3 2026"),
        ("Sep-26", "Sep-26"),
        ("FY26A", "FY2026A"),
        (dt.date(2026, 6, 30), "Jun-26"),
        ("Q1 2026", "Q1 2026"),
    ]
    parsed = []
    for raw, expected_disp in samples:
        p = parse_period_header(raw)
        assert p is not None, f"Failed to parse period {raw!r}"
        assert p.display_label == expected_disp
        parsed.append(p)

    # Canonical equality across formatting styles
    p_a = parse_period_header("Q3-26")
    p_b = parse_period_header("Q3 2026")
    p_c = parse_period_header("2026 Q3")
    assert p_a is not None and p_b is not None and p_c is not None
    assert p_a.canonical_key == p_b.canonical_key == p_c.canonical_key

    # Real date matches text month header
    d_sep = parse_period_header(dt.date(2026, 9, 30))
    t_sep = parse_period_header("Sep-26")
    assert d_sep is not None and t_sep is not None
    assert d_sep.canonical_key == t_sep.canonical_key

    ordered = sort_periods_chronologically(parsed)
    assert [p.display_label for p in ordered] == [
        "Q1 2026",
        "Jun-26",
        "Sep-26",
        "Q3 2026",
        "FY2026A",
        "FY2027E",
    ]


def test_user_editable_mapping_roundtrip_and_unconfirmed_guess_block(tmp_path: Path) -> None:
    xlsx = tmp_path / "inr_crores.xlsx"
    wb = openpyxl.Workbook()
    ws_is = wb.active
    assert ws_is is not None
    ws_is.title = "P&L"
    ws_is["A1"] = "Profit & Loss (INR Crores)"
    ws_is["A4"] = "Line Item"
    for col, p in (("B", "FY25A"), ("C", "FY26A"), ("D", "FY27E")):
        ws_is[f"{col}4"] = p
        ws_is[f"{col}5"] = 100.0
        ws_is[f"{col}6"] = 25.0
    ws_is["A5"] = "Revenue"
    ws_is["A6"] = "EBITDA"

    ws_bs = wb.create_sheet("Statement of Financial Position")
    ws_bs["A1"] = "Balance Sheet (INR Crores)"
    ws_bs["A4"] = "Line Item"
    ws_bs["A5"] = "Cash"
    ws_bs["A6"] = "Total Assets"
    ws_bs["A7"] = "Total Liabilities"
    ws_bs["A8"] = "Owners Net Worth"  # Custom label requiring mapping file!
    for col, p in (("B", "FY25A"), ("C", "FY26A"), ("D", "FY27E")):
        ws_bs[f"{col}4"] = p
        ws_bs[f"{col}5"] = 30.0
        ws_bs[f"{col}6"] = 200.0
        ws_bs[f"{col}7"] = 80.0
        ws_bs[f"{col}8"] = 120.0

    ws_cf = wb.create_sheet("Cash Flows")
    ws_cf["A1"] = "Cash Flows (INR Crores)"
    ws_cf["A4"] = "Line Item"
    ws_cf["A5"] = "Ending Cash"
    for col, p in (("B", "FY25A"), ("C", "FY26A"), ("D", "FY27E")):
        ws_cf[f"{col}4"] = p
        ws_cf[f"{col}5"] = 30.0
    wb.save(xlsx)

    mapping_path = tmp_path / "mapping.json"
    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as ingested:
        draft = propose_kpi_mapping(ingested)
        assert draft.currency == Currency.INR
        assert draft.scale == Scale.CRORES
        assert draft.confirmed is False
        assert draft.guessed_fields

        # Unconfirmed guessed mapping MUST refuse to lock!
        with pytest.raises(MappingError, match="unconfirmed"):
            lock_manifest(draft, ingested.metadata.sha256)

        # User edits mapping file to confirm custom equity label and sheet roles.
        edited = draft.model_copy(
            update={
                "confirmed": True,
                "row_labels": {"total_equity": "Owners Net Worth"},
                "report_title": "FY27E Board Review",
            }
        )
        save_mapping_file(edited, mapping_path)
        reloaded = load_mapping_file(mapping_path)
        locked = lock_manifest(reloaded, ingested.metadata.sha256)
        report = validate_workbook(ingested, locked)
        assert report.passed is True, f"Expected pass after mapping, got {report.checks}"

        res = compile_deck(
            ingested,
            locked,
            report,
            tmp_path / "inr_deck.pptx",
            options=CompileOptions(strict_layout=False),
        )
        prs = Presentation(str(res.output_path))
        full_text = " ".join(
            s.text_frame.text for sl in prs.slides for s in sl.shapes if s.has_text_frame
        )
        assert "₹" in full_text
        assert "Cr" in full_text
        assert "Q3 2026" not in full_text


def test_real_250_percent_growth_passes_while_unformatted_24_5_blocks(tmp_path: Path) -> None:
    xlsx = tmp_path / "high_growth.xlsx"
    wb = openpyxl.Workbook()
    ws_is = wb.active
    assert ws_is is not None
    ws_is.title = "IS"
    ws_is["A1"] = "Income Statement (EUR Millions)"
    ws_is["A4"] = "Line Item"
    for col, p in (("B", "FY25A"), ("C", "FY26A"), ("D", "FY27E")):
        ws_is[f"{col}4"] = p
        ws_is[f"{col}5"] = 10.0
    ws_is["A5"] = "Revenue"
    ws_is["A6"] = "Hyper Growth %"
    ws_is["D6"] = 2.5
    ws_is["D6"].number_format = "0.0%"  # Real 250.0% growth!
    ws_is["A7"] = "Unformatted Pct"
    ws_is["D7"] = 24.5
    ws_is["D7"].number_format = "General"

    ws_bs = wb.create_sheet("BS")
    ws_bs["A1"] = "Balance Sheet (EUR Millions)"
    ws_bs["A4"] = "Line Item"
    ws_bs["A5"] = "Cash"
    ws_bs["A6"] = "Total Assets"
    ws_bs["A7"] = "Total Liabilities"
    ws_bs["A8"] = "Total Equity"
    for col, p in (("B", "FY25A"), ("C", "FY26A"), ("D", "FY27E")):
        ws_bs[f"{col}4"] = p
        ws_bs[f"{col}5"] = 5.0
        ws_bs[f"{col}6"] = 10.0
        ws_bs[f"{col}7"] = 4.0
        ws_bs[f"{col}8"] = 6.0

    ws_cf = wb.create_sheet("CF")
    ws_cf["A1"] = "Cash Flow (EUR Millions)"
    ws_cf["A4"] = "Line Item"
    ws_cf["A5"] = "Ending Cash"
    for col, p in (("B", "FY25A"), ("C", "FY26A"), ("D", "FY27E")):
        ws_cf[f"{col}4"] = p
        ws_cf[f"{col}5"] = 5.0
    wb.save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as ingested:
        manifest = KpiMappingManifest(
            workbook_name=ingested.metadata.file_name,
            workbook_sha256=ingested.metadata.sha256,
            currency=Currency.EUR,
            scale=Scale.MILLIONS,
            kpis=[
                KpiSpec(
                    kpi_id="growth_250",
                    display_name="Hyper Growth %",
                    sheet="IS",
                    cell="D6",
                    expected_unit=UnitScale.PERCENT,
                    period_label="FY27E",
                    confidence=1.0,
                ),
                KpiSpec(
                    kpi_id="bad_pct",
                    display_name="Unformatted Pct",
                    sheet="IS",
                    cell="D7",
                    expected_unit=UnitScale.PERCENT,
                    period_label="FY27E",
                    confidence=1.0,
                ),
            ],
            charts=[],
        )
        report = validate_workbook(ingested, manifest)
    ids = {c.check_id for c in report.checks}
    assert "kpi_percent_scale_growth_250" not in ids, "Real 250% growth (2.5 as 0.0%) must PASS"
    assert "kpi_percent_scale_bad_pct" in ids, "Unformatted 24.5 PERCENT KPI must BLOCK"


def test_ambiguous_currency_or_scale_blocks(tmp_path: Path) -> None:
    xlsx = tmp_path / "mixed_units.xlsx"
    wb = openpyxl.Workbook()
    ws_is = wb.active
    assert ws_is is not None
    ws_is.title = "IS"
    ws_is["A1"] = "Income Statement ($M)"
    ws_is["A4"] = "Line Item"
    ws_is["B4"] = "Q1 2026"
    ws_is["A5"] = "Revenue"
    ws_is["B5"] = 10.0

    ws_bs = wb.create_sheet("BS")
    ws_bs["A1"] = "Balance Sheet ($K)"  # Conflicts with IS $M!
    ws_bs["A4"] = "Line Item"
    ws_bs["B4"] = "Q1 2026"
    ws_bs["A5"] = "Cash"
    ws_bs["B5"] = 5.0
    ws_bs["A6"] = "Total Assets"
    ws_bs["B6"] = 10.0
    ws_bs["A7"] = "Total Liabilities"
    ws_bs["B7"] = 4.0
    ws_bs["A8"] = "Total Equity"
    ws_bs["B8"] = 6.0

    ws_cf = wb.create_sheet("CF")
    ws_cf["A1"] = "Cash Flow ($M)"
    ws_cf["A4"] = "Line Item"
    ws_cf["B4"] = "Q1 2026"
    ws_cf["A5"] = "Ending Cash"
    ws_cf["B5"] = 5.0
    wb.save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as ingested:
        report = validate_workbook(ingested)
    assert report.passed is False
    assert any(
        c.category == CheckCategory.UNIT_CONSISTENCY and c.severity == CheckSeverity.BLOCKER
        for c in report.checks
    )


def test_many_kpis_and_many_periods_paginate_without_dropping(tmp_path: Path) -> None:
    xlsx = tmp_path / "many_kpis_periods.xlsx"
    wb = openpyxl.Workbook()
    ws_is = wb.active
    assert ws_is is not None
    ws_is.title = "IS"
    periods = (
        "Q1 2025",
        "Q2 2025",
        "Q3 2025",
        "Q4 2025",
        "Q1 2026",
        "Q2 2026",
        "Q3 2026",
        "Q4 2026",
    )
    ws_is["A1"] = "Income Statement (USD Millions)"
    ws_is["A4"] = "Line Item"
    for i, p in enumerate(periods, start=2):
        ws_is.cell(row=4, column=i, value=p)
    for r in range(5, 17):
        ws_is.cell(row=r, column=1, value=f"Metric {r - 4}")
        for i in range(2, 2 + len(periods)):
            ws_is.cell(row=r, column=i, value=float(r * 10 + i))

    ws_bs = wb.create_sheet("BS")
    ws_bs["A1"] = "Balance Sheet (USD Millions)"
    ws_bs["A4"] = "Line Item"
    ws_bs["A5"] = "Cash"
    ws_bs["A6"] = "Total Assets"
    ws_bs["A7"] = "Total Liabilities"
    ws_bs["A8"] = "Total Equity"
    for i, p in enumerate(periods, start=2):
        ws_bs.cell(row=4, column=i, value=p)
        ws_bs.cell(row=5, column=i, value=25.0)
        ws_bs.cell(row=6, column=i, value=100.0)
        ws_bs.cell(row=7, column=i, value=40.0)
        ws_bs.cell(row=8, column=i, value=60.0)

    ws_cf = wb.create_sheet("CF")
    ws_cf["A1"] = "Cash Flow (USD Millions)"
    ws_cf["A4"] = "Line Item"
    ws_cf["A5"] = "Ending Cash"
    for i, p in enumerate(periods, start=2):
        ws_cf.cell(row=4, column=i, value=p)
        ws_cf.cell(row=5, column=i, value=25.0)
    wb.save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as ingested:
        kpis = [
            KpiSpec(
                kpi_id=f"metric_{k}",
                display_name=f"Metric {k}",
                sheet="IS",
                cell=f"I{k + 4}",
                expected_unit=UnitScale.USD_MILLIONS,
                period_label="Q4 2026",
                confidence=1.0,
            )
            for k in range(1, 13)
        ]
        manifest = KpiMappingManifest(
            workbook_name=ingested.metadata.file_name,
            workbook_sha256=ingested.metadata.sha256,
            locked=True,
            confirmed=True,
            currency=Currency.USD,
            scale=Scale.MILLIONS,
            report_title="8-Period 12-KPI Review",
            kpis=kpis,
            charts=[],
        )
        report = validate_workbook(ingested, manifest)
        assert report.passed is True
        res = compile_deck(ingested, manifest, report, tmp_path / "paginated.pptx")

    prs = Presentation(str(res.output_path))
    # 1 cover + 2 KPI (9+3) + 1 revenue + 2 stmt (6+2) + 2 ledger (10+2) = 8 slides
    assert res.slide_count == 8
    assert len(prs.slides) == 8
    # Every single one of the 12 KPIs appears in lineage (none dropped!)
    kpi_cards = {
        e.element_name
        for e in res.audit_manifest.entries
        if e.element_name.startswith("kpi_card_")
    }
    assert len(kpi_cards) == 12
    ledger_rows = {
        e.element_name
        for e in res.audit_manifest.entries
        if e.element_name.startswith("audit_ledger_")
    }
    assert len(ledger_rows) == 12
    # Page count stamped dynamically as "i / 8"
    assert any(
        s.has_text_frame and "8 / 8" in s.text_frame.text for s in prs.slides[7].shapes
    )
    # Zero unconfirmed-guess bypass when locked manually
    unconf = manifest.model_copy(
        update={"guessed_fields": ["sheet_role:balance_sheet"], "confirmed": False}
    )
    with (
        load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as ingested,
        pytest.raises(CompilerError, match="unconfirmed"),
    ):
        compile_deck(ingested, unconf, report, tmp_path / "blocked.pptx")
