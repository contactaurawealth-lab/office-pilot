"""Regression tests reproducing Phase 1 false-pass and wrong-number bugs."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from pptx import Presentation

from officepilot.compiler import CompileOptions, compile_deck
from officepilot.contracts import CheckCategory, CheckSeverity, UnitScale
from officepilot.contracts.mapping import KpiMappingManifest, KpiSpec
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.validate import validate_workbook

PERIODS_4 = ("Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026")


def _write_clean_3stmt(
    path: Path,
    *,
    is_name: str = "IS",
    bs_name: str = "BS",
    cf_name: str = "CF",
    kpi_name: str = "KPI_Summary",
    include_bs: bool = True,
    include_cf: bool = True,
    bs_periods: tuple[str, ...] = PERIODS_4,
    cf_periods: tuple[str, ...] = PERIODS_4,
    is_periods: tuple[str, ...] = PERIODS_4,
    equity_label: str = "Total Equity",
    bs_assets_override: float | None = None,
    bs_liab_override: float | None = None,
    bs_equity_override: float | None = None,
    kpi_rev_override: float | None = None,
    bs_assets_per_period: tuple[float, ...] | None = None,
) -> Path:
    wb = openpyxl.Workbook()
    ws_kpi = wb.active
    assert ws_kpi is not None
    ws_kpi.title = kpi_name
    ws_is = wb.create_sheet(is_name)
    ws_bs = wb.create_sheet(bs_name) if include_bs else None
    ws_cf = wb.create_sheet(cf_name) if include_cf else None

    # IS
    ws_is["A1"] = "Income Statement ($M)"
    ws_is["A4"] = "Line Item"
    rev_vals = [100.0, 110.0, 120.0, 130.0]
    for i, p in enumerate(is_periods):
        col = openpyxl.utils.get_column_letter(i + 2)
        ws_is[f"{col}4"] = p
        ws_is[f"{col}5"] = rev_vals[i] if i < len(rev_vals) else 100.0
        ws_is[f"{col}6"] = 20.0
        ws_is[f"{col}7"] = 10.0
        ws_is[f"{col}8"] = 5.0
    ws_is["A5"] = "Revenue"
    ws_is["A6"] = "EBITDA"
    ws_is["A7"] = "Net Income"
    ws_is["A8"] = "Gross Margin %"
    for i in range(len(is_periods)):
        col = openpyxl.utils.get_column_letter(i + 2)
        ws_is[f"{col}8"] = 0.65
        ws_is[f"{col}8"].number_format = "0.0%"

    # BS
    if ws_bs is not None:
        ws_bs["A1"] = "Balance Sheet ($M)"
        ws_bs["A4"] = "Line Item"
        ws_bs["A5"] = "Cash & Equivalents"
        ws_bs["A6"] = "Total Assets"
        ws_bs["A7"] = "Total Liabilities"
        ws_bs["A8"] = equity_label
        assets_seq = bs_assets_per_period or tuple(100.0 + i * 10.0 for i in range(len(bs_periods)))
        for i, p in enumerate(bs_periods):
            col = openpyxl.utils.get_column_letter(i + 2)
            ws_bs[f"{col}4"] = p
            ws_bs[f"{col}5"] = 40.0
            a_val = bs_assets_override if bs_assets_override is not None else assets_seq[i]
            l_val = bs_liab_override if bs_liab_override is not None else 40.0
            e_val = bs_equity_override if bs_equity_override is not None else (assets_seq[i] - 40.0)
            ws_bs[f"{col}6"] = a_val
            ws_bs[f"{col}7"] = l_val
            ws_bs[f"{col}8"] = e_val

    # CF
    if ws_cf is not None:
        ws_cf["A1"] = "Cash Flow ($M)"
        ws_cf["A4"] = "Line Item"
        ws_cf["A5"] = "Operating Cash Flow"
        ws_cf["A6"] = "CapEx"
        ws_cf["A7"] = "Free Cash Flow"
        ws_cf["A8"] = "Ending Cash"
        for i, p in enumerate(cf_periods):
            col = openpyxl.utils.get_column_letter(i + 2)
            ws_cf[f"{col}4"] = p
            ws_cf[f"{col}5"] = 15.0
            ws_cf[f"{col}6"] = 5.0
            ws_cf[f"{col}7"] = 10.0
            ws_cf[f"{col}8"] = 40.0

    # KPI_Summary
    ws_kpi["A1"] = "KPI Summary ($M)"
    ws_kpi["A4"] = "KPI"
    ws_kpi["B4"] = is_periods[-1]
    ws_kpi["A5"] = "Revenue"
    last_is_col = openpyxl.utils.get_column_letter(len(is_periods) + 1)
    if kpi_rev_override is not None:
        ws_kpi["B5"] = kpi_rev_override
    else:
        ws_kpi["B5"] = f"={is_name}!{last_is_col}5" if " " not in is_name else (
            f"='{is_name}'!{last_is_col}5"
        )
    ws_kpi["A6"] = "EBITDA"
    ws_kpi["B6"] = f"={is_name}!{last_is_col}6" if " " not in is_name else (
        f"='{is_name}'!{last_is_col}6"
    )

    wb.save(path)
    return path


def test_issue1_renamed_balance_sheet_tab_blocks_imbalance(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(
        tmp_path / "renamed_bs.xlsx",
        bs_name="Balance Sheet",
        bs_assets_override=999.0,
        bs_liab_override=50.0,
        bs_equity_override=50.0,
    )
    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        report = validate_workbook(wb)
    assert report.passed is False, "Renamed 'Balance Sheet' with 999 != 100 must BLOCK"
    assert any(
        c.category == CheckCategory.ACCOUNTING_TIEOUT and c.severity == CheckSeverity.BLOCKER
        for c in report.checks
    )


def test_issue1_missing_balance_sheet_blocks(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(tmp_path / "no_bs.xlsx", include_bs=False)
    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        report = validate_workbook(wb)
    assert report.passed is False, "Workbook missing Balance Sheet must BLOCK"


def test_issue2_unmatched_equity_label_blocks(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(
        tmp_path / "weird_equity.xlsx",
        equity_label="Total Shareholder Equity",
        bs_assets_override=999.0,
        bs_liab_override=50.0,
        bs_equity_override=50.0,
    )
    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        report = validate_workbook(wb)
    assert report.passed is False, "Unmatched equity label must BLOCK, never pass"

    # Completely unrecognized label must also BLOCK (fail closed), not WARNING.
    xlsx2 = _write_clean_3stmt(
        tmp_path / "unknown_equity.xlsx",
        equity_label="Net Worth Bucket XYZ",
        bs_assets_override=999.0,
        bs_liab_override=50.0,
        bs_equity_override=50.0,
    )
    with load_workbook_ingested(xlsx2, recalc_engine="xlcalculator") as wb:
        report2 = validate_workbook(wb)
    assert report2.passed is False, "Unrecognized equity row label must BLOCK"
    assert any(
        c.category == CheckCategory.ACCOUNTING_TIEOUT and c.severity == CheckSeverity.BLOCKER
        for c in report2.checks
    )


def test_issue3_kpi_summary_mismatch_with_is_blocks(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(tmp_path / "kpi_mismatch.xlsx", kpi_rev_override=500.0)
    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        # IS Revenue is 130.0 while KPI_Summary Revenue is hardcoded 500.0.
        manifest = propose_kpi_mapping(wb)
        report = validate_workbook(wb, manifest)
    assert report.passed is False, "KPI_Summary Revenue 500 vs IS Revenue 130 must BLOCK"
    assert any(
        c.severity == CheckSeverity.BLOCKER
        and ("KPI_Summary!B5" in c.affected_cells or "revenue" in c.message.lower())
        for c in report.checks
    )


def test_issue3_untraceable_kpi_summary_item_blocks(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(tmp_path / "kpi_untraceable.xlsx")
    wb_edit = openpyxl.load_workbook(xlsx)
    ws = wb_edit["KPI_Summary"]
    ws["A7"] = "Mystery Magic Metric"
    ws["B7"] = 42.0
    wb_edit.save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        manifest = propose_kpi_mapping(wb)
        report = validate_workbook(wb, manifest)
    assert report.passed is False, "Untraceable KPI_Summary metric must BLOCK"


def test_issue4_misaligned_periods_block_and_never_mix_columns(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(
        tmp_path / "misaligned_periods.xlsx",
        bs_periods=("Q4 2025", "Q1 2026", "Q2 2026"),
        cf_periods=("Q1 2026", "Q2 2026", "Q3 2026"),
        is_periods=("Q1 2026", "Q2 2026", "Q3 2026"),
        bs_assets_per_period=(777.0, 110.0, 120.0),
    )
    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        manifest = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, manifest)
        assert report.passed is False, "Misaligned BS vs CF periods must BLOCK"

        result = compile_deck(
            wb,
            manifest,
            report,
            tmp_path / "misaligned.pptx",
            options=CompileOptions(allow_blocked=True, strict_layout=False),
        )
    prs = Presentation(str(result.output_path))
    s4_tables = [s.table for s in prs.slides[3].shapes if s.has_table]
    assert s4_tables
    tbl = s4_tables[0]
    headers = [tbl.cell(0, c).text for c in range(len(tbl.columns))]
    assert "Q1 2026" in headers
    q1_col = headers.index("Q1 2026")
    total_assets_row = next(
        r for r in range(1, len(tbl.rows)) if "total assets" in tbl.cell(r, 0).text.lower()
    )
    assert "$777.0M" not in tbl.cell(total_assets_row, q1_col).text, (
        "Slide 4 printed Q4 2025 Total Assets ($777.0M) under Q1 2026!"
    )


def test_issue5_slide2_and_slide5_never_claim_reconciled_without_bs(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(tmp_path / "no_bs_wording.xlsx", include_bs=False)
    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        manifest = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, manifest)
        result = compile_deck(
            wb,
            manifest,
            report,
            tmp_path / "no_bs.pptx",
            options=CompileOptions(allow_blocked=True, strict_layout=False),
        )
    prs = Presentation(str(result.output_path))
    s2_text = " ".join(s.text_frame.text for s in prs.slides[1].shapes if s.has_text_frame).lower()
    assert "reconciled against primary statements" not in s2_text, (
        "Slide 2 falsely claims metrics are reconciled when Balance Sheet is missing"
    )
    s5_bs_status = [
        s.text_frame.text
        for s in prs.slides[4].shapes
        if s.has_text_frame and s.name == "s5_pill_val_0"
    ]
    assert s5_bs_status and s5_bs_status[0] != "PASS", (
        "Slide 5 BS Tie-Out pill falsely shows PASS when Balance Sheet is missing"
    )


def test_issue6_unverified_formulas_block_by_default(tmp_path: Path) -> None:
    xlsx = tmp_path / "unverified.xlsx"
    wb_out = openpyxl.Workbook()
    ws = wb_out.active
    assert ws is not None
    ws.title = "IS"
    ws["A4"] = "Line Item"
    ws["B4"] = "Q1 2026"
    ws["C4"] = "Q2 2026"
    ws["A5"] = "Revenue"
    ws["B5"] = 100.0
    ws["C5"] = "=B5*1.1"  # No recalc run -> unverified!
    wb_out.save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="none") as wb:
        manifest = KpiMappingManifest(
            workbook_name=wb.metadata.file_name,
            workbook_sha256=wb.metadata.sha256,
            kpis=[
                KpiSpec(
                    kpi_id="rev",
                    display_name="Revenue",
                    sheet="IS",
                    cell="C5",
                    expected_unit=UnitScale.USD_MILLIONS,
                    period_label="Q2 2026",
                    confidence=1.0,
                )
            ],
            charts=[],
        )
        report = validate_workbook(wb, manifest)
    assert report.passed is False, "Unverified formula behind reported KPI must BLOCK by default"
    assert any(
        c.category == CheckCategory.CACHE_FRESHNESS and c.severity == CheckSeverity.BLOCKER
        for c in report.checks
    )


def test_issue6_fewer_than_three_periods_does_not_skip_override_check(tmp_path: Path) -> None:
    xlsx = _write_clean_3stmt(
        tmp_path / "two_periods_override.xlsx",
        is_periods=("Q1 2026", "Q2 2026"),
        bs_periods=("Q1 2026", "Q2 2026"),
        cf_periods=("Q1 2026", "Q2 2026"),
    )
    wb_edit = openpyxl.load_workbook(xlsx)
    ws_is = wb_edit["IS"]
    ws_is["A9"] = "Gross Profit"
    ws_is["B9"] = "=B5-B6"
    ws_is["C9"] = 999.0  # Hardcoded override in 2-period formula row!
    wb_edit.save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        report = validate_workbook(wb)
    assert any(
        c.category == CheckCategory.FORMULA_INTEGRITY
        and c.severity == CheckSeverity.BLOCKER
        and "IS!C9" in c.affected_cells
        for c in report.checks
    ), "Hardcoded override in a 2-period formula row must not be silently skipped"
