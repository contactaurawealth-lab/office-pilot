"""Corpus of 16 messy financial workbooks with known expected outcomes (0 false passes)."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

import openpyxl
import pytest

from officepilot.contracts import CheckCategory, CheckSeverity, UnitScale
from officepilot.ingest import load_workbook_ingested, propose_kpi_mapping
from officepilot.validate import validate_workbook


def _base_3stmt(
    *,
    is_name: str = "IS",
    bs_name: str = "BS",
    cf_name: str = "CF",
    unit_hdr: str = "USD Millions",
    periods: tuple[str, ...] = ("Q1 2026", "Q2 2026", "Q3 2026"),
) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    ws_is = wb.active
    assert ws_is is not None
    ws_is.title = is_name
    ws_is["A1"] = f"Income Statement ({unit_hdr})"
    ws_is["A4"] = "Line Item"
    ws_is["A5"] = "Revenue"
    ws_is["A6"] = "EBITDA"
    for i, p in enumerate(periods, start=2):
        ws_is.cell(row=4, column=i, value=p)
        ws_is.cell(row=5, column=i, value=100.0 + i * 5)
        ws_is.cell(row=6, column=i, value=20.0 + i)

    ws_bs = wb.create_sheet(bs_name)
    ws_bs["A1"] = f"Balance Sheet ({unit_hdr})"
    ws_bs["A4"] = "Line Item"
    ws_bs["A5"] = "Cash & Equivalents"
    ws_bs["A6"] = "Total Assets"
    ws_bs["A7"] = "Total Liabilities"
    ws_bs["A8"] = "Total Equity"
    for i, p in enumerate(periods, start=2):
        ws_bs.cell(row=4, column=i, value=p)
        ws_bs.cell(row=5, column=i, value=40.0)
        ws_bs.cell(row=6, column=i, value=100.0)
        ws_bs.cell(row=7, column=i, value=40.0)
        ws_bs.cell(row=8, column=i, value=60.0)

    ws_cf = wb.create_sheet(cf_name)
    ws_cf["A1"] = f"Cash Flow ({unit_hdr})"
    ws_cf["A4"] = "Line Item"
    ws_cf["A5"] = "Ending Cash"
    for i, p in enumerate(periods, start=2):
        ws_cf.cell(row=4, column=i, value=p)
        ws_cf.cell(row=5, column=i, value=40.0)
    return wb


def _case_clean_baseline() -> openpyxl.Workbook:
    return _base_3stmt()


def _case_renamed_bs_imbalanced() -> openpyxl.Workbook:
    wb = _base_3stmt(bs_name="Balance Sheet")
    wb["Balance Sheet"]["D6"] = 999.0
    return wb


def _case_missing_bs() -> openpyxl.Workbook:
    wb = _base_3stmt()
    del wb["BS"]
    return wb


def _case_missing_cf() -> openpyxl.Workbook:
    wb = _base_3stmt()
    del wb["CF"]
    return wb


def _case_missing_is() -> openpyxl.Workbook:
    wb = _base_3stmt()
    del wb["IS"]
    return wb


def _case_duplicate_bs_tabs() -> openpyxl.Workbook:
    wb = _base_3stmt()
    ws2 = wb.create_sheet("Balance Sheet")
    ws2["A1"] = "Balance Sheet (USD Millions)"
    return wb


def _case_unmatched_equity_label() -> openpyxl.Workbook:
    wb = _base_3stmt()
    wb["BS"]["A8"] = "Random Equity Label"
    wb["BS"]["D6"] = 500.0
    return wb


def _case_cash_tieout_break() -> openpyxl.Workbook:
    wb = _base_3stmt()
    wb["CF"]["D5"] = 99.0
    return wb


def _case_misaligned_periods() -> openpyxl.Workbook:
    wb = _base_3stmt()
    wb["BS"]["B4"] = "Q4 2025"
    wb["BS"]["C4"] = "Q1 2026"
    wb["BS"]["D4"] = "Q2 2026"
    return wb


def _case_summary_rev_mismatch() -> openpyxl.Workbook:
    wb = _base_3stmt()
    ws_k = wb.create_sheet("KPI_Summary")
    ws_k["A1"] = "KPI Summary (USD Millions)"
    ws_k["A4"] = "KPI"
    ws_k["B4"] = "Q3 2026"
    ws_k["A5"] = "Revenue"
    ws_k["B5"] = 999.0
    return wb


def _case_summary_untraceable_kpi() -> openpyxl.Workbook:
    wb = _base_3stmt()
    ws_k = wb.create_sheet("KPI_Summary")
    ws_k["A1"] = "KPI Summary (USD Millions)"
    ws_k["A4"] = "KPI"
    ws_k["B4"] = "Q3 2026"
    ws_k["A5"] = "Arbitrary Magic Number"
    ws_k["B5"] = 123.0
    return wb


def _case_hardcoded_override_in_2_period_row() -> openpyxl.Workbook:
    wb = _base_3stmt(periods=("Q1 2026", "Q2 2026"))
    ws = wb["IS"]
    ws["A7"] = "Margin Proxy"
    ws["B7"] = "=B6/B5"
    ws["C7"] = 0.99
    return wb


def _case_formula_error_token() -> openpyxl.Workbook:
    wb = _base_3stmt()
    wb["IS"]["D6"] = "#REF!"
    return wb


def _case_external_link() -> openpyxl.Workbook:
    wb = _base_3stmt()
    wb["IS"]["D5"] = "=[Other.xlsx]Sheet1!A1"
    return wb


def _case_conflicting_currency_units() -> openpyxl.Workbook:
    wb = _base_3stmt()
    wb["BS"]["A1"] = "Balance Sheet (INR Crores)"
    return wb


def _case_unverified_formula_default_block() -> openpyxl.Workbook:
    wb = _base_3stmt()
    wb["IS"]["D6"] = "=D5*0.2"  # Saved by openpyxl with no XML cached value!
    return wb


def _case_missing_currency_header() -> openpyxl.Workbook:
    wb = _base_3stmt(unit_hdr="Figures")
    return wb


CORPUS: list[tuple[str, Callable[[], openpyxl.Workbook], bool, CheckCategory | None]] = [
    ("01_clean_baseline", _case_clean_baseline, True, None),
    (
        "02_renamed_bs_imbalanced",
        _case_renamed_bs_imbalanced,
        False,
        CheckCategory.ACCOUNTING_TIEOUT,
    ),
    ("03_missing_bs", _case_missing_bs, False, CheckCategory.ACCOUNTING_TIEOUT),
    ("04_missing_cf", _case_missing_cf, False, CheckCategory.ACCOUNTING_TIEOUT),
    ("05_missing_is", _case_missing_is, False, CheckCategory.ACCOUNTING_TIEOUT),
    ("06_duplicate_bs_tabs", _case_duplicate_bs_tabs, False, CheckCategory.ACCOUNTING_TIEOUT),
    (
        "07_unmatched_equity_label",
        _case_unmatched_equity_label,
        False,
        CheckCategory.ACCOUNTING_TIEOUT,
    ),
    ("08_cash_tieout_break", _case_cash_tieout_break, False, CheckCategory.ACCOUNTING_TIEOUT),
    ("09_misaligned_periods", _case_misaligned_periods, False, CheckCategory.ACCOUNTING_TIEOUT),
    ("10_summary_rev_mismatch", _case_summary_rev_mismatch, False, CheckCategory.ACCOUNTING_TIEOUT),
    (
        "11_summary_untraceable_kpi",
        _case_summary_untraceable_kpi,
        False,
        CheckCategory.ACCOUNTING_TIEOUT,
    ),
    (
        "12_hardcoded_override_2p",
        _case_hardcoded_override_in_2_period_row,
        False,
        CheckCategory.FORMULA_INTEGRITY,
    ),
    ("13_formula_error_token", _case_formula_error_token, False, CheckCategory.ERROR_CELLS),
    ("14_external_link", _case_external_link, False, CheckCategory.EXTERNAL_LINKS),
    (
        "15_conflicting_units",
        _case_conflicting_currency_units,
        False,
        CheckCategory.UNIT_CONSISTENCY,
    ),
    (
        "16_unverified_formula",
        _case_unverified_formula_default_block,
        False,
        CheckCategory.CACHE_FRESHNESS,
    ),
    (
        "17_missing_currency_header",
        _case_missing_currency_header,
        False,
        CheckCategory.UNIT_CONSISTENCY,
    ),
]


@pytest.mark.parametrize(("name", "builder", "expected_pass", "expected_cat"), CORPUS)
def test_messy_corpus_zero_false_passes(
    tmp_path: Path,
    name: str,
    builder: Callable[[], openpyxl.Workbook],
    expected_pass: bool,
    expected_cat: CheckCategory | None,
) -> None:
    xlsx = tmp_path / f"{name}.xlsx"
    builder().save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as wb:
        manifest = propose_kpi_mapping(wb)
        report = validate_workbook(wb, manifest)

    assert report.passed is expected_pass, (
        f"Corpus case {name!r}: expected passed={expected_pass}, got {report.passed} "
        f"(checks={[(c.check_id, c.severity.value) for c in report.checks]})"
    )
    if expected_cat is not None:
        assert any(
            c.category == expected_cat and c.severity == CheckSeverity.BLOCKER
            for c in report.checks
        ), f"Corpus case {name!r}: missing BLOCKER in {expected_cat.value}"
    # Double check: clean_baseline must have explicit unit detection & zero blockers
    if name == "01_clean_baseline":
        assert all(k.expected_unit != UnitScale.UNKNOWN for k in manifest.kpis)
