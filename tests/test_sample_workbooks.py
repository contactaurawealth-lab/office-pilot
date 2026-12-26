"""Verify deterministic 3-statement clean and broken sample workbooks."""

from __future__ import annotations

from pathlib import Path

import openpyxl

SAMPLES_DIR = Path(__file__).resolve().parent.parent / "samples"
CLEAN_PATH = SAMPLES_DIR / "acme_q3_2026_clean.xlsx"
BROKEN_PATH = SAMPLES_DIR / "acme_q3_2026_broken.xlsx"


def test_clean_workbook_has_formulas_and_populated_caches() -> None:
    assert CLEAN_PATH.is_file()
    wb_f = openpyxl.load_workbook(CLEAN_PATH, data_only=False)
    wb_v = openpyxl.load_workbook(CLEAN_PATH, data_only=True)
    try:
        assert wb_f.sheetnames == ["KPI_Summary", "IS", "BS", "CF"]
        expected_ranges = {
            "KPI_REV_Q3",
            "KPI_REV_YOY_Q3",
            "KPI_GM_Q3",
            "KPI_EBITDA_Q3",
            "KPI_EBITDA_MARGIN_Q3",
            "KPI_NI_Q3",
            "KPI_FCF_Q3",
            "KPI_CASH_Q3",
            "KPI_NET_DEBT_Q3",
        }
        assert expected_ranges.issubset(set(wb_f.defined_names.keys()))

        # Every formula cell must carry a non-None cached value.
        for sheet in wb_f.sheetnames:
            ws_f = wb_f[sheet]
            ws_v = wb_v[sheet]
            for row in ws_f.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        cached = ws_v[cell.coordinate].value
                        assert cached is not None, (
                            f"Missing cached value for {sheet}!{cell.coordinate} ({cell.value})"
                        )

        assert wb_v["BS"]["E20"].value == 0.0
        assert wb_v["CF"]["E14"].value == wb_v["BS"]["E5"].value == 71.0
        assert wb_v["KPI_Summary"]["B5"].value == 125.0
        assert wb_v["KPI_Summary"]["B13"].value == -35.0
    finally:
        wb_f.close()
        wb_v.close()


def test_broken_workbook_contains_all_six_flaws() -> None:
    assert BROKEN_PATH.is_file()
    wb_f = openpyxl.load_workbook(BROKEN_PATH, data_only=False)
    wb_v = openpyxl.load_workbook(BROKEN_PATH, data_only=True)
    try:
        # 1. Balance sheet imbalance (+4.5M)
        assert wb_v["BS"]["E20"].value == 4.5
        # 2. Stale XML cache on IS!E7 (formula intact, cache 87.0 vs true 85.0)
        assert wb_f["IS"]["E7"].value == "=E5-E6"
        assert wb_v["IS"]["E7"].value == 87.0
        # 3. Hardcoded override in IS!E14 while B14:D14 are formulas
        assert isinstance(wb_f["IS"]["E14"].value, (int, float))
        assert str(wb_f["IS"]["D14"].value).startswith("=")
        # 4. Formula error #DIV/0! at IS!E20
        assert wb_f["IS"]["E20"].value == "=1/0"
        assert wb_v["IS"]["E20"].value == "#DIV/0!"
        # 5. External workbook link at KPI_Summary!B15
        assert wb_f["KPI_Summary"]["B15"].value == "=[ExternalBudget2026.xlsx]Sheet1!B4"
        # 6. CF-to-BS tie-out break (-1.2M)
        assert wb_v["CF"]["E14"].value == 69.8
        assert wb_v["BS"]["E5"].value == 71.0
    finally:
        wb_f.close()
        wb_v.close()
