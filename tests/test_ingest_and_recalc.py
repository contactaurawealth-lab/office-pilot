"""Integration tests for dual-pass workbook ingestion and xlcalculator verification."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from officepilot.contracts import UnitScale, ValueOrigin
from officepilot.ingest import load_workbook_ingested

SAMPLES_DIR = Path(__file__).resolve().parent.parent / "samples"
CLEAN_PATH = SAMPLES_DIR / "acme_q3_2026_clean.xlsx"
BROKEN_PATH = SAMPLES_DIR / "acme_q3_2026_broken.xlsx"


def test_clean_workbook_recalculates_to_formula_verified() -> None:
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        assert wb.recalc.engine == "xlcalculator"
        assert len(wb.metadata.sha256) == 64

        gp = wb.get_cell_provenance("IS", "E7", unit_scale=UnitScale.USD_MILLIONS)
        assert gp.origin == ValueOrigin.FORMULA_VERIFIED
        assert gp.cached_value == 85.0
        assert gp.recalculated_value == 85.0

        ebitda = wb.get_cell_provenance("IS", "E14", unit_scale=UnitScale.USD_MILLIONS)
        assert ebitda.origin == ValueOrigin.FORMULA_VERIFIED
        assert ebitda.recalculated_value == 34.8

        gm = wb.get_cell_provenance("KPI_Summary", "B7", unit_scale=UnitScale.PERCENT)
        assert gm.origin == ValueOrigin.FORMULA_VERIFIED
        assert isinstance(gm.recalculated_value, (int, float))
        assert abs(gm.recalculated_value - 0.68) < 1e-4

        rev_input = wb.get_cell_provenance("IS", "E5", unit_scale=UnitScale.USD_MILLIONS)
        assert rev_input.origin == ValueOrigin.CONSTANT_HARDCODED


def test_broken_workbook_detects_stale_cache_and_external_link() -> None:
    with load_workbook_ingested(BROKEN_PATH, recalc_engine="xlcalculator") as wb:
        gp = wb.get_cell_provenance("IS", "E7", unit_scale=UnitScale.USD_MILLIONS)
        assert gp.origin == ValueOrigin.FORMULA_CACHE_MISMATCH
        assert gp.cached_value == 87.0
        assert gp.recalculated_value == 85.0

        ext = wb.get_cell_provenance("KPI_Summary", "B15")
        assert ext.origin == ValueOrigin.EXTERNAL_LINK

        err = wb.get_cell_provenance("IS", "E20")
        assert err.origin == ValueOrigin.ERROR_CELL


def test_unsupported_function_marked_cached_unverified(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "unsupported_fn.xlsx"
    wb_out = openpyxl.Workbook()
    ws = wb_out.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["B1"] = "=XLOOKUP(A1,A1:A1,A1:A1)"
    ws["C1"] = "=IFERROR(XLOOKUP(A1,A1:A1,A1:A1),0)"
    wb_out.save(xlsx_path)

    with load_workbook_ingested(xlsx_path, recalc_engine="xlcalculator") as wb:
        for coord in ("B1", "C1"):
            prov = wb.get_cell_provenance("Sheet1", coord)
            assert prov.origin == ValueOrigin.FORMULA_CACHED_UNVERIFIED
            assert prov.origin != ValueOrigin.FORMULA_VERIFIED
            assert coord in wb.recalc.errors.get("Sheet1", {})
