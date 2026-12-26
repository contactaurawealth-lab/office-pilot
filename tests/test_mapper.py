"""Tests for auto-draft KPI mapping discovery and SHA-256 locking."""

from __future__ import annotations

from pathlib import Path

import pytest

from officepilot.exceptions import MappingError
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping

CLEAN_PATH = Path(__file__).resolve().parent.parent / "samples" / "acme_q3_2026_clean.xlsx"


def test_propose_kpi_mapping_discovers_all_kpis_and_charts() -> None:
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="none") as wb:
        manifest = propose_kpi_mapping(wb)
        assert manifest.locked is False
        assert manifest.workbook_sha256 == wb.metadata.sha256

        names = {k.display_name for k in manifest.kpis}
        assert {
            "Revenue",
            "YoY Revenue Growth %",
            "Gross Margin %",
            "EBITDA",
            "EBITDA Margin %",
            "Net Income",
            "Free Cash Flow",
            "Cash & Equivalents",
            "Net Debt",
        }.issubset(names)
        assert all(k.confidence == 1.0 for k in manifest.kpis if k.kpi_id.startswith("kpi_"))

        chart_ids = {c.chart_id for c in manifest.charts}
        assert {"revenue_trend", "ebitda_trend", "gross_margin_trend", "fcf_trend"}.issubset(
            chart_ids
        )


def test_lock_manifest_enforces_sha256_and_uniqueness() -> None:
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="none") as wb:
        manifest = propose_kpi_mapping(wb)
        locked = lock_manifest(manifest, wb.metadata.sha256)
        assert locked.locked is True
        assert manifest.locked is False  # Original remains immutable draft

        with pytest.raises(MappingError, match="SHA-256 mismatch"):
            lock_manifest(manifest, "0" * 64)

        dup = manifest.model_copy(update={"kpis": [manifest.kpis[0], manifest.kpis[0]]})
        with pytest.raises(MappingError, match="Duplicate kpi_id"):
            lock_manifest(dup, wb.metadata.sha256)
