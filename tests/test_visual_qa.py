"""Tests for unified Visual/Layout QA reporter and graceful LibreOffice degradation."""

from __future__ import annotations

from pathlib import Path

from officepilot.audit import run_visual_qa
from officepilot.compiler import compile_deck
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.validate import validate_workbook

CLEAN_PATH = Path(__file__).resolve().parent.parent / "samples" / "acme_q3_2026_clean.xlsx"


def test_visual_qa_clean_deck_and_skipped_preview(tmp_path: Path) -> None:
    out_path = tmp_path / "clean.pptx"
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        result = compile_deck(wb, locked, report, out_path)

    qa = run_visual_qa(result.output_path, result.layout_issues, render_previews=False)
    assert qa.blocker_count == 0
    assert qa.warning_count == 0
    assert qa.preview_status == "skipped"


def test_visual_qa_handles_missing_libreoffice_gracefully(
    tmp_path: Path, monkeypatch: object
) -> None:
    # Simulate missing soffice regardless of host environment.
    mp = monkeypatch  # type: ignore[assignment]
    mp.setattr("officepilot.audit.visual_qa.shutil.which", lambda _: None)  # type: ignore[attr-defined]

    out_path = tmp_path / "clean.pptx"
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        result = compile_deck(wb, locked, report, out_path)

    qa = run_visual_qa(result.output_path, result.layout_issues, render_previews=True)
    assert qa.preview_status == "libreoffice_unavailable"
    assert qa.preview_paths == []
    assert "not installed" in qa.note
