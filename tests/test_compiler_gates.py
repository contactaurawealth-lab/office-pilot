"""Gate tests for compiler safety: lock, SHA-256, blocked workbooks, and path sandboxing."""

from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation

from officepilot.compiler import CompileOptions, compile_deck
from officepilot.exceptions import CompilationBlockedError, CompilerError, SecurityError
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.validate import validate_workbook

SAMPLES_DIR = Path(__file__).resolve().parent.parent / "samples"
CLEAN_PATH = SAMPLES_DIR / "acme_q3_2026_clean.xlsx"
BROKEN_PATH = SAMPLES_DIR / "acme_q3_2026_broken.xlsx"


def test_rejects_unlocked_manifest(tmp_path: Path) -> None:
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        draft = propose_kpi_mapping(wb)
        report = validate_workbook(wb, draft)
        with pytest.raises(CompilerError, match="locked"):
            compile_deck(wb, draft, report, tmp_path / "out.pptx")


def test_rejects_sha256_mismatch(tmp_path: Path) -> None:
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        bad_manifest = locked.model_copy(update={"workbook_sha256": "0" * 64})
        with pytest.raises(CompilerError, match="SHA-256"):
            compile_deck(wb, bad_manifest, report, tmp_path / "out.pptx")

        bad_report = report.model_copy(update={"workbook_sha256": "f" * 64})
        with pytest.raises(CompilerError, match="SHA-256"):
            compile_deck(wb, locked, bad_report, tmp_path / "out.pptx")


def test_blocks_broken_workbook_by_default_and_watermarks_on_override(tmp_path: Path) -> None:
    with load_workbook_ingested(BROKEN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        assert report.passed is False

        out_path = tmp_path / "broken_draft.pptx"
        with pytest.raises(CompilationBlockedError, match="validation blocker"):
            compile_deck(wb, locked, report, out_path)
        assert not out_path.exists()

        result = compile_deck(
            wb,
            locked,
            report,
            out_path,
            options=CompileOptions(allow_blocked=True),
        )
        assert result.output_path.is_file()
        assert result.audit_manifest.validation_report.passed is False

        prs = Presentation(str(result.output_path))
        assert len(prs.slides) == 5
        for idx, slide in enumerate(prs.slides, start=1):
            all_text = " ".join(
                shape.text_frame.text for shape in slide.shapes if shape.has_text_frame
            )
            assert "AUDIT BLOCKERS PRESENT" in all_text, f"Missing banner on slide {idx}"
            assert "UNVERIFIED DRAFT" in all_text, f"Missing draft label on slide {idx}"


def test_output_path_sandboxing_and_extension_check(tmp_path: Path) -> None:
    allowed = tmp_path / "out"
    allowed.mkdir()
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)

        with pytest.raises(SecurityError, match="escapes allowed directory"):
            compile_deck(
                wb,
                locked,
                report,
                allowed / ".." / "evil.pptx",
                options=CompileOptions(allowed_output_root=allowed),
            )

        with pytest.raises(SecurityError, match=r"\.pptx"):
            compile_deck(
                wb,
                locked,
                report,
                allowed / "deck.pptm",
                options=CompileOptions(allowed_output_root=allowed),
            )
