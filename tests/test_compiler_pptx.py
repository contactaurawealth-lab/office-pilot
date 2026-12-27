"""End-to-end PPTX compilation tests inspecting real generated slides, charts, and lineage."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation

from officepilot.compiler import CompileOptions, compile_deck
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.validate import validate_workbook

CLEAN_PATH = Path(__file__).resolve().parent.parent / "samples" / "acme_q3_2026_clean.xlsx"
BANNED_AI_WORDS = ("delve", "tapestry", "seamless", "game-changer", "unlock", "cutting-edge")


def test_compile_clean_deck_produces_verified_5_slide_pptx(tmp_path: Path) -> None:
    out_path = tmp_path / "acme_q3_2026_board_deck.pptx"
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        assert report.passed is True

        result = compile_deck(
            wb,
            locked,
            report,
            out_path,
            options=CompileOptions(report_title="Acme Q3 2026 Financial Review"),
        )

    assert result.output_path.is_file()
    prs = Presentation(str(result.output_path))
    assert len(prs.slides) == 5

    # Slide 1: Cover certificate shows PASSED
    s1_text = " ".join(s.text_frame.text for s in prs.slides[0].shapes if s.has_text_frame)
    assert "PASSED" in s1_text
    assert "acme_q3_2026_clean.xlsx" in s1_text

    # Slide 3: Native editable chart matching exact IS Revenue & EBITDA series
    s3_charts = [s.chart for s in prs.slides[2].shapes if s.has_chart]
    assert len(s3_charts) == 1
    rev_series = list(s3_charts[0].series[0].values)
    ebitda_series = list(s3_charts[0].series[1].values)
    assert rev_series == [100.0, 108.0, 115.0, 125.0]
    assert ebitda_series == [20.0, 24.2, 28.5, 34.8]

    # Slide 4: Native editable Cash Flow chart matching exact CF series
    s4_charts = [s.chart for s in prs.slides[3].shapes if s.has_chart]
    assert len(s4_charts) == 1
    cfo_series = list(s4_charts[0].series[0].values)
    fcf_series = list(s4_charts[0].series[2].values)
    assert cfo_series == [13.0, 15.7, 19.5, 24.3]
    assert fcf_series == [8.0, 9.7, 13.0, 17.3]

    # Slides 3, 4, and 5 must contain native editable tables
    for slide_idx in (2, 3, 4):
        assert any(s.has_table for s in prs.slides[slide_idx].shapes), (
            f"Missing table on slide {slide_idx + 1}"
        )

    # Slides 2-5 must carry visible source footer citing the workbook
    for slide_idx in (1, 2, 3, 4):
        footer_shapes = [
            s.text_frame.text
            for s in prs.slides[slide_idx].shapes
            if s.has_text_frame and s.name == f"s{slide_idx + 1}_footer"
        ]
        assert footer_shapes, f"Missing footer on slide {slide_idx + 1}"
        assert "acme_q3_2026_clean.xlsx" in footer_shapes[0]

    # Every KPI entry in Slide 2 lineage must actually appear on Slide 2 text (all 9, zero drops)
    s2_text = " ".join(s.text_frame.text for s in prs.slides[1].shapes if s.has_text_frame)
    s2_entries = [e for e in result.audit_manifest.entries if e.slide_number == 2]
    assert len(s2_entries) == 9
    for entry in s2_entries:
        assert entry.rendered_text in s2_text
        assert entry.provenance.workbook_name == "acme_q3_2026_clean.xlsx"

    # Zero banned AI-slop vocabulary anywhere in the deck
    all_deck_text: list[str] = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                all_deck_text.append(shape.text_frame.text)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        all_deck_text.append(cell.text)
    combined = " ".join(all_deck_text).lower()
    for word in BANNED_AI_WORDS:
        assert word not in combined, f"Found banned AI-slop word {word!r} in slide copy"
