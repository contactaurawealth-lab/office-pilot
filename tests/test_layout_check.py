"""Layout guard tests verifying zero violations on clean deck and catching synthetic bugs."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt

from officepilot.compiler import audit_presentation_layout, compile_deck
from officepilot.compiler.theme import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.validate import validate_workbook

CLEAN_PATH = Path(__file__).resolve().parent.parent / "samples" / "acme_q3_2026_clean.xlsx"


def test_clean_compiled_deck_has_zero_layout_issues(tmp_path: Path) -> None:
    out_path = tmp_path / "clean.pptx"
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        result = compile_deck(wb, locked, report, out_path)

    assert result.layout_issues == [], f"Unexpected layout issues: {result.layout_issues}"


def test_layout_guard_catches_overlap_out_of_bounds_and_overflow() -> None:
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # 1. Two overlapping content boxes
    a = slide.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(2.0), Inches(1.0))
    a.name = "box_a"
    a.text_frame.text = "Hello"
    b = slide.shapes.add_textbox(Inches(2.0), Inches(1.2), Inches(2.0), Inches(1.0))
    b.name = "box_b"
    b.text_frame.text = "World"

    # 2. Out-of-bounds box extending past right edge
    oob = slide.shapes.add_textbox(Inches(12.5), Inches(1.0), Inches(2.0), Inches(0.5))
    oob.name = "box_oob"
    oob.text_frame.text = "Clipped"

    # 3. Overflowing text inside tiny height box
    ovf = slide.shapes.add_textbox(Inches(1.0), Inches(4.0), Inches(1.5), Inches(0.20))
    ovf.name = "box_overflow"
    para = ovf.text_frame.paragraphs[0]
    run = para.add_run()
    run.text = "This is a deliberately very long text paragraph that must overflow a 0.20in box."
    run.font.size = Pt(14)

    issues = audit_presentation_layout(prs)
    kinds = {issue.kind for issue in issues}
    assert "OVERLAP" in kinds
    assert "OUT_OF_BOUNDS" in kinds
    assert "TEXT_OVERFLOW" in kinds
