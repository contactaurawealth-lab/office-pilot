"""Institutional financial table builder with hairline rules and aligned numerals."""

from __future__ import annotations

from collections.abc import Sequence

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.slide import Slide
from pptx.util import Inches, Pt

from officepilot.compiler.formatting import sanitize_slide_text
from officepilot.compiler.theme import (
    COLOR_INK,
    COLOR_NAVY,
    COLOR_ROW_ALT,
    COLOR_SURFACE,
    COLOR_WHITE,
    FONT_FAMILY,
    FONT_TABLE_HEADER_PT,
    FONT_TABLE_PT,
    HEX_BORDER,
    HEX_NAVY,
)


def _set_cell_borders(
    cell: object,
    *,
    bottom_hex: str | None = HEX_BORDER,
    bottom_width_emu: int = 9525,  # 0.75pt
    top_hex: str | None = None,
    top_width_emu: int = 9525,
) -> None:
    """Apply clean horizontal-only hairline rules to a table cell."""
    tc = cell._tc  # type: ignore[attr-defined]
    tc_pr = tc.get_or_add_tcPr()

    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        existing = tc_pr.find(qn(tag))
        if existing is not None:
            tc_pr.remove(existing)

    # Clear vertical borders explicitly for editorial restraint.
    for tag in ("a:lnL", "a:lnR"):
        ln = OxmlElement(tag)
        ln.set("w", "0")
        ln.append(OxmlElement("a:noFill"))
        tc_pr.append(ln)

    if top_hex:
        ln_t = OxmlElement("a:lnT")
        ln_t.set("w", str(top_width_emu))
        solid = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", top_hex)
        solid.append(clr)
        ln_t.append(solid)
        tc_pr.append(ln_t)
    else:
        ln_t = OxmlElement("a:lnT")
        ln_t.set("w", "0")
        ln_t.append(OxmlElement("a:noFill"))
        tc_pr.append(ln_t)

    if bottom_hex:
        ln_b = OxmlElement("a:lnB")
        ln_b.set("w", str(bottom_width_emu))
        solid = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", bottom_hex)
        solid.append(clr)
        ln_b.append(solid)
        tc_pr.append(ln_b)
    else:
        ln_b = OxmlElement("a:lnB")
        ln_b.set("w", "0")
        ln_b.append(OxmlElement("a:noFill"))
        tc_pr.append(ln_b)


def add_editorial_table(
    slide: Slide,
    *,
    name: str,
    left_in: float,
    top_in: float,
    col_widths_in: Sequence[float],
    row_height_in: float,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    alignments: Sequence[PP_ALIGN] | None = None,
    bold_rows: set[int] | None = None,
    cell_text_colors: dict[tuple[int, int], RGBColor] | None = None,
    header_font_pt: float = FONT_TABLE_HEADER_PT,
    body_font_pt: float = FONT_TABLE_PT,
) -> object:
    """Create a clean editable PPTX table with hairline horizontal rules and tight margins."""
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    total_w = sum(col_widths_in)
    total_h = row_height_in * n_rows

    frame = slide.shapes.add_table(
        n_rows,
        n_cols,
        Inches(left_in),
        Inches(top_in),
        Inches(total_w),
        Inches(total_h),
    )
    frame.name = name
    table = frame.table

    for col_idx, width in enumerate(col_widths_in):
        table.columns[col_idx].width = Inches(width)

    default_aligns = [PP_ALIGN.LEFT] + [PP_ALIGN.RIGHT] * (n_cols - 1)
    col_aligns = list(alignments) if alignments is not None else default_aligns

    # Header row
    table.rows[0].height = Inches(row_height_in)
    for col_idx, text in enumerate(headers):
        cell = table.cell(0, col_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = COLOR_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        _set_cell_borders(cell, bottom_hex=HEX_NAVY, bottom_width_emu=15875)
        para = cell.text_frame.paragraphs[0]
        para.alignment = col_aligns[col_idx]
        run = para.add_run()
        run.text = sanitize_slide_text(text, max_length=80)
        run.font.name = FONT_FAMILY
        run.font.size = Pt(header_font_pt)
        run.font.bold = True
        run.font.color.rgb = COLOR_WHITE

    # Body rows
    bold_set = bold_rows or set()
    color_overrides = cell_text_colors or {}
    for r_idx, row_vals in enumerate(rows):
        table.rows[r_idx + 1].height = Inches(row_height_in)
        is_bold = r_idx in bold_set
        bg_color = COLOR_ROW_ALT if (r_idx % 2 == 1) else COLOR_SURFACE
        for c_idx, raw_text in enumerate(row_vals):
            cell = table.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_color
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.025)
            cell.margin_bottom = Inches(0.025)
            bottom_width = 12700 if is_bold else 6350
            bottom_hex = HEX_NAVY if (r_idx == len(rows) - 1) else HEX_BORDER
            _set_cell_borders(cell, bottom_hex=bottom_hex, bottom_width_emu=bottom_width)
            para = cell.text_frame.paragraphs[0]
            para.alignment = col_aligns[c_idx]
            run = para.add_run()
            run.text = sanitize_slide_text(raw_text, max_length=120)
            run.font.name = FONT_FAMILY
            run.font.size = Pt(body_font_pt)
            run.font.bold = is_bold
            run.font.color.rgb = color_overrides.get((r_idx, c_idx), COLOR_INK)

    return frame
