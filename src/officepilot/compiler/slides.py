"""Five-slide institutional executive board-deck builder with full cell-level lineage."""

from __future__ import annotations

import math
import re

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.presentation import Presentation
from pptx.slide import Slide
from pptx.util import Inches, Pt

from officepilot.compiler.charts import (
    DEFAULT_SERIES_COLORS,
    add_cash_flow_chart,
    add_clustered_column_chart,
)
from officepilot.compiler.formatting import format_financial_value, sanitize_slide_text
from officepilot.compiler.narrative import build_profitability_takeaways, build_scorecard_headline
from officepilot.compiler.tables import add_editorial_table
from officepilot.compiler.theme import (
    BANNER_HEIGHT_IN,
    COLOR_BLOCKER,
    COLOR_BLOCKER_BG,
    COLOR_BORDER,
    COLOR_BRASS,
    COLOR_CANVAS,
    COLOR_INK,
    COLOR_NAVY,
    COLOR_SAGE,
    COLOR_SLATE,
    COLOR_SURFACE,
    COLOR_VERIFIED,
    COLOR_VERIFIED_BG,
    COLOR_WARNING,
    COLOR_WARNING_BG,
    COLOR_WHITE,
    CONTENT_TOP_IN,
    CONTENT_WIDTH_IN,
    FONT_BADGE_PT,
    FONT_BODY_PT,
    FONT_FAMILY,
    FONT_FOOTER_PT,
    FONT_KPI_LABEL_PT,
    FONT_KPI_VALUE_PT,
    FONT_SUBTITLE_PT,
    FONT_TITLE_PT,
    FOOTER_HEIGHT_IN,
    FOOTER_RULE_Y_IN,
    FOOTER_TEXT_Y_IN,
    MARGIN_LEFT_IN,
    SLIDE_WIDTH_IN,
    SUBTITLE_Y_IN,
    TITLE_Y_IN,
)
from officepilot.contracts.audit import SlideLineageEntry
from officepilot.contracts.mapping import KpiMappingManifest, KpiSpec
from officepilot.contracts.provenance import CellProvenance, ScalarValue, UnitScale, ValueOrigin
from officepilot.contracts.validation import CheckCategory, CheckSeverity, ValidationReport
from officepilot.exceptions import CompilerError
from officepilot.ingest.cell_ref import col_index_to_letter
from officepilot.ingest.workbook import IngestedWorkbook

_PERIOD_RE = re.compile(r"^(?:Q[1-4]\s*\d{4}|FY\s*\d{2,4}|20\d{2})$", re.IGNORECASE)

_ORIGIN_SHORT: dict[ValueOrigin, str] = {
    ValueOrigin.FORMULA_VERIFIED: "Verified",
    ValueOrigin.FORMULA_CACHED_UNVERIFIED: "Cached",
    ValueOrigin.FORMULA_CACHE_MISMATCH: "Stale Cache",
    ValueOrigin.CONSTANT_HARDCODED: "Hardcoded",
    ValueOrigin.EXTERNAL_LINK: "Ext. Link",
    ValueOrigin.ERROR_CELL: "Error",
    ValueOrigin.EMPTY: "Empty",
}


def _is_numeric(value: ScalarValue) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and not math.isnan(value)


def _effective_scalar(prov: CellProvenance) -> ScalarValue:
    if prov.origin == ValueOrigin.ERROR_CELL:
        return prov.cached_value if prov.cached_value is not None else prov.recalculated_value
    if prov.recalculated_value is not None:
        return prov.recalculated_value
    return prov.cached_value


def _format_cell_for_slide(
    prov: CellProvenance,
    unit: UnitScale,
    *,
    allow_blocked: bool,
) -> str:
    val = _effective_scalar(prov)
    if prov.origin == ValueOrigin.ERROR_CELL:
        if allow_blocked:
            return f"ERR: {sanitize_slide_text(str(val or '#ERR'), max_length=24)}"
        raise CompilerError(
            f"Cannot render error cell {prov.sheet}!{prov.cell}: {val!r}",
            workbook=prov.workbook_name,
            sheet=prov.sheet,
            cell=prov.cell,
        )
    if not _is_numeric(val):
        if allow_blocked:
            return sanitize_slide_text(str(val if val is not None else "N/A"), max_length=24)
        return format_financial_value(val, unit, context=f"{prov.sheet}!{prov.cell}")
    return format_financial_value(val, unit, context=f"{prov.sheet}!{prov.cell}")


def _set_canvas(slide: Slide) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = COLOR_CANVAS


def _add_rect(
    slide: Slide,
    *,
    name: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    fill_color: RGBColor,
    border_color: RGBColor | None = None,
    border_pt: float = 0.75,
) -> object:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color is not None:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def _add_textbox(
    slide: Slide,
    *,
    name: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    text: str,
    font_pt: float,
    color: RGBColor = COLOR_INK,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> object:
    box = slide.shapes.add_textbox(
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    para = tf.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = sanitize_slide_text(text)
    run.font.name = FONT_FAMILY
    run.font.size = Pt(font_pt)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def _add_override_banner(slide: Slide, blocker_count: int) -> float:
    """Render crimson warning banner along top edge of every slide when allow_blocked=True."""
    if blocker_count <= 0:
        return 0.0
    _add_rect(
        slide,
        name="bg_override_banner",
        left_in=0.0,
        top_in=0.0,
        width_in=SLIDE_WIDTH_IN,
        height_in=BANNER_HEIGHT_IN,
        fill_color=COLOR_BLOCKER,
    )
    _add_textbox(
        slide,
        name="override_banner_text",
        left_in=0.3,
        top_in=0.02,
        width_in=SLIDE_WIDTH_IN - 0.6,
        height_in=BANNER_HEIGHT_IN - 0.04,
        text=(
            f"AUDIT BLOCKERS PRESENT ({blocker_count}) — "
            "UNVERIFIED DRAFT — DO NOT DISTRIBUTE"
        ),
        font_pt=8.5,
        color=COLOR_WHITE,
        bold=True,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    return BANNER_HEIGHT_IN + 0.04


def _add_chrome(
    slide: Slide,
    *,
    slide_number: int,
    title: str,
    subtitle: str,
    footer_text: str,
    blocker_count: int,
    y_offset: float,
) -> None:
    _add_textbox(
        slide,
        name=f"s{slide_number}_title",
        left_in=MARGIN_LEFT_IN,
        top_in=TITLE_Y_IN + y_offset,
        width_in=CONTENT_WIDTH_IN - 0.8,
        height_in=0.40,
        text=title,
        font_pt=FONT_TITLE_PT,
        color=COLOR_INK,
        bold=True,
    )
    _add_textbox(
        slide,
        name=f"s{slide_number}_subtitle",
        left_in=MARGIN_LEFT_IN,
        top_in=SUBTITLE_Y_IN + y_offset,
        width_in=CONTENT_WIDTH_IN,
        height_in=0.30,
        text=subtitle,
        font_pt=FONT_SUBTITLE_PT,
        color=COLOR_SLATE,
    )
    _add_rect(
        slide,
        name=f"rule_footer_s{slide_number}",
        left_in=MARGIN_LEFT_IN,
        top_in=FOOTER_RULE_Y_IN,
        width_in=CONTENT_WIDTH_IN,
        height_in=0.012,
        fill_color=COLOR_BORDER,
    )
    _add_textbox(
        slide,
        name=f"s{slide_number}_footer",
        left_in=MARGIN_LEFT_IN,
        top_in=FOOTER_TEXT_Y_IN,
        width_in=CONTENT_WIDTH_IN - 0.7,
        height_in=FOOTER_HEIGHT_IN,
        text=footer_text,
        font_pt=FONT_FOOTER_PT,
        color=COLOR_SLATE,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide,
        name=f"s{slide_number}_page",
        left_in=SLIDE_WIDTH_IN - MARGIN_LEFT_IN - 0.5,
        top_in=FOOTER_TEXT_Y_IN,
        width_in=0.5,
        height_in=FOOTER_HEIGHT_IN,
        text=f"{slide_number} / 5",
        font_pt=FONT_FOOTER_PT,
        color=COLOR_SLATE,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
    )


def _find_period_cols(workbook: IngestedWorkbook, sheet: str) -> list[tuple[int, str]]:
    if sheet not in workbook.formula_wb.sheetnames:
        return []
    ws = workbook.formula_wb[sheet]
    for row_idx in range(1, min(ws.max_row, 15) + 1):
        cols: list[tuple[int, str]] = []
        for col_idx in range(2, min(ws.max_column, 20) + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if isinstance(val, str) and _PERIOD_RE.match(val.strip()):
                cols.append((col_idx, val.strip()))
        if cols:
            return cols
    return []


def _find_row(workbook: IngestedWorkbook, sheet: str, labels: tuple[str, ...]) -> int | None:
    if sheet not in workbook.formula_wb.sheetnames:
        return None
    ws = workbook.formula_wb[sheet]
    wanted = {lbl.lower() for lbl in labels}
    for row_idx in range(1, ws.max_row + 1):
        val = ws.cell(row=row_idx, column=1).value
        if isinstance(val, str) and val.strip().lower() in wanted:
            return row_idx
    return None


def _get_series(
    workbook: IngestedWorkbook,
    sheet: str,
    labels: tuple[str, ...],
    periods: list[tuple[int, str]],
    unit: UnitScale,
    *,
    allow_blocked: bool,
) -> tuple[list[float], list[CellProvenance], str | None]:
    row_idx = _find_row(workbook, sheet, labels)
    if row_idx is None or not periods:
        return [], [], None
    values: list[float] = []
    provs: list[CellProvenance] = []
    for col_idx, _ in periods:
        coord = f"{col_index_to_letter(col_idx)}{row_idx}"
        prov = workbook.get_cell_provenance(sheet, coord, unit_scale=unit)
        raw = _effective_scalar(prov)
        if _is_numeric(raw):
            values.append(float(raw))  # type: ignore[arg-type]
        elif allow_blocked:
            values.append(0.0)
        else:
            raise CompilerError(
                f"Non-numeric chart value at {sheet}!{coord}: {raw!r}",
                workbook=workbook.metadata.file_name,
                sheet=sheet,
                cell=coord,
            )
        provs.append(prov)
    c_start = col_index_to_letter(periods[0][0])
    c_end = col_index_to_letter(periods[-1][0])
    return values, provs, f"{sheet}!{c_start}{row_idx}:{c_end}{row_idx}"


def _pick_kpi_numeric(
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    names: tuple[str, ...],
) -> float | None:
    wanted = {n.lower() for n in names}
    for kpi in manifest.kpis:
        if kpi.display_name.lower() in wanted or kpi.kpi_id.lower() in wanted:
            prov = workbook.get_cell_provenance(kpi.sheet, kpi.cell, unit_scale=kpi.expected_unit)
            val = _effective_scalar(prov)
            if prov.origin != ValueOrigin.ERROR_CELL and _is_numeric(val):
                return float(val)  # type: ignore[arg-type]
    return None


def _origin_badge_colors(origin: ValueOrigin) -> tuple[RGBColor, RGBColor]:
    if origin == ValueOrigin.FORMULA_VERIFIED:
        return COLOR_VERIFIED, COLOR_VERIFIED_BG
    if origin in (ValueOrigin.FORMULA_CACHE_MISMATCH, ValueOrigin.ERROR_CELL,
                  ValueOrigin.EXTERNAL_LINK):
        return COLOR_BLOCKER, COLOR_BLOCKER_BG
    return COLOR_WARNING, COLOR_WARNING_BG


def build_slide_1_cover(
    prs: Presentation,
    workbook: IngestedWorkbook,
    report: ValidationReport,
    *,
    report_title: str,
    generated_at_utc: str,
    allow_blocked: bool,
) -> Slide:
    """Slide 1: Editorial cover with validation certificate."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_canvas(slide)
    y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)

    # Subtle vertical navy accent bar framing the title block
    _add_rect(
        slide,
        name="accent_bar_cover",
        left_in=MARGIN_LEFT_IN,
        top_in=1.85 + y_offset,
        width_in=0.07,
        height_in=2.75,
        fill_color=COLOR_NAVY,
    )
    _add_textbox(
        slide,
        name="s1_kicker",
        left_in=MARGIN_LEFT_IN + 0.25,
        top_in=1.90 + y_offset,
        width_in=6.8,
        height_in=0.30,
        text="OFFICEPILOT  |  BOARD FINANCIAL REPORT",
        font_pt=9.5,
        color=COLOR_SLATE,
        bold=True,
    )
    _add_textbox(
        slide,
        name="s1_title",
        left_in=MARGIN_LEFT_IN + 0.25,
        top_in=2.30 + y_offset,
        width_in=6.8,
        height_in=1.20,
        text=report_title,
        font_pt=36,
        color=COLOR_INK,
        bold=True,
    )
    _add_textbox(
        slide,
        name="s1_subtitle",
        left_in=MARGIN_LEFT_IN + 0.25,
        top_in=3.65 + y_offset,
        width_in=6.6,
        height_in=0.75,
        text=(
            "Compiled directly from workbook formulas with cell-level provenance, "
            "independent recalculation, and accounting tie-out verification."
        ),
        font_pt=12,
        color=COLOR_SLATE,
    )

    # Right-hand validation certificate card
    card_x = 8.15
    card_y = 1.65 + y_offset
    card_w = SLIDE_WIDTH_IN - MARGIN_LEFT_IN - card_x
    card_h = 3.95
    _add_rect(
        slide,
        name="card_bg_cover_cert",
        left_in=card_x,
        top_in=card_y,
        width_in=card_w,
        height_in=card_h,
        fill_color=COLOR_SURFACE,
        border_color=COLOR_BORDER,
    )
    _add_textbox(
        slide,
        name="s1_cert_heading",
        left_in=card_x + 0.30,
        top_in=card_y + 0.28,
        width_in=card_w - 0.60,
        height_in=0.30,
        text="VALIDATION CERTIFICATE",
        font_pt=9.0,
        color=COLOR_SLATE,
        bold=True,
    )

    if report.passed:
        badge_fg, badge_bg = COLOR_VERIFIED, COLOR_VERIFIED_BG
        badge_text = f"PASSED — 0 Blockers, {report.warning_count} Warnings"
    else:
        badge_fg, badge_bg = COLOR_BLOCKER, COLOR_BLOCKER_BG
        badge_text = f"OVERRIDE — {report.blocker_count} BLOCKERS DETECTED"

    _add_rect(
        slide,
        name="card_bg_s1_badge",
        left_in=card_x + 0.30,
        top_in=card_y + 0.68,
        width_in=card_w - 0.60,
        height_in=0.46,
        fill_color=badge_bg,
        border_color=badge_fg,
        border_pt=0.75,
    )
    _add_textbox(
        slide,
        name="s1_cert_badge",
        left_in=card_x + 0.38,
        top_in=card_y + 0.72,
        width_in=card_w - 0.76,
        height_in=0.38,
        text=badge_text,
        font_pt=9.0,
        color=badge_fg,
        bold=True,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    meta_lines = (
        ("Source Workbook", workbook.metadata.file_name),
        ("SHA-256 Fingerprint", workbook.metadata.sha256[:12]),
        ("Recalculation Engine", report.recalculation_engine),
        ("Generated (UTC)", generated_at_utc),
        ("Sheets Ingested", ", ".join(workbook.metadata.sheet_names)),
    )
    cur_y = card_y + 1.38
    for idx, (label, val) in enumerate(meta_lines):
        _add_textbox(
            slide,
            name=f"s1_meta_lbl_{idx}",
            left_in=card_x + 0.30,
            top_in=cur_y,
            width_in=card_w - 0.60,
            height_in=0.20,
            text=label,
            font_pt=8.0,
            color=COLOR_SLATE,
            bold=True,
        )
        _add_textbox(
            slide,
            name=f"s1_meta_val_{idx}",
            left_in=card_x + 0.30,
            top_in=cur_y + 0.19,
            width_in=card_w - 0.60,
            height_in=0.24,
            text=val,
            font_pt=9.5,
            color=COLOR_INK,
        )
        cur_y += 0.48

    _add_textbox(
        slide,
        name="s1_footer",
        left_in=MARGIN_LEFT_IN,
        top_in=FOOTER_TEXT_Y_IN,
        width_in=CONTENT_WIDTH_IN - 0.7,
        height_in=FOOTER_HEIGHT_IN,
        text=(
            f"Source: {workbook.metadata.file_name} | "
            f"SHA-256: {workbook.metadata.sha256[:12]} | OfficePilot v0.1.0"
        ),
        font_pt=FONT_FOOTER_PT,
        color=COLOR_SLATE,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide,
        name="s1_page",
        left_in=SLIDE_WIDTH_IN - MARGIN_LEFT_IN - 0.5,
        top_in=FOOTER_TEXT_Y_IN,
        width_in=0.5,
        height_in=FOOTER_HEIGHT_IN,
        text="1 / 5",
        font_pt=FONT_FOOTER_PT,
        color=COLOR_SLATE,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
    )
    return slide


def build_slide_2_kpis(
    prs: Presentation,
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> Slide:
    """Slide 2: Executive KPI Scorecard (up to 8 KPI cards in 2x4 grid)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_canvas(slide)
    y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)

    period_label = manifest.kpis[0].period_label if manifest.kpis else "Current Period"
    headline = build_scorecard_headline(
        period_label=period_label,
        revenue_m=_pick_kpi_numeric(workbook, manifest, ("Revenue", "kpi_rev_q3")),
        yoy_growth=_pick_kpi_numeric(
            workbook, manifest, ("YoY Revenue Growth %", "kpi_rev_yoy_q3")
        ),
        ebitda_margin=_pick_kpi_numeric(
            workbook, manifest, ("EBITDA Margin %", "kpi_ebitda_margin_q3")
        ),
    )

    kpis: list[KpiSpec] = manifest.kpis[:8]
    source_refs: list[str] = []

    cols = 4
    gap_x = 0.24
    gap_y = 0.30
    card_w = (CONTENT_WIDTH_IN - gap_x * (cols - 1)) / cols
    card_h = 2.05
    grid_top = CONTENT_TOP_IN + 0.30 + y_offset

    for idx, kpi in enumerate(kpis):
        row = idx // cols
        col = idx % cols
        cx = MARGIN_LEFT_IN + col * (card_w + gap_x)
        cy = grid_top + row * (card_h + gap_y)

        prov = workbook.get_cell_provenance(kpi.sheet, kpi.cell, unit_scale=kpi.expected_unit)
        rendered = _format_cell_for_slide(prov, kpi.expected_unit, allow_blocked=allow_blocked)
        source_refs.append(f"{prov.sheet}!{prov.cell}")
        entries.append(
            SlideLineageEntry(
                slide_number=2,
                slide_title=headline,
                element_name=f"kpi_card_{kpi.kpi_id}",
                rendered_text=rendered,
                provenance=prov,
            )
        )

        _add_rect(
            slide,
            name=f"card_bg_kpi_{idx}",
            left_in=cx,
            top_in=cy,
            width_in=card_w,
            height_in=card_h,
            fill_color=COLOR_SURFACE,
            border_color=COLOR_BORDER,
        )
        _add_textbox(
            slide,
            name=f"s2_kpi_lbl_{idx}",
            left_in=cx + 0.22,
            top_in=cy + 0.22,
            width_in=card_w - 0.44,
            height_in=0.34,
            text=kpi.display_name.upper(),
            font_pt=FONT_KPI_LABEL_PT,
            color=COLOR_SLATE,
            bold=True,
        )
        val_color = COLOR_BLOCKER if prov.origin == ValueOrigin.ERROR_CELL else COLOR_NAVY
        _add_textbox(
            slide,
            name=f"s2_kpi_val_{idx}",
            left_in=cx + 0.22,
            top_in=cy + 0.62,
            width_in=card_w - 0.44,
            height_in=0.58,
            text=rendered,
            font_pt=FONT_KPI_VALUE_PT,
            color=val_color,
            bold=True,
        )
        badge_fg, badge_bg = _origin_badge_colors(prov.origin)
        badge_label = f"{kpi.period_label}  ·  {_ORIGIN_SHORT[prov.origin]}"
        _add_rect(
            slide,
            name=f"card_bg_s2_pill_{idx}",
            left_in=cx + 0.22,
            top_in=cy + 1.28,
            width_in=card_w - 0.44,
            height_in=0.28,
            fill_color=badge_bg,
            border_color=badge_fg,
            border_pt=0.5,
        )
        _add_textbox(
            slide,
            name=f"s2_kpi_pill_{idx}",
            left_in=cx + 0.26,
            top_in=cy + 1.29,
            width_in=card_w - 0.52,
            height_in=0.26,
            text=badge_label,
            font_pt=FONT_BADGE_PT,
            color=badge_fg,
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            slide,
            name=f"s2_kpi_cite_{idx}",
            left_in=cx + 0.22,
            top_in=cy + 1.66,
            width_in=card_w - 0.44,
            height_in=0.24,
            text=f"Source: {prov.sheet}!{prov.cell}",
            font_pt=8.0,
            color=COLOR_SLATE,
        )

    footer = (
        f"Source: {workbook.metadata.file_name} | Cells: {', '.join(source_refs)} | "
        f"Engine: {report.recalculation_engine}"
    )
    _add_chrome(
        slide,
        slide_number=2,
        title=headline,
        subtitle=f"{period_label} headline metrics reconciled against primary statements",
        footer_text=footer,
        blocker_count=report.blocker_count if allow_blocked else 0,
        y_offset=y_offset,
    )
    return slide


def build_slide_3_revenue_profitability(
    prs: Presentation,
    workbook: IngestedWorkbook,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> Slide:
    """Slide 3: Native clustered column chart (Rev & EBITDA) + profitability table + takeaways."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_canvas(slide)
    y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)

    periods = _find_period_cols(workbook, "IS")
    period_labels = [lbl for _, lbl in periods]
    rev_vals, rev_provs, rev_range = _get_series(
        workbook, "IS", ("revenue",), periods, UnitScale.USD_MILLIONS, allow_blocked=allow_blocked
    )
    ebitda_vals, ebitda_provs, ebitda_range = _get_series(
        workbook, "IS", ("ebitda",), periods, UnitScale.USD_MILLIONS, allow_blocked=allow_blocked
    )
    gm_vals, gm_provs, gm_range = _get_series(
        workbook,
        "IS",
        ("gross margin %", "gross margin"),
        periods,
        UnitScale.PERCENT,
        allow_blocked=allow_blocked,
    )
    em_vals, em_provs, em_range = _get_series(
        workbook,
        "IS",
        ("ebitda margin %", "ebitda margin"),
        periods,
        UnitScale.PERCENT,
        allow_blocked=allow_blocked,
    )
    ni_vals, ni_provs, ni_range = _get_series(
        workbook,
        "IS",
        ("net income",),
        periods,
        UnitScale.USD_MILLIONS,
        allow_blocked=allow_blocked,
    )

    title = "Revenue and EBITDA Performance"
    if len(rev_vals) >= 2 and rev_vals[0] > 0:
        pct = ((rev_vals[-1] - rev_vals[0]) / rev_vals[0]) * 100.0
        title = (
            f"Revenue grew {pct:+.1f}% from {period_labels[0]} to {period_labels[-1]}"
        )

    for prov in rev_provs + ebitda_provs:
        rendered = _format_cell_for_slide(prov, UnitScale.USD_MILLIONS, allow_blocked=allow_blocked)
        entries.append(
            SlideLineageEntry(
                slide_number=3,
                slide_title=title,
                element_name=f"chart_rev_ebitda_{prov.sheet}_{prov.cell}",
                rendered_text=rendered,
                provenance=prov,
            )
        )

    chart_top = CONTENT_TOP_IN + 0.14 + y_offset
    chart_h = FOOTER_RULE_Y_IN - chart_top - 0.25
    chart_w = CONTENT_WIDTH_IN * 0.63

    add_clustered_column_chart(
        slide,
        name="s3_rev_ebitda_chart",
        left_in=MARGIN_LEFT_IN,
        top_in=chart_top,
        width_in=chart_w,
        height_in=chart_h,
        title="Quarterly Revenue & EBITDA ($M)",
        categories=period_labels,
        series=[
            ("Revenue ($M)", rev_vals, DEFAULT_SERIES_COLORS[0]),
            ("EBITDA ($M)", ebitda_vals, DEFAULT_SERIES_COLORS[1]),
        ],
    )

    # Right panel: Profitability snapshot table + 2-bullet takeaway
    right_x = MARGIN_LEFT_IN + chart_w + 0.35
    right_w = CONTENT_WIDTH_IN - chart_w - 0.35

    _add_textbox(
        slide,
        name="s3_table_label",
        left_in=right_x,
        top_in=chart_top,
        width_in=right_w,
        height_in=0.28,
        text="Profitability Snapshot",
        font_pt=10.5,
        color=COLOR_INK,
        bold=True,
    )

    snap_rows: list[list[str]] = []
    if gm_provs:
        txt = _format_cell_for_slide(gm_provs[-1], UnitScale.PERCENT, allow_blocked=allow_blocked)
        snap_rows.append(["Gross Margin %", txt, f"IS!{gm_provs[-1].cell}"])
        entries.append(
            SlideLineageEntry(
                slide_number=3,
                slide_title=title,
                element_name="table_gm_latest",
                rendered_text=txt,
                provenance=gm_provs[-1],
            )
        )
    if em_provs:
        txt = _format_cell_for_slide(em_provs[-1], UnitScale.PERCENT, allow_blocked=allow_blocked)
        snap_rows.append(["EBITDA Margin %", txt, f"IS!{em_provs[-1].cell}"])
        entries.append(
            SlideLineageEntry(
                slide_number=3,
                slide_title=title,
                element_name="table_em_latest",
                rendered_text=txt,
                provenance=em_provs[-1],
            )
        )
    if (
        ni_provs
        and rev_provs
        and rev_vals
        and rev_vals[-1] != 0
        and ni_provs[-1].origin != ValueOrigin.ERROR_CELL
        and rev_provs[-1].origin != ValueOrigin.ERROR_CELL
    ):
        nm_val = ni_vals[-1] / rev_vals[-1]
        nm_txt = format_financial_value(nm_val, UnitScale.PERCENT)
        snap_rows.append(["Net Margin %", nm_txt, f"IS!{ni_provs[-1].cell}"])
    if ebitda_provs:
        eb_txt = _format_cell_for_slide(
            ebitda_provs[-1], UnitScale.USD_MILLIONS, allow_blocked=allow_blocked
        )
        snap_rows.append(["EBITDA ($M)", eb_txt, f"IS!{ebitda_provs[-1].cell}"])
    if ni_provs:
        ni_txt = _format_cell_for_slide(
            ni_provs[-1], UnitScale.USD_MILLIONS, allow_blocked=allow_blocked
        )
        snap_rows.append(["Net Income ($M)", ni_txt, f"IS!{ni_provs[-1].cell}"])

    col_w0 = right_w * 0.48
    col_w1 = right_w * 0.27
    col_w2 = right_w - col_w0 - col_w1
    add_editorial_table(
        slide,
        name="s3_profitability_table",
        left_in=right_x,
        top_in=chart_top + 0.34,
        col_widths_in=(col_w0, col_w1, col_w2),
        row_height_in=0.40,
        headers=("Metric", period_labels[-1] if period_labels else "Latest", "Source"),
        rows=snap_rows,
        alignments=(PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT),
    )

    bullets = build_profitability_takeaways(
        periods=period_labels,
        gross_margins=gm_vals,
        ebitda_margins=em_vals,
        revenues=rev_vals,
    )
    takeaway_y = chart_top + 0.34 + 0.40 * (1 + len(snap_rows)) + 0.36
    _add_rect(
        slide,
        name="card_bg_s3_notes",
        left_in=right_x,
        top_in=takeaway_y,
        width_in=right_w,
        height_in=max(FOOTER_RULE_Y_IN - takeaway_y - 0.25, 1.35),
        fill_color=COLOR_SURFACE,
        border_color=COLOR_BORDER,
    )
    _add_textbox(
        slide,
        name="s3_takeaways_hdr",
        left_in=right_x + 0.20,
        top_in=takeaway_y + 0.16,
        width_in=right_w - 0.40,
        height_in=0.25,
        text="KEY TAKEAWAYS",
        font_pt=8.5,
        color=COLOR_SLATE,
        bold=True,
    )
    body_text = "\n\n".join(f"•  {b}" for b in bullets) if bullets else "Period comparison pending."
    _add_textbox(
        slide,
        name="s3_takeaways_body",
        left_in=right_x + 0.20,
        top_in=takeaway_y + 0.48,
        width_in=right_w - 0.40,
        height_in=max(FOOTER_RULE_Y_IN - takeaway_y - 0.85, 0.80),
        text=body_text,
        font_pt=FONT_BODY_PT,
        color=COLOR_INK,
    )

    ranges = [r for r in (rev_range, ebitda_range, gm_range, em_range, ni_range) if r]
    footer = f"Source: {workbook.metadata.file_name} | Ranges: {', '.join(ranges)} | Unit: $M / %"
    _add_chrome(
        slide,
        slide_number=3,
        title=title,
        subtitle="Native editable PowerPoint chart backed directly by Income Statement ranges",
        footer_text=footer,
        blocker_count=report.blocker_count if allow_blocked else 0,
        y_offset=y_offset,
    )
    return slide


def build_slide_4_statements_cashflow(
    prs: Presentation,
    workbook: IngestedWorkbook,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> Slide:
    """Slide 4: 3-statement summary table + native cash conversion chart."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_canvas(slide)
    y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)

    periods = _find_period_cols(workbook, "CF") or _find_period_cols(workbook, "IS")
    period_labels = [lbl for _, lbl in periods]
    title = "Financial Statements & Cash Flow Conversion"
    subtitle = "Key lines across IS, BS, and CF with native cash-generation chart ($M)"

    line_specs: tuple[tuple[str, str, tuple[str, ...], bool], ...] = (
        ("Revenue", "IS", ("revenue",), False),
        ("Gross Profit", "IS", ("gross profit",), False),
        ("EBITDA", "IS", ("ebitda",), True),
        ("Net Income", "IS", ("net income",), True),
        ("Total Assets", "BS", ("total assets",), False),
        ("Cash & Equiv.", "BS", ("cash & equivalents", "cash and equivalents", "cash"), False),
        ("Operating CF", "CF", ("operating cash flow (cfo)", "operating cash flow"), False),
        ("Free Cash Flow", "CF", ("free cash flow", "fcf"), True),
    )

    rows: list[list[str]] = []
    bold_rows: set[int] = set()
    used_ranges: list[str] = []
    for display, sheet, aliases, is_bold in line_specs:
        row_idx = _find_row(workbook, sheet, aliases)
        if row_idx is None:
            continue
        formatted_vals: list[str] = []
        for col_idx, _ in periods:
            coord = f"{col_index_to_letter(col_idx)}{row_idx}"
            prov = workbook.get_cell_provenance(
                sheet, coord, unit_scale=UnitScale.USD_MILLIONS
            )
            txt = _format_cell_for_slide(prov, UnitScale.USD_MILLIONS, allow_blocked=allow_blocked)
            formatted_vals.append(txt)
            entries.append(
                SlideLineageEntry(
                    slide_number=4,
                    slide_title=title,
                    element_name=f"stmt_table_{sheet}_{coord}",
                    rendered_text=txt,
                    provenance=prov,
                )
            )
        if is_bold:
            bold_rows.add(len(rows))
        c_start = col_index_to_letter(periods[0][0])
        c_end = col_index_to_letter(periods[-1][0])
        used_ranges.append(f"{sheet}!{c_start}{row_idx}:{c_end}{row_idx}")
        rows.append([display, *formatted_vals])

    content_top = CONTENT_TOP_IN + 0.22 + y_offset
    table_w = CONTENT_WIDTH_IN * 0.56
    label_w = table_w * 0.32
    num_w = (table_w - label_w) / max(len(period_labels), 1)
    add_editorial_table(
        slide,
        name="s4_statements_table",
        left_in=MARGIN_LEFT_IN,
        top_in=content_top,
        col_widths_in=(label_w, *([num_w] * len(period_labels))),
        row_height_in=0.46,
        headers=("Line Item ($M)", *period_labels),
        rows=rows,
        bold_rows=bold_rows,
        header_font_pt=9.0,
        body_font_pt=9.0,
    )

    # Right chart: CFO, CapEx, Free Cash Flow
    cfo_vals, _, cfo_range = _get_series(
        workbook,
        "CF",
        ("operating cash flow (cfo)", "operating cash flow"),
        periods,
        UnitScale.USD_MILLIONS,
        allow_blocked=allow_blocked,
    )
    capex_vals, _, capex_range = _get_series(
        workbook, "CF", ("capex",), periods, UnitScale.USD_MILLIONS, allow_blocked=allow_blocked
    )
    fcf_vals, _, fcf_range = _get_series(
        workbook,
        "CF",
        ("free cash flow", "fcf"),
        periods,
        UnitScale.USD_MILLIONS,
        allow_blocked=allow_blocked,
    )

    chart_x = MARGIN_LEFT_IN + table_w + 0.32
    chart_w = CONTENT_WIDTH_IN - table_w - 0.32
    chart_h = FOOTER_RULE_Y_IN - content_top - 0.30
    series_list = []
    if cfo_vals:
        series_list.append(("CFO", cfo_vals, COLOR_NAVY))
    if capex_vals:
        series_list.append(("CapEx", capex_vals, COLOR_BRASS))
    if fcf_vals:
        series_list.append(("FCF", fcf_vals, COLOR_SAGE))

    if series_list:
        add_cash_flow_chart(
            slide,
            name="s4_cashflow_chart",
            left_in=chart_x,
            top_in=content_top,
            width_in=chart_w,
            height_in=chart_h,
            title="Cash Generation ($M)",
            categories=period_labels,
            series=series_list,
        )

    for r in (cfo_range, capex_range, fcf_range):
        if r and r not in used_ranges:
            used_ranges.append(r)

    footer = f"Source: {workbook.metadata.file_name} | Ranges: {', '.join(used_ranges[:6])}..."
    if len(used_ranges) <= 6:
        footer = f"Source: {workbook.metadata.file_name} | Ranges: {', '.join(used_ranges)}"
    _add_chrome(
        slide,
        slide_number=4,
        title=title,
        subtitle=subtitle,
        footer_text=footer,
        blocker_count=report.blocker_count if allow_blocked else 0,
        y_offset=y_offset,
    )
    return slide


def _category_status(report: ValidationReport, category: CheckCategory) -> tuple[str, bool]:
    """Return (label, has_blocker_or_warning)."""
    relevant = [c for c in report.checks if c.category == category]
    blockers = sum(1 for c in relevant if c.severity == CheckSeverity.BLOCKER)
    warnings = sum(1 for c in relevant if c.severity == CheckSeverity.WARNING)
    if blockers:
        return f"FAIL ({blockers})", False
    if warnings:
        return f"WARN ({warnings})", True
    return "PASS", True


def build_slide_5_lineage_audit(
    prs: Presentation,
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> Slide:
    """Slide 5: Validation status pills + KPI provenance ledger."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_canvas(slide)
    y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)

    title = "Data Lineage & Financial Integrity Audit"
    subtitle = (
        f"Every reported KPI traced to exact worksheet cell | "
        f"Engine: {report.recalculation_engine} | SHA-256: {workbook.metadata.sha256[:12]}"
    )

    # 4 compact validation category pills
    bs_blockers = sum(
        1
        for c in report.checks
        if c.check_id.startswith("bs_tieout_fail") and c.severity == CheckSeverity.BLOCKER
    )
    cf_blockers = sum(
        1
        for c in report.checks
        if c.check_id.startswith("cf_bs_cash_fail") and c.severity == CheckSeverity.BLOCKER
    )
    cache_label, cache_ok = _category_status(report, CheckCategory.CACHE_FRESHNESS)
    formula_label, formula_ok = _category_status(report, CheckCategory.FORMULA_INTEGRITY)

    cache_kind = (
        "blocker"
        if cache_label.startswith("FAIL")
        else ("warn" if "WARN" in cache_label else "ok")
    )
    pills: tuple[tuple[str, str, str], ...] = (
        (
            "Balance Sheet Tie-Out",
            "FAIL" if bs_blockers else "PASS",
            "blocker" if bs_blockers else "ok",
        ),
        (
            "CF-to-BS Cash Tie-Out",
            "FAIL" if cf_blockers else "PASS",
            "blocker" if cf_blockers else "ok",
        ),
        (
            "Cache Freshness",
            cache_label,
            cache_kind,
        ),
        (
            "Formula Integrity",
            formula_label,
            "blocker" if not formula_ok else "ok",
        ),
    )

    gap_x = 0.22
    pill_w = (CONTENT_WIDTH_IN - gap_x * 3) / 4
    pill_y = CONTENT_TOP_IN + 0.08 + y_offset
    for idx, (lbl, status, kind) in enumerate(pills):
        px = MARGIN_LEFT_IN + idx * (pill_w + gap_x)
        if kind == "ok":
            fg, bg = COLOR_VERIFIED, COLOR_VERIFIED_BG
        elif kind == "warn":
            fg, bg = COLOR_WARNING, COLOR_WARNING_BG
        else:
            fg, bg = COLOR_BLOCKER, COLOR_BLOCKER_BG
        _add_rect(
            slide,
            name=f"card_bg_s5_pill_{idx}",
            left_in=px,
            top_in=pill_y,
            width_in=pill_w,
            height_in=0.68,
            fill_color=bg,
            border_color=fg,
            border_pt=0.75,
        )
        _add_textbox(
            slide,
            name=f"s5_pill_lbl_{idx}",
            left_in=px + 0.16,
            top_in=pill_y + 0.09,
            width_in=pill_w - 0.32,
            height_in=0.22,
            text=lbl,
            font_pt=8.0,
            color=COLOR_SLATE,
            bold=True,
        )
        _add_textbox(
            slide,
            name=f"s5_pill_val_{idx}",
            left_in=px + 0.16,
            top_in=pill_y + 0.32,
            width_in=pill_w - 0.32,
            height_in=0.28,
            text=status,
            font_pt=12.0,
            color=fg,
            bold=True,
        )

    # Provenance ledger table
    ledger_rows: list[list[str]] = []
    status_colors: dict[tuple[int, int], RGBColor] = {}
    for r_idx, kpi in enumerate(manifest.kpis[:9]):
        prov = workbook.get_cell_provenance(kpi.sheet, kpi.cell, unit_scale=kpi.expected_unit)
        val_txt = _format_cell_for_slide(prov, kpi.expected_unit, allow_blocked=allow_blocked)
        origin_txt = _ORIGIN_SHORT[prov.origin]
        row_status = (
            "PASS"
            if prov.origin == ValueOrigin.FORMULA_VERIFIED
            else (
                "FAIL"
                if prov.origin
                in (ValueOrigin.FORMULA_CACHE_MISMATCH, ValueOrigin.ERROR_CELL,
                    ValueOrigin.EXTERNAL_LINK)
                else "WARN"
            )
        )
        status_colors[(r_idx, 4)] = (
            COLOR_VERIFIED
            if row_status == "PASS"
            else (COLOR_BLOCKER if row_status == "FAIL" else COLOR_WARNING)
        )
        ledger_rows.append(
            [kpi.display_name, val_txt, f"{prov.sheet}!{prov.cell}", origin_txt, row_status]
        )
        entries.append(
            SlideLineageEntry(
                slide_number=5,
                slide_title=title,
                element_name=f"audit_ledger_{kpi.kpi_id}",
                rendered_text=val_txt,
                provenance=prov,
            )
        )

    col_widths = (
        CONTENT_WIDTH_IN * 0.30,
        CONTENT_WIDTH_IN * 0.18,
        CONTENT_WIDTH_IN * 0.18,
        CONTENT_WIDTH_IN * 0.22,
        CONTENT_WIDTH_IN * 0.12,
    )
    add_editorial_table(
        slide,
        name="s5_lineage_table",
        left_in=MARGIN_LEFT_IN,
        top_in=pill_y + 0.90,
        col_widths_in=col_widths,
        row_height_in=0.40,
        headers=("KPI", "Reported Value", "Source Cell", "Origin", "Status"),
        rows=ledger_rows,
        alignments=(
            PP_ALIGN.LEFT,
            PP_ALIGN.RIGHT,
            PP_ALIGN.RIGHT,
            PP_ALIGN.CENTER,
            PP_ALIGN.CENTER,
        ),
        cell_text_colors=status_colors,
        body_font_pt=9.0,
        header_font_pt=9.0,
    )

    footer = (
        f"Source: {workbook.metadata.file_name} | Full audit lineage exported in AuditManifest "
        f"(JSON/HTML)"
    )
    _add_chrome(
        slide,
        slide_number=5,
        title=title,
        subtitle=subtitle,
        footer_text=footer,
        blocker_count=report.blocker_count if allow_blocked else 0,
        y_offset=y_offset,
    )
    return slide
