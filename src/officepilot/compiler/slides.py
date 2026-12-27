"""Executive board-deck builder with dynamic pagination, period joining, and full lineage."""

from __future__ import annotations

import math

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
from officepilot.contracts.provenance import (
    CellProvenance,
    Currency,
    ScalarValue,
    Scale,
    UnitScale,
    ValueOrigin,
)
from officepilot.contracts.validation import CheckCategory, CheckSeverity, ValidationReport
from officepilot.exceptions import CompilerError
from officepilot.ingest.cell_ref import col_index_to_letter
from officepilot.ingest.periods import (
    ParsedPeriod,
    SheetPeriodHeader,
    find_sheet_periods,
    sort_periods_chronologically,
)
from officepilot.ingest.sheet_roles import find_row_by_role, resolve_statement_sheets
from officepilot.ingest.units import (
    chart_number_format,
    detect_workbook_unit,
    format_unit_label,
)
from officepilot.ingest.workbook import IngestedWorkbook

_MAX_KPIS_PER_SLIDE = 9
_MAX_PERIODS_PER_STMT_SLIDE = 6
_MAX_LEDGER_ROWS_PER_SLIDE = 10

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


def _resolve_deck_unit(
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    sheet_roles: dict[str, str],
) -> tuple[UnitScale, str, str]:
    """Return (unit_scale, unit_label, chart_num_fmt) without assuming USD millions."""
    stmt_sheets = [
        workbook.formula_wb[s]
        for s in sheet_roles.values()
        if s in workbook.formula_wb.sheetnames
    ]
    det = detect_workbook_unit(
        stmt_sheets,
        explicit_currency=manifest.currency,
        explicit_scale=manifest.scale,
    )
    if det.is_explicit:
        return (
            det.unit_scale,
            format_unit_label(det.currency, det.scale),
            chart_number_format(det.unit_scale),
        )
    if (
        manifest.currency is not None
        and manifest.scale is not None
        and manifest.currency != Currency.UNKNOWN
        and manifest.scale != Scale.UNKNOWN
    ):
        return (
                det.unit_scale,
                format_unit_label(manifest.currency, manifest.scale),
                chart_number_format(det.unit_scale),
            )
    return UnitScale.UNKNOWN, "Units", chart_number_format(UnitScale.UNKNOWN)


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
    y_offset: float,
) -> None:
    _add_textbox(
        slide,
        name=f"s{slide_number}_title",
        left_in=MARGIN_LEFT_IN,
        top_in=TITLE_Y_IN + y_offset,
        width_in=CONTENT_WIDTH_IN - 0.6,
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
        width_in=CONTENT_WIDTH_IN - 0.9,
        height_in=FOOTER_HEIGHT_IN,
        text=footer_text,
        font_pt=FONT_FOOTER_PT,
        color=COLOR_SLATE,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide,
        name=f"s{slide_number}_page",
        left_in=SLIDE_WIDTH_IN - MARGIN_LEFT_IN - 0.8,
        top_in=FOOTER_TEXT_Y_IN,
        width_in=0.8,
        height_in=FOOTER_HEIGHT_IN,
        text=f"{slide_number}",
        font_pt=FONT_FOOTER_PT,
        color=COLOR_SLATE,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
    )


def stamp_page_numbers(prs: Presentation) -> None:
    """Update every slide's page marker to ``i / total`` after pagination completes."""
    total = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if shape.has_text_frame and shape.name.endswith("_page"):
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        run.text = f"{idx} / {total}"


def _sheet_period_header(
    workbook: IngestedWorkbook,
    sheet: str | None,
    manifest: KpiMappingManifest,
) -> SheetPeriodHeader | None:
    if not sheet or sheet not in workbook.formula_wb.sheetnames:
        return None
    return find_sheet_periods(
        workbook.formula_wb[sheet],
        explicit_header_row=manifest.period_header_rows.get(sheet),
    )


def _get_series_for_periods(
    workbook: IngestedWorkbook,
    sheet: str | None,
    row_key: str,
    target_periods: list[ParsedPeriod],
    hdr: SheetPeriodHeader | None,
    unit: UnitScale,
    manifest: KpiMappingManifest,
    *,
    allow_blocked: bool,
) -> tuple[list[float | None], list[CellProvenance], str | None]:
    """Fetch row values strictly joined by canonical period key (never column index)."""
    if (
        not sheet
        or hdr is None
        or not target_periods
        or sheet not in workbook.formula_wb.sheetnames
    ):
        return [], [], None
    ws = workbook.formula_wb[sheet]
    row_idx = find_row_by_role(ws, row_key, explicit_labels=manifest.row_labels)
    if row_idx is None:
        return [], [], None
    by_key = hdr.by_canonical_key
    values: list[float | None] = []
    provs: list[CellProvenance] = []
    coords: list[str] = []
    for p in target_periods:
        match = by_key.get(p.canonical_key)
        if match is None:
            values.append(None)
            continue
        col_idx, _ = match
        coord = f"{col_index_to_letter(col_idx)}{row_idx}"
        prov = workbook.get_cell_provenance(sheet, coord, unit_scale=unit)
        raw = _effective_scalar(prov)
        if _is_numeric(raw):
            values.append(float(raw))  # type: ignore[arg-type]
        elif allow_blocked:
            values.append(None)
        else:
            raise CompilerError(
                f"Non-numeric chart value at {sheet}!{coord}: {raw!r}",
                workbook=workbook.metadata.file_name,
                sheet=sheet,
                cell=coord,
            )
        provs.append(prov)
        coords.append(coord)
    if not coords:
        return [], [], None
    return values, provs, f"{sheet}!{coords[0]}:{coords[-1]}"


def _pick_kpi_numeric(
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    names: tuple[str, ...],
) -> tuple[float | None, UnitScale]:
    wanted = {n.lower() for n in names}
    for kpi in manifest.kpis:
        if kpi.display_name.lower() in wanted or kpi.kpi_id.lower() in wanted:
            prov = workbook.get_cell_provenance(kpi.sheet, kpi.cell, unit_scale=kpi.expected_unit)
            val = _effective_scalar(prov)
            if prov.origin != ValueOrigin.ERROR_CELL and _is_numeric(val):
                return float(val), kpi.expected_unit  # type: ignore[arg-type]
    return None, UnitScale.UNKNOWN


def _origin_badge_colors(origin: ValueOrigin) -> tuple[RGBColor, RGBColor]:
    if origin == ValueOrigin.FORMULA_VERIFIED:
        return COLOR_VERIFIED, COLOR_VERIFIED_BG
    if origin in (
        ValueOrigin.FORMULA_CACHE_MISMATCH,
        ValueOrigin.ERROR_CELL,
        ValueOrigin.EXTERNAL_LINK,
    ):
        return COLOR_BLOCKER, COLOR_BLOCKER_BG
    return COLOR_WARNING, COLOR_WARNING_BG


def _tieout_status(
    report: ValidationReport,
    pass_prefix: str,
    fail_prefixes: tuple[str, ...],
) -> tuple[str, str]:
    """Fail-closed status helper: requires explicit PASS check and zero blockers."""
    blockers = [
        c
        for c in report.checks
        if c.severity == CheckSeverity.BLOCKER
        and any(c.check_id.startswith(p) for p in fail_prefixes)
    ]
    if blockers:
        return f"FAIL ({len(blockers)})", "blocker"
    passes = [
        c
        for c in report.checks
        if c.severity == CheckSeverity.PASS and c.check_id.startswith(pass_prefix)
    ]
    if not passes:
        return "MISSING", "blocker"
    return "PASS", "ok"


def _build_reconciliation_subtitle(report: ValidationReport, period_label: str) -> str:
    """Emit 'reconciled against primary statements' ONLY when every required check passed."""
    bs_status, bs_kind = _tieout_status(
        report,
        "bs_tieout_pass_",
        (
            "bs_tieout_",
            "statement_sheet_missing_balance_sheet",
            "statement_sheet_ambiguous_balance_sheet",
        ),
    )
    cf_status, cf_kind = _tieout_status(
        report,
        "cf_bs_cash_pass_",
        (
            "cf_bs_cash_",
            "statement_sheet_missing_cash_flow",
            "statement_sheet_missing_balance_sheet",
            "statement_sheet_ambiguous_cash_flow",
        ),
    )
    sum_blockers = sum(
        1
        for c in report.checks
        if c.severity == CheckSeverity.BLOCKER
        and c.check_id.startswith(("kpi_reconcile_", "kpi_untraceable_", "kpi_source_"))
    )
    not_passed: list[str] = []
    if bs_kind != "ok":
        not_passed.append(f"Balance Sheet ({bs_status})")
    if cf_kind != "ok":
        not_passed.append(f"Cash Tie-Out ({cf_status})")
    if sum_blockers:
        not_passed.append(f"KPI Summary ({sum_blockers} blocker(s))")
    if not_passed:
        return f"{period_label} — UNRECONCILED ({', '.join(not_passed)})"
    if report.passed:
        return f"{period_label} headline metrics reconciled against primary statements"
    return f"{period_label} — validation blockers present ({report.blocker_count})"


def build_slide_1_cover(
    prs: Presentation,
    workbook: IngestedWorkbook,
    report: ValidationReport,
    *,
    report_title: str,
    generated_at_utc: str,
    allow_blocked: bool,
    override_reason: str | None = None,
) -> Slide:
    """Slide 1: Editorial cover with validation certificate."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_canvas(slide)
    y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)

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
            "independent recalculation, and accounting tie-out checks."
        ),
        font_pt=12,
        color=COLOR_SLATE,
    )

    card_x = 8.15
    card_y = 1.65 + y_offset
    card_w = SLIDE_WIDTH_IN - MARGIN_LEFT_IN - card_x
    card_h = 4.15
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

    meta_lines: list[tuple[str, str]] = [
        ("Source Workbook", workbook.metadata.file_name),
        ("SHA-256 Fingerprint", workbook.metadata.sha256[:12]),
        ("Recalculation Engine", report.recalculation_engine),
        ("Generated (UTC)", generated_at_utc),
        ("Sheets Ingested", ", ".join(workbook.metadata.sheet_names)),
    ]
    if override_reason:
        meta_lines.append(("Override Reason", sanitize_slide_text(override_reason, max_length=60)))

    cur_y = card_y + 1.32
    step_y = 0.44 if override_reason else 0.48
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
            font_pt=9.0,
            color=COLOR_INK,
        )
        cur_y += step_y

    _add_textbox(
        slide,
        name="s1_footer",
        left_in=MARGIN_LEFT_IN,
        top_in=FOOTER_TEXT_Y_IN,
        width_in=CONTENT_WIDTH_IN - 0.9,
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
        left_in=SLIDE_WIDTH_IN - MARGIN_LEFT_IN - 0.8,
        top_in=FOOTER_TEXT_Y_IN,
        width_in=0.8,
        height_in=FOOTER_HEIGHT_IN,
        text="1",
        font_pt=FONT_FOOTER_PT,
        color=COLOR_SLATE,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
    )
    return slide


def build_kpi_slides(
    prs: Presentation,
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> list[Slide]:
    """Build one or more KPI scorecard slides rendering EVERY KPI without silent truncation."""
    slides_out: list[Slide] = []
    all_kpis = manifest.kpis
    chunks: list[list[KpiSpec]] = [
        all_kpis[i : i + _MAX_KPIS_PER_SLIDE]
        for i in range(0, max(len(all_kpis), 1), _MAX_KPIS_PER_SLIDE)
    ]

    period_label = all_kpis[0].period_label if all_kpis else "Current Period"
    rev_val, rev_unit = _pick_kpi_numeric(workbook, manifest, ("Revenue",))
    yoy_val, _ = _pick_kpi_numeric(workbook, manifest, ("YoY Revenue Growth %",))
    em_val, _ = _pick_kpi_numeric(workbook, manifest, ("EBITDA Margin %",))
    base_headline = build_scorecard_headline(
        period_label=period_label,
        revenue_m=rev_val,
        yoy_growth=yoy_val,
        ebitda_margin=em_val,
        revenue_unit=rev_unit,
    )
    subtitle = _build_reconciliation_subtitle(report, period_label)

    for page_idx, kpis in enumerate(chunks):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _set_canvas(slide)
        slide_number = len(prs.slides)
        y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)
        headline = (
            base_headline if page_idx == 0 else f"{base_headline} (cont. {page_idx + 1})"
        )

        # 3x3 grid when 7-9 KPIs so all 9 fit cleanly; 2x4 or compact rows otherwise.
        cols = 3 if len(kpis) > 8 else min(4, max(len(kpis), 1))
        rows_count = max(1, math.ceil(len(kpis) / cols))
        gap_x = 0.22
        gap_y = 0.20 if rows_count >= 3 else 0.28
        card_w = (CONTENT_WIDTH_IN - gap_x * (cols - 1)) / cols
        avail_h = FOOTER_RULE_Y_IN - (CONTENT_TOP_IN + 0.16 + y_offset) - 0.18
        card_h = min(2.05, (avail_h - gap_y * (rows_count - 1)) / rows_count)
        grid_top = CONTENT_TOP_IN + 0.16 + y_offset

        source_refs: list[str] = []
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
                    slide_number=slide_number,
                    slide_title=headline,
                    element_name=f"kpi_card_{kpi.kpi_id}",
                    rendered_text=rendered,
                    provenance=prov,
                )
            )

            _add_rect(
                slide,
                name=f"card_bg_kpi_{page_idx}_{idx}",
                left_in=cx,
                top_in=cy,
                width_in=card_w,
                height_in=card_h,
                fill_color=COLOR_SURFACE,
                border_color=COLOR_BORDER,
            )
            lbl_h = 0.30 if card_h < 1.75 else 0.34
            val_y = cy + (0.48 if card_h < 1.75 else 0.62)
            val_pt = 20 if card_h < 1.75 else FONT_KPI_VALUE_PT
            pill_y = cy + (0.98 if card_h < 1.75 else 1.28)
            cite_y = cy + (1.28 if card_h < 1.75 else 1.66)

            _add_textbox(
                slide,
                name=f"s{slide_number}_kpi_lbl_{idx}",
                left_in=cx + 0.20,
                top_in=cy + 0.14,
                width_in=card_w - 0.40,
                height_in=lbl_h,
                text=sanitize_slide_text(kpi.display_name.upper(), max_length=60),
                font_pt=8.5 if card_h < 1.75 else FONT_KPI_LABEL_PT,
                color=COLOR_SLATE,
                bold=True,
            )
            val_color = COLOR_BLOCKER if prov.origin == ValueOrigin.ERROR_CELL else COLOR_NAVY
            _add_textbox(
                slide,
                name=f"s{slide_number}_kpi_val_{idx}",
                left_in=cx + 0.20,
                top_in=val_y,
                width_in=card_w - 0.40,
                height_in=0.46,
                text=rendered,
                font_pt=val_pt,
                color=val_color,
                bold=True,
            )
            badge_fg, badge_bg = _origin_badge_colors(prov.origin)
            badge_label = f"{kpi.period_label}  ·  {_ORIGIN_SHORT[prov.origin]}"
            _add_rect(
                slide,
                name=f"card_bg_s{slide_number}_pill_{idx}",
                left_in=cx + 0.20,
                top_in=pill_y,
                width_in=card_w - 0.40,
                height_in=0.25,
                fill_color=badge_bg,
                border_color=badge_fg,
                border_pt=0.5,
            )
            _add_textbox(
                slide,
                name=f"s{slide_number}_kpi_pill_{idx}",
                left_in=cx + 0.24,
                top_in=pill_y + 0.01,
                width_in=card_w - 0.48,
                height_in=0.23,
                text=badge_label,
                font_pt=FONT_BADGE_PT - 0.5,
                color=badge_fg,
                bold=True,
                valign=MSO_ANCHOR.MIDDLE,
            )
            _add_textbox(
                slide,
                name=f"s{slide_number}_kpi_cite_{idx}",
                left_in=cx + 0.20,
                top_in=cite_y,
                width_in=card_w - 0.40,
                height_in=0.22,
                text=f"Source: {prov.sheet}!{prov.cell}",
                font_pt=7.5,
                color=COLOR_SLATE,
            )

        footer = (
            f"Source: {workbook.metadata.file_name} | Cells: {', '.join(source_refs)} | "
            f"Engine: {report.recalculation_engine}"
        )
        _add_chrome(
            slide,
            slide_number=slide_number,
            title=headline,
            subtitle=subtitle,
            footer_text=footer,
            y_offset=y_offset,
        )
        slides_out.append(slide)
    return slides_out


def build_slide_3_revenue_profitability(
    prs: Presentation,
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> Slide:
    """Slide 3: Native clustered column chart (Rev & EBITDA) + profitability table + takeaways."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_canvas(slide)
    slide_number = len(prs.slides)
    y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)

    resolution = resolve_statement_sheets(
        workbook.formula_wb.sheetnames, explicit_roles=manifest.sheet_roles
    )
    is_sheet = resolution.sheets.get("income_statement")
    unit_scale, unit_label, num_fmt = _resolve_deck_unit(workbook, manifest, resolution.sheets)
    is_hdr = _sheet_period_header(workbook, is_sheet, manifest)
    ordered_periods = is_hdr.ordered_periods if is_hdr else []
    period_labels = [p.display_label for p in ordered_periods]

    rev_raw, rev_provs, rev_range = _get_series_for_periods(
        workbook, is_sheet, "revenue", ordered_periods, is_hdr, unit_scale, manifest,
        allow_blocked=allow_blocked,
    )
    ebitda_raw, ebitda_provs, ebitda_range = _get_series_for_periods(
        workbook, is_sheet, "ebitda", ordered_periods, is_hdr, unit_scale, manifest,
        allow_blocked=allow_blocked,
    )
    gm_raw, gm_provs, gm_range = _get_series_for_periods(
        workbook, is_sheet, "gross_margin", ordered_periods, is_hdr, UnitScale.PERCENT, manifest,
        allow_blocked=allow_blocked,
    )
    em_raw, em_provs, em_range = _get_series_for_periods(
        workbook, is_sheet, "ebitda_margin", ordered_periods, is_hdr, UnitScale.PERCENT, manifest,
        allow_blocked=allow_blocked,
    )
    ni_raw, ni_provs, ni_range = _get_series_for_periods(
        workbook, is_sheet, "net_income", ordered_periods, is_hdr, unit_scale, manifest,
        allow_blocked=allow_blocked,
    )

    rev_vals = [v if v is not None else 0.0 for v in rev_raw]
    ebitda_vals = [v if v is not None else 0.0 for v in ebitda_raw]
    gm_vals = [v for v in gm_raw if v is not None]
    em_vals = [v for v in em_raw if v is not None]

    title = "Revenue and EBITDA Performance"
    if len(rev_raw) >= 2 and rev_raw[0] is not None and rev_raw[-1] is not None and rev_raw[0] > 0:
        pct = ((rev_raw[-1] - rev_raw[0]) / rev_raw[0]) * 100.0
        title = f"Revenue grew {pct:+.1f}% from {period_labels[0]} to {period_labels[-1]}"

    for prov in rev_provs + ebitda_provs:
        rendered = _format_cell_for_slide(prov, unit_scale, allow_blocked=allow_blocked)
        entries.append(
            SlideLineageEntry(
                slide_number=slide_number,
                slide_title=title,
                element_name=f"chart_rev_ebitda_{prov.sheet}_{prov.cell}",
                rendered_text=rendered,
                provenance=prov,
            )
        )

    chart_top = CONTENT_TOP_IN + 0.14 + y_offset
    chart_h = FOOTER_RULE_Y_IN - chart_top - 0.25
    chart_w = CONTENT_WIDTH_IN * 0.63

    if period_labels and (rev_raw or ebitda_raw):
        series_data = []
        if rev_raw:
            series_data.append((f"Revenue ({unit_label})", rev_vals, DEFAULT_SERIES_COLORS[0]))
        if ebitda_raw:
            series_data.append((f"EBITDA ({unit_label})", ebitda_vals, DEFAULT_SERIES_COLORS[1]))
        add_clustered_column_chart(
            slide,
            name=f"s{slide_number}_rev_ebitda_chart",
            left_in=MARGIN_LEFT_IN,
            top_in=chart_top,
            width_in=chart_w,
            height_in=chart_h,
            title=f"Revenue & EBITDA ({unit_label})",
            categories=period_labels,
            series=series_data,
            number_format=num_fmt,
        )
    else:
        _add_textbox(
            slide,
            name=f"s{slide_number}_missing_is_notice",
            left_in=MARGIN_LEFT_IN,
            top_in=chart_top + 0.5,
            width_in=chart_w,
            height_in=0.8,
            text="Income Statement data unavailable — chart omitted.",
            font_pt=12.0,
            color=COLOR_BLOCKER,
            bold=True,
        )

    right_x = MARGIN_LEFT_IN + chart_w + 0.35
    right_w = CONTENT_WIDTH_IN - chart_w - 0.35
    _add_textbox(
        slide,
        name=f"s{slide_number}_table_label",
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
        snap_rows.append(["Gross Margin %", txt, f"{gm_provs[-1].sheet}!{gm_provs[-1].cell}"])
        entries.append(
            SlideLineageEntry(
                slide_number=slide_number,
                slide_title=title,
                element_name="table_gm_latest",
                rendered_text=txt,
                provenance=gm_provs[-1],
            )
        )
    if em_provs:
        txt = _format_cell_for_slide(em_provs[-1], UnitScale.PERCENT, allow_blocked=allow_blocked)
        snap_rows.append(["EBITDA Margin %", txt, f"{em_provs[-1].sheet}!{em_provs[-1].cell}"])
        entries.append(
            SlideLineageEntry(
                slide_number=slide_number,
                slide_title=title,
                element_name="table_em_latest",
                rendered_text=txt,
                provenance=em_provs[-1],
            )
        )
    if (
        ni_provs
        and rev_provs
        and rev_raw
        and rev_raw[-1] is not None
        and rev_raw[-1] != 0
        and ni_raw
        and ni_raw[-1] is not None
        and ni_provs[-1].origin != ValueOrigin.ERROR_CELL
        and rev_provs[-1].origin != ValueOrigin.ERROR_CELL
    ):
        nm_val = ni_raw[-1] / rev_raw[-1]
        nm_txt = format_financial_value(nm_val, UnitScale.PERCENT)
        snap_rows.append(["Net Margin %", nm_txt, f"{ni_provs[-1].sheet}!{ni_provs[-1].cell}"])
    if ebitda_provs:
        eb_txt = _format_cell_for_slide(ebitda_provs[-1], unit_scale, allow_blocked=allow_blocked)
        snap_rows.append(
            [f"EBITDA ({unit_label})", eb_txt, f"{ebitda_provs[-1].sheet}!{ebitda_provs[-1].cell}"]
        )
    if ni_provs:
        ni_txt = _format_cell_for_slide(ni_provs[-1], unit_scale, allow_blocked=allow_blocked)
        snap_rows.append(
            [f"Net Income ({unit_label})", ni_txt, f"{ni_provs[-1].sheet}!{ni_provs[-1].cell}"]
        )

    col_w0 = right_w * 0.48
    col_w1 = right_w * 0.27
    col_w2 = right_w - col_w0 - col_w1
    add_editorial_table(
        slide,
        name=f"s{slide_number}_profitability_table",
        left_in=right_x,
        top_in=chart_top + 0.34,
        col_widths_in=(col_w0, col_w1, col_w2),
        row_height_in=0.40,
        headers=("Metric", period_labels[-1] if period_labels else "Latest", "Source"),
        rows=snap_rows,
        alignments=(PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT),
    )

    bullets = (
        build_profitability_takeaways(
            periods=period_labels,
            gross_margins=gm_vals,
            ebitda_margins=em_vals,
            revenues=rev_vals,
            revenue_unit=unit_scale,
        )
        if (len(gm_vals) == len(period_labels) and len(em_vals) == len(period_labels))
        else build_profitability_takeaways(
            periods=period_labels,
            gross_margins=[],
            ebitda_margins=[],
            revenues=rev_vals,
            revenue_unit=unit_scale,
        )
    )
    takeaway_y = chart_top + 0.34 + 0.40 * (1 + len(snap_rows)) + 0.36
    _add_rect(
        slide,
        name=f"card_bg_s{slide_number}_notes",
        left_in=right_x,
        top_in=takeaway_y,
        width_in=right_w,
        height_in=max(FOOTER_RULE_Y_IN - takeaway_y - 0.25, 1.35),
        fill_color=COLOR_SURFACE,
        border_color=COLOR_BORDER,
    )
    _add_textbox(
        slide,
        name=f"s{slide_number}_takeaways_hdr",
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
        name=f"s{slide_number}_takeaways_body",
        left_in=right_x + 0.20,
        top_in=takeaway_y + 0.48,
        width_in=right_w - 0.40,
        height_in=max(FOOTER_RULE_Y_IN - takeaway_y - 0.85, 0.80),
        text=body_text,
        font_pt=FONT_BODY_PT,
        color=COLOR_INK,
    )

    ranges = [r for r in (rev_range, ebitda_range, gm_range, em_range, ni_range) if r]
    footer = (
        f"Source: {workbook.metadata.file_name} | Ranges: {', '.join(ranges)} | "
        f"Unit: {unit_label} / %"
    )
    _add_chrome(
        slide,
        slide_number=slide_number,
        title=title,
        subtitle="Native editable PowerPoint chart backed directly by Income Statement ranges",
        footer_text=footer,
        y_offset=y_offset,
    )
    return slide


def build_statement_cashflow_slides(
    prs: Presentation,
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> list[Slide]:
    """Build 3-statement summary slide(s), strictly joining every sheet by period key."""
    resolution = resolve_statement_sheets(
        workbook.formula_wb.sheetnames, explicit_roles=manifest.sheet_roles
    )
    unit_scale, unit_label, num_fmt = _resolve_deck_unit(workbook, manifest, resolution.sheets)
    is_sheet = resolution.sheets.get("income_statement")
    bs_sheet = resolution.sheets.get("balance_sheet")
    cf_sheet = resolution.sheets.get("cash_flow")

    headers_by_role: dict[str, SheetPeriodHeader | None] = {
        "income_statement": _sheet_period_header(workbook, is_sheet, manifest),
        "balance_sheet": _sheet_period_header(workbook, bs_sheet, manifest),
        "cash_flow": _sheet_period_header(workbook, cf_sheet, manifest),
    }
    all_parsed: list[ParsedPeriod] = []
    for hdr in headers_by_role.values():
        if hdr is not None:
            all_parsed.extend(p for _, p in hdr.columns)
    ordered_union = sort_periods_chronologically(all_parsed)
    chunks: list[list[ParsedPeriod]] = [
        ordered_union[i : i + _MAX_PERIODS_PER_STMT_SLIDE]
        for i in range(0, max(len(ordered_union), 1), _MAX_PERIODS_PER_STMT_SLIDE)
    ]

    line_specs: tuple[tuple[str, str, str, bool], ...] = (
        ("Revenue", "income_statement", "revenue", False),
        ("Gross Profit", "income_statement", "gross_profit", False),
        ("EBITDA", "income_statement", "ebitda", True),
        ("Net Income", "income_statement", "net_income", True),
        ("Total Assets", "balance_sheet", "total_assets", False),
        ("Cash & Equiv.", "balance_sheet", "cash", False),
        ("Operating CF", "cash_flow", "cfo", False),
        ("Free Cash Flow", "cash_flow", "fcf", True),
    )

    slides_out: list[Slide] = []
    for page_idx, periods in enumerate(chunks):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _set_canvas(slide)
        slide_number = len(prs.slides)
        y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)
        period_labels = [p.display_label for p in periods]
        title = (
            "Financial Statements & Cash Flow Conversion"
            if page_idx == 0
            else f"Financial Statements & Cash Flow (cont. {page_idx + 1})"
        )
        subtitle = (
            f"Joined by canonical period label across statements ({unit_label})"
        )

        rows: list[list[str]] = []
        bold_rows: set[int] = set()
        used_ranges: list[str] = []
        for display, role, row_key, is_bold in line_specs:
            sheet = resolution.sheets.get(role)
            hdr = headers_by_role.get(role)
            if not sheet or hdr is None or sheet not in workbook.formula_wb.sheetnames:
                continue
            row_idx = find_row_by_role(
                workbook.formula_wb[sheet], row_key, explicit_labels=manifest.row_labels
            )
            if row_idx is None:
                continue
            by_key = hdr.by_canonical_key
            formatted_vals: list[str] = []
            matched_coords: list[str] = []
            for p in periods:
                match = by_key.get(p.canonical_key)
                if match is None:
                    formatted_vals.append("MISSING")
                    continue
                col_idx, _ = match
                coord = f"{col_index_to_letter(col_idx)}{row_idx}"
                matched_coords.append(coord)
                prov = workbook.get_cell_provenance(sheet, coord, unit_scale=unit_scale)
                txt = _format_cell_for_slide(prov, unit_scale, allow_blocked=allow_blocked)
                formatted_vals.append(txt)
                entries.append(
                    SlideLineageEntry(
                        slide_number=slide_number,
                        slide_title=title,
                        element_name=f"stmt_table_{sheet}_{coord}",
                        rendered_text=txt,
                        provenance=prov,
                    )
                )
            if is_bold:
                bold_rows.add(len(rows))
            if matched_coords:
                used_ranges.append(f"{sheet}!{matched_coords[0]}:{matched_coords[-1]}")
            rows.append([display, *formatted_vals])

        content_top = CONTENT_TOP_IN + 0.22 + y_offset
        table_w = CONTENT_WIDTH_IN * (0.60 if len(period_labels) > 4 else 0.56)
        label_w = table_w * 0.30
        num_w = (table_w - label_w) / max(len(period_labels), 1)
        body_pt = 8.0 if len(period_labels) > 4 else 9.0
        add_editorial_table(
            slide,
            name=f"s{slide_number}_statements_table",
            left_in=MARGIN_LEFT_IN,
            top_in=content_top,
            col_widths_in=(label_w, *([num_w] * len(period_labels))),
            row_height_in=0.46,
            headers=(f"Line Item ({unit_label})", *period_labels),
            rows=rows,
            bold_rows=bold_rows,
            header_font_pt=body_pt,
            body_font_pt=body_pt,
        )

        cf_hdr = headers_by_role["cash_flow"]
        cfo_raw, _, cfo_range = _get_series_for_periods(
            workbook, cf_sheet, "cfo", periods, cf_hdr, unit_scale, manifest,
            allow_blocked=allow_blocked,
        )
        capex_raw, _, capex_range = _get_series_for_periods(
            workbook, cf_sheet, "capex", periods, cf_hdr, unit_scale, manifest,
            allow_blocked=allow_blocked,
        )
        fcf_raw, _, fcf_range = _get_series_for_periods(
            workbook, cf_sheet, "fcf", periods, cf_hdr, unit_scale, manifest,
            allow_blocked=allow_blocked,
        )

        chart_x = MARGIN_LEFT_IN + table_w + 0.30
        chart_w = CONTENT_WIDTH_IN - table_w - 0.30
        chart_h = FOOTER_RULE_Y_IN - content_top - 0.30
        series_list = []
        if cfo_raw:
            series_list.append(("CFO", [v if v is not None else 0.0 for v in cfo_raw], COLOR_NAVY))
        if capex_raw:
            series_list.append(
                ("CapEx", [v if v is not None else 0.0 for v in capex_raw], COLOR_BRASS)
            )
        if fcf_raw:
            series_list.append(("FCF", [v if v is not None else 0.0 for v in fcf_raw], COLOR_SAGE))

        if series_list and period_labels:
            add_cash_flow_chart(
                slide,
                name=f"s{slide_number}_cashflow_chart",
                left_in=chart_x,
                top_in=content_top,
                width_in=chart_w,
                height_in=chart_h,
                title=f"Cash Generation ({unit_label})",
                categories=period_labels,
                series=series_list,
                number_format=num_fmt,
            )

        for r in (cfo_range, capex_range, fcf_range):
            if r and r not in used_ranges:
                used_ranges.append(r)

        footer = f"Source: {workbook.metadata.file_name} | Ranges: {', '.join(used_ranges[:6])}"
        if len(used_ranges) > 6:
            footer += "..."
        _add_chrome(
            slide,
            slide_number=slide_number,
            title=title,
            subtitle=subtitle,
            footer_text=footer,
            y_offset=y_offset,
        )
        slides_out.append(slide)
    return slides_out


def _category_status(report: ValidationReport, category: CheckCategory) -> tuple[str, str]:
    relevant = [c for c in report.checks if c.category == category]
    blockers = sum(1 for c in relevant if c.severity == CheckSeverity.BLOCKER)
    warnings = sum(1 for c in relevant if c.severity == CheckSeverity.WARNING)
    if blockers:
        return f"FAIL ({blockers})", "blocker"
    if warnings:
        return f"WARN ({warnings})", "warn"
    if not relevant:
        return "MISSING", "blocker"
    return "PASS", "ok"


def build_lineage_audit_slides(
    prs: Presentation,
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    report: ValidationReport,
    entries: list[SlideLineageEntry],
    *,
    allow_blocked: bool,
) -> list[Slide]:
    """Build validation status pills + paginated KPI provenance ledger (zero drops)."""
    all_kpis = manifest.kpis
    chunks = [
        all_kpis[i : i + _MAX_LEDGER_ROWS_PER_SLIDE]
        for i in range(0, max(len(all_kpis), 1), _MAX_LEDGER_ROWS_PER_SLIDE)
    ]

    bs_label, bs_kind = _tieout_status(
        report,
        "bs_tieout_pass_",
        (
            "bs_tieout_",
            "statement_sheet_missing_balance_sheet",
            "statement_sheet_ambiguous_balance_sheet",
        ),
    )
    cf_label, cf_kind = _tieout_status(
        report,
        "cf_bs_cash_pass_",
        (
            "cf_bs_cash_",
            "statement_sheet_missing_cash_flow",
            "statement_sheet_missing_balance_sheet",
            "statement_sheet_ambiguous_cash_flow",
        ),
    )
    cache_label, cache_kind = _category_status(report, CheckCategory.CACHE_FRESHNESS)
    formula_label, formula_kind = _category_status(report, CheckCategory.FORMULA_INTEGRITY)

    pills: tuple[tuple[str, str, str], ...] = (
        ("Balance Sheet Tie-Out", bs_label, bs_kind),
        ("CF-to-BS Cash Tie-Out", cf_label, cf_kind),
        ("Cache Freshness", cache_label, cache_kind),
        ("Formula Integrity", formula_label, formula_kind),
    )

    slides_out: list[Slide] = []
    for page_idx, kpis in enumerate(chunks):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _set_canvas(slide)
        slide_number = len(prs.slides)
        y_offset = _add_override_banner(slide, report.blocker_count if allow_blocked else 0)
        title = (
            "Data Lineage & Financial Integrity Audit"
            if page_idx == 0
            else f"Data Lineage & Financial Integrity Audit (cont. {page_idx + 1})"
        )
        subtitle = (
            f"Every reported KPI traced to exact worksheet cell | "
            f"Engine: {report.recalculation_engine} | SHA-256: {workbook.metadata.sha256[:12]}"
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
                name=f"card_bg_s{slide_number}_pill_{idx}",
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
                name=f"s{slide_number}_pill_lbl_{idx}",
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
                name=f"s{slide_number}_pill_val_{idx}",
                left_in=px + 0.16,
                top_in=pill_y + 0.32,
                width_in=pill_w - 0.32,
                height_in=0.28,
                text=status,
                font_pt=12.0,
                color=fg,
                bold=True,
            )

        ledger_rows: list[list[str]] = []
        status_colors: dict[tuple[int, int], RGBColor] = {}
        for r_idx, kpi in enumerate(kpis):
            prov = workbook.get_cell_provenance(kpi.sheet, kpi.cell, unit_scale=kpi.expected_unit)
            val_txt = _format_cell_for_slide(prov, kpi.expected_unit, allow_blocked=allow_blocked)
            origin_txt = _ORIGIN_SHORT[prov.origin]
            row_status = (
                "PASS"
                if prov.origin == ValueOrigin.FORMULA_VERIFIED
                else (
                    "FAIL"
                    if prov.origin
                    in (
                        ValueOrigin.FORMULA_CACHE_MISMATCH,
                        ValueOrigin.ERROR_CELL,
                        ValueOrigin.EXTERNAL_LINK,
                    )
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
                    slide_number=slide_number,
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
            name=f"s{slide_number}_lineage_table",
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
            slide_number=slide_number,
            title=title,
            subtitle=subtitle,
            footer_text=footer,
            y_offset=y_offset,
        )
        slides_out.append(slide)
    return slides_out
