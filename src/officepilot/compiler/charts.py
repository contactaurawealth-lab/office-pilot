"""Native editable python-pptx chart builders styled to institutional standards."""

from __future__ import annotations

from collections.abc import Sequence

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.slide import Slide
from pptx.util import Inches, Pt

from officepilot.compiler.formatting import sanitize_slide_text
from officepilot.compiler.theme import (
    COLOR_GRIDLINE,
    COLOR_INK,
    COLOR_NAVY,
    COLOR_SAGE,
    COLOR_SLATE,
    FONT_FAMILY,
)


def add_clustered_column_chart(
    slide: Slide,
    *,
    name: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    title: str,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float], RGBColor]],
    number_format: str = '$#,##0.0;($#,##0.0);"-"',
) -> object:
    """Add a native editable clustered column chart with clean axes and data labels."""
    chart_data = CategoryChartData()
    chart_data.categories = [sanitize_slide_text(c, max_length=40) for c in categories]
    for series_name, values, _ in series:
        chart_data.add_series(sanitize_slide_text(series_name, max_length=60), list(values))

    graphic_frame = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
        chart_data,
    )
    graphic_frame.name = name
    chart = graphic_frame.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = sanitize_slide_text(title, max_length=100)
    for para in chart.chart_title.text_frame.paragraphs:
        for run in para.runs:
            run.font.name = FONT_FAMILY
            run.font.size = Pt(11)
            run.font.bold = True
            run.font.color.rgb = COLOR_INK

    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT_FAMILY
        chart.legend.font.size = Pt(9)
        chart.legend.font.color.rgb = COLOR_SLATE

    plot = chart.plots[0]
    plot.gap_width = 110
    plot.overlap = -15
    plot.has_data_labels = True
    data_labels = plot.data_labels
    data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    data_labels.number_format = number_format
    data_labels.font.name = FONT_FAMILY
    data_labels.font.size = Pt(8)
    data_labels.font.color.rgb = COLOR_INK

    for idx, (_, _, color) in enumerate(series):
        s = chart.series[idx]
        s.format.fill.solid()
        s.format.fill.fore_color.rgb = color
        s.format.line.fill.background()

    _style_axes(chart, number_format=number_format)
    return graphic_frame


def add_cash_flow_chart(
    slide: Slide,
    *,
    name: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    title: str,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float], RGBColor]],
    number_format: str = '$#,##0.0;($#,##0.0);"-"',
) -> object:
    """Add a native editable clustered column chart tailored for CFO/CapEx/FCF."""
    return add_clustered_column_chart(
        slide,
        name=name,
        left_in=left_in,
        top_in=top_in,
        width_in=width_in,
        height_in=height_in,
        title=title,
        categories=categories,
        series=series,
        number_format=number_format,
    )


def _style_axes(chart: object, *, number_format: str) -> None:
    cat_axis = chart.category_axis  # type: ignore[attr-defined]
    cat_axis.has_major_gridlines = False
    cat_axis.tick_labels.font.name = FONT_FAMILY
    cat_axis.tick_labels.font.size = Pt(8.5)
    cat_axis.tick_labels.font.color.rgb = COLOR_SLATE
    cat_axis.format.line.color.rgb = COLOR_GRIDLINE
    cat_axis.format.line.width = Pt(0.75)

    val_axis = chart.value_axis  # type: ignore[attr-defined]
    val_axis.has_major_gridlines = True
    val_axis.major_gridlines.format.line.color.rgb = COLOR_GRIDLINE
    val_axis.major_gridlines.format.line.width = Pt(0.5)
    val_axis.tick_labels.number_format = number_format
    val_axis.tick_labels.font.name = FONT_FAMILY
    val_axis.tick_labels.font.size = Pt(8)
    val_axis.tick_labels.font.color.rgb = COLOR_SLATE
    val_axis.format.line.fill.background()


DEFAULT_SERIES_COLORS = (COLOR_NAVY, COLOR_SAGE)
