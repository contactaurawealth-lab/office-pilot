"""Auto-draft KPI/chart mapping discovery and manifest locking."""

from __future__ import annotations

import re

from officepilot.contracts.mapping import (
    ChartSeriesSpec,
    KpiMappingManifest,
    KpiSpec,
    UnitScale,
)
from officepilot.exceptions import MappingError
from officepilot.ingest.cell_ref import col_index_to_letter, normalize_cell_ref, split_sheet_and_ref
from officepilot.ingest.workbook import IngestedWorkbook

_NAMED_RANGE_DISPLAY: dict[str, tuple[str, UnitScale]] = {
    "KPI_REV_Q3": ("Revenue", UnitScale.USD_MILLIONS),
    "KPI_REV_YOY_Q3": ("YoY Revenue Growth %", UnitScale.PERCENT),
    "KPI_GM_Q3": ("Gross Margin %", UnitScale.PERCENT),
    "KPI_EBITDA_Q3": ("EBITDA", UnitScale.USD_MILLIONS),
    "KPI_EBITDA_MARGIN_Q3": ("EBITDA Margin %", UnitScale.PERCENT),
    "KPI_NI_Q3": ("Net Income", UnitScale.USD_MILLIONS),
    "KPI_FCF_Q3": ("Free Cash Flow", UnitScale.USD_MILLIONS),
    "KPI_CASH_Q3": ("Cash & Equivalents", UnitScale.USD_MILLIONS),
    "KPI_NET_DEBT_Q3": ("Net Debt", UnitScale.USD_MILLIONS),
}

_CANONICAL_LABEL_SPECS: tuple[tuple[str, str, str, UnitScale, tuple[str, ...]], ...] = (
    ("revenue", "Revenue", "IS", UnitScale.USD_MILLIONS, ("revenue", "total revenue", "sales")),
    (
        "yoy_rev_growth",
        "YoY Revenue Growth %",
        "KPI_Summary",
        UnitScale.PERCENT,
        ("yoy revenue growth %", "revenue growth %"),
    ),
    ("gross_margin", "Gross Margin %", "IS", UnitScale.PERCENT, ("gross margin %", "gross margin")),
    ("ebitda", "EBITDA", "IS", UnitScale.USD_MILLIONS, ("ebitda",)),
    (
        "ebitda_margin",
        "EBITDA Margin %",
        "IS",
        UnitScale.PERCENT,
        ("ebitda margin %", "ebitda margin"),
    ),
    ("net_income", "Net Income", "IS", UnitScale.USD_MILLIONS, ("net income",)),
    ("free_cash_flow", "Free Cash Flow", "CF", UnitScale.USD_MILLIONS, ("free cash flow", "fcf")),
    (
        "cash",
        "Cash & Equivalents",
        "BS",
        UnitScale.USD_MILLIONS,
        ("cash & equivalents", "cash and equivalents", "cash"),
    ),
    ("net_debt", "Net Debt", "KPI_Summary", UnitScale.USD_MILLIONS, ("net debt",)),
)

_PERIOD_HEADER_RE = re.compile(r"^(?:Q[1-4]\s*\d{4}|FY\s*\d{2,4}|20\d{2})$", re.IGNORECASE)


def _slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", name.strip().lower()).strip("_")


def _infer_unit(label: str, number_format: str | None) -> UnitScale:
    lower = label.lower()
    if "%" in lower or "margin" in lower or "growth" in lower or (
        number_format and "%" in number_format
    ):
        return UnitScale.PERCENT
    if number_format and "$" in number_format:
        return UnitScale.USD_MILLIONS
    return UnitScale.USD_MILLIONS


def _find_period_header_row(ingested: IngestedWorkbook, sheet: str) -> tuple[int, list[int], str]:
    """Return (header_row, period_col_indices, latest_period_label) or (0, [], '')."""
    ws = ingested.formula_wb[sheet]
    for row_idx in range(1, min(ws.max_row, 15) + 1):
        cols: list[int] = []
        last_label = ""
        for col_idx in range(2, min(ws.max_column, 20) + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if isinstance(val, str) and _PERIOD_HEADER_RE.match(val.strip()):
                cols.append(col_idx)
                last_label = val.strip()
        if cols:
            return row_idx, cols, last_label
    return 0, [], ""


def _infer_kpi_summary_period(ingested: IngestedWorkbook) -> str:
    if "KPI_Summary" in ingested.formula_wb.sheetnames:
        _, _, label = _find_period_header_row(ingested, "KPI_Summary")
        if label:
            return label
    for sheet in ("IS", "BS", "CF"):
        if sheet in ingested.formula_wb.sheetnames:
            _, _, label = _find_period_header_row(ingested, sheet)
            if label:
                return label
    return "Latest"


def _find_label_row(ingested: IngestedWorkbook, sheet: str, aliases: tuple[str, ...]) -> int | None:
    if sheet not in ingested.formula_wb.sheetnames:
        return None
    ws = ingested.formula_wb[sheet]
    alias_set = {a.lower() for a in aliases}
    for row_idx in range(1, ws.max_row + 1):
        val = ws.cell(row=row_idx, column=1).value
        if isinstance(val, str) and val.strip().lower() in alias_set:
            return row_idx
    return None


def _propose_kpis(ingested: IngestedWorkbook) -> list[KpiSpec]:
    kpis: list[KpiSpec] = []
    seen_ids: set[str] = set()
    seen_names: set[str] = set()
    period_label = _infer_kpi_summary_period(ingested)

    # Priority 1: Workbook-scoped Named Ranges prefixed with KPI_
    for name, ref_text in ingested.metadata.named_ranges.items():
        if not name.upper().startswith("KPI_"):
            continue
        target = ref_text.split(",", 1)[0].strip()
        sheet_opt, cell_part = split_sheet_and_ref(target)
        if sheet_opt is None or sheet_opt not in ingested.formula_wb.sheetnames:
            continue
        norm_cell = normalize_cell_ref(cell_part)
        if name in _NAMED_RANGE_DISPLAY:
            display_name, unit = _NAMED_RANGE_DISPLAY[name]
        else:
            display_name = name.removeprefix("KPI_").replace("_", " ").title()
            ws = ingested.formula_wb[sheet_opt]
            unit = _infer_unit(display_name, ws[norm_cell].number_format)
        kpi_id = _slugify(name)
        kpis.append(
            KpiSpec(
                kpi_id=kpi_id,
                display_name=display_name,
                sheet=sheet_opt,
                cell=norm_cell,
                expected_unit=unit,
                period_label=period_label,
                required=True,
                confidence=1.0,
            )
        )
        seen_ids.add(kpi_id)
        seen_names.add(display_name.lower())

    # Priority 2: KPI_Summary label matches
    if "KPI_Summary" in ingested.formula_wb.sheetnames:
        ws = ingested.formula_wb["KPI_Summary"]
        header_row, cols, summary_period = _find_period_header_row(ingested, "KPI_Summary")
        val_col = cols[-1] if cols else 2
        start_row = (header_row + 1) if header_row else 5
        for row_idx in range(start_row, ws.max_row + 1):
            label_val = ws.cell(row=row_idx, column=1).value
            if not isinstance(label_val, str) or not label_val.strip():
                continue
            label = label_val.strip()
            if label.lower() in seen_names or "external" in label.lower():
                continue
            coord = f"{col_index_to_letter(val_col)}{row_idx}"
            kpi_id = _slugify(label)
            if kpi_id in seen_ids:
                continue
            unit_cell = ws.cell(row=row_idx, column=3).value
            if isinstance(unit_cell, str) and "%" in unit_cell:
                unit = UnitScale.PERCENT
            else:
                unit = _infer_unit(label, ws[coord].number_format)
            kpis.append(
                KpiSpec(
                    kpi_id=kpi_id,
                    display_name=label,
                    sheet="KPI_Summary",
                    cell=coord,
                    expected_unit=unit,
                    period_label=summary_period or period_label,
                    required=True,
                    confidence=0.9,
                )
            )
            seen_ids.add(kpi_id)
            seen_names.add(label.lower())

    # Priority 3: Standard line-item labels on IS / BS / CF
    for kpi_key, display_name, sheet, unit, aliases in _CANONICAL_LABEL_SPECS:
        if display_name.lower() in seen_names or sheet not in ingested.formula_wb.sheetnames:
            continue
        matched_row = _find_label_row(ingested, sheet, aliases)
        if matched_row is None:
            continue
        _, cols, sheet_period = _find_period_header_row(ingested, sheet)
        if not cols:
            continue
        coord = f"{col_index_to_letter(cols[-1])}{matched_row}"
        kpi_id = f"{kpi_key}_latest"
        if kpi_id in seen_ids:
            continue
        kpis.append(
            KpiSpec(
                kpi_id=kpi_id,
                display_name=display_name,
                sheet=sheet,
                cell=coord,
                expected_unit=unit,
                period_label=sheet_period or period_label,
                required=True,
                confidence=0.85,
            )
        )
        seen_ids.add(kpi_id)
        seen_names.add(display_name.lower())

    return kpis


def _propose_charts(ingested: IngestedWorkbook) -> list[ChartSeriesSpec]:
    charts: list[ChartSeriesSpec] = []
    if "IS" in ingested.formula_wb.sheetnames:
        hdr_row, cols, _ = _find_period_header_row(ingested, "IS")
        if hdr_row and len(cols) >= 2:
            c_start = col_index_to_letter(cols[0])
            c_end = col_index_to_letter(cols[-1])
            cat_range = f"{c_start}{hdr_row}:{c_end}{hdr_row}"
            for chart_id, title, aliases, chart_type, unit_label in (
                ("revenue_trend", "Quarterly Revenue ($M)", ("revenue",), "column", "$M"),
                ("ebitda_trend", "Quarterly EBITDA ($M)", ("ebitda",), "column", "$M"),
                (
                    "gross_margin_trend",
                    "Gross Margin %",
                    ("gross margin %", "gross margin"),
                    "line",
                    "%",
                ),
            ):
                row_idx = _find_label_row(ingested, "IS", aliases)
                if row_idx is not None:
                    charts.append(
                        ChartSeriesSpec(
                            chart_id=chart_id,
                            title=title,
                            chart_type=chart_type,  # type: ignore[arg-type]
                            category_sheet="IS",
                            category_range=cat_range,
                            value_sheet="IS",
                            value_range=f"{c_start}{row_idx}:{c_end}{row_idx}",
                            unit_label=unit_label,
                        )
                    )

    if "CF" in ingested.formula_wb.sheetnames:
        hdr_row, cols, _ = _find_period_header_row(ingested, "CF")
        row_idx = _find_label_row(ingested, "CF", ("free cash flow", "fcf"))
        if hdr_row and len(cols) >= 2 and row_idx is not None:
            c_start = col_index_to_letter(cols[0])
            c_end = col_index_to_letter(cols[-1])
            charts.append(
                ChartSeriesSpec(
                    chart_id="fcf_trend",
                    title="Quarterly Free Cash Flow ($M)",
                    chart_type="bar",
                    category_sheet="CF",
                    category_range=f"{c_start}{hdr_row}:{c_end}{hdr_row}",
                    value_sheet="CF",
                    value_range=f"{c_start}{row_idx}:{c_end}{row_idx}",
                    unit_label="$M",
                )
            )
    return charts


def propose_kpi_mapping(ingested: IngestedWorkbook) -> KpiMappingManifest:
    """Auto-discover draft KPI and chart mappings from Named Ranges and sheet layout."""
    return KpiMappingManifest(
        workbook_name=ingested.metadata.file_name,
        workbook_sha256=ingested.metadata.sha256,
        locked=False,
        kpis=_propose_kpis(ingested),
        charts=_propose_charts(ingested),
    )


def lock_manifest(manifest: KpiMappingManifest, workbook_sha256: str) -> KpiMappingManifest:
    """Lock a verified KPI mapping manifest against a specific workbook SHA-256."""
    if manifest.workbook_sha256 != workbook_sha256:
        raise MappingError(
            f"Workbook SHA-256 mismatch: manifest expects {manifest.workbook_sha256}, "
            f"got {workbook_sha256}.",
            workbook=manifest.workbook_name,
        )
    if not manifest.kpis:
        raise MappingError(
            "Cannot lock a mapping manifest with zero KPIs.",
            workbook=manifest.workbook_name,
        )
    seen_kpis: set[str] = set()
    for kpi in manifest.kpis:
        if kpi.kpi_id in seen_kpis:
            raise MappingError(
                f"Duplicate kpi_id {kpi.kpi_id!r} in mapping manifest.",
                workbook=manifest.workbook_name,
                sheet=kpi.sheet,
                cell=kpi.cell,
            )
        seen_kpis.add(kpi.kpi_id)

    seen_charts: set[str] = set()
    for chart in manifest.charts:
        if chart.chart_id in seen_charts:
            raise MappingError(
                f"Duplicate chart_id {chart.chart_id!r} in mapping manifest.",
                workbook=manifest.workbook_name,
            )
        seen_charts.add(chart.chart_id)

    return manifest.model_copy(update={"locked": True})
