"""Auto-draft KPI/chart mapping discovery and manifest locking.

Uses shared statement-role, period-header, and unit-scale detection so draft
mappings never hardcode Q3/USD assumptions and record every guessed field for
explicit user confirmation.
"""

from __future__ import annotations

import re

from officepilot.contracts.mapping import (
    ChartSeriesSpec,
    KpiMappingManifest,
    KpiSpec,
    UnitScale,
)
from officepilot.contracts.provenance import Currency, Scale
from officepilot.exceptions import MappingError
from officepilot.ingest.cell_ref import col_index_to_letter, normalize_cell_ref, split_sheet_and_ref
from officepilot.ingest.periods import find_sheet_periods
from officepilot.ingest.sheet_roles import find_row_by_role, resolve_statement_sheets
from officepilot.ingest.units import (
    detect_sheet_unit,
    detect_workbook_unit,
    format_unit_label,
    unit_scale_from_currency_scale,
)
from officepilot.ingest.workbook import IngestedWorkbook

_SIMPLE_CELL_LINK_RE = re.compile(
    r"^\s*=\s*(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Za-z]+)\$?(\d+)\s*$"
)
_PERIOD_SUFFIX_RE = re.compile(r"(?:_Q[1-4](?:_\d{2,4})?|_FY\d{2,4}[AEBF]?|_20\d{2})$", re.I)

_CANONICAL_LABEL_SPECS: tuple[tuple[str, str, str, str, bool], ...] = (
    ("revenue", "Revenue", "income_statement", "revenue", False),
    ("gross_margin", "Gross Margin %", "income_statement", "gross_margin", True),
    ("ebitda", "EBITDA", "income_statement", "ebitda", False),
    ("ebitda_margin", "EBITDA Margin %", "income_statement", "ebitda_margin", True),
    ("net_income", "Net Income", "income_statement", "net_income", False),
    ("free_cash_flow", "Free Cash Flow", "cash_flow", "fcf", False),
    ("cash", "Cash & Equivalents", "balance_sheet", "cash", False),
)


def _slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", name.strip().lower()).strip("_")


def _humanize_named_range(name: str) -> str:
    stripped = re.sub(r"^KPI_", "", name, flags=re.IGNORECASE)
    stripped = _PERIOD_SUFFIX_RE.sub("", stripped)
    tokens = [t for t in stripped.split("_") if t]
    abbrevs = {
        "REV": "Revenue",
        "YOY": "YoY",
        "GM": "Gross Margin %",
        "EBITDA": "EBITDA",
        "NI": "Net Income",
        "FCF": "Free Cash Flow",
        "CFO": "Operating Cash Flow",
        "CASH": "Cash & Equivalents",
        "NET": "Net",
        "DEBT": "Debt",
        "MARGIN": "Margin %",
    }
    if tokens == ["REV", "YOY"]:
        return "YoY Revenue Growth %"
    if tokens == ["EBITDA", "MARGIN"]:
        return "EBITDA Margin %"
    return " ".join(abbrevs.get(t.upper(), t.title()) for t in tokens)


def _infer_unit(
    label: str,
    number_format: str | None,
    unit_hint_text: str | None,
    workbook_unit: UnitScale,
) -> UnitScale:
    lower = label.lower()
    if (
        "%" in lower
        or "margin" in lower
        or "growth" in lower
        or (unit_hint_text and "%" in unit_hint_text)
        or (number_format and "%" in number_format)
    ):
        return UnitScale.PERCENT
    if unit_hint_text:
        hint_low = unit_hint_text.strip().lower()
        if hint_low in ("x", "ratio", "multiple"):
            return UnitScale.RATIO
        if hint_low in ("count", "#", "units"):
            return UnitScale.COUNT
        if "₹" in unit_hint_text or "inr" in hint_low or "rs" in hint_low:
            if "cr" in hint_low:
                return UnitScale.INR_CRORES
            if "l" in hint_low:
                return UnitScale.INR_LAKHS
            if "k" in hint_low or "thousand" in hint_low:
                return UnitScale.INR_THOUSANDS
            if "m" in hint_low or "million" in hint_low:
                return UnitScale.INR_MILLIONS
        if "€" in unit_hint_text or "eur" in hint_low:
            if "k" in hint_low or "thousand" in hint_low:
                return UnitScale.EUR_THOUSANDS
            if "m" in hint_low or "million" in hint_low:
                return UnitScale.EUR_MILLIONS
        if "$" in unit_hint_text or "usd" in hint_low:
            if "k" in hint_low or "thousand" in hint_low:
                return UnitScale.USD_THOUSANDS
            if "m" in hint_low or "million" in hint_low:
                return UnitScale.USD_MILLIONS
    if number_format and "$" in number_format and workbook_unit == UnitScale.UNKNOWN:
        return UnitScale.UNKNOWN
    return workbook_unit


def _extract_direct_source(raw_formula: object) -> tuple[str | None, str | None]:
    if not isinstance(raw_formula, str):
        return None, None
    match = _SIMPLE_CELL_LINK_RE.match(raw_formula)
    if not match:
        return None, None
    sheet = match.group(1) or match.group(2)
    cell = f"{match.group(3).upper()}{match.group(4)}"
    return sheet, cell


def _infer_latest_period(
    ingested: IngestedWorkbook,
    sheet_roles: dict[str, str],
    period_header_rows: dict[str, int],
) -> str:
    for role in ("kpi_summary", "income_statement", "balance_sheet", "cash_flow"):
        sheet = sheet_roles.get(role)
        if not sheet or sheet not in ingested.formula_wb.sheetnames:
            continue
        hdr = find_sheet_periods(
            ingested.formula_wb[sheet],
            explicit_header_row=period_header_rows.get(sheet),
        )
        if hdr is not None and hdr.latest is not None:
            return hdr.latest[1].display_label
    return "Unspecified"


def _propose_kpis(
    ingested: IngestedWorkbook,
    sheet_roles: dict[str, str],
    period_header_rows: dict[str, int],
    workbook_unit: UnitScale,
    guessed_fields: list[str],
) -> list[KpiSpec]:
    kpis: list[KpiSpec] = []
    seen_ids: set[str] = set()
    seen_names: set[str] = set()
    default_period = _infer_latest_period(ingested, sheet_roles, period_header_rows)

    # Priority 1: Workbook-scoped Named Ranges prefixed with KPI_
    for name, ref_text in ingested.metadata.named_ranges.items():
        if not name.upper().startswith("KPI_"):
            continue
        target = ref_text.split(",", 1)[0].strip()
        sheet_opt, cell_part = split_sheet_and_ref(target)
        if sheet_opt is None or sheet_opt not in ingested.formula_wb.sheetnames:
            continue
        norm_cell = normalize_cell_ref(cell_part)
        ws = ingested.formula_wb[sheet_opt]
        cell_obj = ws[norm_cell]
        # Prefer the adjacent row label on the worksheet when available.
        row_lbl_val = ws.cell(row=cell_obj.row, column=1).value
        if isinstance(row_lbl_val, str) and row_lbl_val.strip():
            display_name = row_lbl_val.strip()
        else:
            display_name = _humanize_named_range(name)
            guessed_fields.append(f"kpi_label:{name}")
        unit_hint = ws.cell(row=cell_obj.row, column=3).value
        unit_hint_str = unit_hint if isinstance(unit_hint, str) else None
        sheet_det = detect_sheet_unit(ws)
        fallback_unit = sheet_det.unit_scale if sheet_det.is_explicit else workbook_unit
        unit = _infer_unit(display_name, cell_obj.number_format, unit_hint_str, fallback_unit)
        if unit == UnitScale.UNKNOWN:
            guessed_fields.append(f"kpi_unit:{name}")
        src_sheet, src_cell = _extract_direct_source(cell_obj.value)
        kpi_id = _slugify(name)
        kpis.append(
            KpiSpec(
                kpi_id=kpi_id,
                display_name=display_name,
                sheet=sheet_opt,
                cell=norm_cell,
                expected_unit=unit,
                period_label=default_period,
                required=True,
                confidence=1.0 if unit != UnitScale.UNKNOWN else 0.6,
                source_sheet=src_sheet,
                source_cell=src_cell,
            )
        )
        seen_ids.add(kpi_id)
        seen_names.add(display_name.lower())

    # Priority 2: Summary sheet label matches
    summary_sheet = sheet_roles.get("kpi_summary")
    if summary_sheet and summary_sheet in ingested.formula_wb.sheetnames:
        ws = ingested.formula_wb[summary_sheet]
        hdr = find_sheet_periods(
            ws, explicit_header_row=period_header_rows.get(summary_sheet)
        )
        val_col = hdr.latest[0] if (hdr and hdr.latest) else 2
        summary_period = hdr.latest[1].display_label if (hdr and hdr.latest) else default_period
        start_row = (hdr.header_row + 1) if hdr else 5
        sheet_det = detect_sheet_unit(ws)
        fallback_unit = sheet_det.unit_scale if sheet_det.is_explicit else workbook_unit
        for row_idx in range(start_row, ws.max_row + 1):
            label_val = ws.cell(row=row_idx, column=1).value
            if not isinstance(label_val, str) or not label_val.strip():
                continue
            label = label_val.strip()
            if label.lower() in seen_names or "external" in label.lower():
                continue
            coord = f"{col_index_to_letter(val_col)}{row_idx}"
            kpi_id = _slugify(label)
            if not kpi_id or kpi_id in seen_ids:
                continue
            unit_cell = ws.cell(row=row_idx, column=3).value
            unit_hint_str = unit_cell if isinstance(unit_cell, str) else None
            cell_obj = ws[coord]
            unit = _infer_unit(label, cell_obj.number_format, unit_hint_str, fallback_unit)
            if unit == UnitScale.UNKNOWN:
                guessed_fields.append(f"kpi_unit:{kpi_id}")
            src_sheet, src_cell = _extract_direct_source(cell_obj.value)
            kpis.append(
                KpiSpec(
                    kpi_id=kpi_id,
                    display_name=label,
                    sheet=summary_sheet,
                    cell=coord,
                    expected_unit=unit,
                    period_label=summary_period,
                    required=True,
                    confidence=0.9 if unit != UnitScale.UNKNOWN else 0.5,
                    source_sheet=src_sheet,
                    source_cell=src_cell,
                )
            )
            seen_ids.add(kpi_id)
            seen_names.add(label.lower())

    # Priority 3: Standard line-item labels on resolved statement sheets
    for kpi_key, display_name, role, row_key, is_pct in _CANONICAL_LABEL_SPECS:
        if display_name.lower() in seen_names:
            continue
        sheet = sheet_roles.get(role)
        if not sheet or sheet not in ingested.formula_wb.sheetnames:
            continue
        ws = ingested.formula_wb[sheet]
        matched_row = find_row_by_role(ws, row_key)
        if matched_row is None:
            continue
        hdr = find_sheet_periods(ws, explicit_header_row=period_header_rows.get(sheet))
        if hdr is None or hdr.latest is None:
            continue
        latest_col, latest_period = hdr.latest
        coord = f"{col_index_to_letter(latest_col)}{matched_row}"
        kpi_id = f"{kpi_key}_latest"
        if kpi_id in seen_ids:
            continue
        if is_pct:
            unit = UnitScale.PERCENT
        else:
            sheet_det = detect_sheet_unit(ws)
            unit = sheet_det.unit_scale if sheet_det.is_explicit else workbook_unit
            if unit == UnitScale.UNKNOWN:
                guessed_fields.append(f"kpi_unit:{kpi_id}")
        kpis.append(
            KpiSpec(
                kpi_id=kpi_id,
                display_name=display_name,
                sheet=sheet,
                cell=coord,
                expected_unit=unit,
                period_label=latest_period.display_label,
                required=True,
                confidence=0.85 if unit != UnitScale.UNKNOWN else 0.5,
            )
        )
        seen_ids.add(kpi_id)
        seen_names.add(display_name.lower())

    return kpis


def _propose_charts(
    ingested: IngestedWorkbook,
    sheet_roles: dict[str, str],
    period_header_rows: dict[str, int],
    unit_label: str,
) -> list[ChartSeriesSpec]:
    charts: list[ChartSeriesSpec] = []
    is_sheet = sheet_roles.get("income_statement")
    if is_sheet and is_sheet in ingested.formula_wb.sheetnames:
        ws_is = ingested.formula_wb[is_sheet]
        hdr = find_sheet_periods(ws_is, explicit_header_row=period_header_rows.get(is_sheet))
        if hdr is not None and len(hdr.columns) >= 2:
            c_start = col_index_to_letter(hdr.columns[0][0])
            c_end = col_index_to_letter(hdr.columns[-1][0])
            cat_range = f"{c_start}{hdr.header_row}:{c_end}{hdr.header_row}"
            for chart_id, title, row_key, chart_type, c_unit in (
                ("revenue_trend", f"Revenue ({unit_label})", "revenue", "column", unit_label),
                ("ebitda_trend", f"EBITDA ({unit_label})", "ebitda", "column", unit_label),
                ("gross_margin_trend", "Gross Margin %", "gross_margin", "line", "%"),
            ):
                row_idx = find_row_by_role(ws_is, row_key)
                if row_idx is not None:
                    charts.append(
                        ChartSeriesSpec(
                            chart_id=chart_id,
                            title=title,
                            chart_type=chart_type,  # type: ignore[arg-type]
                            category_sheet=is_sheet,
                            category_range=cat_range,
                            value_sheet=is_sheet,
                            value_range=f"{c_start}{row_idx}:{c_end}{row_idx}",
                            unit_label=c_unit,
                        )
                    )

    cf_sheet = sheet_roles.get("cash_flow")
    if cf_sheet and cf_sheet in ingested.formula_wb.sheetnames:
        ws_cf = ingested.formula_wb[cf_sheet]
        hdr = find_sheet_periods(ws_cf, explicit_header_row=period_header_rows.get(cf_sheet))
        row_idx = find_row_by_role(ws_cf, "fcf")
        if hdr is not None and len(hdr.columns) >= 2 and row_idx is not None:
            c_start = col_index_to_letter(hdr.columns[0][0])
            c_end = col_index_to_letter(hdr.columns[-1][0])
            charts.append(
                ChartSeriesSpec(
                    chart_id="fcf_trend",
                    title=f"Free Cash Flow ({unit_label})",
                    chart_type="bar",
                    category_sheet=cf_sheet,
                    category_range=f"{c_start}{hdr.header_row}:{c_end}{hdr.header_row}",
                    value_sheet=cf_sheet,
                    value_range=f"{c_start}{row_idx}:{c_end}{row_idx}",
                    unit_label=unit_label,
                )
            )
    return charts


def propose_kpi_mapping(
    ingested: IngestedWorkbook,
    *,
    explicit_sheet_roles: dict[str, str] | None = None,
    explicit_currency: Currency | None = None,
    explicit_scale: Scale | None = None,
) -> KpiMappingManifest:
    """Auto-discover draft KPI/chart mappings with explicit currency/scale and guess tracking."""
    resolution = resolve_statement_sheets(
        ingested.formula_wb.sheetnames,
        explicit_roles=explicit_sheet_roles,
    )
    guessed_fields: list[str] = [f"sheet_role:{role}" for role in resolution.guessed_roles]

    period_header_rows: dict[str, int] = {}
    for sheet in resolution.sheets.values():
        hdr = find_sheet_periods(ingested.formula_wb[sheet])
        if hdr is not None:
            period_header_rows[sheet] = hdr.header_row

    stmt_worksheets = [
        ingested.formula_wb[s]
        for role, s in resolution.sheets.items()
        if role in ("income_statement", "balance_sheet", "cash_flow", "kpi_summary")
        and s in ingested.formula_wb.sheetnames
    ]
    det_unit = detect_workbook_unit(
        stmt_worksheets,
        explicit_currency=explicit_currency,
        explicit_scale=explicit_scale,
    )
    workbook_unit = det_unit.unit_scale if det_unit.is_explicit else UnitScale.UNKNOWN
    if not det_unit.is_explicit:
        guessed_fields.append("currency_scale")

    unit_label = (
        format_unit_label(det_unit.currency, det_unit.scale)
        if det_unit.is_explicit
        else "Units"
    )
    kpis = _propose_kpis(
        ingested,
        resolution.sheets,
        period_header_rows,
        workbook_unit,
        guessed_fields,
    )
    charts = _propose_charts(ingested, resolution.sheets, period_header_rows, unit_label)

    # Deduplicate guessed_fields preserving order.
    dedup_guessed = list(dict.fromkeys(guessed_fields))
    latest_period = _infer_latest_period(ingested, resolution.sheets, period_header_rows)
    title = f"{latest_period} Financial Review" if latest_period != "Unspecified" else (
        "Financial Review"
    )
    return KpiMappingManifest(
        workbook_name=ingested.metadata.file_name,
        workbook_sha256=ingested.metadata.sha256,
        locked=False,
        confirmed=(len(dedup_guessed) == 0),
        guessed_fields=dedup_guessed,
        sheet_roles=dict(resolution.sheets),
        period_header_rows=period_header_rows,
        currency=det_unit.currency if det_unit.currency != Currency.UNKNOWN else None,
        scale=det_unit.scale if det_unit.scale != Scale.UNKNOWN else None,
        report_title=title,
        kpis=kpis,
        charts=charts,
    )


def lock_manifest(
    manifest: KpiMappingManifest,
    workbook_sha256: str,
    *,
    confirm_guesses: bool = False,
) -> KpiMappingManifest:
    """Lock a verified KPI mapping manifest against a specific workbook SHA-256."""
    if manifest.workbook_sha256 != workbook_sha256:
        raise MappingError(
            f"Workbook SHA-256 mismatch: manifest expects {manifest.workbook_sha256}, "
            f"got {workbook_sha256}.",
            workbook=manifest.workbook_name,
        )
    if manifest.guessed_fields and not manifest.confirmed and not confirm_guesses:
        raise MappingError(
            f"Mapping contains unconfirmed guessed field(s): "
            f"{', '.join(manifest.guessed_fields)}. Review and set confirmed=true or pass "
            "confirm_guesses=True.",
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

    updates: dict[str, object] = {"locked": True}
    if confirm_guesses:
        updates["confirmed"] = True
    # Preserve explicit currency/scale consistency if caller edited currency/scale directly.
    if (
        manifest.currency is not None
        and manifest.scale is not None
        and manifest.currency != Currency.UNKNOWN
        and manifest.scale != Scale.UNKNOWN
    ):
        unit_scale_from_currency_scale(manifest.currency, manifest.scale)
    return manifest.model_copy(update=updates)
