"""Hardened Excel workbook ingestion, cell parsing, recalculation, and KPI mapping."""

from officepilot.ingest.cell_ref import (
    CellCoord,
    CellRangeRef,
    col_index_to_letter,
    col_letter_to_index,
    format_qualified_ref,
    is_valid_cell_ref,
    normalize_cell_ref,
    parse_cell_ref,
    parse_range_ref,
    split_sheet_and_ref,
)
from officepilot.ingest.mapper import lock_manifest, propose_kpi_mapping
from officepilot.ingest.periods import (
    ParsedPeriod,
    SheetPeriodHeader,
    find_sheet_periods,
    parse_period_header,
    sort_periods_chronologically,
)
from officepilot.ingest.recalc import RecalcEngine, RecalcResult, recalculate_workbook
from officepilot.ingest.security import (
    has_external_workbook_ref,
    sanitize_spreadsheet_text,
    scan_external_links_xml,
    validate_workbook_path,
    validate_xlsx_zip_safety,
)
from officepilot.ingest.sheet_roles import (
    StatementSheetResolution,
    find_row_by_role,
    resolve_statement_sheets,
)
from officepilot.ingest.units import (
    DetectedUnit,
    chart_number_format,
    currency_and_scale_of,
    detect_sheet_unit,
    detect_workbook_unit,
    format_unit_label,
    unit_scale_from_currency_scale,
)
from officepilot.ingest.workbook import IngestedWorkbook, load_workbook_ingested

__all__ = [
    "CellCoord",
    "CellRangeRef",
    "DetectedUnit",
    "IngestedWorkbook",
    "ParsedPeriod",
    "RecalcEngine",
    "RecalcResult",
    "SheetPeriodHeader",
    "StatementSheetResolution",
    "chart_number_format",
    "col_index_to_letter",
    "col_letter_to_index",
    "currency_and_scale_of",
    "detect_sheet_unit",
    "detect_workbook_unit",
    "find_row_by_role",
    "find_sheet_periods",
    "format_qualified_ref",
    "format_unit_label",
    "has_external_workbook_ref",
    "is_valid_cell_ref",
    "load_workbook_ingested",
    "lock_manifest",
    "normalize_cell_ref",
    "parse_cell_ref",
    "parse_period_header",
    "parse_range_ref",
    "propose_kpi_mapping",
    "recalculate_workbook",
    "resolve_statement_sheets",
    "sanitize_spreadsheet_text",
    "scan_external_links_xml",
    "sort_periods_chronologically",
    "split_sheet_and_ref",
    "unit_scale_from_currency_scale",
    "validate_workbook_path",
    "validate_xlsx_zip_safety",
]
