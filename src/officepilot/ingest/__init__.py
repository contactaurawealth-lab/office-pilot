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
from officepilot.ingest.recalc import RecalcEngine, RecalcResult, recalculate_workbook
from officepilot.ingest.security import (
    has_external_workbook_ref,
    sanitize_spreadsheet_text,
    scan_external_links_xml,
    validate_workbook_path,
    validate_xlsx_zip_safety,
)
from officepilot.ingest.workbook import IngestedWorkbook, load_workbook_ingested

__all__ = [
    "CellCoord",
    "CellRangeRef",
    "IngestedWorkbook",
    "RecalcEngine",
    "RecalcResult",
    "col_index_to_letter",
    "col_letter_to_index",
    "format_qualified_ref",
    "has_external_workbook_ref",
    "is_valid_cell_ref",
    "load_workbook_ingested",
    "lock_manifest",
    "normalize_cell_ref",
    "parse_cell_ref",
    "parse_range_ref",
    "propose_kpi_mapping",
    "recalculate_workbook",
    "sanitize_spreadsheet_text",
    "scan_external_links_xml",
    "split_sheet_and_ref",
    "validate_workbook_path",
    "validate_xlsx_zip_safety",
]
