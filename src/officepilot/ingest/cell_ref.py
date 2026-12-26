"""Strict A1 cell reference and range parsing/formatting utilities (re-exported)."""

from officepilot.contracts._a1 import (
    MAX_COLUMN,
    MAX_ROW,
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

__all__ = [
    "MAX_COLUMN",
    "MAX_ROW",
    "CellCoord",
    "CellRangeRef",
    "col_index_to_letter",
    "col_letter_to_index",
    "format_qualified_ref",
    "is_valid_cell_ref",
    "normalize_cell_ref",
    "parse_cell_ref",
    "parse_range_ref",
    "split_sheet_and_ref",
]
