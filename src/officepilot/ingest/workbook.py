"""Hardened dual-pass openpyxl workbook loader with cell-level provenance."""

from __future__ import annotations

import hashlib
import math
from dataclasses import dataclass
from pathlib import Path
from types import TracebackType

import openpyxl
from openpyxl.workbook.workbook import Workbook

from officepilot.contracts.provenance import (
    CellProvenance,
    ScalarValue,
    UnitScale,
    ValueOrigin,
    WorkbookMetadata,
)
from officepilot.exceptions import IngestionError
from officepilot.ingest.cell_ref import (
    col_index_to_letter,
    normalize_cell_ref,
    parse_cell_ref,
)
from officepilot.ingest.recalc import (
    EXCEL_ERROR_TOKENS,
    RecalcEngine,
    RecalcResult,
    recalculate_workbook,
)
from officepilot.ingest.security import (
    DEFAULT_MAX_FILE_BYTES,
    has_external_workbook_ref,
    scan_external_links_xml,
    validate_workbook_path,
    validate_xlsx_zip_safety,
)

CURRENCY_TOLERANCE = 1e-2
PERCENT_RATIO_TOLERANCE = 1e-4


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65_536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _coerce_openpyxl_value(raw: object) -> ScalarValue:
    """Preserve exact typed scalar values without coercing None or text to 0.0."""
    if raw is None or isinstance(raw, (bool, int, float, str)):
        return raw
    return str(raw)


def _is_percent_format(number_format: str | None) -> bool:
    return bool(number_format and "%" in number_format)


def _is_error_token(value: ScalarValue) -> bool:
    return isinstance(value, str) and value.strip() in EXCEL_ERROR_TOKENS


def _values_match(
    cached: ScalarValue,
    recalculated: ScalarValue,
    *,
    tolerance: float,
) -> bool:
    if isinstance(cached, bool) or isinstance(recalculated, bool):
        return cached is recalculated
    if isinstance(cached, (int, float)) and isinstance(recalculated, (int, float)):
        if math.isnan(cached) or math.isnan(recalculated):
            return False
        return abs(float(cached) - float(recalculated)) <= tolerance
    if isinstance(cached, str) and isinstance(recalculated, str):
        return cached.strip() == recalculated.strip()
    return False


@dataclass(slots=True)
class IngestedWorkbook:
    """Dual-pass loaded workbook paired with security metadata and recalculation results."""

    metadata: WorkbookMetadata
    formula_wb: Workbook
    value_wb: Workbook
    formula_cells: dict[str, dict[str, str]]
    recalc: RecalcResult

    def close(self) -> None:
        self.formula_wb.close()
        self.value_wb.close()

    def __enter__(self) -> IngestedWorkbook:
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc_val: BaseException | None,
        exc_tb: TracebackType | None,
    ) -> None:
        self.close()

    def is_cell_merged(self, sheet: str, row: int, col: int) -> bool:
        ws = self.formula_wb[sheet]
        return any(
            rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col
            for rng in ws.merged_cells.ranges
        )

    def resolve_merged_anchor(self, sheet: str, row: int, col: int) -> tuple[int, int]:
        ws = self.formula_wb[sheet]
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
                return int(rng.min_row), int(rng.min_col)
        return row, col

    def is_cell_hidden(self, sheet: str, row: int, col: int) -> bool:
        ws = self.formula_wb[sheet]
        if ws.sheet_state != "visible":
            return True
        row_dim = ws.row_dimensions.get(row)
        if row_dim is not None and bool(row_dim.hidden):
            return True
        col_letter = col_index_to_letter(col)
        col_dim = ws.column_dimensions.get(col_letter)
        return bool(col_dim is not None and col_dim.hidden)

    def get_cell_provenance(
        self,
        sheet: str,
        cell: str,
        *,
        unit_scale: UnitScale = UnitScale.UNKNOWN,
    ) -> CellProvenance:
        if sheet not in self.formula_wb.sheetnames:
            raise IngestionError(
                f"Sheet {sheet!r} not found in workbook.",
                workbook=self.metadata.file_name,
                sheet=sheet,
                cell=cell,
            )
        norm_cell = normalize_cell_ref(cell)
        coord = parse_cell_ref(norm_cell)
        is_merged = self.is_cell_merged(sheet, coord.row, coord.col)
        anchor_row, anchor_col = (
            self.resolve_merged_anchor(sheet, coord.row, coord.col)
            if is_merged
            else (coord.row, coord.col)
        )
        anchor_ref = f"{col_index_to_letter(anchor_col)}{anchor_row}"

        ws_f = self.formula_wb[sheet]
        ws_v = self.value_wb[sheet]
        cell_f = ws_f[anchor_ref]
        cell_v = ws_v[anchor_ref]

        raw_f = _coerce_openpyxl_value(cell_f.value)
        cached_val = _coerce_openpyxl_value(cell_v.value)
        num_fmt = cell_f.number_format or None
        is_hidden = self.is_cell_hidden(sheet, coord.row, coord.col)

        raw_formula: str | None = None
        recalc_val: ScalarValue = None

        if isinstance(raw_f, str) and raw_f.startswith("="):
            raw_formula = raw_f
            recalc_val = self.recalc.values.get(sheet, {}).get(anchor_ref)
            if has_external_workbook_ref(raw_f):
                origin = ValueOrigin.EXTERNAL_LINK
            elif _is_error_token(cached_val) or _is_error_token(recalc_val):
                origin = ValueOrigin.ERROR_CELL
            elif recalc_val is not None:
                tol = (
                    PERCENT_RATIO_TOLERANCE
                    if (
                        unit_scale in (UnitScale.PERCENT, UnitScale.RATIO)
                        or _is_percent_format(num_fmt)
                    )
                    else CURRENCY_TOLERANCE
                )
                origin = (
                    ValueOrigin.FORMULA_VERIFIED
                    if _values_match(cached_val, recalc_val, tolerance=tol)
                    else ValueOrigin.FORMULA_CACHE_MISMATCH
                )
            else:
                origin = ValueOrigin.FORMULA_CACHED_UNVERIFIED
        elif isinstance(raw_f, str) and raw_f.strip() in EXCEL_ERROR_TOKENS:
            origin = ValueOrigin.ERROR_CELL
        elif raw_f is None or (isinstance(raw_f, str) and raw_f == ""):
            origin = ValueOrigin.EMPTY
        else:
            origin = ValueOrigin.CONSTANT_HARDCODED

        return CellProvenance(
            workbook_name=self.metadata.file_name,
            sheet=sheet,
            cell=norm_cell,
            raw_formula=raw_formula,
            cached_value=cached_val,
            recalculated_value=recalc_val,
            origin=origin,
            number_format=num_fmt,
            unit_scale=unit_scale,
            is_hidden=is_hidden,
            is_merged=is_merged,
        )

    def iter_external_link_cells(self) -> list[tuple[str, str, str]]:
        """Return (sheet, cell, formula) for all formulas referencing external workbooks."""
        hits: list[tuple[str, str, str]] = []
        for sheet, cells in self.formula_cells.items():
            for coord, formula in cells.items():
                if has_external_workbook_ref(formula):
                    hits.append((sheet, coord, formula))
        return hits


def _extract_formula_cells(formula_wb: Workbook) -> dict[str, dict[str, str]]:
    formula_cells: dict[str, dict[str, str]] = {}
    for sheet_name in formula_wb.sheetnames:
        ws = formula_wb[sheet_name]
        sheet_formulas: dict[str, str] = {}
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    sheet_formulas[cell.coordinate] = cell.value
        if sheet_formulas:
            formula_cells[sheet_name] = sheet_formulas
    return formula_cells


def _extract_named_ranges(formula_wb: Workbook) -> dict[str, str]:
    named: dict[str, str] = {}
    for name, defn in formula_wb.defined_names.items():
        if defn.attr_text:
            named[name] = defn.attr_text
    return named


def load_workbook_ingested(
    path: str | Path,
    *,
    allowed_root: Path | None = None,
    recalc_engine: RecalcEngine = "xlcalculator",
    max_file_bytes: int = DEFAULT_MAX_FILE_BYTES,
) -> IngestedWorkbook:
    """Validate, hash, dual-pass load, and optionally recalculate an .xlsx workbook."""
    resolved = validate_workbook_path(
        path, allowed_root=allowed_root, max_file_bytes=max_file_bytes
    )
    validate_xlsx_zip_safety(resolved)
    external_links = scan_external_links_xml(resolved)
    sha256 = _sha256_file(resolved)

    try:
        formula_wb = openpyxl.load_workbook(resolved, data_only=False)
        value_wb = openpyxl.load_workbook(resolved, data_only=True)
    except Exception as exc:
        raise IngestionError(
            f"Failed to load workbook via openpyxl: {exc}",
            workbook=resolved.name,
        ) from exc

    hidden_sheets = [
        name for name in formula_wb.sheetnames if formula_wb[name].sheet_state != "visible"
    ]
    formula_cells = _extract_formula_cells(formula_wb)
    named_ranges = _extract_named_ranges(formula_wb)

    metadata = WorkbookMetadata(
        file_name=resolved.name,
        resolved_path=str(resolved),
        sha256=sha256,
        sheet_names=list(formula_wb.sheetnames),
        hidden_sheets=hidden_sheets,
        named_ranges=named_ranges,
        external_links=external_links,
    )
    recalc = recalculate_workbook(resolved, formula_cells, engine=recalc_engine)
    return IngestedWorkbook(
        metadata=metadata,
        formula_wb=formula_wb,
        value_wb=value_wb,
        formula_cells=formula_cells,
        recalc=recalc,
    )
