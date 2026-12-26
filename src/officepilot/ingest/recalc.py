"""Independent formula recalculation via xlcalculator or optional LibreOffice."""

from __future__ import annotations

import math
import os
import re
import shutil
import subprocess  # noqa: S404  # nosec B404 - fixed argv list, shell=False
import tempfile
import xml.etree.ElementTree as ET  # nosec B405 - write/serialize only; parsing uses defusedxml
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

import openpyxl
from defusedxml import ElementTree as DefusedET

from officepilot.contracts.provenance import ScalarValue
from officepilot.exceptions import IngestionError
from officepilot.ingest.cell_ref import format_qualified_ref
from officepilot.ingest.security import has_external_workbook_ref

RecalcEngine = Literal["none", "xlcalculator", "libreoffice", "excel_com"]

EXCEL_ERROR_TOKENS = frozenset(
    {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}
)
_UNSUPPORTED_FN_RE = re.compile(
    r"(?:^|[^A-Za-z0-9_])"
    r"(?:_XLFN\.[A-Z0-9_]+|XLOOKUP|XMATCH|LET|LAMBDA|FILTER|UNIQUE|SORT|SEQUENCE)\s*\(",
    re.IGNORECASE,
)
_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ET.register_namespace("", _NS_MAIN)
ET.register_namespace("r", _NS_REL)


@dataclass(slots=True)
class RecalcResult:
    """Per-cell results produced by independent formula evaluation."""

    engine: RecalcEngine
    values: dict[str, dict[str, ScalarValue]] = field(default_factory=dict)
    errors: dict[str, dict[str, str]] = field(default_factory=dict)


def _normalize_scalar(value: Any) -> ScalarValue:
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        fval = float(value)
        if math.isnan(fval) or math.isinf(fval):
            return str(value)
        return value
    if isinstance(value, str):
        return value
    # Handle xlcalculator XLCell/ExcelError or numpy scalar objects cleanly.
    if hasattr(value, "item") and callable(value.item):
        return _normalize_scalar(value.item())
    if hasattr(value, "value"):
        return _normalize_scalar(value.value)
    text = str(value).strip()
    if text in EXCEL_ERROR_TOKENS:
        return text
    return text


def _build_sanitized_copy_for_xlcalc(
    source_path: Path,
    external_cells: set[tuple[str, str]],
    target_path: Path,
) -> None:
    """Copy .xlsx replacing external-link formulas so xlcalculator can still check peers."""
    if not external_cells:
        shutil.copy2(source_path, target_path)
        return

    with zipfile.ZipFile(source_path, "r") as zin:
        wb_xml = DefusedET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = DefusedET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

        rid_to_target: dict[str, str] = {}
        for rel in rels_xml:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rid and target:
                norm = target.lstrip("/")
                if not norm.startswith("xl/"):
                    norm = f"xl/{norm}"
                rid_to_target[rid] = norm

        target_to_sheet: dict[str, str] = {}
        for sheet_el in wb_xml.findall(f".//{{{_NS_MAIN}}}sheet"):
            name = sheet_el.attrib.get("name", "")
            rid = sheet_el.attrib.get(f"{{{_NS_REL}}}id", "")
            if name and rid in rid_to_target:
                target_to_sheet[rid_to_target[rid]] = name

        cells_by_sheet: dict[str, set[str]] = {}
        for sheet, cell in external_cells:
            cells_by_sheet.setdefault(sheet, set()).add(cell)

        with zipfile.ZipFile(target_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                sheet_name = target_to_sheet.get(item.filename)
                if sheet_name in cells_by_sheet:
                    root = DefusedET.fromstring(data)
                    cell_tag = f"{{{_NS_MAIN}}}c"
                    f_tag = f"{{{_NS_MAIN}}}f"
                    for cell_el in root.findall(f".//{cell_tag}"):
                        if cell_el.attrib.get("r") in cells_by_sheet[sheet_name]:
                            f_el = cell_el.find(f_tag)
                            if f_el is not None:
                                cell_el.remove(f_el)
                            cell_el.attrib["t"] = "str"
                            v_el = cell_el.find(f"{{{_NS_MAIN}}}v")
                            if v_el is None:
                                v_el = ET.SubElement(cell_el, f"{{{_NS_MAIN}}}v")
                            v_el.text = "__EXTERNAL_LINK__"
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)


def recalculate_with_xlcalculator(
    path: Path,
    formula_cells: dict[str, dict[str, str]],
) -> RecalcResult:
    """Evaluate formula cells independently using xlcalculator."""
    from xlcalculator import Evaluator, ModelCompiler

    external_cells: set[tuple[str, str]] = {
        (sheet, coord)
        for sheet, cells in formula_cells.items()
        for coord, formula in cells.items()
        if has_external_workbook_ref(formula)
    }

    result = RecalcResult(engine="xlcalculator")
    fd, tmp_name = tempfile.mkstemp(suffix=".xlsx", prefix="op_xlcalc_")
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        _build_sanitized_copy_for_xlcalc(path, external_cells, tmp_path)
        compiler = ModelCompiler()
        try:
            model = compiler.read_and_parse_archive(file_name=str(tmp_path))
        except Exception as exc:
            # If parsing fails globally (e.g., unsupported syntax), leave all cells unverified.
            for sheet, cells in formula_cells.items():
                err_map = result.errors.setdefault(sheet, {})
                for coord in cells:
                    err_map[coord] = f"xlcalculator parse failed: {type(exc).__name__}: {exc}"
            return result

        evaluator = Evaluator(model)
        for sheet, cells in formula_cells.items():
            val_map = result.values.setdefault(sheet, {})
            err_map = result.errors.setdefault(sheet, {})
            for coord, formula in cells.items():
                if (sheet, coord) in external_cells:
                    err_map[coord] = "External workbook link cannot be evaluated offline."
                    continue
                if _UNSUPPORTED_FN_RE.search(formula):
                    err_map[coord] = f"Unsupported Excel function in formula: {formula}"
                    continue
                addr = format_qualified_ref(sheet, coord)
                try:
                    raw_val = evaluator.evaluate(addr)
                except Exception as exc:
                    err_map[coord] = f"{type(exc).__name__}: {exc}"
                    continue
                normalized = _normalize_scalar(raw_val)
                if normalized is None:
                    err_map[coord] = "xlcalculator returned None"
                    continue
                if isinstance(normalized, str) and (
                    normalized in EXCEL_ERROR_TOKENS or normalized.startswith("#")
                ):
                    if normalized in EXCEL_ERROR_TOKENS:
                        val_map[coord] = normalized
                    else:
                        err_map[coord] = f"xlcalculator returned error token: {normalized}"
                    continue
                # xlcalculator sometimes emits error objects whose string matches function failure.
                val_map[coord] = normalized
    finally:
        tmp_path.unlink(missing_ok=True)

    return result


def recalculate_with_libreoffice(
    path: Path,
    formula_cells: dict[str, dict[str, str]],
    *,
    timeout_seconds: int = 30,
) -> RecalcResult:
    """Optionally recalculate formulas via headless LibreOffice (soffice) if installed."""
    soffice = shutil.which("soffice")
    if soffice is None:
        raise IngestionError(
            "LibreOffice ('soffice') is not installed on PATH; use xlcalculator or none.",
            workbook=path.name,
        )

    result = RecalcResult(engine="libreoffice")
    with tempfile.TemporaryDirectory(prefix="op_soffice_") as tmp_dir:
        proc = subprocess.run(  # noqa: S603  # nosec B603 - fixed argv list, shell=False
            [soffice, "--headless", "--convert-to", "xlsx", "--outdir", tmp_dir, str(path)],
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
            check=False,
        )
        converted = Path(tmp_dir) / path.name
        if proc.returncode != 0 or not converted.is_file():
            raise IngestionError(
                f"LibreOffice recalculation failed (exit {proc.returncode}): {proc.stderr.strip()}",
                workbook=path.name,
            )
        wb_val = openpyxl.load_workbook(converted, data_only=True, read_only=True)
        try:
            for sheet, cells in formula_cells.items():
                if sheet not in wb_val.sheetnames:
                    continue
                ws = wb_val[sheet]
                val_map = result.values.setdefault(sheet, {})
                err_map = result.errors.setdefault(sheet, {})
                for coord in cells:
                    val = _normalize_scalar(ws[coord].value)
                    if val is None:
                        err_map[coord] = "LibreOffice returned empty value"
                    else:
                        val_map[coord] = val
        finally:
            wb_val.close()
    return result


def recalculate_workbook(
    path: Path,
    formula_cells: dict[str, dict[str, str]],
    *,
    engine: RecalcEngine = "xlcalculator",
) -> RecalcResult:
    """Dispatch formula recalculation to the requested engine."""
    if engine == "none":
        return RecalcResult(engine="none")
    if engine == "xlcalculator":
        return recalculate_with_xlcalculator(path, formula_cells)
    if engine == "libreoffice":
        return recalculate_with_libreoffice(path, formula_cells)
    if engine == "excel_com":
        from officepilot.ingest.win_com import recalculate_with_excel_com

        values, errors = recalculate_with_excel_com(
            path,
            formula_cells,
            normalize_scalar=_normalize_scalar,
        )
        return RecalcResult(engine="excel_com", values=values, errors=errors)
    raise IngestionError(f"Unknown recalculation engine: {engine!r}", workbook=path.name)
