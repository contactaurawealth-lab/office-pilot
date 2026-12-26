"""Optional, lazy-imported Windows COM Excel recalculation adapter.

Requires Windows, Microsoft Excel desktop, and ``uv sync --extra windows-com``.
Never imports ``win32com`` or ``pythoncom`` at module import time so macOS/Linux
stay completely unaffected.
"""

from __future__ import annotations

import contextlib
import importlib
import sys
from collections.abc import Callable
from pathlib import Path
from typing import Any

from officepilot.contracts.provenance import ScalarValue
from officepilot.exceptions import IngestionError

MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
EXCEL_UPDATE_LINKS_NEVER = 0
EXCEL_READ_ONLY = True


def _load_com_modules() -> tuple[Any, Any]:
    """Lazy-import pywin32 COM modules strictly on Windows."""
    if sys.platform != "win32":
        raise IngestionError(
            "recalc_engine='excel_com' requires Windows with Microsoft Excel installed "
            "and 'uv sync --extra windows-com'. Use 'xlcalculator' or 'libreoffice' instead."
        )
    try:
        pythoncom = importlib.import_module("pythoncom")
        win32_client = importlib.import_module("win32com.client")
    except ImportError as exc:
        raise IngestionError(
            "Optional dependency 'pywin32' is missing. Install it on Windows with "
            "'uv sync --extra windows-com' to use recalc_engine='excel_com'."
        ) from exc
    return pythoncom, win32_client


def _com_open_kwargs(path: Path) -> dict[str, object]:
    """Explicitly lock down Excel COM open flags (no links, read-only)."""
    return {
        "Filename": str(path.resolve()),
        "UpdateLinks": EXCEL_UPDATE_LINKS_NEVER,
        "ReadOnly": EXCEL_READ_ONLY,
    }


def _apply_safe_app_settings(excel_app: Any) -> None:
    """Disable alerts, link prompts, visibility, and macros before opening untrusted files."""
    excel_app.Visible = False
    excel_app.DisplayAlerts = False
    excel_app.AskToUpdateLinks = False
    excel_app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE


def recalculate_with_excel_com(
    path: Path,
    formula_cells: dict[str, dict[str, str]],
    *,
    normalize_scalar: Callable[[Any], ScalarValue],
) -> tuple[dict[str, dict[str, ScalarValue]], dict[str, dict[str, str]]]:
    """Open workbook read-only in Excel COM with macros/links disabled and read formulas."""
    pythoncom, win32_client = _load_com_modules()

    values: dict[str, dict[str, ScalarValue]] = {}
    errors: dict[str, dict[str, str]] = {}

    excel_app: Any = None
    workbook: Any = None
    co_initialized = False
    try:
        pythoncom.CoInitialize()
        co_initialized = True
        excel_app = win32_client.DispatchEx("Excel.Application")
        _apply_safe_app_settings(excel_app)

        workbook = excel_app.Workbooks.Open(**_com_open_kwargs(path))
        excel_app.CalculateFull()

        for sheet_name, cells in formula_cells.items():
            val_map = values.setdefault(sheet_name, {})
            err_map = errors.setdefault(sheet_name, {})
            try:
                worksheet = workbook.Worksheets(sheet_name)
            except Exception as exc:
                for coord in cells:
                    err_map[coord] = f"COM worksheet access failed: {exc}"
                continue
            for coord in cells:
                try:
                    raw = worksheet.Range(coord).Value
                except Exception as exc:
                    err_map[coord] = f"COM cell read failed: {exc}"
                    continue
                normalized = normalize_scalar(raw)
                if normalized is None:
                    err_map[coord] = "Excel COM returned empty value"
                else:
                    val_map[coord] = normalized
    except IngestionError:
        raise
    except Exception as exc:
        raise IngestionError(
            f"Excel COM recalculation failed: {type(exc).__name__}: {exc}",
            workbook=path.name,
        ) from exc
    finally:
        if workbook is not None:
            with contextlib.suppress(Exception):
                workbook.Close(SaveChanges=False)
        if excel_app is not None:
            with contextlib.suppress(Exception):
                excel_app.Quit()
        if co_initialized:
            with contextlib.suppress(Exception):
                pythoncom.CoUninitialize()

    return values, errors
