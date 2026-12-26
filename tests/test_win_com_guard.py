"""Tests for optional lazy-imported Windows COM Excel recalculation adapter."""

from __future__ import annotations

import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

from officepilot.exceptions import IngestionError
from officepilot.ingest.recalc import recalculate_workbook
from officepilot.ingest.win_com import (
    EXCEL_READ_ONLY,
    EXCEL_UPDATE_LINKS_NEVER,
    MSO_AUTOMATION_SECURITY_FORCE_DISABLE,
    _apply_safe_app_settings,
    _com_open_kwargs,
)


def test_excel_com_fails_gracefully_off_windows(tmp_path: Path) -> None:
    if sys.platform == "win32":
        pytest.skip("Non-Windows guard check")
    dummy = tmp_path / "model.xlsx"
    dummy.write_bytes(b"placeholder")
    with pytest.raises(IngestionError, match=r"windows-com"):
        recalculate_workbook(dummy, {"IS": {"E7": "=E5-E6"}}, engine="excel_com")


def test_excel_com_enforces_hardened_security_flags(tmp_path: Path) -> None:
    model = tmp_path / "model.xlsx"
    model.write_bytes(b"placeholder")

    open_kwargs = _com_open_kwargs(model)
    assert open_kwargs["UpdateLinks"] == EXCEL_UPDATE_LINKS_NEVER == 0
    assert open_kwargs["ReadOnly"] is EXCEL_READ_ONLY is True
    assert open_kwargs["Filename"] == str(model.resolve())

    fake_app = SimpleNamespace(
        Visible=True,
        DisplayAlerts=True,
        AskToUpdateLinks=True,
        AutomationSecurity=1,
    )
    _apply_safe_app_settings(fake_app)
    assert fake_app.Visible is False
    assert fake_app.DisplayAlerts is False
    assert fake_app.AskToUpdateLinks is False
    assert fake_app.AutomationSecurity == MSO_AUTOMATION_SECURITY_FORCE_DISABLE == 3
