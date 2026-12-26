"""Security hardening tests for path sandboxing, macro rejection, ZIP bombs, and XML links."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from officepilot.exceptions import SecurityError
from officepilot.ingest.security import (
    sanitize_spreadsheet_text,
    scan_external_links_xml,
    validate_workbook_path,
    validate_xlsx_zip_safety,
)


def test_path_traversal_outside_allowed_root_blocked(tmp_path: Path) -> None:
    allowed = tmp_path / "allowed"
    allowed.mkdir()
    outside = tmp_path / "secret.xlsx"
    outside.write_bytes(b"placeholder")

    with pytest.raises(SecurityError, match="escapes allowed root"):
        validate_workbook_path(allowed / ".." / "secret.xlsx", allowed_root=allowed)


def test_macro_and_non_xlsx_extensions_rejected(tmp_path: Path) -> None:
    for name in ("model.xlsm", "model.xlsb", "model.xltm", "model.csv"):
        p = tmp_path / name
        p.write_bytes(b"dummy")
        with pytest.raises(SecurityError):
            validate_workbook_path(p)


def test_zip_bomb_ratio_rejected(tmp_path: Path) -> None:
    bomb = tmp_path / "bomb.xlsx"
    # 1.5 MB of zeros compresses > 500:1, tripping the default 100:1 ratio limit.
    with zipfile.ZipFile(bomb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/worksheets/sheet1.xml", b"0" * (1_500_000))

    with pytest.raises(SecurityError, match="compression ratio|ZIP bomb"):
        validate_xlsx_zip_safety(bomb)


def test_zip_traversal_and_embedded_vba_rejected(tmp_path: Path) -> None:
    trav = tmp_path / "trav.xlsx"
    with zipfile.ZipFile(trav, "w") as zf:
        zf.writestr("../evil.xml", b"<x/>")
    with pytest.raises(SecurityError, match="path traversal"):
        validate_xlsx_zip_safety(trav)

    vba = tmp_path / "macro_in_xlsx.xlsx"
    with zipfile.ZipFile(vba, "w") as zf:
        zf.writestr("xl/vbaProject.bin", b"VBA")
    with pytest.raises(SecurityError, match="VBA"):
        validate_xlsx_zip_safety(vba)


def test_external_links_xml_scan_detects_relationships(tmp_path: Path) -> None:
    pkg = tmp_path / "ext.xlsx"
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId9" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" '
        'Target="externalLinks/externalLink1.xml" TargetMode="External"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(pkg, "w") as zf:
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/externalLinks/externalLink1.xml", "<externalLink/>")

    links = scan_external_links_xml(pkg)
    assert any("externalLink1.xml" in item for item in links)


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("=SUM(A1:A2)", "'=SUM(A1:A2)"),
        ("+1+1", "'+1+1"),
        ("-cmd|'/c calc'!A0", "'-cmd|'/c calc'!A0"),
        ("@SUM(1)", "'@SUM(1)"),
        ("Normal Revenue Label", "Normal Revenue Label"),
        ("", ""),
    ],
)
def test_sanitize_spreadsheet_text(raw: str, expected: str) -> None:
    assert sanitize_spreadsheet_text(raw) == expected
