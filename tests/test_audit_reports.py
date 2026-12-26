"""Tests for atomic JSON/HTML audit reports, zero-CDN isolation, and XSS defense."""

from __future__ import annotations

import re
from pathlib import Path

import pytest

from officepilot.audit import render_audit_html, write_audit_html, write_audit_json
from officepilot.compiler import compile_deck
from officepilot.contracts import AuditManifest, CellProvenance, SlideLineageEntry, ValueOrigin
from officepilot.exceptions import SecurityError
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.validate import validate_workbook

CLEAN_PATH = Path(__file__).resolve().parent.parent / "samples" / "acme_q3_2026_clean.xlsx"


def _build_clean_manifest(tmp_path: Path) -> AuditManifest:
    with load_workbook_ingested(CLEAN_PATH, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        result = compile_deck(wb, locked, report, tmp_path / "clean.pptx")
    return result.audit_manifest


def test_json_and_html_audit_reports_round_trip_and_zero_cdn(tmp_path: Path) -> None:
    manifest = _build_clean_manifest(tmp_path)

    json_path = write_audit_json(
        manifest, tmp_path / "clean_audit.json", allowed_output_root=tmp_path
    )
    reloaded = AuditManifest.model_validate_json(json_path.read_text(encoding="utf-8"))
    assert reloaded.workbook_sha256 == manifest.workbook_sha256
    assert len(reloaded.entries) == len(manifest.entries)

    html_path = write_audit_html(
        manifest, tmp_path / "clean_audit.html", layout_issues=[], allowed_output_root=tmp_path
    )
    html = html_path.read_text(encoding="utf-8")

    # CSP locked offline + zero external URLs
    assert 'http-equiv="Content-Security-Policy"' in html
    assert "default-src 'none'" in html
    assert not re.search(r"https?://", html), "HTML audit report must not reference external URLs"
    assert "tabular-nums" in html

    # Expected metadata, KPIs, and cell lineage citations
    assert "acme_q3_2026_clean.xlsx" in html
    assert manifest.workbook_sha256 in html
    assert "IS!" in html
    assert "KPI_Summary!" in html
    assert "PASSED" in html
    assert "0 layout blockers and 0 overflow warnings" in html


def test_html_report_escapes_malicious_script_payloads(tmp_path: Path) -> None:
    manifest = _build_clean_manifest(tmp_path)
    xss_payload = '<script>alert("xss")</script>'
    evil_entry = SlideLineageEntry(
        slide_number=2,
        slide_title="XSS Probe",
        element_name=f"kpi_{xss_payload}",
        rendered_text=xss_payload,
        provenance=CellProvenance(
            workbook_name=f"evil_{xss_payload}.xlsx",
            sheet="IS",
            cell="E5",
            raw_formula=f'="{xss_payload}"',
            cached_value=xss_payload,
            origin=ValueOrigin.CONSTANT_HARDCODED,
        ),
    )
    tampered = manifest.model_copy(
        update={
            "workbook_name": f"evil_{xss_payload}.xlsx",
            "entries": [evil_entry],
        }
    )
    rendered = render_audit_html(tampered)
    assert xss_payload not in rendered
    assert "&lt;script&gt;alert(&#34;xss&#34;)&lt;/script&gt;" in rendered


def test_audit_writers_reject_traversal_and_wrong_extension(tmp_path: Path) -> None:
    manifest = _build_clean_manifest(tmp_path)
    sandbox = tmp_path / "sandbox"
    sandbox.mkdir()

    with pytest.raises(SecurityError, match="escapes allowed directory"):
        write_audit_json(manifest, sandbox / ".." / "escape.json", allowed_output_root=sandbox)

    with pytest.raises(SecurityError, match=r"\.json"):
        write_audit_json(manifest, sandbox / "report.txt", allowed_output_root=sandbox)

    with pytest.raises(SecurityError, match="escapes allowed directory"):
        write_audit_html(manifest, sandbox / ".." / "escape.html", allowed_output_root=sandbox)

    with pytest.raises(SecurityError, match=r"\.html"):
        write_audit_html(manifest, sandbox / "report.htm", allowed_output_root=sandbox)
