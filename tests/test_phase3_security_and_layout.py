"""Phase 3 tests: adversarial security, override audit trail, HTML XSS, and layout stress."""

from __future__ import annotations

import shutil
import zipfile
from pathlib import Path

import openpyxl
import pytest

from officepilot.audit import render_audit_html, write_audit_json
from officepilot.compiler import CompileOptions, compile_deck
from officepilot.contracts import (
    AuditManifest,
    CellProvenance,
    Currency,
    KpiMappingManifest,
    KpiSpec,
    Scale,
    SlideLineageEntry,
    UnitScale,
    ValueOrigin,
)
from officepilot.exceptions import SecurityError
from officepilot.ingest import load_workbook_ingested, lock_manifest, propose_kpi_mapping
from officepilot.ingest.security import (
    scan_external_links_xml,
    validate_workbook_path,
    validate_xlsx_zip_safety,
)
from officepilot.validate import validate_workbook

BROKEN_SRC = Path(__file__).resolve().parent.parent / "samples" / "acme_q3_2026_broken.xlsx"


def test_symlink_outside_allowed_root_is_blocked(tmp_path: Path) -> None:
    allowed = tmp_path / "sandbox"
    allowed.mkdir()
    outside = tmp_path / "outside.xlsx"
    outside.write_bytes(b"secret")
    link = allowed / "evil_link.xlsx"
    link.symlink_to(outside)

    with pytest.raises(SecurityError, match="escapes allowed root"):
        validate_workbook_path(link, allowed_root=allowed)


def test_file_size_limit_is_enforced(tmp_path: Path) -> None:
    big = tmp_path / "big.xlsx"
    big.write_bytes(b"0" * 4096)
    with pytest.raises(SecurityError, match="exceeds limit"):
        validate_workbook_path(big, max_file_bytes=1024)


def test_zip_entry_count_limit_and_xxe_attack_blocked(tmp_path: Path) -> None:
    many = tmp_path / "many.xlsx"
    with zipfile.ZipFile(many, "w") as zf:
        for i in range(15):
            zf.writestr(f"xl/part_{i}.xml", b"<x/>")
    with pytest.raises(SecurityError, match="exceeding limit"):
        validate_xlsx_zip_safety(many, max_entries=10)

    xxe = tmp_path / "xxe.xlsx"
    xxe_payload = (
        b'<?xml version="1.0"?>'
        b'<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
        b"<workbook><name>&xxe;</name></workbook>"
    )
    with zipfile.ZipFile(xxe, "w") as zf:
        zf.writestr("xl/workbook.xml", xxe_payload)
    with pytest.raises(SecurityError, match="Failed safe XML scan"):
        scan_external_links_xml(xxe)


def test_override_watermark_persisted_in_json_and_html(tmp_path: Path) -> None:
    wb_copy = tmp_path / "broken.xlsx"
    shutil.copy2(BROKEN_SRC, wb_copy)
    reason = "Emergency board preview approved by CFO"
    with load_workbook_ingested(wb_copy, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        assert report.passed is False
        res = compile_deck(
            wb,
            locked,
            report,
            tmp_path / "override.pptx",
            options=CompileOptions(allow_blocked=True, override_reason=reason),
        )

    assert res.audit_manifest.override_applied is True
    assert res.audit_manifest.override_reason == reason
    json_path = write_audit_json(res.audit_manifest, tmp_path / "override_audit.json")
    reloaded = AuditManifest.model_validate_json(json_path.read_text(encoding="utf-8"))
    assert reloaded.override_applied is True
    assert reloaded.override_reason == reason

    html = render_audit_html(res.audit_manifest, layout_issues=res.layout_issues)
    assert "OVERRIDE WATERMARK" in html
    assert "AUDIT BLOCKERS OVERRIDDEN" in html
    assert reason in html


def test_html_report_escapes_xss_in_override_reason_and_sheet_and_attributes(
    tmp_path: Path,
) -> None:
    wb_copy = tmp_path / "broken.xlsx"
    shutil.copy2(BROKEN_SRC, wb_copy)
    with load_workbook_ingested(wb_copy, recalc_engine="xlcalculator") as wb:
        locked = lock_manifest(propose_kpi_mapping(wb), wb.metadata.sha256)
        report = validate_workbook(wb, locked)
        res = compile_deck(
            wb,
            locked,
            report,
            tmp_path / "xss_override.pptx",
            options=CompileOptions(
                allow_blocked=True,
                override_reason='<img src=x onerror="alert(1)">',
            ),
        )
    evil = SlideLineageEntry(
        slide_number=2,
        slide_title='<script>alert("t")</script>',
        element_name='a" onmouseover="alert(2)',
        rendered_text='<svg onload=alert(3)>',
        provenance=CellProvenance(
            workbook_name='bad"<script>.xlsx',
            sheet='Sheet"onclick="alert(4)',
            cell="A1",
            raw_formula='="</script><script>alert(5)</script>"',
            cached_value="<b>hi</b>",
            origin=ValueOrigin.CONSTANT_HARDCODED,
        ),
    )
    tampered = res.audit_manifest.model_copy(update={"entries": [evil]})
    html = render_audit_html(tampered)
    assert '<img src=x onerror="alert(1)">' not in html
    assert '<script>alert("t")</script>' not in html
    assert 'onmouseover="alert(2)' not in html
    assert "<svg onload=alert(3)>" not in html
    assert "</script><script>alert(5)</script>" not in html
    assert "&lt;img src=x onerror=&#34;alert(1)&#34;&gt;" in html


def test_layout_stress_long_labels_huge_and_negative_numbers(tmp_path: Path) -> None:
    xlsx = tmp_path / "stress.xlsx"
    wb = openpyxl.Workbook()
    ws_is = wb.active
    assert ws_is is not None
    ws_is.title = "IS"
    ws_is["A1"] = "Income Statement (USD Millions)"
    ws_is["A4"] = "Line Item"
    periods = ("Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026")
    for idx, p in enumerate(periods, start=2):
        ws_is.cell(row=4, column=idx, value=p)
    ws_is["A5"] = "Revenue"
    ws_is["A6"] = "Net Income"
    for idx in range(2, 2 + len(periods)):
        ws_is.cell(row=5, column=idx, value=9_876_543.2)
        ws_is.cell(row=6, column=idx, value=-1_234_567.8)

    ws_bs = wb.create_sheet("BS")
    ws_bs["A1"] = "Balance Sheet (USD Millions)"
    ws_bs["A4"] = "Line Item"
    ws_bs["A5"] = "Cash"
    ws_bs["A6"] = "Total Assets"
    ws_bs["A7"] = "Total Liabilities"
    ws_bs["A8"] = "Total Equity"
    for idx, p in enumerate(periods, start=2):
        ws_bs.cell(row=4, column=idx, value=p)
        ws_bs.cell(row=5, column=idx, value=500_000.0)
        ws_bs.cell(row=6, column=idx, value=2_000_000.0)
        ws_bs.cell(row=7, column=idx, value=800_000.0)
        ws_bs.cell(row=8, column=idx, value=1_200_000.0)

    ws_cf = wb.create_sheet("CF")
    ws_cf["A1"] = "Cash Flow (USD Millions)"
    ws_cf["A4"] = "Line Item"
    ws_cf["A5"] = "Ending Cash"
    for idx, p in enumerate(periods, start=2):
        ws_cf.cell(row=4, column=idx, value=p)
        ws_cf.cell(row=5, column=idx, value=500_000.0)
    wb.save(xlsx)

    with load_workbook_ingested(xlsx, recalc_engine="xlcalculator") as ingested:
        manifest = KpiMappingManifest(
            workbook_name=ingested.metadata.file_name,
            workbook_sha256=ingested.metadata.sha256,
            locked=True,
            confirmed=True,
            currency=Currency.USD,
            scale=Scale.MILLIONS,
            report_title="Layout Stress Review With Extended Executive Title",
            kpis=[
                KpiSpec(
                    kpi_id="long_rev",
                    display_name="Consolidated Global Recurring Subscription Revenue Run Rate",
                    sheet="IS",
                    cell="H5",
                    expected_unit=UnitScale.USD_MILLIONS,
                    period_label="Q3 2026",
                    confidence=1.0,
                ),
                KpiSpec(
                    kpi_id="neg_ni",
                    display_name="GAAP Consolidated Net Loss After Restructuring Charges",
                    sheet="IS",
                    cell="H6",
                    expected_unit=UnitScale.USD_MILLIONS,
                    period_label="Q3 2026",
                    confidence=1.0,
                ),
            ],
            charts=[],
        )
        report = validate_workbook(ingested, manifest)
        assert report.passed is True
        res = compile_deck(ingested, manifest, report, tmp_path / "stress.pptx")
    blockers = [i for i in res.layout_issues if i.severity == "BLOCKER"]
    assert not blockers, f"Unexpected layout blockers: {blockers}"
