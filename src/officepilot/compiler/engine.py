"""Presentation compiler orchestrator with hard gates, layout audit, and atomic saves."""

from __future__ import annotations

import os
import tempfile
from dataclasses import dataclass, field
from datetime import UTC, datetime
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

from officepilot import __version__
from officepilot.compiler.layout_check import LayoutIssue, audit_presentation_layout
from officepilot.compiler.slides import (
    build_kpi_slides,
    build_lineage_audit_slides,
    build_slide_1_cover,
    build_slide_3_revenue_profitability,
    build_statement_cashflow_slides,
    stamp_page_numbers,
)
from officepilot.compiler.theme import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN
from officepilot.contracts.audit import AuditManifest, SlideLineageEntry
from officepilot.contracts.mapping import KpiMappingManifest
from officepilot.contracts.validation import CheckSeverity, ValidationReport
from officepilot.exceptions import (
    CompilationBlockedError,
    CompilerError,
    LayoutViolationError,
    SecurityError,
)
from officepilot.ingest.workbook import IngestedWorkbook


@dataclass(slots=True)
class CompileOptions:
    """Configuration controlling validation gates, sandboxing, and deck metadata."""

    report_title: str | None = None
    allow_blocked: bool = False
    override_reason: str | None = None
    strict_layout: bool = True
    allowed_output_root: Path | None = None


@dataclass(slots=True)
class CompileResult:
    """Artifact paths, lineage manifest, and layout audit results from compile_deck()."""

    output_path: Path
    audit_manifest: AuditManifest
    layout_issues: list[LayoutIssue] = field(default_factory=list)
    slide_count: int = 0


def _validate_output_path(output_path: Path, allowed_root: Path | None) -> Path:
    raw = str(output_path)
    if not raw.strip() or "\x00" in raw:
        raise SecurityError("Output path must be a non-empty path without null bytes.")
    resolved = output_path.expanduser().resolve()
    if allowed_root is not None:
        root_resolved = allowed_root.resolve()
        if not resolved.is_relative_to(root_resolved):
            raise SecurityError(
                f"Output path escapes allowed directory {root_resolved}: {raw!r}"
            )
    if resolved.suffix.lower() != ".pptx":
        raise SecurityError(
            f"Output file must have .pptx extension, got {resolved.suffix!r}."
        )
    return resolved


def _derive_default_title(manifest: KpiMappingManifest) -> str:
    if manifest.report_title and manifest.report_title.strip():
        return manifest.report_title.strip()
    if manifest.kpis and manifest.kpis[0].period_label.strip():
        return f"{manifest.kpis[0].period_label.strip()} Financial Review"
    return "Financial Review"


def compile_deck(
    workbook: IngestedWorkbook,
    manifest: KpiMappingManifest,
    validation_report: ValidationReport,
    output_path: Path,
    options: CompileOptions | None = None,
) -> CompileResult:
    """Compile a validated Excel model into an editable .pptx deck atomically."""
    opts = options or CompileOptions()
    resolved_out = _validate_output_path(output_path, opts.allowed_output_root)
    report_title = (opts.report_title or "").strip() or _derive_default_title(manifest)

    # Gate 1: Confirmed & locked manifest with matching SHA-256 across all inputs
    if manifest.guessed_fields and not manifest.confirmed:
        raise CompilerError(
            f"KPI mapping contains unconfirmed guessed field(s): "
            f"{', '.join(manifest.guessed_fields)}. Confirm mapping before compiling.",
            workbook=workbook.metadata.file_name,
        )
    if not manifest.locked:
        raise CompilerError(
            "KPI mapping manifest must be locked (locked=True) before compiling.",
            workbook=workbook.metadata.file_name,
        )
    if manifest.workbook_sha256 != workbook.metadata.sha256:
        raise CompilerError(
            "Mapping manifest SHA-256 does not match ingested workbook.",
            workbook=workbook.metadata.file_name,
        )
    if validation_report.workbook_sha256 != workbook.metadata.sha256:
        raise CompilerError(
            "Validation report SHA-256 does not match ingested workbook.",
            workbook=workbook.metadata.file_name,
        )

    # Gate 2: Refuse blocked workbooks unless allow_blocked=True explicitly requested
    override_applied = not validation_report.passed and opts.allow_blocked
    if not validation_report.passed and not opts.allow_blocked:
        blockers = [
            f"{c.check_id} ({', '.join(c.affected_cells) or 'workbook'})"
            for c in validation_report.checks
            if c.severity == CheckSeverity.BLOCKER
        ]
        raise CompilationBlockedError(
            f"Compilation blocked by {validation_report.blocker_count} validation blocker(s): "
            f"{'; '.join(blockers)}. Fix errors or pass allow_blocked=True for a watermarked "
            "draft.",
            workbook=workbook.metadata.file_name,
        )

    override_reason: str | None = None
    if override_applied:
        override_reason = (opts.override_reason or "").strip() or (
            "Explicit allow_blocked=True override requested without custom reason."
        )

    generated_at = datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)

    entries: list[SlideLineageEntry] = []
    build_slide_1_cover(
        prs,
        workbook,
        validation_report,
        report_title=report_title,
        generated_at_utc=generated_at,
        allow_blocked=opts.allow_blocked,
        override_reason=override_reason,
    )
    build_kpi_slides(
        prs,
        workbook,
        manifest,
        validation_report,
        entries,
        allow_blocked=opts.allow_blocked,
    )
    build_slide_3_revenue_profitability(
        prs,
        workbook,
        manifest,
        validation_report,
        entries,
        allow_blocked=opts.allow_blocked,
    )
    build_statement_cashflow_slides(
        prs,
        workbook,
        manifest,
        validation_report,
        entries,
        allow_blocked=opts.allow_blocked,
    )
    build_lineage_audit_slides(
        prs,
        workbook,
        manifest,
        validation_report,
        entries,
        allow_blocked=opts.allow_blocked,
    )
    stamp_page_numbers(prs)
    expected_slides = len(prs.slides)

    layout_issues = audit_presentation_layout(prs)
    layout_blockers = [issue for issue in layout_issues if issue.severity == "BLOCKER"]
    if opts.strict_layout and layout_blockers:
        summary = "; ".join(
            f"Slide {i.slide_number} [{i.kind}] {i.message}" for i in layout_blockers
        )
        raise LayoutViolationError(
            f"Layout check failed with {len(layout_blockers)} blocker(s): {summary}",
            workbook=workbook.metadata.file_name,
        )

    resolved_out.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        suffix=".pptx", dir=resolved_out.parent, prefix=f".{resolved_out.stem}_"
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        prs.save(str(tmp_path))
        reopened = Presentation(str(tmp_path))
        if len(reopened.slides) != expected_slides:
            raise CompilerError(
                f"Expected {expected_slides} slides after save verification, found "
                f"{len(reopened.slides)}.",
                workbook=workbook.metadata.file_name,
            )
        os.replace(tmp_path, resolved_out)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise

    audit_manifest = AuditManifest(
        generated_at_utc=generated_at,
        officepilot_version=__version__,
        workbook_name=workbook.metadata.file_name,
        workbook_sha256=workbook.metadata.sha256,
        output_pptx_name=resolved_out.name,
        report_title=report_title,
        override_applied=override_applied,
        override_reason=override_reason,
        validation_report=validation_report,
        entries=entries,
    )
    return CompileResult(
        output_path=resolved_out,
        audit_manifest=audit_manifest,
        layout_issues=layout_issues,
        slide_count=expected_slides,
    )
