"""Unified layout geometry QA and optional headless LibreOffice preview renderer."""

from __future__ import annotations

import shutil
import subprocess  # noqa: S404  # nosec B404 - fixed argv list, shell=False
from collections.abc import Sequence
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field

from officepilot.compiler.layout_check import LayoutIssue

PreviewStatus = Literal["skipped", "rendered", "libreoffice_unavailable", "render_failed"]


class LayoutIssueSummary(BaseModel):
    """Serializable view of a LayoutIssue for QA reports and MCP envelopes."""

    model_config = ConfigDict(extra="forbid")

    slide_number: int = Field(ge=1)
    shape_name: str
    severity: Literal["WARNING", "BLOCKER"]
    kind: Literal["OUT_OF_BOUNDS", "OVERLAP", "TEXT_OVERFLOW"]
    message: str


class VisualQaReport(BaseModel):
    """Combined deterministic layout check and optional visual preview status."""

    model_config = ConfigDict(extra="forbid")

    pptx_path: str
    blocker_count: int = Field(ge=0)
    warning_count: int = Field(ge=0)
    issues: list[LayoutIssueSummary]
    preview_status: PreviewStatus
    preview_paths: list[str] = Field(default_factory=list)
    note: str = ""


def run_visual_qa(
    pptx_path: Path,
    layout_issues: Sequence[LayoutIssue],
    *,
    render_previews: bool = False,
    preview_dir: Path | None = None,
    timeout_seconds: int = 60,
) -> VisualQaReport:
    """Summarize layout check findings and optionally convert PPTX to PDF via soffice."""
    summaries = [
        LayoutIssueSummary(
            slide_number=issue.slide_number,
            shape_name=issue.shape_name,
            severity=issue.severity,
            kind=issue.kind,
            message=issue.message,
        )
        for issue in layout_issues
    ]
    blocker_count = sum(1 for item in summaries if item.severity == "BLOCKER")
    warning_count = sum(1 for item in summaries if item.severity == "WARNING")

    if not render_previews:
        return VisualQaReport(
            pptx_path=str(pptx_path),
            blocker_count=blocker_count,
            warning_count=warning_count,
            issues=summaries,
            preview_status="skipped",
            note="Preview rendering not requested.",
        )

    soffice = shutil.which("soffice")
    if soffice is None:
        return VisualQaReport(
            pptx_path=str(pptx_path),
            blocker_count=blocker_count,
            warning_count=warning_count,
            issues=summaries,
            preview_status="libreoffice_unavailable",
            note="LibreOffice ('soffice') is not installed on PATH; geometry QA ran cleanly.",
        )

    target_dir = (preview_dir or pptx_path.parent).expanduser().resolve()
    target_dir.mkdir(parents=True, exist_ok=True)
    resolved_pptx = pptx_path.expanduser().resolve()

    try:
        proc = subprocess.run(  # noqa: S603  # nosec B603 - fixed argv list, shell=False
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(target_dir),
             str(resolved_pptx)],
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
            check=False,
        )
    except (subprocess.TimeoutExpired, OSError) as exc:
        return VisualQaReport(
            pptx_path=str(resolved_pptx),
            blocker_count=blocker_count,
            warning_count=warning_count,
            issues=summaries,
            preview_status="render_failed",
            note=f"LibreOffice preview conversion failed: {exc}",
        )

    pdf_out = target_dir / f"{resolved_pptx.stem}.pdf"
    if proc.returncode != 0 or not pdf_out.is_file():
        err_detail = proc.stderr.strip() or f"exit code {proc.returncode}"
        return VisualQaReport(
            pptx_path=str(resolved_pptx),
            blocker_count=blocker_count,
            warning_count=warning_count,
            issues=summaries,
            preview_status="render_failed",
            note=f"LibreOffice preview conversion failed: {err_detail}",
        )

    return VisualQaReport(
        pptx_path=str(resolved_pptx),
        blocker_count=blocker_count,
        warning_count=warning_count,
        issues=summaries,
        preview_status="rendered",
        preview_paths=[str(pdf_out)],
        note=f"Rendered PDF preview via LibreOffice: {pdf_out.name}",
    )
