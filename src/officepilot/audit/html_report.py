"""Standalone, XSS-safe Jinja2 HTML provenance audit report generator."""

from __future__ import annotations

from collections.abc import Sequence
from importlib import resources
from pathlib import Path

from jinja2 import Environment, StrictUndefined, select_autoescape

from officepilot.audit.json_report import validate_artifact_output_path, write_text_atomic
from officepilot.compiler.layout_check import LayoutIssue
from officepilot.contracts.audit import AuditManifest
from officepilot.contracts.validation import CheckSeverity

_TEMPLATE_NAME = "audit_report.html.j2"


def _load_template_source() -> str:
    template_file = resources.files("officepilot.audit").joinpath("templates", _TEMPLATE_NAME)
    return template_file.read_text(encoding="utf-8")


def render_audit_html(
    manifest: AuditManifest,
    layout_issues: Sequence[LayoutIssue] | None = None,
) -> str:
    """Render AuditManifest into a self-contained HTML string with strict autoescaping."""
    env = Environment(
        autoescape=select_autoescape(["html", "xml", "j2"], default=True),
        undefined=StrictUndefined,
    )
    template = env.from_string(_load_template_source())
    passed_count = sum(
        1 for c in manifest.validation_report.checks if c.severity == CheckSeverity.PASS
    )
    return template.render(
        manifest=manifest,
        layout_issues=list(layout_issues) if layout_issues is not None else [],
        passed_count=passed_count,
    )


def write_audit_html(
    manifest: AuditManifest,
    output_path: Path,
    layout_issues: Sequence[LayoutIssue] | None = None,
    allowed_output_root: Path | None = None,
) -> Path:
    """Render and atomically write the standalone HTML audit report."""
    resolved = validate_artifact_output_path(
        output_path,
        expected_suffix=".html",
        allowed_output_root=allowed_output_root,
    )
    html = render_audit_html(manifest, layout_issues=layout_issues)
    return write_text_atomic(html, resolved, prefix=f".{resolved.stem}_")
