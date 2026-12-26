"""Standalone JSON/HTML audit reporting and visual QA."""

from officepilot.audit.html_report import render_audit_html, write_audit_html
from officepilot.audit.json_report import write_audit_json
from officepilot.audit.visual_qa import LayoutIssueSummary, VisualQaReport, run_visual_qa

__all__ = [
    "LayoutIssueSummary",
    "VisualQaReport",
    "render_audit_html",
    "run_visual_qa",
    "write_audit_html",
    "write_audit_json",
]
