"""Editable PowerPoint slide and native chart compiler."""

from officepilot.compiler.engine import CompileOptions, CompileResult, compile_deck
from officepilot.compiler.layout_check import LayoutIssue, audit_presentation_layout

__all__ = [
    "CompileOptions",
    "CompileResult",
    "LayoutIssue",
    "audit_presentation_layout",
    "compile_deck",
]
