"""Typed domain exceptions for OfficePilot."""

from __future__ import annotations


class OfficePilotError(Exception):
    """Base exception for all OfficePilot failures."""

    def __init__(
        self,
        message: str,
        *,
        workbook: str | None = None,
        sheet: str | None = None,
        cell: str | None = None,
    ) -> None:
        self.workbook = workbook
        self.sheet = sheet
        self.cell = cell
        location = _format_location(workbook=workbook, sheet=sheet, cell=cell)
        super().__init__(f"{message} ({location})" if location else message)


class SecurityError(OfficePilotError):
    """Raised when path sandboxing, ZIP safety, macro, or XML checks fail."""


class IngestionError(OfficePilotError):
    """Raised when a workbook cannot be read, parsed, or recalculated."""


class ValidationError(OfficePilotError):
    """Raised when validation encounters a structural failure or invariant violation."""


class MappingError(OfficePilotError):
    """Raised when KPI mapping discovery or locking fails."""


class CompilerError(OfficePilotError):
    """Raised when slide compilation fails due to invalid inputs or formatting errors."""


class CompilationBlockedError(CompilerError):
    """Raised when compiling a workbook with unresolved validation blockers."""


class LayoutViolationError(CompilerError):
    """Raised when strict layout checks detect overlapping or out-of-bounds shapes."""


def _format_location(*, workbook: str | None, sheet: str | None, cell: str | None) -> str:
    parts: list[str] = []
    if workbook:
        parts.append(workbook)
    if sheet and cell:
        parts.append(f"{sheet}!{cell}")
    elif sheet:
        parts.append(sheet)
    elif cell:
        parts.append(cell)
    return " -> ".join(parts)
