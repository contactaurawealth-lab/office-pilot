"""Financial validation check and report contracts."""

from __future__ import annotations

from enum import StrEnum
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator


class CheckSeverity(StrEnum):
    """Outcome severity for a single validation check."""

    PASS = "PASS"  # noqa: S105  # nosec B105 - validation status literal, not a credential
    WARNING = "WARNING"
    BLOCKER = "BLOCKER"


class CheckCategory(StrEnum):
    """Domain category for a validation check."""

    ACCOUNTING_TIEOUT = "ACCOUNTING_TIEOUT"
    CACHE_FRESHNESS = "CACHE_FRESHNESS"
    FORMULA_INTEGRITY = "FORMULA_INTEGRITY"
    ERROR_CELLS = "ERROR_CELLS"
    EXTERNAL_LINKS = "EXTERNAL_LINKS"
    UNIT_CONSISTENCY = "UNIT_CONSISTENCY"
    MAPPING_COMPLETENESS = "MAPPING_COMPLETENESS"
    HIDDEN_DATA = "HIDDEN_DATA"


class ValidationCheck(BaseModel):
    """A single auditable validation result."""

    model_config = ConfigDict(extra="forbid")

    check_id: str = Field(min_length=1)
    category: CheckCategory
    severity: CheckSeverity
    message: str = Field(min_length=1)
    affected_cells: list[str] = Field(default_factory=list)
    expected_value: float | str | None = None
    actual_value: float | str | None = None


class ValidationReport(BaseModel):
    """Aggregate validation report with enforced summary invariants."""

    model_config = ConfigDict(extra="forbid")

    workbook_name: str = Field(min_length=1)
    workbook_sha256: str = Field(min_length=64, max_length=64)
    recalculation_engine: Literal["none", "xlcalculator", "libreoffice", "excel_com"]
    passed: bool
    blocker_count: int = Field(ge=0)
    warning_count: int = Field(ge=0)
    checks: list[ValidationCheck]

    @model_validator(mode="after")
    def _enforce_summary_invariants(self) -> ValidationReport:
        actual_blockers = sum(1 for c in self.checks if c.severity == CheckSeverity.BLOCKER)
        actual_warnings = sum(1 for c in self.checks if c.severity == CheckSeverity.WARNING)
        if self.blocker_count != actual_blockers:
            raise ValueError(
                f"blocker_count ({self.blocker_count}) does not match checks ({actual_blockers})"
            )
        if self.warning_count != actual_warnings:
            raise ValueError(
                f"warning_count ({self.warning_count}) does not match checks ({actual_warnings})"
            )
        expected_passed = self.blocker_count == 0
        if self.passed != expected_passed:
            raise ValueError(
                f"passed ({self.passed}) must equal (blocker_count == 0) ({expected_passed})"
            )
        return self

    @classmethod
    def from_checks(
        cls,
        *,
        workbook_name: str,
        workbook_sha256: str,
        recalculation_engine: Literal["none", "xlcalculator", "libreoffice", "excel_com"],
        checks: list[ValidationCheck],
    ) -> ValidationReport:
        """Construct a report with derived counts and pass status."""
        blocker_count = sum(1 for c in checks if c.severity == CheckSeverity.BLOCKER)
        warning_count = sum(1 for c in checks if c.severity == CheckSeverity.WARNING)
        return cls(
            workbook_name=workbook_name,
            workbook_sha256=workbook_sha256,
            recalculation_engine=recalculation_engine,
            passed=(blocker_count == 0),
            blocker_count=blocker_count,
            warning_count=warning_count,
            checks=checks,
        )
