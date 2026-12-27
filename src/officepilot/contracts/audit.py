"""Slide-level lineage and audit manifest contracts (used by Phases 2-3)."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, ConfigDict, Field

from officepilot.contracts.provenance import CellProvenance
from officepilot.contracts.validation import ValidationReport


class SlideLineageEntry(BaseModel):
    """Links a single rendered slide element back to its source cell provenance."""

    model_config = ConfigDict(extra="forbid")

    slide_number: int = Field(ge=1)
    slide_title: str = Field(min_length=1)
    element_name: str = Field(min_length=1)
    rendered_text: str
    provenance: CellProvenance


class AuditManifest(BaseModel):
    """Complete lineage and validation bundle accompanying a compiled PPTX deck."""

    model_config = ConfigDict(extra="forbid")

    schema_version: Literal["0.1.0"] = "0.1.0"
    generated_at_utc: str = Field(min_length=1)
    officepilot_version: str = Field(min_length=1)
    workbook_name: str = Field(min_length=1)
    workbook_sha256: str = Field(min_length=64, max_length=64)
    output_pptx_name: str = Field(min_length=1)
    report_title: str = "Financial Review"
    override_applied: bool = False
    override_reason: str | None = None
    validation_report: ValidationReport
    entries: list[SlideLineageEntry]
