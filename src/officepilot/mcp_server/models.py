"""Strict Pydantic v2 response envelopes for OfficePilot MCP tools."""

from __future__ import annotations

from pydantic import BaseModel, ConfigDict, Field

from officepilot.audit.visual_qa import VisualQaReport
from officepilot.contracts.mapping import KpiMappingManifest
from officepilot.contracts.provenance import WorkbookMetadata
from officepilot.contracts.validation import ValidationCheck


class ValidationSummary(BaseModel):
    """Compact summary of workbook validation findings."""

    model_config = ConfigDict(extra="forbid")

    passed: bool
    blocker_count: int = Field(ge=0)
    warning_count: int = Field(ge=0)
    recalculation_engine: str
    top_issues: list[ValidationCheck] = Field(default_factory=list)


class InspectWorkbookResponse(BaseModel):
    """Structured output for the inspect_workbook MCP tool."""

    model_config = ConfigDict(extra="forbid")

    metadata: WorkbookMetadata
    validation_summary: ValidationSummary
    proposed_manifest: KpiMappingManifest


class CompileBoardDeckResponse(BaseModel):
    """Structured output for the compile_board_deck MCP tool."""

    model_config = ConfigDict(extra="forbid")

    output_pptx_path: str
    audit_json_path: str | None = None
    audit_html_path: str | None = None
    passed: bool
    blocker_count: int = Field(ge=0)
    warning_count: int = Field(ge=0)
    override_watermark_applied: bool
    slide_count: int = Field(ge=1)
    lineage_entry_count: int = Field(ge=0)
    visual_qa: VisualQaReport
