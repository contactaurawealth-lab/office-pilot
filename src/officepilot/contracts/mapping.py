"""KPI and chart mapping manifest contracts."""

from __future__ import annotations

from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, field_validator

from officepilot.contracts._a1 import normalize_cell_ref, parse_range_ref
from officepilot.contracts.provenance import Currency, Scale, UnitScale

__all__ = [
    "ChartSeriesSpec",
    "KpiMappingManifest",
    "KpiSpec",
    "UnitScale",
    "load_mapping_file",
    "save_mapping_file",
]


class KpiSpec(BaseModel):
    """Specification binding a semantic KPI to an exact worksheet cell."""

    model_config = ConfigDict(extra="forbid")

    kpi_id: str = Field(min_length=1)
    display_name: str = Field(min_length=1)
    sheet: str = Field(min_length=1)
    cell: str
    expected_unit: UnitScale
    period_label: str = Field(min_length=1)
    required: bool = True
    confidence: float = Field(ge=0.0, le=1.0)
    source_sheet: str | None = None
    source_cell: str | None = None

    @field_validator("cell")
    @classmethod
    def _validate_cell(cls, value: str) -> str:
        return normalize_cell_ref(value)

    @field_validator("source_cell")
    @classmethod
    def _validate_source_cell(cls, value: str | None) -> str | None:
        if value is None:
            return None
        return normalize_cell_ref(value)


class ChartSeriesSpec(BaseModel):
    """Specification for a chart series backed by exact worksheet ranges."""

    model_config = ConfigDict(extra="forbid")

    chart_id: str = Field(min_length=1)
    title: str = Field(min_length=1)
    chart_type: Literal["column", "bar", "line", "waterfall"]
    category_sheet: str = Field(min_length=1)
    category_range: str
    value_sheet: str = Field(min_length=1)
    value_range: str
    unit_label: str = Field(min_length=1)

    @field_validator("category_range", "value_range")
    @classmethod
    def _validate_range(cls, value: str) -> str:
        return parse_range_ref(value).label


class KpiMappingManifest(BaseModel):
    """Versioned, user-editable, lockable mapping from a workbook to KPIs and charts."""

    model_config = ConfigDict(extra="forbid")

    schema_version: Literal["0.1.0"] = "0.1.0"
    workbook_name: str = Field(min_length=1)
    workbook_sha256: str = Field(min_length=64, max_length=64)
    locked: bool = False
    confirmed: bool = True
    guessed_fields: list[str] = Field(default_factory=list)
    sheet_roles: dict[str, str] = Field(default_factory=dict)
    row_labels: dict[str, str] = Field(default_factory=dict)
    period_header_rows: dict[str, int] = Field(default_factory=dict)
    currency: Currency | None = None
    scale: Scale | None = None
    report_title: str | None = None
    allow_unverified_formulas: bool = False
    kpis: list[KpiSpec]
    charts: list[ChartSeriesSpec]


def load_mapping_file(path: Path) -> KpiMappingManifest:
    """Load and strictly validate a user-edited JSON mapping file."""
    return KpiMappingManifest.model_validate_json(path.read_text(encoding="utf-8"))


def save_mapping_file(manifest: KpiMappingManifest, path: Path) -> Path:
    """Write a mapping manifest as indented JSON for user review and editing."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(manifest.model_dump_json(indent=2) + "\n", encoding="utf-8")
    return path
