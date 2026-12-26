"""KPI and chart mapping manifest contracts."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, field_validator

from officepilot.contracts._a1 import normalize_cell_ref, parse_range_ref
from officepilot.contracts.provenance import UnitScale

__all__ = ["ChartSeriesSpec", "KpiMappingManifest", "KpiSpec", "UnitScale"]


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

    @field_validator("cell")
    @classmethod
    def _validate_cell(cls, value: str) -> str:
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
    """Versioned, lockable mapping from a workbook's cells to report KPIs and charts."""

    model_config = ConfigDict(extra="forbid")

    schema_version: Literal["0.1.0"] = "0.1.0"
    workbook_name: str = Field(min_length=1)
    workbook_sha256: str = Field(min_length=64, max_length=64)
    locked: bool = False
    kpis: list[KpiSpec]
    charts: list[ChartSeriesSpec]
