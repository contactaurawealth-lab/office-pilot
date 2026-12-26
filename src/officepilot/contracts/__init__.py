"""Public Pydantic v2 contracts for OfficePilot."""

from officepilot.contracts.audit import AuditManifest, SlideLineageEntry
from officepilot.contracts.mapping import ChartSeriesSpec, KpiMappingManifest, KpiSpec
from officepilot.contracts.provenance import (
    CellProvenance,
    ScalarValue,
    UnitScale,
    ValueOrigin,
    WorkbookMetadata,
)
from officepilot.contracts.validation import (
    CheckCategory,
    CheckSeverity,
    ValidationCheck,
    ValidationReport,
)

__all__ = [
    "AuditManifest",
    "CellProvenance",
    "ChartSeriesSpec",
    "CheckCategory",
    "CheckSeverity",
    "KpiMappingManifest",
    "KpiSpec",
    "ScalarValue",
    "SlideLineageEntry",
    "UnitScale",
    "ValidationCheck",
    "ValidationReport",
    "ValueOrigin",
    "WorkbookMetadata",
]
