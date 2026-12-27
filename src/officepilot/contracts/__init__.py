"""Public Pydantic v2 contracts for OfficePilot."""

from officepilot.contracts.audit import AuditManifest, SlideLineageEntry
from officepilot.contracts.mapping import (
    ChartSeriesSpec,
    KpiMappingManifest,
    KpiSpec,
    load_mapping_file,
    save_mapping_file,
)
from officepilot.contracts.provenance import (
    CellProvenance,
    Currency,
    ScalarValue,
    Scale,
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
    "Currency",
    "KpiMappingManifest",
    "KpiSpec",
    "ScalarValue",
    "Scale",
    "SlideLineageEntry",
    "UnitScale",
    "ValidationCheck",
    "ValidationReport",
    "ValueOrigin",
    "WorkbookMetadata",
    "load_mapping_file",
    "save_mapping_file",
]
