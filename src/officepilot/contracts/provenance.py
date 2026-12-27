"""Provenance and workbook metadata contracts."""

from __future__ import annotations

from enum import StrEnum

from pydantic import BaseModel, ConfigDict, computed_field, field_validator, model_validator

from officepilot.contracts._a1 import normalize_cell_ref, parse_range_ref

ScalarValue = float | int | str | bool | None


class ValueOrigin(StrEnum):
    """How a cell's value was obtained and verified."""

    FORMULA_VERIFIED = "FORMULA_VERIFIED"
    FORMULA_CACHED_UNVERIFIED = "FORMULA_CACHED_UNVERIFIED"
    FORMULA_CACHE_MISMATCH = "FORMULA_CACHE_MISMATCH"
    CONSTANT_HARDCODED = "CONSTANT_HARDCODED"
    EXTERNAL_LINK = "EXTERNAL_LINK"
    ERROR_CELL = "ERROR_CELL"
    EMPTY = "EMPTY"


class Currency(StrEnum):
    """Explicit reporting currency codes."""

    USD = "USD"
    INR = "INR"
    EUR = "EUR"
    UNKNOWN = "UNKNOWN"


class Scale(StrEnum):
    """Explicit reporting magnitude scales."""

    RAW = "RAW"
    THOUSANDS = "THOUSANDS"
    LAKHS = "LAKHS"
    MILLIONS = "MILLIONS"
    CRORES = "CRORES"
    UNKNOWN = "UNKNOWN"


class UnitScale(StrEnum):
    """Semantic unit/scale classification for financial values."""

    USD_MILLIONS = "USD_MILLIONS"
    USD_THOUSANDS = "USD_THOUSANDS"
    USD_RAW = "USD_RAW"
    INR_CRORES = "INR_CRORES"
    INR_LAKHS = "INR_LAKHS"
    INR_MILLIONS = "INR_MILLIONS"
    INR_THOUSANDS = "INR_THOUSANDS"
    INR_RAW = "INR_RAW"
    EUR_MILLIONS = "EUR_MILLIONS"
    EUR_THOUSANDS = "EUR_THOUSANDS"
    EUR_RAW = "EUR_RAW"
    PERCENT = "PERCENT"
    RATIO = "RATIO"
    COUNT = "COUNT"
    UNKNOWN = "UNKNOWN"


_ORIGIN_LABELS: dict[ValueOrigin, str] = {
    ValueOrigin.FORMULA_VERIFIED: "Formula: Verified",
    ValueOrigin.FORMULA_CACHED_UNVERIFIED: "Formula: Cached/Unverified",
    ValueOrigin.FORMULA_CACHE_MISMATCH: "Formula: Cache Mismatch",
    ValueOrigin.CONSTANT_HARDCODED: "Hardcoded",
    ValueOrigin.EXTERNAL_LINK: "External Link",
    ValueOrigin.ERROR_CELL: "Error Cell",
    ValueOrigin.EMPTY: "Empty",
}


class CellProvenance(BaseModel):
    """Auditable lineage record for a single spreadsheet cell."""

    model_config = ConfigDict(extra="forbid")

    workbook_name: str
    sheet: str
    cell: str
    range_ref: str | None = None
    raw_formula: str | None = None
    cached_value: ScalarValue = None
    recalculated_value: ScalarValue = None
    origin: ValueOrigin
    number_format: str | None = None
    unit_scale: UnitScale = UnitScale.UNKNOWN
    is_hidden: bool = False
    is_merged: bool = False

    @field_validator("cell")
    @classmethod
    def _validate_cell(cls, value: str) -> str:
        return normalize_cell_ref(value)

    @field_validator("range_ref")
    @classmethod
    def _validate_range_ref(cls, value: str | None) -> str | None:
        if value is None:
            return None
        return parse_range_ref(value).label

    @model_validator(mode="before")
    @classmethod
    def _drop_computed_citation_label(cls, data: object) -> object:
        # Allow JSON round-tripping of model_dump_json() output under extra="forbid".
        if isinstance(data, dict) and "citation_label" in data:
            return {k: v for k, v in data.items() if k != "citation_label"}
        return data

    @computed_field  # type: ignore[prop-decorator]
    @property
    def citation_label(self) -> str:
        """Concise human-readable source citation for slides and audit reports."""
        origin_text = _ORIGIN_LABELS[self.origin]
        return f"{self.workbook_name} -> {self.sheet}!{self.cell} [{origin_text}]"


class WorkbookMetadata(BaseModel):
    """Structural and security metadata captured during workbook ingestion."""

    model_config = ConfigDict(extra="forbid")

    file_name: str
    resolved_path: str
    sha256: str
    sheet_names: list[str]
    hidden_sheets: list[str]
    named_ranges: dict[str, str]
    external_links: list[str]
