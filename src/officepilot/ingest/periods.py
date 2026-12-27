"""Period header parsing, canonicalization, chronological ordering, and cross-sheet alignment."""

from __future__ import annotations

import calendar
import datetime as dt
import re
from dataclasses import dataclass
from typing import Literal

from openpyxl.worksheet.worksheet import Worksheet

PeriodKind = Literal["day", "month", "quarter", "fiscal_year", "year"]

_MONTH_MAP: dict[str, int] = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}

_Q_YEAR_RE = re.compile(
    r"^Q(?P<q>[1-4])(?:\s*FY)?[\s\-/']*(?P<y>(?:19|20)\d{2}|\d{2})(?P<tag>[AEBF])?$",
    re.IGNORECASE,
)
_YEAR_Q_RE = re.compile(
    r"^(?P<y>(?:19|20)\d{2})[\s\-/]*Q(?P<q>[1-4])(?P<tag>[AEBF])?$",
    re.IGNORECASE,
)
_MON_YEAR_RE = re.compile(
    r"^(?P<m>[A-Za-z]{3,9})[\s\-/']*(?P<y>(?:19|20)\d{2}|\d{2})(?P<tag>[AEBF])?$",
    re.IGNORECASE,
)
_YEAR_MON_NUM_RE = re.compile(
    r"^(?P<y>(?:19|20)\d{2})[\-/](?P<m>0?[1-9]|1[0-2])$",
)
_MON_NUM_YEAR_RE = re.compile(
    r"^(?P<m>0?[1-9]|1[0-2])/(?P<y>(?:19|20)\d{2})$",
)
_FY_RE = re.compile(
    r"^FY[\s\-/']*(?P<y>(?:19|20)\d{2}|\d{2})(?P<tag>[AEBF])?$",
    re.IGNORECASE,
)
_YEAR_RE = re.compile(
    r"^(?P<y>(?:19|20)\d{2})(?P<tag>[AEBF])?$",
    re.IGNORECASE,
)
_PAREN_TAG_RE = re.compile(r"\s*\(([AEBF])\)\s*$", re.IGNORECASE)
_TAG_RANK = {"A": 0, "": 1, "B": 2, "F": 3, "E": 4}
_KIND_RANK: dict[PeriodKind, int] = {
    "day": 0,
    "month": 1,
    "quarter": 2,
    "fiscal_year": 3,
    "year": 4,
}


def _expand_year(raw: str) -> int:
    year = int(raw)
    if year < 100:
        return 2000 + year if year < 70 else 1900 + year
    return year


@dataclass(frozen=True, slots=True)
class ParsedPeriod:
    """Canonical representation of a single financial period header."""

    raw_label: str
    display_label: str
    canonical_key: str
    kind: PeriodKind
    year: int
    end_month: int
    end_day: int
    tag: str = ""

    @property
    def sort_key(self) -> tuple[int, int, int, int, int]:
        return (
            self.year,
            self.end_month,
            self.end_day,
            _KIND_RANK[self.kind],
            _TAG_RANK.get(self.tag, 5),
        )


def parse_period_header(raw: object) -> ParsedPeriod | None:
    """Parse common financial period headers or Excel date cells; return None if not a period."""
    if isinstance(raw, (dt.datetime, dt.date)):
        d = raw.date() if isinstance(raw, dt.datetime) else raw
        mon_abbr = calendar.month_abbr[d.month]
        disp = f"{mon_abbr}-{d.year % 100:02d}"
        return ParsedPeriod(
            raw_label=d.isoformat(),
            display_label=disp,
            canonical_key=f"M:{d.year}:{d.month:02d}",
            kind="month",
            year=d.year,
            end_month=d.month,
            end_day=d.day,
        )

    if not isinstance(raw, str):
        return None
    text = raw.strip()
    if not text:
        return None

    paren_tag = ""
    m_paren = _PAREN_TAG_RE.search(text)
    if m_paren:
        paren_tag = m_paren.group(1).upper()
        text = text[: m_paren.start()].strip()

    m = _Q_YEAR_RE.match(text) or _YEAR_Q_RE.match(text)
    if m:
        q = int(m.group("q"))
        year = _expand_year(m.group("y"))
        tag = (m.group("tag") or paren_tag or "").upper()
        end_m = q * 3
        end_d = calendar.monthrange(year, end_m)[1]
        key = f"Q:{year}:{q}" + (f":{tag}" if tag else "")
        disp = f"Q{q} {year}{tag}"
        return ParsedPeriod(raw.strip(), disp, key, "quarter", year, end_m, end_d, tag)

    m = _MON_YEAR_RE.match(text)
    if m:
        mon_key = m.group("m").lower()
        if mon_key in _MONTH_MAP:
            month = _MONTH_MAP[mon_key]
            year = _expand_year(m.group("y"))
            tag = (m.group("tag") or paren_tag or "").upper()
            end_d = calendar.monthrange(year, month)[1]
            key = f"M:{year}:{month:02d}" + (f":{tag}" if tag else "")
            disp = f"{calendar.month_abbr[month]}-{year % 100:02d}{tag}"
            return ParsedPeriod(raw.strip(), disp, key, "month", year, month, end_d, tag)

    m = _YEAR_MON_NUM_RE.match(text) or _MON_NUM_YEAR_RE.match(text)
    if m:
        month = int(m.group("m"))
        year = _expand_year(m.group("y"))
        end_d = calendar.monthrange(year, month)[1]
        key = f"M:{year}:{month:02d}" + (f":{paren_tag}" if paren_tag else "")
        disp = f"{calendar.month_abbr[month]}-{year % 100:02d}{paren_tag}"
        return ParsedPeriod(raw.strip(), disp, key, "month", year, month, end_d, paren_tag)

    m = _FY_RE.match(text)
    if m:
        year = _expand_year(m.group("y"))
        tag = (m.group("tag") or paren_tag or "").upper()
        key = f"FY:{year}" + (f":{tag}" if tag else "")
        disp = f"FY{year}{tag}"
        return ParsedPeriod(raw.strip(), disp, key, "fiscal_year", year, 12, 31, tag)

    m = _YEAR_RE.match(text)
    if m:
        year = _expand_year(m.group("y"))
        tag = (m.group("tag") or paren_tag or "").upper()
        key = f"Y:{year}" + (f":{tag}" if tag else "")
        disp = f"{year}{tag}"
        return ParsedPeriod(raw.strip(), disp, key, "year", year, 12, 31, tag)

    return None


@dataclass(frozen=True, slots=True)
class SheetPeriodHeader:
    """Detected period columns on a worksheet, ordered chronologically."""

    header_row: int
    columns: tuple[tuple[int, ParsedPeriod], ...]

    @property
    def by_canonical_key(self) -> dict[str, tuple[int, ParsedPeriod]]:
        return {p.canonical_key: (col, p) for col, p in self.columns}

    @property
    def ordered_periods(self) -> list[ParsedPeriod]:
        return sorted((p for _, p in self.columns), key=lambda p: p.sort_key)

    @property
    def latest(self) -> tuple[int, ParsedPeriod] | None:
        if not self.columns:
            return None
        return max(self.columns, key=lambda item: item[1].sort_key)


def find_sheet_periods(
    ws: Worksheet,
    *,
    explicit_header_row: int | None = None,
    max_scan_rows: int = 15,
    max_scan_cols: int = 50,
) -> SheetPeriodHeader | None:
    """Locate the period header row on ``ws`` and return parsed period columns."""
    rows_to_check = (
        [explicit_header_row]
        if explicit_header_row is not None
        else list(range(1, min(ws.max_row, max_scan_rows) + 1))
    )
    for row_idx in rows_to_check:
        if row_idx < 1 or row_idx > ws.max_row:
            continue
        found: list[tuple[int, ParsedPeriod]] = []
        for col_idx in range(2, min(ws.max_column, max_scan_cols) + 1):
            parsed = parse_period_header(ws.cell(row=row_idx, column=col_idx).value)
            if parsed is not None:
                found.append((col_idx, parsed))
        if found:
            return SheetPeriodHeader(header_row=row_idx, columns=tuple(found))
    return None


def sort_periods_chronologically(periods: list[ParsedPeriod]) -> list[ParsedPeriod]:
    """Deduplicate by canonical_key and sort chronologically."""
    dedup: dict[str, ParsedPeriod] = {}
    for p in periods:
        dedup.setdefault(p.canonical_key, p)
    return sorted(dedup.values(), key=lambda p: p.sort_key)
