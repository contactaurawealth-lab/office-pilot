"""Strict A1 cell reference and range parsing/formatting utilities."""

from __future__ import annotations

import re
from dataclasses import dataclass

from officepilot.exceptions import IngestionError

MAX_ROW = 1_048_576
MAX_COLUMN = 16_384  # XFD

_A1_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$")


@dataclass(frozen=True, slots=True)
class CellCoord:
    """1-based row/column coordinate with optional absolute markers."""

    col: int
    row: int
    abs_col: bool = False
    abs_row: bool = False

    def __post_init__(self) -> None:
        if not (1 <= self.col <= MAX_COLUMN):
            raise ValueError(f"Column index {self.col} out of range 1..{MAX_COLUMN}")
        if not (1 <= self.row <= MAX_ROW):
            raise ValueError(f"Row index {self.row} out of range 1..{MAX_ROW}")

    @property
    def label(self) -> str:
        """Canonical unanchored A1 label, e.g. 'D14'."""
        return f"{col_index_to_letter(self.col)}{self.row}"

    def format(self, *, keep_anchors: bool = False) -> str:
        col_str = col_index_to_letter(self.col)
        if keep_anchors:
            col_prefix = "$" if self.abs_col else ""
            row_prefix = "$" if self.abs_row else ""
            return f"{col_prefix}{col_str}{row_prefix}{self.row}"
        return f"{col_str}{self.row}"


@dataclass(frozen=True, slots=True)
class CellRangeRef:
    """Normalized rectangular A1 range (1-based, inclusive, ordered top-left to bottom-right)."""

    start: CellCoord
    end: CellCoord

    @property
    def min_col(self) -> int:
        return self.start.col

    @property
    def max_col(self) -> int:
        return self.end.col

    @property
    def min_row(self) -> int:
        return self.start.row

    @property
    def max_row(self) -> int:
        return self.end.row

    @property
    def label(self) -> str:
        if self.start.col == self.end.col and self.start.row == self.end.row:
            return self.start.label
        return f"{self.start.label}:{self.end.label}"

    def cell_count(self) -> int:
        return (self.max_row - self.min_row + 1) * (self.max_col - self.min_col + 1)

    def iter_labels(self) -> list[str]:
        return [
            f"{col_index_to_letter(c)}{r}"
            for r in range(self.min_row, self.max_row + 1)
            for c in range(self.min_col, self.max_col + 1)
        ]


def col_letter_to_index(letters: str) -> int:
    """Convert Excel column letters ('A'..'XFD') to a 1-based column index."""
    if not letters or not letters.isascii() or not letters.isalpha() or len(letters) > 3:
        raise ValueError(f"Invalid Excel column letters: {letters!r}")
    index = 0
    for ch in letters.upper():
        index = index * 26 + (ord(ch) - ord("A") + 1)
    if index > MAX_COLUMN:
        raise ValueError(f"Column {letters!r} exceeds Excel limit XFD ({MAX_COLUMN})")
    return index


def col_index_to_letter(index: int) -> str:
    """Convert a 1-based column index (1..16384) to uppercase Excel column letters."""
    if not (1 <= index <= MAX_COLUMN):
        raise ValueError(f"Column index {index} out of range 1..{MAX_COLUMN}")
    chars: list[str] = []
    remaining = index
    while remaining > 0:
        remaining, rem = divmod(remaining - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def parse_cell_ref(raw: str) -> CellCoord:
    """Parse strict A1 cell notation (e.g. 'D14', '$D$14', 'a1') into CellCoord."""
    if not isinstance(raw, str):
        raise ValueError(f"Cell reference must be a string, got {type(raw).__name__}")
    token = raw.strip()
    match = _A1_CELL_RE.match(token)
    if not match:
        raise ValueError(f"Invalid A1 cell reference: {raw!r}")
    col_str, row_str = match.groups()
    abs_col = token.startswith("$")
    after_col = token[1 + len(col_str) :] if abs_col else token[len(col_str) :]
    abs_row = after_col.startswith("$")
    col = col_letter_to_index(col_str)
    row = int(row_str)
    if not (1 <= row <= MAX_ROW):
        raise ValueError(f"Row {row} in {raw!r} exceeds Excel limit {MAX_ROW}")
    return CellCoord(col=col, row=row, abs_col=abs_col, abs_row=abs_row)


def normalize_cell_ref(raw: str) -> str:
    """Validate and return canonical uppercase unanchored A1 reference (e.g. 'D14')."""
    return parse_cell_ref(raw).label


def is_valid_cell_ref(raw: str) -> bool:
    """Return True if raw is a valid strict A1 cell reference."""
    try:
        parse_cell_ref(raw)
        return True
    except ValueError:
        return False


def parse_range_ref(raw: str) -> CellRangeRef:
    """Parse a single cell ('D14') or rectangular range ('B4:E10') in A1 notation."""
    token = raw.strip()
    if not token:
        raise ValueError("Range reference cannot be empty")
    if ":" not in token:
        coord = parse_cell_ref(token)
        return CellRangeRef(start=coord, end=coord)
    parts = token.split(":")
    if len(parts) != 2:
        raise ValueError(f"Invalid A1 range reference: {raw!r}")
    first = parse_cell_ref(parts[0])
    second = parse_cell_ref(parts[1])
    start = CellCoord(col=min(first.col, second.col), row=min(first.row, second.row))
    end = CellCoord(col=max(first.col, second.col), row=max(first.row, second.row))
    return CellRangeRef(start=start, end=end)


def split_sheet_and_ref(qualified_ref: str) -> tuple[str | None, str]:
    """Split a qualified Excel ref like \"'My Sheet'!$B$2:$E$2\" into (sheet, ref)."""
    token = qualified_ref.strip()
    if "!" not in token:
        return None, token
    sheet_part, ref_part = token.rsplit("!", 1)
    sheet_name = sheet_part.strip()
    if sheet_name.startswith("'") and sheet_name.endswith("'") and len(sheet_name) >= 2:
        sheet_name = sheet_name[1:-1].replace("''", "'")
    if not sheet_name or not ref_part.strip():
        raise IngestionError(f"Malformed qualified reference: {qualified_ref!r}")
    return sheet_name, ref_part.strip()


def format_qualified_ref(sheet: str, ref: str) -> str:
    """Format sheet + cell/range reference, quoting sheet names containing spaces or punctuation."""
    needs_quote = bool(re.search(r"[^A-Za-z0-9_]", sheet)) or sheet[:1].isdigit()
    escaped_sheet = f"'{sheet.replace(chr(39), chr(39) * 2)}'" if needs_quote else sheet
    return f"{escaped_sheet}!{ref}"
