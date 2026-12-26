"""Hypothesis property-based tests for A1 cell reference and range parsing."""

from __future__ import annotations

import pytest
from hypothesis import given
from hypothesis import strategies as st

from officepilot.ingest.cell_ref import (
    MAX_COLUMN,
    MAX_ROW,
    col_index_to_letter,
    col_letter_to_index,
    format_qualified_ref,
    is_valid_cell_ref,
    normalize_cell_ref,
    parse_cell_ref,
    parse_range_ref,
    split_sheet_and_ref,
)

valid_cols = st.integers(min_value=1, max_value=MAX_COLUMN)
valid_rows = st.integers(min_value=1, max_value=MAX_ROW)
sheet_names = st.text(
    alphabet=st.characters(
        whitelist_categories=("Lu", "Ll", "Nd"), whitelist_characters=" _-'&"
    ),
    min_size=1,
    max_size=25,
).filter(lambda s: s.strip() == s and len(s) > 0)


@given(col=valid_cols)
def test_column_round_trip(col: int) -> None:
    letter = col_index_to_letter(col)
    assert letter.isascii()
    assert letter.isupper()
    assert 1 <= len(letter) <= 3
    assert col_letter_to_index(letter) == col
    assert col_letter_to_index(letter.lower()) == col


@given(col=valid_cols, row=valid_rows, abs_col=st.booleans(), abs_row=st.booleans())
def test_cell_ref_round_trip(col: int, row: int, abs_col: bool, abs_row: bool) -> None:
    letter = col_index_to_letter(col)
    raw = f"{'$' if abs_col else ''}{letter}{'$' if abs_row else ''}{row}"
    coord = parse_cell_ref(raw)
    assert coord.col == col
    assert coord.row == row
    assert coord.abs_col is abs_col
    assert coord.abs_row is abs_row
    assert coord.label == f"{letter}{row}"
    assert normalize_cell_ref(raw.lower()) == f"{letter}{row}"
    assert is_valid_cell_ref(raw)


@given(c1=valid_cols, r1=valid_rows, c2=valid_cols, r2=valid_rows)
def test_range_ref_normalization_invariants(c1: int, r1: int, c2: int, r2: int) -> None:
    raw = f"{col_index_to_letter(c1)}{r1}:{col_index_to_letter(c2)}{r2}"
    rng = parse_range_ref(raw)
    assert rng.min_col == min(c1, c2)
    assert rng.max_col == max(c1, c2)
    assert rng.min_row == min(r1, r2)
    assert rng.max_row == max(r1, r2)
    assert rng.cell_count() == (abs(r1 - r2) + 1) * (abs(c1 - c2) + 1)
    assert parse_range_ref(rng.label) == rng


@given(sheet=sheet_names, col=valid_cols, row=valid_rows)
def test_qualified_sheet_ref_round_trip(sheet: str, col: int, row: int) -> None:
    cell_ref = f"{col_index_to_letter(col)}{row}"
    qualified = format_qualified_ref(sheet, cell_ref)
    parsed_sheet, parsed_ref = split_sheet_and_ref(qualified)
    assert parsed_sheet == sheet
    assert parsed_ref == cell_ref


@pytest.mark.parametrize(
    "bad",
    [
        "",
        "0",
        "A0",
        "XFE1",  # 16385 > XFD
        "A1048577",  # > MAX_ROW
        "A1:B2:C3",
        "1A",
        "$$A1",
    ],
)
def test_invalid_refs_rejected(bad: str) -> None:
    assert not is_valid_cell_ref(bad)
    with pytest.raises(ValueError):
        parse_range_ref(bad)
