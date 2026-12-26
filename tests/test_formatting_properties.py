"""Hypothesis property-based tests for accounting number formatting and text sanitization."""

from __future__ import annotations

import math

import pytest
from hypothesis import given
from hypothesis import strategies as st

from officepilot.compiler.formatting import format_financial_value, sanitize_slide_text
from officepilot.contracts import UnitScale
from officepilot.exceptions import CompilerError

finite_floats = st.floats(
    min_value=-1e6,
    max_value=1e6,
    allow_nan=False,
    allow_infinity=False,
)


@given(val=finite_floats)
def test_usd_millions_accounting_parens_and_suffix(val: float) -> None:
    out = format_financial_value(val, UnitScale.USD_MILLIONS)
    assert out.endswith("M") or out.endswith("M)")
    rounded = round(abs(val), 1)
    if rounded == 0.0:
        assert out == "$0.0M"
    elif val < 0:
        assert out.startswith("($") and out.endswith("M)")
    else:
        assert out.startswith("$") and out.endswith("M")


@given(val=finite_floats)
def test_usd_thousands_accounting_parens_and_suffix(val: float) -> None:
    out = format_financial_value(val, UnitScale.USD_THOUSANDS)
    rounded = round(abs(val), 1)
    if rounded == 0.0:
        assert out == "$0.0K"
    elif val < 0:
        assert out.startswith("($") and out.endswith("K)")
    else:
        assert out.startswith("$") and out.endswith("K")


@given(val=st.floats(min_value=-5.0, max_value=5.0, allow_nan=False, allow_infinity=False))
def test_percent_ratio_formatting(val: float) -> None:
    out = format_financial_value(val, UnitScale.PERCENT)
    assert out.endswith("%")
    if round(abs(val) * 100.0, 1) == 0.0:
        assert out == "0.0%"
    elif val < 0:
        assert out.startswith("-")


@given(val=st.floats(min_value=-100.0, max_value=100.0, allow_nan=False, allow_infinity=False))
def test_multiple_ratio_formatting(val: float) -> None:
    out = format_financial_value(val, UnitScale.RATIO)
    assert out.endswith("x")


@pytest.mark.parametrize("bad", [None, "123", "N/A", True, False, math.nan, math.inf, -math.inf])
def test_non_numeric_and_non_finite_rejected(bad: object) -> None:
    with pytest.raises(CompilerError):
        format_financial_value(bad, UnitScale.USD_MILLIONS)  # type: ignore[arg-type]


def test_exact_expected_examples() -> None:
    assert format_financial_value(142.5, UnitScale.USD_MILLIONS) == "$142.5M"
    assert format_financial_value(-12.3, UnitScale.USD_MILLIONS) == "($12.3M)"
    assert format_financial_value(450.0, UnitScale.USD_THOUSANDS) == "$450.0K"
    assert format_financial_value(-45.2, UnitScale.USD_THOUSANDS) == "($45.2K)"
    assert format_financial_value(1250.0, UnitScale.USD_RAW) == "$1,250.00"
    assert format_financial_value(0.248, UnitScale.PERCENT) == "24.8%"
    assert format_financial_value(2.4, UnitScale.RATIO) == "2.4x"
    assert format_financial_value(-0.001, UnitScale.USD_MILLIONS) == "$0.0M"


def test_sanitize_slide_text_strips_controls_and_caps_length() -> None:
    assert sanitize_slide_text("Rev\x00enue\x07") == "Revenue"
    long_text = "A" * 600
    capped = sanitize_slide_text(long_text, max_length=100)
    assert len(capped) == 100
    assert capped.endswith("...")
