"""Deterministic accounting number formatting and untrusted slide text sanitization."""

from __future__ import annotations

import math
import re

from officepilot.contracts.provenance import ScalarValue, UnitScale
from officepilot.exceptions import CompilerError

_CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
MAX_SLIDE_TEXT_LENGTH = 500


def sanitize_slide_text(text: str, *, max_length: int = MAX_SLIDE_TEXT_LENGTH) -> str:
    """Strip control characters/null bytes and cap excessive cell strings."""
    cleaned = _CONTROL_CHAR_RE.sub("", text).replace("\r\n", "\n").replace("\r", " ").strip()
    if max_length > 0 and len(cleaned) > max_length:
        if max_length <= 3:
            return cleaned[:max_length]
        return cleaned[: max_length - 3].rstrip() + "..."
    return cleaned


def _require_numeric(value: ScalarValue, *, context: str = "") -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        detail = f" ({context})" if context else ""
        raise CompilerError(
            f"Expected numeric financial value{detail}, got {value!r} ({type(value).__name__})."
        )
    fval = float(value)
    if math.isnan(fval) or math.isinf(fval):
        detail = f" ({context})" if context else ""
        raise CompilerError(f"Non-finite numeric value{detail}: {value!r}.")
    return fval


def _neg_paren(text: str, is_negative: bool) -> str:
    return f"({text})" if is_negative else text


def format_financial_value(
    value: ScalarValue,
    unit_scale: UnitScale,
    *,
    context: str = "",
) -> str:
    """Format a validated numeric value with accounting conventions.

    Raises CompilerError on None, booleans, strings, NaN, or Inf rather than
    silently rendering $0.0M.
    """
    num = _require_numeric(value, context=context)
    is_neg = num < 0
    abs_num = abs(num)

    # Normalize tiny negative floating residue that rounds to zero.
    if unit_scale == UnitScale.USD_MILLIONS:
        rounded = round(abs_num, 1)
        if rounded == 0.0:
            return "$0.0M"
        return _neg_paren(f"${rounded:,.1f}M", is_neg)

    if unit_scale == UnitScale.USD_THOUSANDS:
        rounded = round(abs_num, 1)
        if rounded == 0.0:
            return "$0.0K"
        return _neg_paren(f"${rounded:,.1f}K", is_neg)

    if unit_scale == UnitScale.USD_RAW:
        rounded = round(abs_num, 2)
        if rounded == 0.0:
            return "$0.00"
        return _neg_paren(f"${rounded:,.2f}", is_neg)

    if unit_scale == UnitScale.PERCENT:
        pct = round(abs_num * 100.0, 1)
        if pct == 0.0:
            return "0.0%"
        return f"-{pct:.1f}%" if is_neg else f"{pct:.1f}%"

    if unit_scale == UnitScale.RATIO:
        rounded = round(abs_num, 1)
        if rounded == 0.0:
            return "0.0x"
        return f"-{rounded:.1f}x" if is_neg else f"{rounded:.1f}x"

    if unit_scale == UnitScale.COUNT:
        rounded_int = round(num)
        return f"{rounded_int:,}"

    # UNKNOWN fallback: compact numeric with accounting parens for negatives.
    rounded = round(abs_num, 2)
    if rounded == 0.0:
        return "0.00"
    return _neg_paren(f"{rounded:,.2f}", is_neg)


def format_signed_pp_delta(delta_ratio: float) -> str:
    """Format a percentage-point delta from decimal ratios (e.g. 0.03 -> '+3.0 pp')."""
    pp = round(delta_ratio * 100.0, 1)
    if pp == 0.0:
        return "0.0 pp"
    return f"{pp:+.1f} pp"


def format_signed_percent(ratio: float) -> str:
    """Format a signed relative percentage change (e.g. 0.25 -> '+25.0%')."""
    pct = round(ratio * 100.0, 1)
    if pct == 0.0:
        return "0.0%"
    return f"{pct:+.1f}%"
