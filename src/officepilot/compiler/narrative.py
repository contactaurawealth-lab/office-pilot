"""Deterministic, humanized finance takeaways computed strictly from real workbook values."""

from __future__ import annotations

from collections.abc import Sequence

from officepilot.compiler.formatting import (
    format_financial_value,
    format_signed_percent,
    format_signed_pp_delta,
)
from officepilot.contracts.provenance import UnitScale


def build_scorecard_headline(
    *,
    period_label: str,
    revenue_m: float | None,
    yoy_growth: float | None,
    ebitda_margin: float | None,
    revenue_unit: UnitScale = UnitScale.UNKNOWN,
) -> str:
    """Build a crisp executive action headline strictly from extracted figures."""
    parts: list[str] = []
    if revenue_m is not None:
        rev_str = format_financial_value(revenue_m, revenue_unit)
        if yoy_growth is not None:
            parts.append(
                f"{period_label} revenue reached {rev_str} "
                f"({format_signed_percent(yoy_growth)} YoY)"
            )
        else:
            parts.append(f"{period_label} revenue reached {rev_str}")
    if ebitda_margin is not None:
        margin_txt = format_financial_value(ebitda_margin, UnitScale.PERCENT)
        parts.append(f"with {margin_txt} EBITDA margin")
    if parts:
        return " ".join(parts)
    return f"{period_label} Key Performance Indicator Summary"


def build_profitability_takeaways(
    *,
    periods: Sequence[str],
    gross_margins: Sequence[float],
    ebitda_margins: Sequence[float],
    revenues: Sequence[float],
    revenue_unit: UnitScale = UnitScale.UNKNOWN,
) -> list[str]:
    """Generate two concise period-delta bullets using exact workbook numbers."""
    bullets: list[str] = []
    if len(periods) >= 2 and len(revenues) == len(periods) and revenues[0] != 0:
        rev_delta = (revenues[-1] - revenues[0]) / abs(revenues[0])
        bullets.append(
            f"Revenue moved from {format_financial_value(revenues[0], revenue_unit)} "
            f"({periods[0]}) to {format_financial_value(revenues[-1], revenue_unit)} "
            f"({periods[-1]}), {format_signed_percent(rev_delta)}."
        )
    if (
        len(periods) >= 2
        and len(gross_margins) == len(periods)
        and len(ebitda_margins) == len(periods)
    ):
        gm_chg = gross_margins[-1] - gross_margins[0]
        em_chg = ebitda_margins[-1] - ebitda_margins[0]
        bullets.append(
            f"Gross margin shifted {format_signed_pp_delta(gm_chg)} and EBITDA margin shifted "
            f"{format_signed_pp_delta(em_chg)} over {periods[0]} to {periods[-1]}."
        )
    return bullets
