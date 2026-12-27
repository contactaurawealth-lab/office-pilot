"""Explicit currency, scale, and percent-format detection (never assumes USD millions)."""

from __future__ import annotations

import re
from dataclasses import dataclass

from openpyxl.worksheet.worksheet import Worksheet

from officepilot.contracts.provenance import Currency, Scale, UnitScale

_CURRENCY_PATTERNS: tuple[tuple[Currency, re.Pattern[str]], ...] = (
    (Currency.INR, re.compile(r"(?:₹|\bINR\b|\bRs\.?\b|\bRupees?\b)", re.IGNORECASE)),
    (Currency.EUR, re.compile(r"(?:€|\bEUR\b|\bEuros?\b)", re.IGNORECASE)),
    (Currency.USD, re.compile(r"(?:\$|\bUSD\b|\bUS\s+Dollars?\b)", re.IGNORECASE)),
)

_SCALE_PATTERNS: tuple[tuple[Scale, re.Pattern[str]], ...] = (
    (Scale.CRORES, re.compile(r"(?:\bcrores?\b|\bcr\b)", re.IGNORECASE)),
    (Scale.LAKHS, re.compile(r"(?:\blakhs?\b|\blacs?\b|₹\s*L\b|\bINR\s*L\b)", re.IGNORECASE)),
    (Scale.MILLIONS, re.compile(r"(?:\bmillions?\b|\$M\b|€M\b|₹M\b|\bin\s+M\b|\bmn\b)", re.I)),
    (Scale.THOUSANDS, re.compile(r"(?:\bthousands?\b|\$K\b|€K\b|₹K\b|\bin\s+K\b)", re.I)),
)

_UNIT_MAP: dict[tuple[Currency, Scale], UnitScale] = {
    (Currency.USD, Scale.MILLIONS): UnitScale.USD_MILLIONS,
    (Currency.USD, Scale.THOUSANDS): UnitScale.USD_THOUSANDS,
    (Currency.USD, Scale.RAW): UnitScale.USD_RAW,
    (Currency.INR, Scale.CRORES): UnitScale.INR_CRORES,
    (Currency.INR, Scale.LAKHS): UnitScale.INR_LAKHS,
    (Currency.INR, Scale.MILLIONS): UnitScale.INR_MILLIONS,
    (Currency.INR, Scale.THOUSANDS): UnitScale.INR_THOUSANDS,
    (Currency.INR, Scale.RAW): UnitScale.INR_RAW,
    (Currency.EUR, Scale.MILLIONS): UnitScale.EUR_MILLIONS,
    (Currency.EUR, Scale.THOUSANDS): UnitScale.EUR_THOUSANDS,
    (Currency.EUR, Scale.RAW): UnitScale.EUR_RAW,
}

_REVERSE_UNIT_MAP: dict[UnitScale, tuple[Currency, Scale]] = {v: k for k, v in _UNIT_MAP.items()}

_CURRENCY_SYMBOL: dict[Currency, str] = {
    Currency.USD: "$",
    Currency.INR: "₹",
    Currency.EUR: "€",
    Currency.UNKNOWN: "",
}

_SCALE_SUFFIX: dict[Scale, str] = {
    Scale.RAW: "",
    Scale.THOUSANDS: "K",
    Scale.LAKHS: "L",
    Scale.MILLIONS: "M",
    Scale.CRORES: "Cr",
    Scale.UNKNOWN: "",
}


@dataclass(frozen=True, slots=True)
class DetectedUnit:
    """Explicit currency/scale extracted from worksheet headers or number formats."""

    currency: Currency
    scale: Scale
    unit_scale: UnitScale
    ambiguous: bool
    evidence: tuple[str, ...]

    @property
    def is_explicit(self) -> bool:
        return (
            not self.ambiguous
            and self.currency != Currency.UNKNOWN
            and self.scale != Scale.UNKNOWN
            and self.unit_scale != UnitScale.UNKNOWN
        )


def unit_scale_from_currency_scale(currency: Currency, scale: Scale) -> UnitScale:
    return _UNIT_MAP.get((currency, scale), UnitScale.UNKNOWN)


def currency_and_scale_of(unit_scale: UnitScale) -> tuple[Currency, Scale]:
    return _REVERSE_UNIT_MAP.get(unit_scale, (Currency.UNKNOWN, Scale.UNKNOWN))


def format_unit_label(currency: Currency, scale: Scale) -> str:
    """Short editorial unit tag such as '$M', '₹ Cr', '€K'."""
    sym = _CURRENCY_SYMBOL[currency]
    suf = _SCALE_SUFFIX[scale]
    if sym == "₹" and suf in ("L", "Cr"):
        return f"₹ {suf}"
    if sym or suf:
        return f"{sym}{suf}"
    return "Units"


def currency_symbol(currency: Currency) -> str:
    return _CURRENCY_SYMBOL[currency]


def chart_number_format(unit_scale: UnitScale) -> str:
    """Return an OOXML chart number format matching the explicit currency/scale."""
    if unit_scale == UnitScale.PERCENT:
        return "0.0%"
    if unit_scale == UnitScale.RATIO:
        return "0.0\"x\""
    cur, _ = currency_and_scale_of(unit_scale)
    sym = _CURRENCY_SYMBOL.get(cur, "")
    if sym:
        return f'{sym}#,##0.0;({sym}#,##0.0);"-"'
    return '#,##0.0;(#,##0.0);"-"'


def detect_currency_scale_in_text(text: str) -> tuple[set[Currency], set[Scale]]:
    currencies = {cur for cur, pat in _CURRENCY_PATTERNS if pat.search(text)}
    scales = {sc for sc, pat in _SCALE_PATTERNS if pat.search(text)}
    return currencies, scales


def detect_sheet_unit(ws: Worksheet, *, max_rows: int = 5, max_cols: int = 8) -> DetectedUnit:
    """Inspect title/subtitle/header rows for explicit currency and scale declarations."""
    currencies: set[Currency] = set()
    scales: set[Scale] = set()
    evidence: list[str] = []

    for row_idx in range(1, min(ws.max_row, max_rows) + 1):
        for col_idx in range(1, min(ws.max_column, max_cols) + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if not isinstance(val, str) or not val.strip():
                continue
            found_c, found_s = detect_currency_scale_in_text(val)
            if found_c or found_s:
                currencies.update(found_c)
                scales.update(found_s)
                evidence.append(val.strip()[:80])

    # Fallback: check cell number formats for explicit currency symbols if header lacks one.
    if not currencies:
        for row_idx in range(1, min(ws.max_row, 25) + 1):
            for col_idx in range(2, min(ws.max_column, 12) + 1):
                fmt = ws.cell(row=row_idx, column=col_idx).number_format or ""
                if "₹" in fmt or "INR" in fmt.upper():
                    currencies.add(Currency.INR)
                elif "€" in fmt or "EUR" in fmt.upper():
                    currencies.add(Currency.EUR)
                elif "$" in fmt or "USD" in fmt.upper():
                    currencies.add(Currency.USD)

    ambiguous = len(currencies) > 1 or len(scales) > 1
    currency = next(iter(currencies)) if len(currencies) == 1 else Currency.UNKNOWN
    scale = next(iter(scales)) if len(scales) == 1 else Scale.UNKNOWN
    unit_scale = (
        UnitScale.UNKNOWN if ambiguous else unit_scale_from_currency_scale(currency, scale)
    )
    return DetectedUnit(
        currency=currency,
        scale=scale,
        unit_scale=unit_scale,
        ambiguous=ambiguous,
        evidence=tuple(evidence[:5]),
    )


def detect_workbook_unit(
    worksheets: list[Worksheet],
    *,
    explicit_currency: Currency | None = None,
    explicit_scale: Scale | None = None,
) -> DetectedUnit:
    """Resolve a single unambiguous workbook currency and scale across statements."""
    if explicit_currency is not None and explicit_scale is not None:
        if explicit_currency == Currency.UNKNOWN or explicit_scale == Scale.UNKNOWN:
            return DetectedUnit(
                currency=explicit_currency,
                scale=explicit_scale,
                unit_scale=UnitScale.UNKNOWN,
                ambiguous=True,
                evidence=("explicit mapping incomplete",),
            )
        return DetectedUnit(
            currency=explicit_currency,
            scale=explicit_scale,
            unit_scale=unit_scale_from_currency_scale(explicit_currency, explicit_scale),
            ambiguous=False,
            evidence=("explicit mapping",),
        )

    all_c: set[Currency] = set()
    all_s: set[Scale] = set()
    ev: list[str] = []
    for ws in worksheets:
        det = detect_sheet_unit(ws)
        if det.currency != Currency.UNKNOWN:
            all_c.add(det.currency)
        if det.scale != Scale.UNKNOWN:
            all_s.add(det.scale)
        if det.ambiguous:
            # Propagate conflict even when single sheet differs internally.
            cur_list, sc_list = detect_currency_scale_in_text(" ".join(det.evidence))
            all_c.update(cur_list)
            all_s.update(sc_list)
        ev.extend(det.evidence)

    if explicit_currency is not None and explicit_currency != Currency.UNKNOWN:
        all_c = {explicit_currency}
    if explicit_scale is not None and explicit_scale != Scale.UNKNOWN:
        all_s = {explicit_scale}

    ambiguous = len(all_c) > 1 or len(all_s) > 1
    currency = next(iter(all_c)) if len(all_c) == 1 else Currency.UNKNOWN
    scale = next(iter(all_s)) if len(all_s) == 1 else Scale.UNKNOWN
    unit_scale = (
        UnitScale.UNKNOWN if ambiguous else unit_scale_from_currency_scale(currency, scale)
    )
    return DetectedUnit(
        currency=currency,
        scale=scale,
        unit_scale=unit_scale,
        ambiguous=ambiguous,
        evidence=tuple(ev[:5]),
    )
