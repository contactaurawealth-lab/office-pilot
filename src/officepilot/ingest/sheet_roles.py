"""Shared statement-sheet role resolution and canonical row-label matching.

Used by mapper, validator, and slide compiler so all three agree on which
worksheet represents IS, BS, CF, and KPI_Summary and which row holds each line.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from dataclasses import dataclass

from openpyxl.worksheet.worksheet import Worksheet

REQUIRED_STATEMENT_ROLES: tuple[str, ...] = (
    "income_statement",
    "balance_sheet",
    "cash_flow",
)

ALL_ROLES: tuple[str, ...] = (
    "kpi_summary",
    "income_statement",
    "balance_sheet",
    "cash_flow",
)

SHEET_ROLE_ALIASES: dict[str, tuple[str, ...]] = {
    "kpi_summary": (
        "kpi_summary",
        "kpi summary",
        "kpis",
        "kpi dashboard",
        "executive summary",
        "summary",
    ),
    "income_statement": (
        "is",
        "income statement",
        "income_statement",
        "p&l",
        "pnl",
        "profit & loss",
        "profit and loss",
        "statement of operations",
        "statement of income",
    ),
    "balance_sheet": (
        "bs",
        "balance sheet",
        "balance_sheet",
        "statement of financial position",
    ),
    "cash_flow": (
        "cf",
        "cash flow",
        "cash_flow",
        "cash flow statement",
        "cash flows",
        "statement of cash flows",
    ),
}

EXACT_DEFAULT_SHEET_NAMES: dict[str, str] = {
    "kpi_summary": "KPI_Summary",
    "income_statement": "IS",
    "balance_sheet": "BS",
    "cash_flow": "CF",
}

ROW_LABEL_ALIASES: dict[str, tuple[str, ...]] = {
    "total_assets": ("total assets",),
    "total_liabilities": ("total liabilities",),
    "total_equity": (
        "total equity",
        "total shareholders' equity",
        "total shareholder equity",
        "total shareholders equity",
        "total stockholders' equity",
        "total stockholder equity",
        "total stockholders equity",
        "shareholders' equity",
        "shareholder equity",
        "stockholders' equity",
        "stockholder equity",
    ),
    "cash": (
        "cash & equivalents",
        "cash and equivalents",
        "cash & cash equivalents",
        "cash and cash equivalents",
        "cash",
    ),
    "ending_cash": (
        "ending cash",
        "cash at end of period",
        "closing cash",
        "cash, end of period",
        "cash and cash equivalents at end of period",
    ),
    "revenue": ("revenue", "total revenue", "net revenue", "sales", "total sales"),
    "gross_profit": ("gross profit",),
    "ebitda": ("ebitda", "adjusted ebitda"),
    "net_income": ("net income", "net profit", "profit after tax", "pat"),
    "gross_margin": ("gross margin %", "gross margin"),
    "ebitda_margin": ("ebitda margin %", "ebitda margin"),
    "cfo": (
        "operating cash flow (cfo)",
        "operating cash flow",
        "cash from operations",
        "net cash from operating activities",
        "cfo",
    ),
    "capex": ("capex", "capital expenditures", "capital expenditure"),
    "fcf": ("free cash flow", "fcf"),
}


def _normalize_label(text: str) -> str:
    collapsed = re.sub(r"\s+", " ", text.strip().lower())
    return collapsed.replace("\u2019", "'")


@dataclass(frozen=True, slots=True)
class StatementSheetResolution:
    """Result of resolving canonical statement roles to actual workbook sheet names."""

    sheets: dict[str, str]
    missing_required: tuple[str, ...]
    ambiguous: dict[str, tuple[str, ...]]
    guessed_roles: tuple[str, ...]


def resolve_statement_sheets(
    sheet_names: list[str] | tuple[str, ...],
    explicit_roles: Mapping[str, str] | None = None,
) -> StatementSheetResolution:
    """Resolve IS, BS, CF, and KPI_Summary roles using explicit mapping then aliases."""
    available = list(sheet_names)
    explicit = dict(explicit_roles or {})
    resolved: dict[str, str] = {}
    ambiguous: dict[str, tuple[str, ...]] = {}
    guessed: list[str] = []

    for role in ALL_ROLES:
        if role in explicit:
            chosen = explicit[role]
            if chosen in available:
                resolved[role] = chosen
            continue

        norm_aliases = {_normalize_label(a) for a in SHEET_ROLE_ALIASES[role]}
        matches = [name for name in available if _normalize_label(name) in norm_aliases]
        if len(matches) == 1:
            chosen = matches[0]
            resolved[role] = chosen
            if chosen != EXACT_DEFAULT_SHEET_NAMES[role]:
                guessed.append(role)
        elif len(matches) > 1:
            ambiguous[role] = tuple(matches)

    missing_required = tuple(
        role
        for role in REQUIRED_STATEMENT_ROLES
        if role not in resolved and role not in ambiguous
    )
    return StatementSheetResolution(
        sheets=resolved,
        missing_required=missing_required,
        ambiguous=ambiguous,
        guessed_roles=tuple(guessed),
    )


def find_row_by_role(
    ws: Worksheet,
    row_key: str,
    *,
    explicit_labels: Mapping[str, str] | None = None,
    extra_aliases: tuple[str, ...] = (),
) -> int | None:
    """Find a row index on ``ws`` matching explicit mapping or canonical aliases."""
    if explicit_labels and row_key in explicit_labels:
        target = _normalize_label(explicit_labels[row_key])
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=1).value
            if isinstance(val, str) and _normalize_label(val) == target:
                return row_idx
        return None

    aliases = ROW_LABEL_ALIASES.get(row_key, ()) + extra_aliases
    wanted = {_normalize_label(a) for a in aliases}
    if not wanted:
        return None
    for row_idx in range(1, ws.max_row + 1):
        val = ws.cell(row=row_idx, column=1).value
        if isinstance(val, str) and _normalize_label(val) in wanted:
            return row_idx
    return None
