"""Deterministic generator for OfficePilot 3-statement sample workbooks.

Outputs:
  - samples/acme_q3_2026_clean.xlsx  (reconciled, 0 blockers)
  - samples/acme_q3_2026_broken.xlsx (6 deliberate flaws for validator tests)

Deliberate flaws injected into ``acme_q3_2026_broken.xlsx``:
  1. Balance Sheet imbalance (+4.5M in Q3 2026): BS!E9 PP&E changed 86.0 -> 90.5; BS!E20 check = 4.5
  2. Stale XML cached value (+2.0M): IS!E7 keeps formula ``=E5-E6`` (true 85.0), cached <v> = 87.0
  3. Hardcoded override in formula row: IS!E14 (Q3 2026 EBITDA) replaced with literal 34.8
  4. Excel formula error: IS!E20 (Q3 2026 EBITDA Margin %) set to ``=1/0`` with cached #DIV/0!
  5. External workbook link: KPI_Summary!B15 set to ``=[ExternalBudget2026.xlsx]Sheet1!B4``
  6. CF-to-BS cash tie-out break (-1.2M): CF!E11 Financing CF changed -4.0 -> -5.2 (End Cash 69.8)
"""

from __future__ import annotations

import os
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from defusedxml import ElementTree as DefusedET
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.worksheet import Worksheet

SAMPLES_DIR = Path(__file__).resolve().parent
PACKAGED_SAMPLES_DIR = SAMPLES_DIR.parent / "src" / "officepilot" / "samples"
PERIODS = ("Q3 2025", "Q1 2026", "Q2 2026", "Q3 2026")
PERIOD_COLS = ("B", "C", "D", "E")

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ET.register_namespace("", _NS_MAIN)
ET.register_namespace("r", _NS_REL)

_HEADER_FILL = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1A1D21")
_SUBTITLE_FONT = Font(name="Calibri", size=9, italic=True, color="525866")
_LABEL_FONT = Font(name="Calibri", size=10, color="1A1D21")
_TOTAL_FONT = Font(name="Calibri", size=10, bold=True, color="1A1D21")
_INPUT_FONT = Font(name="Calibri", size=10, color="0000FF")
_LINK_FONT = Font(name="Calibri", size=10, color="008000")

_USD_FMT = "$#,##0.0;($#,##0.0);-"
_PCT_FMT = "0.0%"

CachedValue = float | int | str
CacheMap = dict[str, dict[str, CachedValue]]


def _style_header_row(ws: Worksheet, row: int, headers: tuple[str, ...]) -> None:
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=text)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = Alignment(horizontal="left" if idx == 1 else "right")


def _write_title_block(ws: Worksheet, title: str, subtitle: str) -> None:
    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = _TITLE_FONT
    sub_cell = ws.cell(row=2, column=1, value=subtitle)
    sub_cell.font = _SUBTITLE_FONT


def _build_workbook(*, broken: bool) -> tuple[Workbook, CacheMap]:
    wb = Workbook()
    ws_kpi = wb.active
    if ws_kpi is None:
        raise RuntimeError("openpyxl created a workbook with no active worksheet.")
    ws_kpi.title = "KPI_Summary"
    ws_is = wb.create_sheet("IS")
    ws_bs = wb.create_sheet("BS")
    ws_cf = wb.create_sheet("CF")

    # Exact input arrays ordered across Q3 2025, Q1 2026, Q2 2026, Q3 2026 ($M)
    rev = [100.0, 108.0, 115.0, 125.0]
    cogs = [35.0, 36.72, 37.95, 40.0]
    rnd = [18.0, 19.0, 20.0, 21.0]
    sm = [22.0, 23.0, 24.0, 25.0]
    ga = [9.0, 9.28, 9.05, 9.0]
    da = [4.0, 4.2, 4.5, 4.8]
    interest = [2.0, 2.0, 2.0, 2.0]
    tax = [3.5, 4.5, 5.5, 7.0]

    cash = [40.0, 47.7, 57.7, 71.0]
    ar = [20.0, 22.0, 24.0, 26.0]
    inv = [10.0, 11.0, 12.0, 13.0]
    ppe = [80.0, 81.8, 83.8, 90.5 if broken else 86.0]
    ap = [15.0, 16.0, 17.5, 19.0]
    st_debt = [5.0, 3.0, 3.0, 3.0]
    lt_debt = [40.0, 40.0, 37.0, 33.0]
    common_stock = [50.0, 50.0, 50.0, 50.0]
    retained_earnings = [40.0, 53.5, 70.0, 91.0]

    delta_wc = [-1.5, -2.0, -1.5, -1.5]
    capex = [5.0, 6.0, 6.5, 7.0]
    financing_cf = [-3.0, -2.0, -3.0, -5.2 if broken else -4.0]
    beg_cash = [35.0, 40.0, 47.7, 57.7]

    cache: CacheMap = {"KPI_Summary": {}, "IS": {}, "BS": {}, "CF": {}}

    # --- IS (Income Statement) ---
    _write_title_block(
        ws_is,
        "Acme Corp — Income Statement ($M)",
        "Unit: USD Millions ($M) | Unaudited Management Model",
    )
    _style_header_row(ws_is, 4, ("Line Item", *PERIODS))

    is_rows: list[tuple[int, str, list[float], str, bool]] = [
        (5, "Revenue", rev, _USD_FMT, False),
        (6, "COGS", cogs, _USD_FMT, False),
        (8, "R&D", rnd, _USD_FMT, False),
        (9, "S&M", sm, _USD_FMT, False),
        (10, "G&A", ga, _USD_FMT, False),
        (13, "D&A", da, _USD_FMT, False),
        (15, "Interest Expense", interest, _USD_FMT, False),
        (17, "Tax Expense", tax, _USD_FMT, False),
    ]
    for row_idx, label, values, num_fmt, _ in is_rows:
        ws_is.cell(row=row_idx, column=1, value=label).font = _LABEL_FONT
        for col_idx, val in enumerate(values, start=2):
            c = ws_is.cell(row=row_idx, column=col_idx, value=val)
            c.font = _INPUT_FONT
            c.number_format = num_fmt

    formula_labels = {
        7: ("Gross Profit", True, _USD_FMT),
        11: ("Total OpEx", True, _USD_FMT),
        12: ("Operating Income (EBIT)", True, _USD_FMT),
        14: ("EBITDA", True, _USD_FMT),
        16: ("Income Before Tax", False, _USD_FMT),
        18: ("Net Income", True, _USD_FMT),
        19: ("Gross Margin %", False, _PCT_FMT),
        20: ("EBITDA Margin %", False, _PCT_FMT),
    }
    for row_idx, (label, is_bold, _) in formula_labels.items():
        ws_is.cell(row=row_idx, column=1, value=label).font = (
            _TOTAL_FONT if is_bold else _LABEL_FONT
        )

    net_incomes: list[float] = []
    for i, col in enumerate(PERIOD_COLS):
        col_idx = i + 2
        gp = round(rev[i] - cogs[i], 6)
        opex = round(rnd[i] + sm[i] + ga[i], 6)
        ebit = round(gp - opex, 6)
        ebitda = round(ebit + da[i], 6)
        ebt = round(ebit - interest[i], 6)
        ni = round(ebt - tax[i], 6)
        gm = gp / rev[i]
        ebitda_m = ebitda / rev[i]
        net_incomes.append(ni)

        gp_cache = round(gp + 2.0, 6) if (broken and col == "E") else gp
        c_gp = ws_is.cell(row=7, column=col_idx, value=f"={col}5-{col}6")
        c_gp.font = _TOTAL_FONT
        c_gp.number_format = _USD_FMT
        cache["IS"][f"{col}7"] = gp_cache

        c_opex = ws_is.cell(row=11, column=col_idx, value=f"=SUM({col}8:{col}10)")
        c_opex.font = _TOTAL_FONT
        c_opex.number_format = _USD_FMT
        cache["IS"][f"{col}11"] = opex

        c_ebit = ws_is.cell(row=12, column=col_idx, value=f"={col}7-{col}11")
        c_ebit.font = _TOTAL_FONT
        c_ebit.number_format = _USD_FMT
        cache["IS"][f"{col}12"] = ebit

        if broken and col == "E":
            c_ebitda = ws_is.cell(row=14, column=col_idx, value=ebitda)
            c_ebitda.font = _INPUT_FONT
        else:
            c_ebitda = ws_is.cell(row=14, column=col_idx, value=f"={col}12+{col}13")
            c_ebitda.font = _TOTAL_FONT
            cache["IS"][f"{col}14"] = ebitda
        c_ebitda.number_format = _USD_FMT

        c_ebt = ws_is.cell(row=16, column=col_idx, value=f"={col}12-{col}15")
        c_ebt.font = _LABEL_FONT
        c_ebt.number_format = _USD_FMT
        cache["IS"][f"{col}16"] = ebt

        c_ni = ws_is.cell(row=18, column=col_idx, value=f"={col}16-{col}17")
        c_ni.font = _TOTAL_FONT
        c_ni.number_format = _USD_FMT
        cache["IS"][f"{col}18"] = ni

        c_gm = ws_is.cell(row=19, column=col_idx, value=f"={col}7/{col}5")
        c_gm.font = _LABEL_FONT
        c_gm.number_format = _PCT_FMT
        cache["IS"][f"{col}19"] = round(gm, 8)

        if broken and col == "E":
            c_em = ws_is.cell(row=20, column=col_idx, value="=1/0")
            cache["IS"][f"{col}20"] = "#DIV/0!"
        else:
            c_em = ws_is.cell(row=20, column=col_idx, value=f"={col}14/{col}5")
            cache["IS"][f"{col}20"] = round(ebitda_m, 8)
        c_em.font = _LABEL_FONT
        c_em.number_format = _PCT_FMT

    # --- BS (Balance Sheet) ---
    _write_title_block(
        ws_bs,
        "Acme Corp — Balance Sheet ($M)",
        "Unit: USD Millions ($M) | Unaudited Management Model",
    )
    _style_header_row(ws_bs, 4, ("Line Item", *PERIODS))

    bs_inputs: list[tuple[int, str, list[float]]] = [
        (5, "Cash & Equivalents", cash),
        (6, "Accounts Receivable", ar),
        (7, "Inventory", inv),
        (9, "PP&E, net", ppe),
        (12, "Accounts Payable", ap),
        (13, "Short-Term Debt", st_debt),
        (15, "Long-Term Debt", lt_debt),
        (17, "Common Stock", common_stock),
        (18, "Retained Earnings", retained_earnings),
    ]
    for row_idx, label, values in bs_inputs:
        ws_bs.cell(row=row_idx, column=1, value=label).font = _LABEL_FONT
        for col_idx, val in enumerate(values, start=2):
            c = ws_bs.cell(row=row_idx, column=col_idx, value=val)
            c.font = _INPUT_FONT
            c.number_format = _USD_FMT

    for row_idx, label in (
        (8, "Total Current Assets"),
        (10, "Total Assets"),
        (14, "Total Current Liabilities"),
        (16, "Total Liabilities"),
        (19, "Total Equity"),
        (20, "Balance Check"),
    ):
        ws_bs.cell(row=row_idx, column=1, value=label).font = _TOTAL_FONT

    for i, col in enumerate(PERIOD_COLS):
        col_idx = i + 2
        cur_assets = round(cash[i] + ar[i] + inv[i], 6)
        tot_assets = round(cur_assets + ppe[i], 6)
        cur_liab = round(ap[i] + st_debt[i], 6)
        tot_liab = round(cur_liab + lt_debt[i], 6)
        tot_eq = round(common_stock[i] + retained_earnings[i], 6)
        check = round(tot_assets - (tot_liab + tot_eq), 6)

        specs = (
            (8, f"=SUM({col}5:{col}7)", cur_assets),
            (10, f"={col}8+{col}9", tot_assets),
            (14, f"=SUM({col}12:{col}13)", cur_liab),
            (16, f"={col}14+{col}15", tot_liab),
            (19, f"=SUM({col}17:{col}18)", tot_eq),
            (20, f"={col}10-({col}16+{col}19)", check),
        )
        for row_idx, formula, val in specs:
            c = ws_bs.cell(row=row_idx, column=col_idx, value=formula)
            c.font = _TOTAL_FONT
            c.number_format = _USD_FMT
            cache["BS"][f"{col}{row_idx}"] = val

    # --- CF (Cash Flow Statement) ---
    _write_title_block(
        ws_cf,
        "Acme Corp — Cash Flow Statement ($M)",
        "Unit: USD Millions ($M) | Unaudited Management Model",
    )
    _style_header_row(ws_cf, 4, ("Line Item", *PERIODS))

    for row_idx, label, bold in (
        (5, "Net Income", False),
        (6, "D&A", False),
        (7, "Change in Working Capital", False),
        (8, "Operating Cash Flow (CFO)", True),
        (9, "CapEx", False),
        (10, "Free Cash Flow", True),
        (11, "Financing Cash Flow", False),
        (12, "Net Change in Cash", True),
        (13, "Beginning Cash", False),
        (14, "Ending Cash", True),
    ):
        ws_cf.cell(row=row_idx, column=1, value=label).font = _TOTAL_FONT if bold else _LABEL_FONT

    end_cashes: list[float] = []
    for i, col in enumerate(PERIOD_COLS):
        col_idx = i + 2
        ni = net_incomes[i]
        cfo = round(ni + da[i] + delta_wc[i], 6)
        fcf = round(cfo - capex[i], 6)
        net_chg = round(fcf + financing_cf[i], 6)
        end_c = round(beg_cash[i] + net_chg, 6)
        end_cashes.append(end_c)

        c_ni = ws_cf.cell(row=5, column=col_idx, value=f"=IS!{col}18")
        c_ni.font = _LINK_FONT
        c_ni.number_format = _USD_FMT
        cache["CF"][f"{col}5"] = ni

        c_da = ws_cf.cell(row=6, column=col_idx, value=f"=IS!{col}13")
        c_da.font = _LINK_FONT
        c_da.number_format = _USD_FMT
        cache["CF"][f"{col}6"] = da[i]

        c_wc = ws_cf.cell(row=7, column=col_idx, value=delta_wc[i])
        c_wc.font = _INPUT_FONT
        c_wc.number_format = _USD_FMT

        c_cfo = ws_cf.cell(row=8, column=col_idx, value=f"=SUM({col}5:{col}7)")
        c_cfo.font = _TOTAL_FONT
        c_cfo.number_format = _USD_FMT
        cache["CF"][f"{col}8"] = cfo

        c_cap = ws_cf.cell(row=9, column=col_idx, value=capex[i])
        c_cap.font = _INPUT_FONT
        c_cap.number_format = _USD_FMT

        c_fcf = ws_cf.cell(row=10, column=col_idx, value=f"={col}8-{col}9")
        c_fcf.font = _TOTAL_FONT
        c_fcf.number_format = _USD_FMT
        cache["CF"][f"{col}10"] = fcf

        c_fin = ws_cf.cell(row=11, column=col_idx, value=financing_cf[i])
        c_fin.font = _INPUT_FONT
        c_fin.number_format = _USD_FMT

        c_chg = ws_cf.cell(row=12, column=col_idx, value=f"={col}10+{col}11")
        c_chg.font = _TOTAL_FONT
        c_chg.number_format = _USD_FMT
        cache["CF"][f"{col}12"] = net_chg

        c_beg = ws_cf.cell(row=13, column=col_idx, value=beg_cash[i])
        c_beg.font = _INPUT_FONT
        c_beg.number_format = _USD_FMT

        c_end = ws_cf.cell(row=14, column=col_idx, value=f"={col}13+{col}12")
        c_end.font = _TOTAL_FONT
        c_end.number_format = _USD_FMT
        cache["CF"][f"{col}14"] = end_c

    # --- KPI_Summary ---
    _write_title_block(
        ws_kpi,
        "Acme Corp — Q3 2026 KPI Summary",
        "Linked to IS, BS, and CF | Unit: USD Millions ($M) unless labeled %",
    )
    _style_header_row(ws_kpi, 4, ("KPI", "Q3 2026", "Unit", "Source Reference"))

    q3_gp = round(rev[3] - cogs[3], 6)
    q3_ebitda = round((q3_gp - (rnd[3] + sm[3] + ga[3])) + da[3], 6)
    q3_net_debt = round(st_debt[3] + lt_debt[3] - cash[3], 6)

    kpi_rows: list[tuple[int, str, str, str, str, str, CachedValue]] = [
        (5, "Revenue", "=IS!E5", "$M", "IS!E5", _USD_FMT, rev[3]),
        (
            6,
            "YoY Revenue Growth %",
            "=(IS!E5-IS!B5)/IS!B5",
            "%",
            "IS!E5 vs IS!B5",
            _PCT_FMT,
            round((rev[3] - rev[0]) / rev[0], 8),
        ),
        (7, "Gross Margin %", "=IS!E19", "%", "IS!E19", _PCT_FMT, round(q3_gp / rev[3], 8)),
        (8, "EBITDA", "=IS!E14", "$M", "IS!E14", _USD_FMT, q3_ebitda),
        (
            9,
            "EBITDA Margin %",
            "=IS!E20",
            "%",
            "IS!E20",
            _PCT_FMT,
            "#DIV/0!" if broken else round(q3_ebitda / rev[3], 8),
        ),
        (10, "Net Income", "=IS!E18", "$M", "IS!E18", _USD_FMT, net_incomes[3]),
        (11, "Free Cash Flow", "=CF!E10", "$M", "CF!E10", _USD_FMT, round(
            net_incomes[3] + da[3] + delta_wc[3] - capex[3], 6
        )),
        (12, "Cash & Equivalents", "=BS!E5", "$M", "BS!E5", _USD_FMT, cash[3]),
        (
            13,
            "Net Debt",
            "=BS!E13+BS!E15-BS!E5",
            "$M",
            "BS!E13+BS!E15-BS!E5",
            _USD_FMT,
            q3_net_debt,
        ),
    ]
    named_map = {
        5: "KPI_REV_Q3",
        6: "KPI_REV_YOY_Q3",
        7: "KPI_GM_Q3",
        8: "KPI_EBITDA_Q3",
        9: "KPI_EBITDA_MARGIN_Q3",
        10: "KPI_NI_Q3",
        11: "KPI_FCF_Q3",
        12: "KPI_CASH_Q3",
        13: "KPI_NET_DEBT_Q3",
    }

    for row_idx, label, formula, unit, source, num_fmt, cached in kpi_rows:
        ws_kpi.cell(row=row_idx, column=1, value=label).font = _LABEL_FONT
        val_cell = ws_kpi.cell(row=row_idx, column=2, value=formula)
        val_cell.font = _LINK_FONT
        val_cell.number_format = num_fmt
        ws_kpi.cell(row=row_idx, column=3, value=unit).font = _LABEL_FONT
        ws_kpi.cell(row=row_idx, column=4, value=source).font = _LABEL_FONT
        cache["KPI_Summary"][f"B{row_idx}"] = cached
        wb.defined_names.add(
            DefinedName(name=named_map[row_idx], attr_text=f"KPI_Summary!$B${row_idx}")
        )

    if broken:
        ws_kpi.cell(row=15, column=1, value="External Budget Reference").font = _LABEL_FONT
        ext_cell = ws_kpi.cell(
            row=15, column=2, value="=[ExternalBudget2026.xlsx]Sheet1!B4"
        )
        ext_cell.number_format = _USD_FMT
        ws_kpi.cell(row=15, column=3, value="$M").font = _LABEL_FONT
        ws_kpi.cell(row=15, column=4, value="External workbook").font = _LABEL_FONT
        cache["KPI_Summary"]["B15"] = 122.0

    # Set clean column widths
    for ws in (ws_kpi, ws_is, ws_bs, ws_cf):
        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 15
        ws.column_dimensions["C"].width = 15
        ws.column_dimensions["D"].width = 22
        ws.column_dimensions["E"].width = 15

    return wb, cache


def _inject_cached_values(xlsx_path: Path, cache: CacheMap) -> None:
    """Populate exact XML ``<v>`` cached values for formula cells in an .xlsx archive."""
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = DefusedET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = DefusedET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

        rid_to_target: dict[str, str] = {}
        for rel in rels_xml:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rid and target:
                normalized = target.lstrip("/")
                if not normalized.startswith("xl/"):
                    normalized = f"xl/{normalized}"
                rid_to_target[rid] = normalized

        target_to_sheet: dict[str, str] = {}
        for sheet_el in wb_xml.findall(f".//{{{_NS_MAIN}}}sheet"):
            name = sheet_el.attrib.get("name", "")
            rid = sheet_el.attrib.get(f"{{{_NS_REL}}}id", "")
            if name in cache and rid in rid_to_target:
                target_to_sheet[rid_to_target[rid]] = name

        fd, tmp_name = tempfile.mkstemp(
            suffix=".xlsx", dir=xlsx_path.parent, prefix=f".{xlsx_path.stem}_"
        )
        os.close(fd)
        tmp_path = Path(tmp_name)
        try:
            with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    sheet_name = target_to_sheet.get(item.filename)
                    if sheet_name is not None:
                        data = _patch_sheet_xml(data, cache[sheet_name])
                    zout.writestr(item, data)
            os.replace(tmp_path, xlsx_path)
        except Exception:
            tmp_path.unlink(missing_ok=True)
            raise


def _patch_sheet_xml(xml_bytes: bytes, sheet_cache: dict[str, CachedValue]) -> bytes:
    # DefusedET parses untrusted XML safely; serialize with stdlib ET after copying nodes.
    root = DefusedET.fromstring(xml_bytes)
    cell_tag = f"{{{_NS_MAIN}}}c"
    val_tag = f"{{{_NS_MAIN}}}v"
    for cell_el in root.findall(f".//{cell_tag}"):
        ref = cell_el.attrib.get("r", "")
        if ref not in sheet_cache:
            continue
        cached = sheet_cache[ref]
        v_el = cell_el.find(val_tag)
        if v_el is None:
            v_el = ET.SubElement(cell_el, val_tag)
        if isinstance(cached, str) and cached.startswith("#"):
            cell_el.attrib["t"] = "e"
            v_el.text = cached
        elif isinstance(cached, str):
            cell_el.attrib["t"] = "str"
            v_el.text = cached
        else:
            cell_el.attrib.pop("t", None)
            v_el.text = str(cached)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def generate_sample(output_path: Path, *, broken: bool) -> Path:
    """Write a deterministic sample workbook with populated XML cached values."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb, cache = _build_workbook(broken=broken)
    wb.save(output_path)
    _inject_cached_values(output_path, cache)
    return output_path


def main() -> None:
    for target_dir in (SAMPLES_DIR, PACKAGED_SAMPLES_DIR):
        clean_path = generate_sample(target_dir / "acme_q3_2026_clean.xlsx", broken=False)
        broken_path = generate_sample(target_dir / "acme_q3_2026_broken.xlsx", broken=True)
        print(f"Generated: {clean_path}")
        print(f"Generated: {broken_path}")


if __name__ == "__main__":
    main()
