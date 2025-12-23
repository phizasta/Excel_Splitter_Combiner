#!/usr/bin/env python3
"""
Generate a simple, linked financial statement template:
- Inputs (easy data entry)
- Income Statement
- Balance Sheet
- Cash Flow (Indirect)
- Ratios

Output: Financial_Tracking_Template.xlsx
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


OUTPUT_XLSX = "Financial_Tracking_Template.xlsx"
YEARS = 5


@dataclass(frozen=True)
class Styles:
    title: Font
    header: Font
    label: Font
    section: Font
    number: Font
    border: Border
    fill_header: PatternFill
    fill_section: PatternFill
    fill_input: PatternFill
    align_left: Alignment
    align_right: Alignment
    align_center: Alignment


def _styles() -> Styles:
    thin = Side(style="thin", color="D0D0D0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    return Styles(
        title=Font(bold=True, size=16, color="1F2937"),
        header=Font(bold=True, size=11, color="111827"),
        label=Font(bold=False, size=11, color="111827"),
        section=Font(bold=True, size=11, color="111827"),
        number=Font(bold=False, size=11, color="111827"),
        border=border,
        fill_header=PatternFill("solid", fgColor="E5E7EB"),  # gray-200
        fill_section=PatternFill("solid", fgColor="F3F4F6"),  # gray-100
        fill_input=PatternFill("solid", fgColor="FFF2CC"),  # light yellow
        align_left=Alignment(horizontal="left", vertical="center"),
        align_right=Alignment(horizontal="right", vertical="center"),
        align_center=Alignment(horizontal="center", vertical="center"),
    )


def _year_cols(n: int = YEARS) -> list[str]:
    # Start at column C
    start_idx = 3
    return [get_column_letter(start_idx + i) for i in range(n)]


def _set_col_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def _apply_row_style(ws, row: int, cols: Iterable[int], *, fill=None, font=None, border=None, align=None) -> None:
    for c in cols:
        cell = ws.cell(row=row, column=c)
        if fill is not None:
            cell.fill = fill
        if font is not None:
            cell.font = font
        if border is not None:
            cell.border = border
        if align is not None:
            cell.alignment = align


def _currency(ws, cell_addr: str) -> None:
    # Positive; negative in red with leading minus; zero as $0
    ws[cell_addr].number_format = '"$"#,##0;[Red]-"$"#,##0;"$"0'


def _percent(ws, cell_addr: str) -> None:
    ws[cell_addr].number_format = "0.0%"


def _number(ws, cell_addr: str) -> None:
    ws[cell_addr].number_format = "#,##0"


def _make_inputs_sheet(wb: Workbook, s: Styles) -> dict[str, int]:
    ws = wb.active
    ws.title = "Inputs"

    _set_col_widths(ws, {1: 36, 2: 26, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})

    ws["A1"] = "Company Financial Tracking Template"
    ws["A1"].font = s.title
    ws.merge_cells("A1:G1")

    ws["A2"] = "Company name"
    ws["A2"].font = s.header
    ws["B2"] = "(input)"
    ws["B2"].font = s.label
    ws["C2"] = "Your Company, Inc."
    ws["C2"].fill = s.fill_input
    ws["C2"].border = s.border

    ws["A3"] = "Notes"
    ws["A3"].font = s.header
    ws["B3"] = "Enter values only in yellow cells. All statements + ratios update automatically."
    ws.merge_cells("B3:G3")

    ws["A5"] = "Year"
    ws["A5"].font = s.header
    ws["A5"].fill = s.fill_header
    ws["A5"].border = s.border

    year_cols = _year_cols()
    for i, col in enumerate(year_cols, start=1):
        ws[f"{col}5"] = f"Year {i}"
        ws[f"{col}5"].font = s.header
        ws[f"{col}5"].fill = s.fill_header
        ws[f"{col}5"].border = s.border
        ws[f"{col}5"].alignment = s.align_center

    ws.freeze_panes = "C6"

    # Assumptions
    ws["A7"] = "Assumptions"
    ws["A7"].font = s.section
    ws["A7"].fill = s.fill_section
    ws.merge_cells("A7:G7")

    rows: dict[str, int] = {}

    def input_row(key: str, row: int, label: str, note: str, default=None, fmt: str | None = None) -> None:
        rows[key] = row
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = s.label
        ws[f"A{row}"].alignment = s.align_left
        ws[f"B{row}"] = note
        ws[f"B{row}"].font = s.label

        for col in year_cols:
            addr = f"{col}{row}"
            ws[addr] = default if default is not None else 0
            ws[addr].fill = s.fill_input
            ws[addr].border = s.border
            ws[addr].alignment = s.align_right
            if fmt == "percent":
                _percent(ws, addr)
            elif fmt == "currency":
                _currency(ws, addr)
            elif fmt == "number":
                _number(ws, addr)

    input_row(
        "tax_rate",
        8,
        "Tax rate",
        "Used for income tax calculation (per year)",
        0.21,
        fmt="percent",
    )

    # Beginning balances
    ws["A10"] = "Beginning balances (start of Year 1)"
    ws["A10"].font = s.section
    ws["A10"].fill = s.fill_section
    ws.merge_cells("A10:G10")

    def begin_row(key: str, row: int, label: str, note: str, default=0) -> None:
        rows[key] = row
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = s.label
        ws[f"B{row}"] = note
        # Put beginning balances in column C only; formulas pull this as the "start of Year 1"
        addr = f"C{row}"
        ws[addr] = default
        ws[addr].fill = s.fill_input
        ws[addr].border = s.border
        ws[addr].alignment = s.align_right
        _currency(ws, addr)
        for col in year_cols[1:]:
            ws[f"{col}{row}"] = ""

    begin_row("beg_cash", 11, "Beginning cash", "Cash on hand at start of Year 1", 0)
    begin_row("beg_ar", 12, "Beginning accounts receivable", "AR balance at start of Year 1", 0)
    begin_row("beg_inv", 13, "Beginning inventory", "Inventory balance at start of Year 1", 0)
    begin_row("beg_ap", 14, "Beginning accounts payable", "AP balance at start of Year 1", 0)
    begin_row("beg_ppe", 15, "Beginning net PPE", "Net property/plant/equipment at start of Year 1", 0)
    begin_row("beg_debt", 16, "Beginning long-term debt", "Debt outstanding at start of Year 1", 0)
    begin_row("beg_equity", 17, "Beginning equity", "Total equity at start of Year 1", 0)

    # Income statement inputs
    ws["A20"] = "Income Statement inputs (per year)"
    ws["A20"].font = s.section
    ws["A20"].fill = s.fill_section
    ws.merge_cells("A20:G20")

    input_row("revenue", 21, "Revenue", "Total sales", 0, fmt="currency")
    input_row("cogs", 22, "Cost of goods sold (COGS)", "Direct costs", 0, fmt="currency")
    input_row("rd", 23, "R&D expense", "Operating expense", 0, fmt="currency")
    input_row("sm", 24, "Sales & marketing expense", "Operating expense", 0, fmt="currency")
    input_row("ga", 25, "G&A expense", "Operating expense", 0, fmt="currency")
    input_row("da", 26, "Depreciation & amortization", "Non-cash expense; also reduces net PPE", 0, fmt="currency")
    input_row("other", 27, "Other income/(expense)", "Non-operating (positive or negative)", 0, fmt="currency")
    input_row("interest", 28, "Interest expense", "Financing cost", 0, fmt="currency")

    # Cash flow / financing inputs
    ws["A32"] = "Cash Flow / Balance Sheet drivers (per year)"
    ws["A32"].font = s.section
    ws["A32"].fill = s.fill_section
    ws.merge_cells("A32:G32")

    input_row("capex", 33, "Capex (cash outflow)", "Enter as a positive number (we treat as a cash use)", 0, fmt="currency")
    input_row("chg_ar", 34, "Change in accounts receivable", "Enter increase as positive (cash use), decrease negative", 0, fmt="currency")
    input_row("chg_inv", 35, "Change in inventory", "Enter increase as positive (cash use), decrease negative", 0, fmt="currency")
    input_row("chg_ap", 36, "Change in accounts payable", "Enter increase as positive (cash source), decrease negative", 0, fmt="currency")
    input_row("debt_net", 37, "Debt issued/(repaid)", "Positive = issued, negative = repaid", 0, fmt="currency")
    input_row("equity_issued", 38, "Equity issued", "Owner/investor contributions", 0, fmt="currency")
    input_row("dividends", 39, "Dividends paid", "Enter as a positive number (cash outflow)", 0, fmt="currency")

    # Light grid styling for the main input block
    for r in range(5, 40):
        for c in range(1, 8):
            cell = ws.cell(row=r, column=c)
            if cell.value is None:
                continue
            # Only add borders for the year columns and key labels.
            if c in {1, 3, 4, 5, 6, 7} and cell.border is None:
                cell.border = s.border

    return rows


def _link_year_headers(dst_ws, src_ws_name: str, src_row: int, s: Styles) -> list[str]:
    year_cols = _year_cols()
    dst_ws["A3"] = "Year"
    dst_ws["A3"].font = s.header
    dst_ws["A3"].fill = s.fill_header
    dst_ws["A3"].border = s.border
    for i, col in enumerate(year_cols, start=1):
        addr = f"{col}3"
        dst_ws[addr] = f"={src_ws_name}!{col}{src_row}"
        dst_ws[addr].font = s.header
        dst_ws[addr].fill = s.fill_header
        dst_ws[addr].border = s.border
        dst_ws[addr].alignment = s.align_center
    return year_cols


def _make_income_statement(wb: Workbook, s: Styles) -> dict[str, int]:
    ws = wb.create_sheet("Income Statement")
    _set_col_widths(ws, {1: 34, 2: 22, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})

    ws["A1"] = "Income Statement"
    ws["A1"].font = s.title
    ws.merge_cells("A1:G1")

    year_cols = _link_year_headers(ws, "Inputs", 5, s)
    ws.freeze_panes = "C4"

    rows: dict[str, int] = {}

    def label_row(key: str, row: int, label: str, note: str = "") -> None:
        rows[key] = row
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = s.label
        ws[f"A{row}"].alignment = s.align_left
        if note:
            ws[f"B{row}"] = note
            ws[f"B{row}"].font = s.label

    def formula_row(key: str, row: int, label: str, formulas: dict[str, str], *, bold=False, currency=True) -> None:
        label_row(key, row, label)
        for col in year_cols:
            addr = f"{col}{row}"
            ws[addr] = formulas[col]
            ws[addr].border = s.border
            ws[addr].alignment = s.align_right
            if currency:
                _currency(ws, addr)
            if bold:
                ws[addr].font = Font(bold=True, size=11, color="111827")

    label_row("revenue", 6, "Revenue")
    label_row("cogs", 7, "Cost of goods sold (COGS)")
    label_row("gross_profit", 8, "Gross profit", "Revenue - COGS")

    ws["A10"] = "Operating expenses"
    ws["A10"].font = s.section
    ws["A10"].fill = s.fill_section
    ws.merge_cells("A10:G10")

    label_row("rd", 11, "R&D")
    label_row("sm", 12, "Sales & marketing")
    label_row("ga", 13, "G&A")
    label_row("opex", 14, "Total operating expenses")

    label_row("ebitda", 16, "EBITDA", "Gross profit - OpEx")
    label_row("da", 17, "Depreciation & amortization")
    label_row("ebit", 18, "EBIT", "EBITDA - D&A")

    label_row("other", 20, "Other income/(expense)")
    label_row("interest", 21, "Interest expense")
    label_row("ebt", 22, "Earnings before tax (EBT)")
    label_row("tax", 23, "Income tax")
    label_row("net_income", 24, "Net income")

    for col in year_cols:
        ws[f"{col}6"] = f"=Inputs!{col}21"
        ws[f"{col}7"] = f"=Inputs!{col}22"
        ws[f"{col}8"] = f"={col}6-{col}7"

        ws[f"{col}11"] = f"=Inputs!{col}23"
        ws[f"{col}12"] = f"=Inputs!{col}24"
        ws[f"{col}13"] = f"=Inputs!{col}25"
        ws[f"{col}14"] = f"=SUM({col}11:{col}13)"

        ws[f"{col}16"] = f"={col}8-{col}14"
        ws[f"{col}17"] = f"=Inputs!{col}26"
        ws[f"{col}18"] = f"={col}16-{col}17"

        ws[f"{col}20"] = f"=Inputs!{col}27"
        ws[f"{col}21"] = f"=Inputs!{col}28"
        ws[f"{col}22"] = f"={col}18+{col}20-{col}21"
        ws[f"{col}23"] = f"=MAX(0,{col}22*Inputs!{col}8)"
        ws[f"{col}24"] = f"={col}22-{col}23"

    # Styling / formats
    money_rows = [6, 7, 8, 11, 12, 13, 14, 16, 17, 18, 20, 21, 22, 23, 24]
    for r in money_rows:
        for col in year_cols:
            addr = f"{col}{r}"
            ws[addr].border = s.border
            ws[addr].alignment = s.align_right
            _currency(ws, addr)

    # Bold subtotals
    for r in [8, 14, 16, 18, 22, 24]:
        for col in year_cols:
            ws[f"{col}{r}"].font = Font(bold=True, size=11, color="111827")
        ws[f"A{r}"].font = Font(bold=True, size=11, color="111827")

    return rows


def _make_cash_flow(wb: Workbook, s: Styles) -> dict[str, int]:
    ws = wb.create_sheet("Cash Flow")
    _set_col_widths(ws, {1: 34, 2: 28, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})

    ws["A1"] = "Cash Flow Statement (Indirect Method)"
    ws["A1"].font = s.title
    ws.merge_cells("A1:G1")

    year_cols = _link_year_headers(ws, "Inputs", 5, s)
    ws.freeze_panes = "C4"

    rows: dict[str, int] = {}

    def label_row(key: str, row: int, label: str, note: str = "") -> None:
        rows[key] = row
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = s.label
        ws[f"A{row}"].alignment = s.align_left
        if note:
            ws[f"B{row}"] = note
            ws[f"B{row}"].font = s.label

    ws["A5"] = "Cash flow from operating activities"
    ws["A5"].font = s.section
    ws["A5"].fill = s.fill_section
    ws.merge_cells("A5:G5")

    label_row("net_income", 6, "Net income")
    label_row("da", 7, "Add: Depreciation & amortization")
    label_row("chg_ar", 8, "Less: Increase in accounts receivable", "Uses Inputs change (increase positive)")
    label_row("chg_inv", 9, "Less: Increase in inventory", "Uses Inputs change (increase positive)")
    label_row("chg_ap", 10, "Add: Increase in accounts payable", "Uses Inputs change (increase positive)")
    label_row("cfo", 11, "Net cash from operating activities")

    ws["A13"] = "Cash flow from investing activities"
    ws["A13"].font = s.section
    ws["A13"].fill = s.fill_section
    ws.merge_cells("A13:G13")

    label_row("capex", 14, "Capital expenditures (Capex)", "Cash outflow (entered positive in Inputs)")
    label_row("cfi", 15, "Net cash from investing activities")

    ws["A17"] = "Cash flow from financing activities"
    ws["A17"].font = s.section
    ws["A17"].fill = s.fill_section
    ws.merge_cells("A17:G17")

    label_row("debt_net", 18, "Debt issued/(repaid)")
    label_row("equity_issued", 19, "Equity issued")
    label_row("dividends", 20, "Dividends paid", "Cash outflow (entered positive in Inputs)")
    label_row("cff", 21, "Net cash from financing activities")

    label_row("net_change", 23, "Net change in cash")
    label_row("beg_cash", 24, "Beginning cash")
    label_row("end_cash", 25, "Ending cash")

    for col in year_cols:
        ws[f"{col}6"] = f"='Income Statement'!{col}24"
        ws[f"{col}7"] = f"=Inputs!{col}26"
        ws[f"{col}8"] = f"=Inputs!{col}34"
        ws[f"{col}9"] = f"=Inputs!{col}35"
        ws[f"{col}10"] = f"=Inputs!{col}36"
        ws[f"{col}11"] = f"={col}6+{col}7-{col}8-{col}9+{col}10"

        ws[f"{col}14"] = f"=-Inputs!{col}33"
        ws[f"{col}15"] = f"={col}14"

        ws[f"{col}18"] = f"=Inputs!{col}37"
        ws[f"{col}19"] = f"=Inputs!{col}38"
        ws[f"{col}20"] = f"=-Inputs!{col}39"
        ws[f"{col}21"] = f"={col}18+{col}19+{col}20"

        ws[f"{col}23"] = f"={col}11+{col}15+{col}21"

    # Beginning cash is recursive; Year 1 starts from Inputs C11
    first_col = year_cols[0]
    ws[f"{first_col}24"] = "=Inputs!C11"
    for i in range(1, len(year_cols)):
        prev_col = year_cols[i - 1]
        col = year_cols[i]
        ws[f"{col}24"] = f"={prev_col}25"

    for col in year_cols:
        ws[f"{col}25"] = f"={col}24+{col}23"

    money_rows = [6, 7, 8, 9, 10, 11, 14, 15, 18, 19, 20, 21, 23, 24, 25]
    for r in money_rows:
        for col in year_cols:
            addr = f"{col}{r}"
            ws[addr].border = s.border
            ws[addr].alignment = s.align_right
            _currency(ws, addr)

    # Bold totals
    for r in [11, 15, 21, 23, 25]:
        ws[f"A{r}"].font = Font(bold=True, size=11, color="111827")
        for col in year_cols:
            ws[f"{col}{r}"].font = Font(bold=True, size=11, color="111827")

    return rows


def _make_balance_sheet(wb: Workbook, s: Styles) -> dict[str, int]:
    ws = wb.create_sheet("Balance Sheet")
    _set_col_widths(ws, {1: 34, 2: 28, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})

    ws["A1"] = "Balance Sheet"
    ws["A1"].font = s.title
    ws.merge_cells("A1:G1")

    year_cols = _link_year_headers(ws, "Inputs", 5, s)
    ws.freeze_panes = "C4"

    rows: dict[str, int] = {}

    def label_row(key: str, row: int, label: str, note: str = "") -> None:
        rows[key] = row
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = s.label
        ws[f"A{row}"].alignment = s.align_left
        if note:
            ws[f"B{row}"] = note
            ws[f"B{row}"].font = s.label

    ws["A5"] = "Assets"
    ws["A5"].font = s.section
    ws["A5"].fill = s.fill_section
    ws.merge_cells("A5:G5")

    label_row("cash", 6, "Cash", "Links from Cash Flow ending cash")
    label_row("ar", 7, "Accounts receivable", "Beginning AR + cumulative change")
    label_row("inv", 8, "Inventory", "Beginning inventory + cumulative change")
    label_row("tca", 9, "Total current assets")
    label_row("ppe", 11, "Net PPE", "Beginning net PPE + capex - D&A")
    label_row("ta", 12, "Total assets")

    ws["A14"] = "Liabilities"
    ws["A14"].font = s.section
    ws["A14"].fill = s.fill_section
    ws.merge_cells("A14:G14")

    label_row("ap", 15, "Accounts payable", "Beginning AP + cumulative change")
    label_row("debt", 16, "Long-term debt", "Beginning debt + net debt issued/(repaid)")
    label_row("tl", 17, "Total liabilities")

    ws["A19"] = "Equity"
    ws["A19"].font = s.section
    ws["A19"].fill = s.fill_section
    ws.merge_cells("A19:G19")

    label_row("eq", 20, "Total equity", "Beginning equity + equity issued + net income - dividends")
    label_row("tle", 21, "Total liabilities & equity")
    label_row("check", 23, "Balance check (Assets - Liabilities & Equity)", "Should be 0")

    # Cash from cash flow
    for col in year_cols:
        ws[f"{col}6"] = f"='Cash Flow'!{col}25"

    # AR/Inv/AP cumulative via recursion (Year 1 uses beginning + change)
    first = year_cols[0]
    ws[f"{first}7"] = "=Inputs!C12+Inputs!C34"
    ws[f"{first}8"] = "=Inputs!C13+Inputs!C35"
    ws[f"{first}15"] = "=Inputs!C14+Inputs!C36"

    for i in range(1, len(year_cols)):
        prev = year_cols[i - 1]
        col = year_cols[i]
        ws[f"{col}7"] = f"={prev}7+Inputs!{col}34"
        ws[f"{col}8"] = f"={prev}8+Inputs!{col}35"
        ws[f"{col}15"] = f"={prev}15+Inputs!{col}36"

    # Net PPE cumulative: prior + capex - D&A
    ws[f"{first}11"] = "=Inputs!C15+Inputs!C33-Inputs!C26"
    for i in range(1, len(year_cols)):
        prev = year_cols[i - 1]
        col = year_cols[i]
        ws[f"{col}11"] = f"={prev}11+Inputs!{col}33-Inputs!{col}26"

    # Debt cumulative: prior + net debt
    ws[f"{first}16"] = "=Inputs!C16+Inputs!C37"
    for i in range(1, len(year_cols)):
        prev = year_cols[i - 1]
        col = year_cols[i]
        ws[f"{col}16"] = f"={prev}16+Inputs!{col}37"

    # Equity cumulative: prior + equity issued + net income - dividends
    ws[f"{first}20"] = "=Inputs!C17+Inputs!C38+'Income Statement'!C24-Inputs!C39"
    for i in range(1, len(year_cols)):
        prev = year_cols[i - 1]
        col = year_cols[i]
        ws[f"{col}20"] = f"={prev}20+Inputs!{col}38+'Income Statement'!{col}24-Inputs!{col}39"

    # Totals
    for col in year_cols:
        ws[f"{col}9"] = f"=SUM({col}6:{col}8)"
        ws[f"{col}12"] = f"={col}9+{col}11"
        ws[f"{col}17"] = f"=SUM({col}15:{col}16)"
        ws[f"{col}21"] = f"={col}17+{col}20"
        ws[f"{col}23"] = f"={col}12-{col}21"

    # Styling / formats
    money_rows = [6, 7, 8, 9, 11, 12, 15, 16, 17, 20, 21, 23]
    for r in money_rows:
        for col in year_cols:
            addr = f"{col}{r}"
            ws[addr].border = s.border
            ws[addr].alignment = s.align_right
            _currency(ws, addr)

    # Bold totals
    for r in [9, 12, 17, 20, 21]:
        ws[f"A{r}"].font = Font(bold=True, size=11, color="111827")
        for col in year_cols:
            ws[f"{col}{r}"].font = Font(bold=True, size=11, color="111827")

    return rows


def _make_ratios(wb: Workbook, s: Styles) -> None:
    ws = wb.create_sheet("Ratios")
    _set_col_widths(ws, {1: 30, 2: 30, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})

    ws["A1"] = "Key Ratios"
    ws["A1"].font = s.title
    ws.merge_cells("A1:G1")

    year_cols = _link_year_headers(ws, "Inputs", 5, s)
    ws.freeze_panes = "C4"

    ws["A5"] = "Profitability"
    ws["A5"].font = s.section
    ws["A5"].fill = s.fill_section
    ws.merge_cells("A5:G5")

    items = [
        ("Gross margin", "=IFERROR('Income Statement'!{c}8/'Income Statement'!{c}6,0)", "percent"),
        ("EBITDA margin", "=IFERROR('Income Statement'!{c}16/'Income Statement'!{c}6,0)", "percent"),
        ("Operating margin (EBIT)", "=IFERROR('Income Statement'!{c}18/'Income Statement'!{c}6,0)", "percent"),
        ("Net margin", "=IFERROR('Income Statement'!{c}24/'Income Statement'!{c}6,0)", "percent"),
    ]

    ws["A11"] = "Liquidity & leverage"
    ws["A11"].font = s.section
    ws["A11"].fill = s.fill_section
    ws.merge_cells("A11:G11")

    items2 = [
        ("Current ratio", "=IFERROR('Balance Sheet'!{c}9/'Balance Sheet'!{c}15,0)", "number"),
        ("Quick ratio", "=IFERROR(('Balance Sheet'!{c}6+'Balance Sheet'!{c}7)/'Balance Sheet'!{c}15,0)", "number"),
        ("Debt / Equity", "=IFERROR('Balance Sheet'!{c}16/'Balance Sheet'!{c}20,0)", "number"),
        ("Interest coverage (EBIT/Interest)", "=IFERROR('Income Statement'!{c}18/'Income Statement'!{c}21,0)", "number"),
    ]

    ws["A18"] = "Returns"
    ws["A18"].font = s.section
    ws["A18"].fill = s.fill_section
    ws.merge_cells("A18:G18")

    # Beginning totals for Year 1 averages (from Inputs beginning balances)
    # Begin assets = beg cash + beg AR + beg inv + beg PPE
    ws["B19"] = "Notes: ROA/ROE use average balances (Year 1 averages begin vs end)."
    ws.merge_cells("B19:G19")

    roa_row = 20
    roe_row = 21
    ws[f"A{roa_row}"] = "ROA"
    ws[f"A{roe_row}"] = "ROE"

    for col in year_cols:
        # Average total assets
        if col == year_cols[0]:
            avg_assets = (
                "(("
                "Inputs!C11+Inputs!C12+Inputs!C13+Inputs!C15"
                ")+('Balance Sheet'!{c}12))/2"
            ).format(c=col)
            avg_equity = "((Inputs!C17)+('Balance Sheet'!{c}20))/2".format(c=col)
        else:
            prev = year_cols[year_cols.index(col) - 1]
            avg_assets = "(('Balance Sheet'!{p}12+'Balance Sheet'!{c}12))/2".format(p=prev, c=col)
            avg_equity = "(('Balance Sheet'!{p}20+'Balance Sheet'!{c}20))/2".format(p=prev, c=col)

        ws[f"{col}{roa_row}"] = f"=IFERROR('Income Statement'!{col}24/{avg_assets},0)"
        ws[f"{col}{roe_row}"] = f"=IFERROR('Income Statement'!{col}24/{avg_equity},0)"
        _percent(ws, f"{col}{roa_row}")
        _percent(ws, f"{col}{roe_row}")
        ws[f"{col}{roa_row}"].border = s.border
        ws[f"{col}{roe_row}"].border = s.border
        ws[f"{col}{roa_row}"].alignment = s.align_right
        ws[f"{col}{roe_row}"].alignment = s.align_right

    # Fill the two main tables
    start_row = 6
    r = start_row
    for name, formula_tpl, fmt in items:
        ws[f"A{r}"] = name
        for col in year_cols:
            addr = f"{col}{r}"
            ws[addr] = formula_tpl.format(c=col)
            ws[addr].border = s.border
            ws[addr].alignment = s.align_right
            if fmt == "percent":
                _percent(ws, addr)
            else:
                _number(ws, addr)
        r += 1

    start_row2 = 12
    r = start_row2
    for name, formula_tpl, fmt in items2:
        ws[f"A{r}"] = name
        for col in year_cols:
            addr = f"{col}{r}"
            ws[addr] = formula_tpl.format(c=col)
            ws[addr].border = s.border
            ws[addr].alignment = s.align_right
            _number(ws, addr)
        r += 1

    # Style left labels and headers
    for row in range(6, 22):
        ws[f"A{row}"].font = s.label
        ws[f"A{row}"].alignment = s.align_left


def build_template(out_path: Path) -> Path:
    s = _styles()
    wb = Workbook()

    _make_inputs_sheet(wb, s)
    _make_income_statement(wb, s)
    _make_balance_sheet(wb, s)
    _make_cash_flow(wb, s)
    _make_ratios(wb, s)

    # Put Inputs first
    wb._sheets = [wb["Inputs"], wb["Income Statement"], wb["Balance Sheet"], wb["Cash Flow"], wb["Ratios"]]

    wb.save(out_path)
    return out_path


def main() -> None:
    out_path = Path(__file__).with_name(OUTPUT_XLSX).resolve()
    build_template(out_path)
    print(f"Wrote: {out_path}")


if __name__ == "__main__":
    main()

