"""Build Supermarket_Sales_Dashboard.xlsx from the raw and cleaned CSV files.

Calculations are Excel formulas (SUMIFS, COUNTIFS, INDEX/MATCH ...), so the dashboard
recalculates when the dropdown filters or the data change.
"""
import json
import math
import os
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / "build"
OUT = Path(os.environ.get("DASH_OUT", ROOT / "Supermarket_Sales_Dashboard.xlsx"))
START = json.loads(os.environ.get("DASH_FILTERS", "{}"))  # preview helper: initial dropdown values
LAST = 5000  # named ranges run to this row so appended data is picked up

NAVY, BLUE, TEAL, ORANGE, GREY, LIGHT = "1F3864", "2E75B6", "1B998B", "F4A259", "7F7F7F", "F2F6FC"
PALETTE = [NAVY, BLUE, TEAL, ORANGE, "8E7DBE", "C0504D", "9BBB59", "A6A6A6"]
FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=16, bold=True, color=NAVY)
F_SECTION = Font(name=FONT, size=11, bold=True, color=NAVY)
F_NOTE = Font(name=FONT, size=9, italic=True, color=GREY)
F_INPUT = Font(name=FONT, size=10, color="0000FF")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_BAND = PatternFill("solid", fgColor=LIGHT)
THIN = Side(style="thin", color="D0D7E2")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RUPEE = '"₹"#,##0'
NUM = "#,##0"

COLS = ["Order ID", "Order Date", "Customer ID", "Customer Name", "Gender", "Product ID", "Product Name",
        "Category", "Sub-Category", "Quantity", "Unit Price", "Sales", "Cost", "Profit", "Region", "State",
        "Payment Mode"]
CALC = ["Year", "Month No", "Month", "Profit Margin %", "Customer Segment", "Validation",
        "First Order Flag", "Customer Orders"]
ALL_COLS = COLS + CALC
COL = {name: L(i + 1) for i, name in enumerate(ALL_COLS)}
NAMES = {"d_Order": "Order ID", "d_Cust": "Customer ID", "d_Gender": "Gender", "d_Product": "Product Name",
         "d_Category": "Category", "d_Sub": "Sub-Category", "d_Qty": "Quantity", "d_Price": "Unit Price",
         "d_Sales": "Sales", "d_Cost": "Cost", "d_Profit": "Profit", "d_Region": "Region",
         "d_State": "State", "d_Pay": "Payment Mode", "d_Year": "Year", "d_MonthNo": "Month No",
         "d_YM": "Month", "d_Segment": "Customer Segment", "d_Check": "Validation",
         "d_First": "First Order Flag", "d_CustOrders": "Customer Orders"}
FILT = ("d_Region,crit_Region,d_Category,crit_Category,d_Year,crit_Year,d_Pay,crit_Pay")
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def style_range(ws, ref, font=None, fill=None, fmt=None, border=None, align=None):
    for row in ws[ref]:
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if fmt:
                cell.number_format = fmt
            if border:
                cell.border = border
            if align:
                cell.alignment = align


def header(ws, row, col, labels, widths=None):
    for i, label in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=label)
        c.font, c.fill, c.border = F_HEAD, FILL_HEAD, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def put(ws, row, col, value, fmt=None, bold=False, align=None, font=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font or (F_BOLD if bold else F_BASE)
    c.border = BOX
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = Alignment(horizontal=align)
    return c


# ----------------------------------------------------------------------------- data sheets
def write_raw(wb, raw: pd.DataFrame) -> None:
    ws = wb.create_sheet("Raw_Data")
    header(ws, 1, 1, COLS)
    for r, rec in enumerate(raw[COLS].itertuples(index=False), start=2):
        for c, v in enumerate(rec, start=1):
            if v is None or (isinstance(v, float) and math.isnan(v)):
                continue
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = F_BASE
            if isinstance(v, __import__("datetime").datetime):
                cell.number_format = "dd-mmm-yyyy"
    for i, w in enumerate([12, 13, 11, 20, 9, 10, 26, 22, 20, 9, 10, 10, 10, 10, 10, 16, 14], 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{L(len(COLS))}{len(raw) + 1}"
    ws.sheet_properties.tabColor = "A6A6A6"


def write_clean(wb, df: pd.DataFrame, seg_high: str, seg_mid: str) -> int:
    ws = wb.create_sheet("Cleaned_Data")
    header(ws, 1, 1, ALL_COLS)
    n = len(df)
    for r, rec in enumerate(df[COLS].itertuples(index=False), start=2):
        for c, v in enumerate(rec, start=1):
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            elif hasattr(v, "item"):
                v = v.item()
            ws.cell(row=r, column=c, value=v)
        b, c_, j, k, l_, m, nn = (COL[x] for x in ["Order Date", "Customer ID", "Quantity", "Unit Price",
                                                   "Sales", "Cost", "Profit"])
        formulas = {
            "Year": f"=YEAR({b}{r})",
            "Month No": f"=MONTH({b}{r})",
            "Month": f'=TEXT({b}{r},"yyyy-mm")',
            "Profit Margin %": f"=IF({l_}{r}=0,0,{nn}{r}/{l_}{r})",
            "Customer Segment": (f'=IF(SUMIFS(d_Sales,d_Cust,{c_}{r})>={seg_high},"High Value",'
                                 f'IF(SUMIFS(d_Sales,d_Cust,{c_}{r})>={seg_mid},"Mid Value","Low Value"))'),
            "Validation": (f'=IF(AND(ABS({j}{r}*{k}{r}-{l_}{r})<=0.01,ABS({l_}{r}-{m}{r}-{nn}{r})<=0.01,'
                           f'{l_}{r}>0),"OK","Check")'),
            "First Order Flag": f"=IF(COUNTIF(${c_}$2:{c_}{r},{c_}{r})=1,1,0)",
            "Customer Orders": f"=COUNTIF(d_Cust,{c_}{r})",
        }
        for name, f in formulas.items():
            ws[f"{COL[name]}{r}"] = f
    fmts = {"Order Date": "dd-mmm-yyyy", "Unit Price": "#,##0.00", "Sales": "#,##0.00", "Cost": "#,##0.00",
            "Profit": "#,##0.00", "Profit Margin %": "0.0%"}
    for name in ALL_COLS:
        for r in range(2, n + 2):
            cell = ws[f"{COL[name]}{r}"]
            cell.font = F_BASE
            if name in fmts:
                cell.number_format = fmts[name]
    tab = Table(displayName="SalesData", ref=f"A1:{L(len(ALL_COLS))}{n + 1}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)
    for i, w in enumerate([12, 13, 11, 20, 9, 10, 26, 22, 20, 9, 10, 11, 11, 11, 10, 16, 14,
                           7, 9, 10, 10, 15, 11, 11, 11], 1):
        ws.column_dimensions[L(i)].width = w
    for name in ALL_COLS:
        ws[f"{COL[name]}1"].font = F_HEAD
        ws[f"{COL[name]}1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = TEAL
    return n


# ----------------------------------------------------------------------------- Pivot_Analysis
class Layout:
    """Remember where each block was written so charts and insights can point at it."""

    def __init__(self) -> None:
        self.at = {}


def build_analysis(wb, df, lay: Layout, seg_hi: float, seg_mid: float) -> None:
    ws = wb.create_sheet("Pivot_Analysis")
    ws.sheet_properties.tabColor = BLUE
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for i in range(2, 13):
        ws.column_dimensions[L(i)].width = 15
    ws.column_dimensions["B"].width = 38
    ws["B1"], ws["B1"].font = "Pivot Analysis & Calculations", F_TITLE
    ws["B2"] = ("Sections C-N are live formulas that follow the Dashboard filters. The PivotTables "
                "(columns P onward) summarise the full dataset and are refreshed with Data > Refresh All.")
    ws["B2"].font = F_NOTE

    def section(row: int, text: str) -> None:
        ws.cell(row=row, column=2, value=text).font = F_SECTION

    # A. criteria -------------------------------------------------------------------------
    section(4, "A. Filter criteria (read from the Dashboard dropdowns)")
    header(ws, 5, 2, ["Filter", "Selected", "SUMIFS criterion"])
    crit = [("Region", "sel_Region", 'IF(sel_Region="All","*",sel_Region)', "crit_Region"),
            ("Category", "sel_Category", 'IF(sel_Category="All","*",sel_Category)', "crit_Category"),
            ("Year", "sel_Year", 'IF(sel_Year="All",">0","="&sel_Year)', "crit_Year"),
            ("Payment Mode", "sel_Pay", 'IF(sel_Pay="All","*",sel_Pay)', "crit_Pay")]
    for i, (label, sel, formula, name) in enumerate(crit):
        r = 6 + i
        put(ws, r, 2, label)
        put(ws, r, 3, f"={sel}")
        put(ws, r, 4, f"={formula}")
        wb.defined_names[name] = DefinedName(name, attr_text=f"Pivot_Analysis!$D${r}")
    ws["B10"] = '"All" becomes the wildcard * (text fields) or >0 (Year), so every SUMIFS below keeps all rows.'
    ws["B10"].font = F_NOTE

    section(12, "B. Customer segment thresholds (input assumptions - edit the blue cells)")
    header(ws, 13, 2, ["Segment rule", "Lifetime sales (₹)"])
    put(ws, 14, 2, "High Value: lifetime sales at or above")
    put(ws, 14, 3, seg_hi, NUM, font=F_INPUT)
    put(ws, 15, 2, "Mid Value: lifetime sales at or above")
    put(ws, 15, 3, seg_mid, NUM, font=F_INPUT)
    ws["B16"] = "Set at about the 80th and 40th percentile of customer lifetime sales; below Mid = Low Value."
    ws["B16"].font = F_NOTE
    wb.defined_names["seg_High"] = DefinedName("seg_High", attr_text="Pivot_Analysis!$C$14")
    wb.defined_names["seg_Mid"] = DefinedName("seg_Mid", attr_text="Pivot_Analysis!$C$15")

    S = lambda key_rng, key: f"SUMIFS(d_Sales,{key_rng},{key},{FILT})"
    r = 18

    # C. monthly (chart) -----------------------------------------------------------------
    section(r, "C. Monthly sales by year (Dashboard line chart)")
    years = sorted(df["Order Date"].dt.year.unique())
    header(ws, r + 1, 2, ["Month", "Month No"] + [""] * len(years))
    for i, y in enumerate(years):
        c = ws.cell(row=r + 1, column=4 + i, value=int(y))
        c.number_format = '0" Sales (₹)"'
    lay.at["monthly"] = (r + 2, r + 13, 2, 4)
    for m in range(12):
        rr = r + 2 + m
        put(ws, rr, 2, MONTHS[m])
        put(ws, rr, 3, m + 1, "0")
        for i, y in enumerate(years):
            hc = f"{L(4 + i)}${r + 1}"
            f = (f'=IF(OR(sel_Year="All",sel_Year={hc}),SUMIFS(d_Sales,d_MonthNo,$C{rr},d_Year,{hc},'
                 f"d_Region,crit_Region,d_Category,crit_Category,d_Pay,crit_Pay),NA())")
            put(ws, rr, 4 + i, f, NUM)
    from openpyxl.formatting.rule import FormulaRule
    ws.conditional_formatting.add(f"D{r + 2}:{L(3 + len(years))}{r + 13}",
                                  FormulaRule(formula=[f"ISNA(D{r + 2})"], font=Font(color="BFBFBF")))
    ws.cell(row=r + 14, column=2, value="A value of N/A means the year is hidden by the Year filter, so the chart skips it.").font = F_NOTE
    r += 17

    # D. monthly detail --------------------------------------------------------------------
    section(r, "D. Monthly detail - sales, profit, orders, quantity (selected filters)")
    header(ws, r + 1, 2, ["Month (yyyy-mm)", "Sales (₹)", "Profit (₹)", "Orders", "Quantity", "Avg Order Value (₹)"])
    yms = sorted(df["Order Date"].dt.strftime("%Y-%m").unique())
    lay.at["detail"] = (r + 2, r + 1 + len(yms))
    for i, ym in enumerate(yms):
        rr = r + 2 + i
        put(ws, rr, 2, ym)
        put(ws, rr, 3, f"=SUMIFS(d_Sales,d_YM,$B{rr},{FILT})", NUM)
        put(ws, rr, 4, f"=SUMIFS(d_Profit,d_YM,$B{rr},{FILT})", NUM)
        put(ws, rr, 5, f"=COUNTIFS(d_YM,$B{rr},{FILT})", NUM)
        put(ws, rr, 6, f"=SUMIFS(d_Qty,d_YM,$B{rr},{FILT})", NUM)
        put(ws, rr, 7, f"=IFERROR(C{rr}/E{rr},0)", NUM)
    r += len(yms) + 4

    # E. yearly ---------------------------------------------------------------------------------
    section(r, "E. Yearly summary")
    header(ws, r + 1, 2, ["Year", "Sales (₹)", "Profit (₹)", "Orders", "Quantity", "Profit Margin", "Sales Growth"])
    lay.at["yearly"] = (r + 2, r + 1 + len(years))
    for i, y in enumerate(years):
        rr = r + 2 + i
        put(ws, rr, 2, int(y), "0")
        put(ws, rr, 3, S("d_Year", f"$B{rr}"), NUM).value = "=" + S("d_Year", f"$B{rr}")
        put(ws, rr, 4, f"=SUMIFS(d_Profit,d_Year,$B{rr},{FILT})", NUM)
        put(ws, rr, 5, f"=COUNTIFS(d_Year,$B{rr},{FILT})", NUM)
        put(ws, rr, 6, f"=SUMIFS(d_Qty,d_Year,$B{rr},{FILT})", NUM)
        put(ws, rr, 7, f"=IFERROR(D{rr}/C{rr},0)", "0.0%")
        put(ws, rr, 8, "" if i == 0 else f'=IFERROR(C{rr}/C{rr - 1}-1,"")', "0.0%")
    r += len(years) + 4

    # generic dimension block --------------------------------------------------------------
    def dimension(title, key, rng, items, extra_cols=True, name=None):
        nonlocal r
        section(r, title)
        head = [key, "Sales (₹)", "Profit (₹)", "Profit Margin", "Orders", "Quantity", "Avg Qty / Order",
                "Share of Sales"]
        if not extra_cols:
            head = [key, "Sales (₹)", "Profit (₹)", "Orders", "Share of Sales", "Avg Order Value (₹)"]
        header(ws, r + 1, 2, head)
        first, last = r + 2, r + 1 + len(items)
        for i, item in enumerate(items):
            rr = first + i
            put(ws, rr, 2, item)
            put(ws, rr, 3, f"=SUMIFS(d_Sales,{rng},$B{rr},{FILT})", NUM)
            put(ws, rr, 4, f"=SUMIFS(d_Profit,{rng},$B{rr},{FILT})", NUM)
            if extra_cols:
                put(ws, rr, 5, f"=IFERROR(D{rr}/C{rr},0)", "0.0%")
                put(ws, rr, 6, f"=COUNTIFS({rng},$B{rr},{FILT})", NUM)
                put(ws, rr, 7, f"=SUMIFS(d_Qty,{rng},$B{rr},{FILT})", NUM)
                put(ws, rr, 8, f"=IFERROR(G{rr}/F{rr},0)", "0.0")
                put(ws, rr, 9, f"=IFERROR(C{rr}/SUM($C${first}:$C${last}),0)", "0.0%")
            else:
                put(ws, rr, 5, f"=COUNTIFS({rng},$B{rr},{FILT})", NUM)
                put(ws, rr, 6, f"=IFERROR(C{rr}/SUM($C${first}:$C${last}),0)", "0.0%")
                put(ws, rr, 7, f"=IFERROR(C{rr}/E{rr},0)", NUM)
        if name:
            lay.at[name] = (first, last)
        r = last + 3

    order = lambda col: list(df.groupby(col)["Sales"].sum().sort_values(ascending=False).index)
    dimension("F. Sales & profit by category", "Category", "d_Category", order("Category"), name="category")
    dimension("G. Sales & profit by region", "Region", "d_Region", order("Region"), name="region")
    dimension("H. Sales by payment mode", "Payment Mode", "d_Pay", order("Payment Mode"), False, "payment")
    dimension("I. Sales by customer gender", "Gender", "d_Gender", order("Gender"), False, "gender")
    dimension("J. Customer segment analysis (selected filters)", "Customer Segment", "d_Segment",
              ["High Value", "Mid Value", "Low Value"], False, "segment")

    # K. sub-category ------------------------------------------------------------------------------
    section(r, "K. Sales & profit by sub-category")
    header(ws, r + 1, 2, ["Sub-Category", "Category", "Sales (₹)", "Profit (₹)", "Profit Margin", "Orders"])
    subs = (df.groupby(["Sub-Category", "Category"])["Sales"].sum().reset_index()
            .sort_values("Sales", ascending=False))
    first = r + 2
    for i, (sub, cat) in enumerate(zip(subs["Sub-Category"], subs["Category"])):
        rr = first + i
        put(ws, rr, 2, sub)
        put(ws, rr, 3, cat)
        put(ws, rr, 4, f"=SUMIFS(d_Sales,d_Sub,$B{rr},{FILT})", NUM)
        put(ws, rr, 5, f"=SUMIFS(d_Profit,d_Sub,$B{rr},{FILT})", NUM)
        put(ws, rr, 6, f"=IFERROR(E{rr}/D{rr},0)", "0.0%")
        put(ws, rr, 7, f"=COUNTIFS(d_Sub,$B{rr},{FILT})", NUM)
    lay.at["sub"] = (first, first + len(subs) - 1)
    r = first + len(subs) + 2

    # L. customer behaviour (unfiltered) -------------------------------------------------------
    section(r, "L. Customer purchasing patterns (all data, not affected by filters)")
    header(ws, r + 1, 2, ["Customer Segment", "Customers", "Orders", "Sales (₹)", "Orders per Customer",
                          "Avg Lifetime Spend (₹)", "Share of Customers"])
    first = r + 2
    for i, seg in enumerate(["High Value", "Mid Value", "Low Value"]):
        rr = first + i
        put(ws, rr, 2, seg)
        put(ws, rr, 3, f"=SUMIFS(d_First,d_Segment,$B{rr})", NUM)
        put(ws, rr, 4, f"=COUNTIFS(d_Segment,$B{rr})", NUM)
        put(ws, rr, 5, f"=SUMIFS(d_Sales,d_Segment,$B{rr})", NUM)
        put(ws, rr, 6, f"=IFERROR(D{rr}/C{rr},0)", "0.0")
        put(ws, rr, 7, f"=IFERROR(E{rr}/C{rr},0)", NUM)
        put(ws, rr, 8, f"=IFERROR(C{rr}/SUM($C${first}:$C${first + 2}),0)", "0.0%")
    rr = first + 3
    put(ws, rr, 2, "Repeat customers (2+ orders)", bold=True)
    put(ws, rr, 3, '=SUMIFS(d_First,d_CustOrders,">1")', NUM)
    put(ws, rr, 4, "")
    put(ws, rr, 5, "")
    put(ws, rr, 6, "")
    put(ws, rr, 7, "")
    put(ws, rr, 8, f"=IFERROR(C{rr}/SUM(C{first}:C{first + 2}),0)", "0.0%")
    lay.at["behaviour"] = (first, first + 3)
    r = first + 6

    # M. product master -----------------------------------------------------------------------------
    section(r, "M. Product performance (selected filters) - helper columns I:K rank the products")
    header(ws, r + 1, 2, ["Product", "Category", "Sales (₹)", "Profit (₹)", "Profit Margin", "Quantity",
                          "Sales rank key", "Profit rank key", "Margin rank key"])
    prods = df.groupby(["Product Name", "Category"])["Sales"].sum().reset_index().sort_values("Product Name")
    first, last = r + 2, r + 1 + len(prods)
    for i, (p, c) in enumerate(zip(prods["Product Name"], prods["Category"])):
        rr = first + i
        put(ws, rr, 2, p)
        put(ws, rr, 3, c)
        put(ws, rr, 4, f"=SUMIFS(d_Sales,d_Product,$B{rr},{FILT})", NUM)
        put(ws, rr, 5, f"=SUMIFS(d_Profit,d_Product,$B{rr},{FILT})", NUM)
        put(ws, rr, 6, f"=IFERROR(E{rr}/D{rr},0)", "0.0%")
        put(ws, rr, 7, f"=SUMIFS(d_Qty,d_Product,$B{rr},{FILT})", NUM)
        for col, f in [(8, f"=D{rr}+ROW()/1000000000"), (9, f"=E{rr}+ROW()/1000000000"),
                       (10, f'=IF(D{rr}>0,F{rr}+ROW()/1000000000,"")')]:
            put(ws, rr, col, f, "0.000", font=Font(name=FONT, size=9, color=GREY))
    lay.at["products"] = (first, last)
    r = last + 3

    def ranked(title, key_col, value_note, name, smallest=False):
        nonlocal r
        section(r, title)
        header(ws, r + 1, 2, ["Rank", "Product", "Sales (₹)", "Profit (₹)", "Profit Margin"])
        top = r + 2
        key = f"${key_col}${first}:${key_col}${last}"
        for k in range(1, 11):
            rr = top + k - 1
            put(ws, rr, 2, k, "0", align="center")
            pick = (f"SMALL({key},$B{rr})" if smallest else f"LARGE({key},$B{rr})")
            idx = f"MATCH({pick},{key},0)"
            ok = f'$B{rr}<=COUNT({key})' if smallest else f"INDEX($D${first}:$D${last},{idx})>0"
            for col, src in [(3, "B"), (4, "D"), (5, "E"), (6, "F")]:
                rng = f"${src}${first}:${src}${last}"
                fmt = "0.0%" if col == 6 else (None if col == 3 else NUM)
                blank = '""' if col == 3 else "0"
                put(ws, rr, col, f"=IFERROR(IF({ok},INDEX({rng},{idx}),{blank}),{blank})", fmt)
        lay.at[name] = (top, top + 9)
        ws.cell(row=top + 10, column=2, value=value_note).font = F_NOTE
        r = top + 13

    ranked("N1. Top 10 products by revenue (Dashboard bar chart)", "H", "Blank rows appear when fewer than 10 products match the filters.", "top_sales")
    ranked("N2. Top 10 products by profit", "I", "Blank rows appear when fewer than 10 products match the filters.", "top_profit")
    ranked("N3. Ten lowest-margin products (products with sales only)", "J", "Lowest profit margin first; use these for repricing or supplier talks.", "low_margin", True)
    lay.at["end"] = r

    # defined names for the dropdown cells are set on the Dashboard
    ws.freeze_panes = "A4"


# ----------------------------------------------------------------------------- Dashboard
def build_dashboard(wb, df, lay: Layout) -> None:
    ws = wb.create_sheet("Dashboard")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    ws.column_dimensions["A"].width = 2
    for i in range(2, 20):
        ws.column_dimensions[L(i)].width = 10.7
    ws.column_dimensions["T"].width = 2
    dark = PatternFill("solid", fgColor=NAVY)
    for col in range(1, 21):
        for row in (1, 2):
            ws.cell(row=row, column=col).fill = dark
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 18
    ws["B1"] = "Supermarket Sales & Profit Analysis Dashboard"
    ws["B1"].font = Font(name=FONT, size=20, bold=True, color="FFFFFF")
    ws["B1"].alignment = Alignment(vertical="center")
    ws["B2"] = ("Synthetic sample data (2023-2024, India, ₹). Choose filters from the dropdowns; "
                "every KPI and chart updates.")
    ws["B2"].font = Font(name=FONT, size=9, color="D9E2F3")
    ws.row_dimensions[3].height = 8

    filters = [("Region", "sel_Region", ["All"] + sorted(df["Region"].unique())),
               ("Category", "sel_Category", ["All"] + sorted(df["Category"].unique())),
               ("Year", "sel_Year", ["All"] + [str(y) for y in sorted(df["Order Date"].dt.year.unique())]),
               ("Payment Mode", "sel_Pay", ["All"] + sorted(df["Payment Mode"].unique()))]
    for i, (label, name, options) in enumerate(filters):
        c0 = 2 + i * 4
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 2)
        ws.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c0 + 2)
        ws.cell(row=4, column=c0, value=label.upper()).font = Font(name=FONT, size=8, bold=True, color=GREY)
        start = START.get(label.split()[0], "All")
        cell = ws.cell(row=5, column=c0, value=int(start) if str(start).isdigit() else start)
        cell.font = Font(name=FONT, size=11, bold=True, color=NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for cc in range(c0, c0 + 3):
            ws.cell(row=5, column=cc).fill = PatternFill("solid", fgColor="FFF2CC")
            ws.cell(row=5, column=cc).border = Border(top=THIN, bottom=THIN, left=THIN if cc == c0 else None,
                                                      right=THIN if cc == c0 + 2 else None)
        dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=False,
                            showErrorMessage=True, errorTitle="Invalid choice",
                            error="Pick a value from the list.")
        dv.promptTitle, dv.prompt, dv.showInputMessage = label, "Pick a value, or All for no filter.", True
        ws.add_data_validation(dv)
        dv.add(cell)
        wb.defined_names[name] = DefinedName(name, attr_text=f"Dashboard!${L(c0)}$5")
    ws.row_dimensions[5].height = 24
    ws.merge_cells("R4:S5")
    ws["R4"] = "Yellow cells\nare filters"
    ws["R4"].font = F_NOTE
    ws["R4"].alignment = Alignment(wrap_text=True, vertical="center")

    ws.merge_cells("B6:S6")
    ws["B6"] = ('="Showing: Region = "&sel_Region&"  |  Category = "&sel_Category&"  |  Year = "&sel_Year'
                '&"  |  Payment = "&sel_Pay&IF(H10=0,"   -   no orders match these filters","")')
    ws["B6"].font = Font(name=FONT, size=9, italic=True, color=BLUE)
    ws.row_dimensions[7].height = 6

    kpis = [("TOTAL REVENUE", f"=SUMIFS(d_Sales,{FILT})", RUPEE),
            ("TOTAL PROFIT", f"=SUMIFS(d_Profit,{FILT})", RUPEE),
            ("TOTAL ORDERS", f"=COUNTIFS({FILT})", NUM),
            ("QUANTITY SOLD", f"=SUMIFS(d_Qty,{FILT})", NUM),
            ("AVG ORDER VALUE", "=IFERROR(B10/H10,0)", RUPEE),
            ("PROFIT MARGIN", "=IFERROR(E10/B10,0)", "0.0%")]
    ws.row_dimensions[8].height = 4
    ws.row_dimensions[9].height = 20
    ws.row_dimensions[10].height = 38
    accent = [NAVY, TEAL, BLUE, ORANGE, "8E7DBE", "C0504D"]
    positions = []
    for i, (label, formula, fmt) in enumerate(kpis):
        c0 = 2 + i * 3
        positions.append(L(c0))
        ws.merge_cells(start_row=9, start_column=c0, end_row=9, end_column=c0 + 2)
        ws.merge_cells(start_row=10, start_column=c0, end_row=10, end_column=c0 + 2)
        top = ws.cell(row=9, column=c0, value=label)
        top.font = Font(name=FONT, size=9, bold=True, color=GREY)
        top.alignment = Alignment(horizontal="center", vertical="center")
        val = ws.cell(row=10, column=c0, value=formula)
        val.font = Font(name=FONT, size=22, bold=True, color=NAVY)
        val.number_format = fmt
        val.alignment = Alignment(horizontal="center", vertical="center")
        for cc in range(c0, c0 + 3):
            ws.cell(row=8, column=cc).fill = PatternFill("solid", fgColor=accent[i])
            ws.cell(row=9, column=cc).fill = PatternFill("solid", fgColor="F7F9FC")
            ws.cell(row=10, column=cc).fill = PatternFill("solid", fgColor="F7F9FC")
            side_l = THIN if cc == c0 else None
            side_r = THIN if cc == c0 + 2 else None
            ws.cell(row=9, column=cc).border = Border(left=side_l, right=side_r)
            ws.cell(row=10, column=cc).border = Border(left=side_l, right=side_r, bottom=THIN)
    # KPI anchors: B10 revenue, E10 profit, H10 orders, K10 quantity, N10 avg order value, Q10 margin
    ws.row_dimensions[11].height = 10

    # charts --------------------------------------------------------------------------------
    pa = wb["Pivot_Analysis"]

    def ref(col, rows, title_row=None):
        return Reference(pa, min_col=col, min_row=rows[0], max_row=rows[1])

    def finish(ch, title, w=12.6, h=8.2):
        ch.title = title
        ch.title.overlay = False
        ch.roundedCorners = False
        ch.width, ch.height = w, h
        if ch.legend is not None:
            ch.legend.overlay = False

    def axes(ch, xt, yt, ynum=NUM):
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.x_axis.title, ch.y_axis.title = xt, yt
        for axis in (ch.x_axis, ch.y_axis):
            if axis.title is not None:
                axis.title.overlay = False
        ch.y_axis.number_format = ynum
        ch.y_axis.majorGridlines.spPr = None

    def color(series, hexcolor):
        series.graphicalProperties.solidFill = hexcolor
        series.graphicalProperties.line.solidFill = hexcolor

    def labels(series, fmt=NUM, pct=False):
        series.dLbls = DataLabelList()
        series.dLbls.showVal = not pct
        series.dLbls.showPercent = pct
        for a in ("showSerName", "showCatName", "showLegendKey"):
            setattr(series.dLbls, a, False)
        series.dLbls.numFmt = "0.0%" if pct else fmt

    # 1 monthly line
    m_first, m_last, _, _ = lay.at["monthly"]
    ln = LineChart()
    for col in (4, 5):
        ln.add_data(Reference(pa, min_col=col, min_row=m_first - 1, max_row=m_last), titles_from_data=True)
    ln.set_categories(ref(2, (m_first, m_last)))
    for s, c in zip(ln.series, (BLUE, ORANGE)):
        color(s, c)
        s.marker.symbol, s.marker.size, s.smooth = "circle", 6, False
        s.marker.graphicalProperties.solidFill = c
        s.marker.graphicalProperties.line.solidFill = c
    finish(ln, "Monthly Sales Trend")
    axes(ln, "Month", "Sales (₹)")
    ln.legend.position = "b"
    ws.add_chart(ln, "B12")

    # 2 category bar
    c_first, c_last = lay.at["category"]
    bar = BarChart()
    bar.type = "bar"
    bar.add_data(ref(3, (c_first - 1, c_last)), titles_from_data=True)
    bar.set_categories(ref(2, (c_first, c_last)))
    color(bar.series[0], BLUE)
    labels(bar.series[0])
    bar.gapWidth = 60
    bar.legend = None
    finish(bar, "Sales by Category")
    axes(bar, None, "Sales (₹)")
    bar.x_axis.scaling.orientation = "maxMin"
    bar.y_axis.crosses = "max"
    ws.add_chart(bar, "H12")

    # 3 region column
    r_first, r_last = lay.at["region"]
    col = BarChart()
    col.type = "col"
    col.add_data(ref(4, (r_first - 1, r_last)), titles_from_data=True)
    col.set_categories(ref(2, (r_first, r_last)))
    color(col.series[0], TEAL)
    labels(col.series[0])
    col.gapWidth = 60
    col.legend = None
    finish(col, "Profit by Region")
    axes(col, "Region", "Profit (₹)")
    ws.add_chart(col, "N12")

    # 4 payment doughnut
    p_first, p_last = lay.at["payment"]
    dn = DoughnutChart()
    dn.holeSize = 55
    dn.add_data(ref(3, (p_first - 1, p_last)), titles_from_data=True)
    dn.set_categories(ref(2, (p_first, p_last)))
    labels(dn.series[0], pct=True)
    for i in range(p_last - p_first + 1):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = PALETTE[i % len(PALETTE)]
        dn.series[0].dPt.append(pt)
    finish(dn, "Sales by Payment Mode")
    dn.legend.position = "r"
    ws.add_chart(dn, "B29")

    # 5 top 10 products
    t_first, t_last = lay.at["top_sales"]
    tp = BarChart()
    tp.type = "bar"
    tp.add_data(ref(4, (t_first - 1, t_last)), titles_from_data=True)
    tp.set_categories(ref(3, (t_first, t_last)))
    color(tp.series[0], NAVY)
    labels(tp.series[0])
    tp.gapWidth = 40
    tp.legend = None
    finish(tp, "Top 10 Products by Revenue")
    axes(tp, None, "Sales (₹)")
    tp.x_axis.scaling.orientation = "maxMin"
    tp.y_axis.crosses = "max"
    ws.add_chart(tp, "H29")

    # 6 gender pie
    g_first, g_last = lay.at["gender"]
    pie = PieChart()
    pie.add_data(ref(3, (g_first - 1, g_last)), titles_from_data=True)
    pie.set_categories(ref(2, (g_first, g_last)))
    labels(pie.series[0], pct=True)
    for i in range(g_last - g_first + 1):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = [BLUE, ORANGE, "A6A6A6"][i % 3]
        pie.series[0].dPt.append(pt)
    finish(pie, "Sales by Customer Gender")
    pie.legend.position = "r"
    ws.add_chart(pie, "N29")

    ws["B46"] = ("Notes: Revenue = Sales. Profit = Sales - Cost. Orders = order lines (one product per Order ID). "
                 "Data is synthetic; see README.md.")
    ws["B46"].font = F_NOTE
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:T46"
    ws.page_margins.left = ws.page_margins.right = 0.3


# ----------------------------------------------------------------------------- insights
def pct(x, d=1):
    return f"{x * 100:.{d}f}%"


def inr(x):
    return f"₹{x:,.0f}"


def build_insights(wb, df, log, seg_hi: float, seg_mid: float) -> None:
    ws = wb.create_sheet("Business_Insights")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = ORANGE
    for col, w in zip("ABCDEFG", [2, 5, 18, 62, 26, 14, 58]):
        ws.column_dimensions[col].width = w
    ws["B1"], ws["B1"].font = "Business Insights & Recommendations", F_TITLE
    ws["B2"] = ("Findings come from the full cleaned dataset (all filters off). The metric column is a live "
                "formula on Cleaned_Data, so every number can be checked. Data is synthetic.")
    ws["B2"].font = F_NOTE

    tot_s, tot_p = df["Sales"].sum(), df["Profit"].sum()
    by = lambda k: df.groupby(k).agg(S=("Sales", "sum"), P=("Profit", "sum"), O=("Order ID", "count"))
    cat, reg, pay, prod = by("Category"), by("Region"), by("Payment Mode"), by("Product Name")
    for t in (cat, reg, pay, prod):
        t["M"] = t["P"] / t["S"]
    items = []

    top = prod.sort_values("S", ascending=False)
    p1 = top.index[0]
    top5 = top["S"].head(5).sum() / tot_s
    items.append(("Top revenue products",
                  f"{p1} is the highest-revenue product at {inr(top.S.iloc[0])} ({pct(top.S.iloc[0] / tot_s)} of "
                  f"sales). The top 5 products together bring in {pct(top5)} of revenue.",
                  f"{p1} share of sales", f'=SUMIFS(d_Sales,d_Product,"{p1}")/SUM(d_Sales)', "0.0%",
                  f"Keep the top 5 products always in stock, negotiate volume pricing on them and use them as "
                  f"anchors for bundle offers."))

    pc = cat.sort_values("P", ascending=False)
    c1 = pc.index[0]
    items.append(("Most profitable category",
                  f"{c1} earns the most profit ({inr(pc.P.iloc[0])}, {pct(pc.P.iloc[0] / tot_p)} of total) at a "
                  f"{pct(pc.M.iloc[0])} margin. The two best categories by profit are {pc.index[0]} and "
                  f"{pc.index[1]}.",
                  f"{c1} share of profit", f'=SUMIFS(d_Profit,d_Category,"{c1}")/SUM(d_Profit)', "0.0%",
                  f"Give {c1} more shelf space and promotion; protect its margin by avoiding deep discounts."))

    rev_c = cat.sort_values("S", ascending=False).index[0]
    items.append(("Revenue vs margin",
                  f"{rev_c} is the largest category by revenue ({pct(cat.S[rev_c] / tot_s)} of sales) but earns "
                  f"only a {pct(cat.M[rev_c])} margin, against {pct(tot_p / tot_s)} for the whole store. Its "
                  f"share of profit is just {pct(cat.P[rev_c] / tot_p)}.",
                  f"{rev_c} profit margin", f'=SUMIFS(d_Profit,d_Category,"{rev_c}")/SUMIFS(d_Sales,d_Category,"{rev_c}")', "0.0%",
                  "Review pricing and supplier terms for staples, add a modest price increase on the "
                  "least price-sensitive lines and use staples as traffic drivers for high-margin cross-sales."))

    rr = reg.sort_values("S", ascending=False)
    r1, rl = rr.index[0], rr.index[-1]
    r2 = rr.index[1]
    items.append(("Best-performing regions",
                  f"{r1} and {r2} lead with {pct((rr.S.iloc[0] + rr.S.iloc[1]) / tot_s)} of revenue "
                  f"({inr(rr.S.iloc[0])} and {inr(rr.S.iloc[1])}). {reg.P.idxmax()} earns the most profit "
                  f"({inr(reg.P.max())}); the highest profit margin is in {reg.M.idxmax()} ({pct(reg.M.max())}).",
                  f"{r1} + {r2} share of sales",
                  f'=(SUMIFS(d_Sales,d_Region,"{r1}")+SUMIFS(d_Sales,d_Region,"{r2}"))/SUM(d_Sales)', "0.0%",
                  f"Use the {r1} and {r2} stores as the playbook for assortment and promotions, and "
                  f"plan inventory capacity there first."))
    r_2 = rr.index[-2]
    items.append(("Under-penetrated regions",
                  f"{rl} contributes only {pct(rr.S.iloc[-1] / tot_s)} of revenue and {r_2} "
                  f"{pct(rr.S.iloc[-2] / tot_s)}. Their margins ({pct(reg.M[rl])} and {pct(reg.M[r_2])}) are "
                  f"comparable to {r1} and {r2} ({pct(reg.M[r1])} and {pct(reg.M[r2])}), so the gap is volume, "
                  f"not profitability.",
                  f"{rl} share of sales", f'=SUMIFS(d_Sales,d_Region,"{rl}")/SUM(d_Sales)', "0.0%",
                  f"Test targeted offers and delivery coverage in {rl} and {r_2}; their margins leave room "
                  f"to fund introductory promotions."))

    mon = df.groupby(df["Order Date"].dt.month)["Sales"].sum()
    q4 = mon.loc[10:12].sum() / tot_s
    pk = mon.idxmax()
    slow = ", ".join(MONTHS[m - 1] for m in sorted(mon.nsmallest(3).index))
    items.append(("Monthly seasonality",
                  f"October-December generate {pct(q4)} of annual sales although they are 25% of the calendar. "
                  f"{MONTHS[pk - 1]} is the strongest month overall ({inr(mon.max())}).",
                  "Oct-Dec share of sales", '=SUMIFS(d_Sales,d_MonthNo,">=10")/SUM(d_Sales)', "0.0%",
                  "Build festive-season stock from September, schedule extra staff for Q4 and plan promotions "
                  f"for the slower months ({slow})."))

    yr = df.groupby(df["Order Date"].dt.year).agg(S=("Sales", "sum"), P=("Profit", "sum"))
    y1, y2 = yr.index[0], yr.index[-1]
    g = yr.S[y2] / yr.S[y1] - 1
    m1, m2 = yr.P[y1] / yr.S[y1], yr.P[y2] / yr.S[y2]
    items.append(("Year-on-year growth",
                  f"Sales grew {pct(g)} from {y1} to {y2} ({inr(yr.S[y1])} to {inr(yr.S[y2])}), while the profit "
                  f"margin moved from {pct(m1)} to {pct(m2)}.",
                  f"{y2} sales growth", f"=SUMIFS(d_Sales,d_Year,{y2})/SUMIFS(d_Sales,d_Year,{y1})-1", "0.0%",
                  "Keep growth profitable: track margin monthly and check whether the mix shift or higher "
                  "costs explain the margin change before adding more promotions."))

    items.append(("Payment preferences",
                  f"UPI is the leading payment mode with {pct(pay.S['UPI'] / tot_s)} of sales, ahead of "
                  f"{pay.S.drop(['UPI', 'Unknown']).idxmax()} ({pct(pay.S.drop(['UPI', 'Unknown']).max() / tot_s)}). "
                  f"{pct(pay.S['Unknown'] / tot_s)} of sales have no recorded payment mode.",
                  "UPI share of sales", '=SUMIFS(d_Sales,d_Pay,"UPI")/SUM(d_Sales)', "0.0%",
                  "Make UPI checkout fast at every counter, run UPI cashback offers and make payment mode a "
                  "mandatory field at billing to remove unknown values."))

    low = prod[prod.S > 0].sort_values("M").head(3)
    lows = list(low.index)
    crit = lambda c: "+".join(f'SUMIFS({c},d_Product,"{p}")' for p in lows)
    items.append(("Low-profitability products",
                  f"{lows[0]}, {lows[1]} and {lows[2]} have the thinnest margins "
                  f"({pct(low.M.iloc[0])}, {pct(low.M.iloc[1])}, {pct(low.M.iloc[2])}). Together they sell "
                  f"{inr(low.S.sum())} but earn only {inr(low.P.sum())} profit.",
                  "Combined margin of the three", f"=({crit('d_Profit')})/({crit('d_Sales')})", "0.0%",
                  "Renegotiate purchase prices, raise shelf prices slightly or switch to bulk packs; if margin "
                  "stays below 5%, treat them as traffic items and limit their promotion."))

    cust = df.groupby("Customer ID")["Sales"].sum()
    hi = cust[cust >= seg_hi]
    items.append(("Customer value concentration",
                  f"The High Value segment (lifetime spend of {inr(seg_hi)} or more) is {len(hi)} of "
                  f"{len(cust)} customers ({pct(len(hi) / len(cust))}) but generates "
                  f"{pct(hi.sum() / tot_s)} of all sales.",
                  "High Value share of sales", '=SUMIFS(d_Sales,d_Segment,"High Value")/SUM(d_Sales)', "0.0%",
                  "Start a loyalty programme with early access and personalised offers for the High Value group; "
                  "run reactivation offers for Low Value customers."))

    counts = df.groupby("Customer ID").size()
    items.append(("Repeat purchasing",
                  f"{pct((counts > 1).mean())} of customers bought more than once, with "
                  f"{counts.mean():.1f} orders per customer on average.",
                  "Repeat customer share", '=SUMIFS(d_First,d_CustOrders,">1")/SUM(d_First)', "0.0%",
                  "Capture contact details at billing and send replenishment reminders for staples, dairy and "
                  "household items to keep repeat rates high."))

    aov = (cat.S / cat.O)
    low_aov, hi_aov = aov.idxmin(), aov.idxmax()
    most_orders = cat.O.idxmax()
    if most_orders == low_aov:
        text = (f"{most_orders} is the most frequently ordered category ({int(cat.O[most_orders])} orders) yet has "
                f"the lowest average order value ({inr(aov.min())}), against {inr(aov.max())} for {hi_aov}. "
                f"Overall AOV is {inr(tot_s / len(df))}.")
    else:
        text = (f"{most_orders} has the most orders ({int(cat.O[most_orders])}); {low_aov} has the lowest "
                f"average order value ({inr(aov.min())}) against {inr(aov.max())} for {hi_aov}. "
                f"Overall AOV is {inr(tot_s / len(df))}.")
    items.append(("Basket size", text,
                  f"{low_aov} avg order value",
                  f'=SUMIFS(d_Sales,d_Category,"{low_aov}")/COUNTIFS(d_Category,"{low_aov}")', '"₹"#,##0',
                  f"Raise basket size with multi-buy offers and 'complete the meal' bundles that pair "
                  f"{low_aov} with higher-value items."))

    header(ws, 4, 2, ["#", "Area", "Finding", "Supporting metric", "Value (live formula)", "Recommendation"])
    wrap = Alignment(wrap_text=True, vertical="top")
    for i, (area, finding, label, formula, fmt, rec) in enumerate(items, start=1):
        r = 4 + i
        put(ws, r, 2, i, "0", align="center")
        put(ws, r, 3, area, bold=True)
        put(ws, r, 4, finding)
        put(ws, r, 5, label)
        put(ws, r, 6, formula, fmt, bold=True)
        put(ws, r, 7, rec)
        for c in range(2, 8):
            ws.cell(row=r, column=c).alignment = wrap if c not in (2, 6) else Alignment(
                vertical="top", horizontal="center" if c == 2 else "right")
        ws.row_dimensions[r].height = 15 * max(math.ceil(len(finding) / 62), math.ceil(len(rec) / 58), 2) + 4
    r = 4 + len(items) + 3

    ws.cell(row=r, column=2, value="Data cleaning summary (recorded when the raw file was cleaned)").font = F_SECTION
    header(ws, r + 1, 2, ["#", "Check", "What was found in Raw_Data", "Action in Excel", "Count", "Result"])
    clean_rows = [
        ("Exact duplicate rows", "Rows identical in every column", "Data > Remove Duplicates", log["duplicates_removed"], "Removed"),
        ("Impossible quantity", "Quantity of 0 or below", "Filter Quantity <= 0, delete rows", log["invalid_quantity_removed"], "Removed"),
        ("Text-typed quantity", "Numbers stored as text", "VALUE() / Text to Columns", log["text_quantity"], "Converted to numbers"),
        ("Text-typed dates", "Dates stored as text", "DATEVALUE() / Text to Columns", log["text_dates"], "Converted to dates"),
        ("Inconsistent text", "Region, Category, Payment Mode and Gender typed with different case or spelling (extra spaces were also trimmed)",
         "TRIM, PROPER, Find & Replace, lookup table",
         log["region_variants_fixed"] + log["category_variants_fixed"] + log["payment_variants_fixed"] + log["gender_variants_fixed"], "Standardised"),
        ("Missing text values", "Blank Customer Name, Gender, State, Payment Mode",
         "INDEX/MATCH from other rows of the same Customer ID; else 'Unknown'",
         sum(log["blank_before"].get(k, 0) for k in ["Customer Name", "Gender", "State", "Payment Mode"]), "Filled"),
        ("Missing Unit Price / Sales", "Blank Unit Price or Sales", "Formulas: Sales/Quantity and Quantity*Unit Price",
         log["blank_before"].get("Unit Price", 0) + log["sales_recalculated_blank"], "Recalculated"),
        ("Wrong Sales", "Sales not equal to Quantity x Unit Price", "Formula: ROUND(Quantity*Unit Price,2)", log["sales_recalculated_wrong"], "Corrected"),
        ("Missing Cost", "Blank Cost", "Sales x the product's median cost ratio (estimate)", log["cost_estimated_blank"], "Estimated"),
        ("Wrong or missing Profit", "Profit not equal to Sales - Cost, or blank", "Formula: Sales - Cost",
         log["profit_recalculated_wrong"] + log["profit_recalculated_blank"], "Recalculated"),
    ]
    for i, (a, b, c, n, d) in enumerate(clean_rows, start=1):
        rr = r + 1 + i
        for col, v in enumerate([i, a, b, c, n, d], start=2):
            cell = put(ws, rr, col, v, "0" if col in (2, 6) else None, bold=col == 3)
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center" if col in (2, 6) else None)
        ws.row_dimensions[rr].height = 30
    r = r + len(clean_rows) + 4

    ws.cell(row=r, column=2, value="Live data-quality checks on Cleaned_Data (formulas)").font = F_SECTION
    header(ws, r + 1, 2, ["#", "Check", "How it is calculated", "", "Value", "Expected"])
    n = len(df)
    checks = [
        ("Records", "COUNTA of Order ID", f"=COUNTA(Cleaned_Data!A2:A{LAST})", "0", str(n)),
        ("Duplicate Order IDs", "Rows whose Order ID appears more than once",
         f"=SUMPRODUCT(--(COUNTIF(Cleaned_Data!A2:A{n + 1},Cleaned_Data!A2:A{n + 1})>1))", "0", "0"),
        ("Blank cells", "COUNTBLANK over the 17 source columns", f"=COUNTBLANK(Cleaned_Data!A2:Q{n + 1})", "0", "0"),
        ("Rows failing validation", "Validation column = Check", f'=COUNTIF(d_Check,"Check")', "0", "0"),
        ("Sales vs Quantity x Price", "Total Sales minus SUMPRODUCT(Quantity, Unit Price)",
         f"=ROUND(SUM(d_Sales)-SUMPRODUCT(d_Qty,d_Price),2)", "0.00", "0.00"),
        ("Profit vs Sales - Cost", "Total Sales - Cost - Profit", "=ROUND(SUM(d_Sales)-SUM(d_Cost)-SUM(d_Profit),2)", "0.00", "0.00"),
    ]
    for i, (a, b, f, fmt, exp) in enumerate(checks, start=1):
        rr = r + 1 + i
        put(ws, rr, 2, i, "0", align="center")
        put(ws, rr, 3, a, bold=True)
        put(ws, rr, 4, b)
        put(ws, rr, 5, "")
        put(ws, rr, 6, f, fmt, bold=True)
        put(ws, rr, 7, f"Expected: {exp}")
    ws.freeze_panes = "A5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ----------------------------------------------------------------------------- main
def strip_pivot_rid(path: Path) -> None:
    """openpyxl adds an r:id attribute to pivotTableDefinition that Excel itself never writes."""
    import re
    import shutil
    import zipfile

    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.startswith("xl/pivotTables/pivotTable"):
                data = re.sub(rb' r:id="[^"]*"', b"", data, count=1)
            dst.writestr(item, data)
    shutil.move(tmp, path)


def main() -> None:
    raw = pd.read_pickle(BUILD / "raw_native.pkl")
    df = pd.read_csv(ROOT / "data" / "supermarket_sales_cleaned.csv", parse_dates=["Order Date"])
    log = json.loads((BUILD / "clean_log.json").read_text())
    log["text_quantity"] = int(sum(isinstance(v, str) for v in raw["Quantity"]))
    log["text_dates"] = int(sum(isinstance(v, str) for v in raw["Order Date"]))
    life = df.groupby("Customer ID")["Sales"].sum()
    seg_hi, seg_mid = round(float(life.quantile(0.8)), -2), round(float(life.quantile(0.4)), -2)

    wb = Workbook()
    wb.remove(wb.active)
    write_raw(wb, raw)
    n = write_clean(wb, df, "seg_High", "seg_Mid")
    for name, header_name in NAMES.items():
        c = COL[header_name]
        wb.defined_names[name] = DefinedName(name, attr_text=f"Cleaned_Data!${c}$2:${c}${LAST}")
    lay = Layout()
    build_analysis(wb, df, lay, seg_hi, seg_mid)
    build_dashboard(wb, df, lay)
    build_insights(wb, df, log, seg_hi, seg_mid)
    if (ROOT / "scripts" / "pivots.py").exists():
        from pivots import add_pivots
        add_pivots(wb, df, n)
    wb._sheets = [wb[s] for s in ["Raw_Data", "Cleaned_Data", "Pivot_Analysis", "Dashboard", "Business_Insights"]]
    wb.active = wb._sheets.index(wb["Dashboard"])
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Dashboard"
    wb.save(OUT)
    strip_pivot_rid(OUT)
    json.dump({k: list(v) if isinstance(v, tuple) else v for k, v in lay.at.items()},
              open(BUILD / "layout.json", "w"))
    print("saved", OUT, "rows", n)


if __name__ == "__main__":
    import sys

    sys.path.insert(0, str(Path(__file__).parent))
    main()
