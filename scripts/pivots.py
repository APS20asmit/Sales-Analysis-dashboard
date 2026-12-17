"""Add real Excel PivotTables (with refresh-on-open) to the Pivot_Analysis sheet.

The cells under each PivotTable are pre-filled with the correct totals so the tables
also show in Protected View, before Excel refreshes them.
"""
import datetime as dt

import pandas as pd
from openpyxl.pivot.cache import CacheDefinition, CacheField, CacheSource, SharedItems, WorksheetSource
from openpyxl.pivot.fields import Text
from openpyxl.pivot.table import (DataField, FieldItem, Location, PivotField, PivotTableStyle,
                                  RowColField, RowColItem, TableDefinition)
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as L

from build_workbook import ALL_COLS, BOX, F_BASE, F_BOLD, F_SECTION, FILL_BAND, FILL_HEAD, F_HEAD, NUM

AXES = ["Category", "Region", "Payment Mode", "Month", "Product Name"]


def _cache(df: pd.DataFrame, n: int) -> CacheDefinition:
    table = df.copy()
    table["Month"] = table["Order Date"].dt.strftime("%Y-%m")
    table["Year"] = table["Order Date"].dt.year
    table["Month No"] = table["Order Date"].dt.month
    fields = []
    for name in ALL_COLS:
        if name in AXES:
            values = sorted(table[name].unique())
            shared = SharedItems(_fields=[Text(v=str(v)) for v in values], count=len(values))
        elif name == "Order Date":
            shared = SharedItems(containsSemiMixedTypes=False, containsNonDate=False, containsDate=True,
                                 containsString=False, minDate=table[name].min().to_pydatetime(),
                                 maxDate=table[name].max().to_pydatetime())
        elif name in table and pd.api.types.is_numeric_dtype(table[name]):
            whole = bool((table[name] == table[name].round()).all())
            shared = SharedItems(containsSemiMixedTypes=False, containsString=False, containsNumber=True,
                                 containsInteger=whole, minValue=float(table[name].min()),
                                 maxValue=float(table[name].max()))
        elif name in ("Profit Margin %", "First Order Flag", "Customer Orders"):
            shared = SharedItems(containsSemiMixedTypes=False, containsString=False, containsNumber=True)
        else:
            shared = SharedItems()
        fields.append(CacheField(name=name, numFmtId=0, sharedItems=shared))
    return CacheDefinition(
        refreshOnLoad=True, saveData=False, createdVersion=6, refreshedVersion=6, minRefreshableVersion=3,
        cacheSource=CacheSource(type="worksheet",
                                worksheetSource=WorksheetSource(ref=f"A1:{L(len(ALL_COLS))}{n + 1}",
                                                                sheet="Cleaned_Data")),
        cacheFields=fields)


def add_pivots(wb, df: pd.DataFrame, n: int) -> None:
    ws = wb["Pivot_Analysis"]
    data = df.copy()
    data["Month"] = data["Order Date"].dt.strftime("%Y-%m")
    cache = _cache(df, n)
    sales_i, profit_i = ALL_COLS.index("Sales"), ALL_COLS.index("Profit")

    ws["P3"] = "PivotTables (full dataset; Data > Refresh All after changing Cleaned_Data)"
    ws["P3"].font = F_SECTION
    specs = [("PT_Category", "Category", "P", "Sales & profit by category"),
             ("PT_Region", "Region", "P", "Sales & profit by region"),
             ("PT_Payment", "Payment Mode", "P", "Sales & profit by payment mode"),
             ("PT_Month", "Month", "T", "Monthly sales & profit"),
             ("PT_Product", "Product Name", "X", "Sales & profit by product")]
    next_row = {"P": 5, "T": 5, "X": 5}
    for name, field, col, title in specs:
        start = next_row[col]
        c0 = ws[f"{col}1"].column
        items = sorted(data[field].unique())
        k = len(items)
        ws.cell(row=start - 1, column=c0, value=title).font = F_BOLD
        head = [field, "Sales (₹)", "Profit (₹)"]
        for j, text in enumerate(head):
            c = ws.cell(row=start, column=c0 + j, value=text)
            c.font, c.fill, c.border = F_HEAD, FILL_HEAD, BOX
        totals = data.groupby(field)[["Sales", "Profit"]].sum()
        for i, item in enumerate(items):
            r = start + 1 + i
            ws.cell(row=r, column=c0, value=item).font = F_BASE
            for j, m in enumerate(("Sales", "Profit")):
                c = ws.cell(row=r, column=c0 + 1 + j, value=round(float(totals.loc[item, m]), 2))
                c.font, c.number_format = F_BASE, NUM
        r = start + 1 + k
        ws.cell(row=r, column=c0, value="Grand Total").font = F_BOLD
        for j, m in enumerate(("Sales", "Profit")):
            c = ws.cell(row=r, column=c0 + 1 + j, value=round(float(totals[m].sum()), 2))
            c.font, c.number_format = F_BOLD, NUM
        fi = ALL_COLS.index(field)
        pt = TableDefinition(
            name=name, cacheId=1, dataCaption="Values", updatedVersion=6, minRefreshableVersion=3,
            createdVersion=6, useAutoFormatting=True, itemPrintTitles=True, indent=0, outline=True,
            outlineData=True, compact=True, compactData=True, multipleFieldFilters=False,
            applyWidthHeightFormats=True, rowHeaderCaption=field,
            location=Location(ref=f"{L(c0)}{start}:{L(c0 + 2)}{start + 1 + k}", firstHeaderRow=0,
                              firstDataRow=1, firstDataCol=1))
        pt.pivotFields = []
        for i, fname in enumerate(ALL_COLS):
            if i == fi:
                pt.pivotFields.append(PivotField(axis="axisRow", showAll=False,
                                                 items=[FieldItem(x=j) for j in range(k)] + [FieldItem(t="default")]))
            elif i in (sales_i, profit_i):
                pt.pivotFields.append(PivotField(dataField=True, showAll=False))
            else:
                pt.pivotFields.append(PivotField(showAll=False))
        pt.rowFields = [RowColField(x=fi)]
        pt.rowItems = [RowColItem(x=[j]) for j in range(k)] + [RowColItem(t="grand", x=[0])]
        pt.colFields = [RowColField(x=-2)]
        pt.colItems = [RowColItem(x=[0]), RowColItem(i=1, x=[1])]
        pt.dataFields = [DataField(name="Sales (₹)", fld=sales_i, baseField=0, baseItem=0, numFmtId=3),
                         DataField(name="Profit (₹)", fld=profit_i, baseField=0, baseItem=0, numFmtId=3)]
        pt.pivotTableStyleInfo = PivotTableStyle(name="PivotStyleMedium2", showRowHeaders=True,
                                                 showColHeaders=True, showRowStripes=False,
                                                 showColStripes=False, showLastColumn=True)
        pt.cache = cache
        ws._pivots.append(pt)
        next_row[col] = start + k + 5
    for col, width in (("P", 26), ("Q", 13), ("R", 13), ("T", 14), ("U", 13), ("V", 13), ("X", 27),
                       ("Y", 13), ("Z", 13)):
        ws.column_dimensions[col].width = width
    ws.column_dimensions["O"].width = 3
    ws.column_dimensions["S"].width = 3
    ws.column_dimensions["W"].width = 3
