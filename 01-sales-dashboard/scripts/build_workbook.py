"""Build Sales_Dashboard_2025.xlsx: interactive KPI dashboard driven by formulas.

Sheets: Dashboard | Calc (formula helper tables) | Data (clean Excel Table)
        | Cleaning Log | Raw Export | About
Filters on the Dashboard (Region, Channel) drive every SUMIFS.
"""
import json
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from start_sheet import AUTHOR, EMAIL, build_start_sheet

ROOT = Path(__file__).resolve().parent.parent
clean = pd.read_csv(ROOT / "data" / "clean_sales.csv", parse_dates=["Order Date"])
raw = pd.read_csv(ROOT / "data" / "raw_sales_export.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
log = json.loads((ROOT / "data" / "cleaning_log.json").read_text(encoding="utf-8"))
OUT = ROOT / "Sales_Dashboard_2025.xlsx"

FONT = "Arial"
NAVY = "1F2A44"
ACCENT = "2F6FDE"
LIGHT = "F3F5F9"
WHITE = "FFFFFF"
GREY = "6B7280"
thin = Side(style="thin", color="D9DEE7")


def f(size=10, bold=False, color="000000", italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def style_chart(ch, title, ytitle=None, legend=False):
    ch.title = title
    ch.roundedCorners = False
    ch.style = 10
    if legend:
        ch.legend.position = "b"
        ch.legend.overlay = False
    else:
        ch.legend = None
    if hasattr(ch, "x_axis"):
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.y_axis.majorGridlines = None
        if ytitle:
            ch.y_axis.title = ytitle
    ch.title.overlay = False
    if getattr(ch, "type", None) == "bar":
        ch.y_axis.crosses = "max"   # value axis at the bottom when categories are reversed
    return ch


wb = Workbook()
ws_dash = wb.active
ws_dash.title = "Dashboard"
ws_calc = wb.create_sheet("Calc")
ws_data = wb.create_sheet("Data")
ws_log = wb.create_sheet("Cleaning Log")
ws_raw = wb.create_sheet("Raw Export")
ws_about = wb.create_sheet("About")

# ---------------------------------------------------------------- Data sheet
cols = ["Order ID", "Order Date", "Month", "Customer ID", "Region", "Channel", "Category", "Product",
        "Unit Price", "Quantity", "Discount %", "Gross Sales", "Revenue", "Payment Method", "Order Count"]
ws_data.append(cols)
for i, r in enumerate(clean.itertuples(index=False), start=2):
    ws_data.append([
        r[0], r[1].to_pydatetime(), f"=DATE(YEAR(B{i}),MONTH(B{i}),1)", r[2], r[3], r[4], r[5], r[6],
        r[7], r[8], r[9], f"=I{i}*J{i}", f"=L{i}*(1-K{i})", r[10], r[11],
    ])
n_last = len(clean) + 1
for row in ws_data.iter_rows(min_row=2, max_row=n_last):
    row[1].number_format = "dd/mm/yyyy"
    row[2].number_format = "mmm yyyy"
    row[8].number_format = "€#,##0.00"
    row[10].number_format = "0%"
    row[11].number_format = "€#,##0.00"
    row[12].number_format = "€#,##0.00"
    for c in row:
        c.font = f(10)
for c in ws_data[1]:
    c.font = f(10, True, WHITE)
tab = Table(displayName="SalesData", ref=f"A1:{get_column_letter(len(cols))}{n_last}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws_data.add_table(tab)
widths = [13, 12, 11, 12, 18, 13, 13, 24, 11, 9, 11, 12, 12, 17, 11]
for i, w in enumerate(widths, 1):
    ws_data.column_dimensions[get_column_letter(i)].width = w
ws_data.freeze_panes = "A2"

# Column ranges used by SUMIFS (fixed ranges = fast + LibreOffice-safe)
def rng(col):
    return f"Data!${col}$2:${col}${n_last}"

R_MONTH, R_REGION, R_CHANNEL, R_CAT, R_PROD = rng("C"), rng("E"), rng("F"), rng("G"), rng("H")
R_QTY, R_GROSS, R_REV, R_ORD = rng("J"), rng("L"), rng("M"), rng("O")

regions = ["Attica", "Central Macedonia", "Crete", "Thessaly", "Western Greece", "Central Greece", "Peloponnese", "Unknown"]
channels = ["Website", "Mobile App", "Marketplace"]
categories = ["Kitchen", "Living Room", "Bedroom", "Bathroom", "Outdoor"]
products = sorted(clean["Product"].unique())
assert set(regions) == set(clean["Region"]) and set(channels) == set(clean["Channel"])
assert set(categories) == set(clean["Category"])

# ---------------------------------------------------------------- Calc sheet
c = ws_calc
c["A1"] = "Helper tables for the Dashboard. Everything here is a formula — do not type over it."
c["A1"].font = f(10, italic=True, color=GREY)
c["A3"], c["B3"] = "Region criterion", '=IF(Dashboard!$C$5="All","*",Dashboard!$C$5)'
c["A4"], c["B4"] = "Channel criterion", '=IF(Dashboard!$F$5="All","*",Dashboard!$F$5)'
CR, CC = "Calc!$B$3", "Calc!$B$4"
FILT = f"{R_REGION},{CR},{R_CHANNEL},{CC}"


def header(ws, row, col, labels):
    for j, lab in enumerate(labels):
        cell = ws.cell(row=row, column=col + j, value=lab)
        cell.font = f(10, True, WHITE)
        cell.fill = fill(NAVY)


# Monthly table  (A6:E18)
header(c, 6, 1, ["Month", "Revenue", "Orders", "Avg Order Value", "MoM growth"])
for k in range(12):
    r = 7 + k
    c.cell(r, 1, f"=DATE(2025,{k + 1},1)").number_format = "mmm"
    c.cell(r, 2, f"=SUMIFS({R_REV},{R_MONTH},A{r},{FILT})").number_format = "€#,##0"
    c.cell(r, 3, f"=SUMIFS({R_ORD},{R_MONTH},A{r},{FILT})").number_format = "#,##0"
    c.cell(r, 4, f"=IFERROR(B{r}/C{r},0)").number_format = "€#,##0.00"
    c.cell(r, 5, "" if k == 0 else f"=IFERROR(B{r}/B{r - 1}-1,0)").number_format = "0.0%;-0.0%;-"

# Category table (G6:I11)
header(c, 6, 7, ["Category", "Revenue", "Share"])
for k, cat in enumerate(categories):
    r = 7 + k
    c.cell(r, 7, cat)
    c.cell(r, 8, f"=SUMIFS({R_REV},{R_CAT},G{r},{FILT})").number_format = "€#,##0"
    c.cell(r, 9, f"=IFERROR(H{r}/SUM($H$7:$H$11),0)").number_format = "0.0%"

# Channel table (K6:M9)
header(c, 6, 11, ["Channel", "Revenue", "Orders", "AOV"])
for k, ch in enumerate(channels):
    r = 7 + k
    c.cell(r, 11, ch)
    c.cell(r, 12, f"=SUMIFS({R_REV},{R_CHANNEL},K{r},{R_REGION},{CR})").number_format = "€#,##0"
    c.cell(r, 13, f"=SUMIFS({R_ORD},{R_CHANNEL},K{r},{R_REGION},{CR})").number_format = "#,##0"
    c.cell(r, 14, f"=IFERROR(L{r}/M{r},0)").number_format = "€#,##0.00"

# Region table (O6:Q14) — filtered by channel only
header(c, 6, 15, ["Region", "Revenue", "Orders"])
for k, rg in enumerate(regions):
    r = 7 + k
    c.cell(r, 15, rg)
    c.cell(r, 16, f"=SUMIFS({R_REV},{R_REGION},O{r},{R_CHANNEL},{CC})").number_format = "€#,##0"
    c.cell(r, 17, f"=SUMIFS({R_ORD},{R_REGION},O{r},{R_CHANNEL},{CC})").number_format = "#,##0"

# Product table (S6:U) with tie-break helper, then Top 10 (W6:X16)
header(c, 6, 19, ["Product", "Revenue", "Rank helper", "All-data revenue"])
p_first, p_last = 7, 6 + len(products)
for k, p in enumerate(products):
    r = 7 + k
    c.cell(r, 19, p)
    c.cell(r, 20, f"=SUMIFS({R_REV},{R_PROD},S{r},{FILT})").number_format = "€#,##0"
    c.cell(r, 21, f"=T{r}+ROW()/1000000")  # unique values so ties never break INDEX/MATCH
    c.cell(r, 22, f"=SUMIFS({R_REV},{R_PROD},S{r})").number_format = "€#,##0"  # unfiltered, for Start Here
header(c, 6, 23, ["Top 10 product", "Revenue"])
for k in range(10):
    r = 7 + k
    big = f"LARGE($U${p_first}:$U${p_last},{k + 1})"
    c.cell(r, 23, f"=INDEX($S${p_first}:$S${p_last},MATCH({big},$U${p_first}:$U${p_last},0))")
    c.cell(r, 24, f"=INDEX($T${p_first}:$T${p_last},MATCH({big},$U${p_first}:$U${p_last},0))").number_format = "€#,##0"

for row in c.iter_rows(min_row=3, max_row=p_last):
    for cell in row:
        if cell.font != f(10, True, WHITE):
            cell.font = f(10)
c["A3"].font = c["A4"].font = f(10, True)
for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVWX", [16, 12, 9, 15, 11, 2, 13, 12, 9, 2, 13, 12, 9, 11, 18, 12, 9, 2, 24, 12, 12, 15, 24, 12]):
    c.column_dimensions[col].width = w

# ---------------------------------------------------------------- Dashboard
d = ws_dash
d.sheet_view.showGridLines = False
for col in range(1, 30):
    d.column_dimensions[get_column_letter(col)].width = 10.5
d.column_dimensions["A"].width = 2
for r in range(1, 90):
    for col in range(1, 30):
        d.cell(r, col).fill = fill(LIGHT)

d.merge_cells("B1:Q1")
d["B1"] = "Sales Performance Dashboard — 2025"
d["B1"].font = f(20, True, NAVY)
d["B1"].alignment = Alignment(vertical="center")
d.row_dimensions[1].height = 38
d["B2"] = "Online home & kitchen retailer · Greece · synthetic demo data · pick a Region / Channel below and everything updates · prepared by " + AUTHOR
d["B2"].font = f(10, italic=True, color=GREY)

# Filters
d["B5"], d["E5"] = "Region ▸", "Channel ▸"
for ref in ("B5", "E5"):
    d[ref].font = f(10, True, NAVY)
    d[ref].alignment = Alignment(horizontal="right")
d.merge_cells("C5:D5")
d["C5"] = "All"
d["F5"] = "All"
d.merge_cells("F5:G5")
for ref in ("C5", "F5"):
    d[ref].font = f(11, True, ACCENT)
    d[ref].fill = fill("FFF7CC")
    d[ref].border = Border(top=thin, bottom=thin, left=thin, right=thin)
dv1 = DataValidation(type="list", formula1='"All,' + ",".join(regions) + '"', allow_blank=False)
dv2 = DataValidation(type="list", formula1='"All,' + ",".join(channels) + '"', allow_blank=False)
d.add_data_validation(dv1); dv1.add("C5")
d.add_data_validation(dv2); dv2.add("F5")
d["I5"] = "◂ yellow cells are drop-down filters"
d["I5"].font = f(9, italic=True, color=GREY)

# KPI cards: (label, formula, number format) — each card spans 3 columns
kpis = [
    ("Revenue", f"=SUMIFS({R_REV},{FILT})", "€#,##0"),
    ("Orders", f"=SUMIFS({R_ORD},{FILT})", "#,##0"),
    ("Avg Order Value", "=IFERROR(B9/E9,0)", "€#,##0.00"),
    ("Units Sold", f"=SUMIFS({R_QTY},{FILT})", "#,##0"),
    ("Avg Discount", f"=IFERROR(1-B9/SUMIFS({R_GROSS},{FILT}),0)", "0.0%"),
]
for k, (label, formula, fmt) in enumerate(kpis):
    col = 2 + k * 3
    L1, L2 = get_column_letter(col), get_column_letter(col + 2)
    d.merge_cells(f"{L1}7:{L2}7")
    d.merge_cells(f"{L1}9:{L2}9")
    d.merge_cells(f"{L1}8:{L2}8")
    d[f"{L1}7"] = label.upper()
    d[f"{L1}7"].font = f(9, True, GREY)
    d[f"{L1}9"] = formula
    d[f"{L1}9"].number_format = fmt
    d[f"{L1}9"].font = f(20, True, NAVY)
    for r in (7, 8, 9, 10):
        for cc in range(col, col + 3):
            cell = d.cell(r, cc)
            cell.fill = fill(WHITE)
            cell.alignment = Alignment(horizontal="center", vertical="center")
    d.cell(10, col).border = Border(bottom=Side(style="thick", color=ACCENT))
    d.cell(10, col + 1).border = Border(bottom=Side(style="thick", color=ACCENT))
    d.cell(10, col + 2).border = Border(bottom=Side(style="thick", color=ACCENT))
d.row_dimensions[9].height = 32
# "What this tells us" panel: plain-English sentences that rewrite themselves when the filters change
BEST_M = 'TEXT(INDEX(Calc!$A$7:$A$18,MATCH(MAX(Calc!$B$7:$B$18),Calc!$B$7:$B$18,0)),"mmmm")'
TOP_CAT = 'INDEX(Calc!$G$7:$G$11,MATCH(MAX(Calc!$H$7:$H$11),Calc!$H$7:$H$11,0))'
BEST_CH = 'INDEX(Calc!$K$7:$K$9,MATCH(MAX(Calc!$N$7:$N$9),Calc!$N$7:$N$9,0))'
insights = [
    '="▸  Revenue was "&TEXT(B9,"€#,##0")&" from "&TEXT(E9,"#,##0")&" orders: the average customer spent "&TEXT(H9,"€#,##0")&" per order."',
    '="▸  November + December brought "&TEXT(IFERROR((Calc!B17+Calc!B18)/SUM(Calc!B7:B18),0),"0%")&" of the year\'s sales (best month: "&' + BEST_M + '&"). ➜ Book stock and ad budget for Q4 by September."',
    '="▸  Top category is "&' + TOP_CAT + '&" ("&TEXT(MAX(Calc!$I$7:$I$11),"0%")&"). The top 3 products alone make "&TEXT(IFERROR(SUM(Calc!X7:X9)/B9,0),"0%")&" of revenue. ➜ Keep safety stock on them."',
    '="▸  Comparing channels"&IF($C$5="All",""," in "&$C$5)&": "&' + BEST_CH + '&" customers spend the most per order ("&TEXT(MAX(Calc!$N$7:$N$9),"€#,##0")&"). ➜ Worth steering more buyers to that channel."',
    '="▸  Data quality: "&TEXT(Calc!P14,"€#,##0")&" of sales have no region recorded. ➜ Make region a required field at checkout."',
]
d["B11"] = "WHAT THIS TELLS US  ·  these sentences rewrite themselves when you change the filters"
d["B11"].font = f(9, True, ACCENT)
for k, txt in enumerate(insights):
    r = 12 + k
    d.merge_cells(f"B{r}:P{r}")
    d[f"B{r}"] = txt
    d[f"B{r}"].font = f(11, False, NAVY)
    d[f"B{r}"].alignment = Alignment(vertical="center", indent=1)
    d.row_dimensions[r].height = 21
    for cc in range(2, 17):
        d.cell(r, cc).fill = fill(WHITE)
    d.cell(r, 2).border = Border(left=Side(style="thick", color=ACCENT))

# Charts
line = LineChart()
line.add_data(Reference(ws_calc, min_col=2, min_row=6, max_row=18), titles_from_data=True)
line.set_categories(Reference(ws_calc, min_col=1, min_row=7, max_row=18))
style_chart(line, "Monthly revenue")
line.series[0].graphicalProperties.line.solidFill = ACCENT
line.series[0].graphicalProperties.line.width = 28000
line.series[0].smooth = False
line.y_axis.numFmt = '[=0]€0;[<10000]€0.0,"k";€#,##0,"k"'
line.height, line.width = 7.5, 15.8
d.add_chart(line, "B19")

bar_cat = BarChart()
bar_cat.type = "bar"
bar_cat.add_data(Reference(ws_calc, min_col=8, min_row=6, max_row=11), titles_from_data=True)
bar_cat.set_categories(Reference(ws_calc, min_col=7, min_row=7, max_row=11))
style_chart(bar_cat, "Revenue by category")
bar_cat.series[0].graphicalProperties.solidFill = ACCENT
bar_cat.y_axis.numFmt = '[=0]€0;[<10000]€0.0,"k";€#,##0,"k"'
bar_cat.x_axis.scaling.orientation = "maxMin"
bar_cat.height, bar_cat.width = 7.5, 14.6
d.add_chart(bar_cat, "J19")

top = BarChart()
top.type = "bar"
top.add_data(Reference(ws_calc, min_col=24, min_row=6, max_row=16), titles_from_data=True)
top.set_categories(Reference(ws_calc, min_col=23, min_row=7, max_row=16))
style_chart(top, "Top 10 products by revenue")
top.series[0].graphicalProperties.solidFill = NAVY
top.x_axis.scaling.orientation = "maxMin"
top.y_axis.numFmt = '[=0]€0;[<10000]€0.0,"k";€#,##0,"k"'
top.height, top.width = 9, 15.8
d.add_chart(top, "B35")

bar_reg = BarChart()
bar_reg.type = "bar"
bar_reg.add_data(Reference(ws_calc, min_col=16, min_row=6, max_row=14), titles_from_data=True)
bar_reg.set_categories(Reference(ws_calc, min_col=15, min_row=7, max_row=14))
style_chart(bar_reg, "Revenue by region (channel filter only)")
bar_reg.series[0].graphicalProperties.solidFill = "7FA7EE"
bar_reg.x_axis.scaling.orientation = "maxMin"
bar_reg.y_axis.numFmt = '[=0]€0;[<10000]€0.0,"k";€#,##0,"k"'
bar_reg.height, bar_reg.width = 9, 14.6
d.add_chart(bar_reg, "J35")

col_ch = BarChart()
col_ch.type = "col"
col_ch.add_data(Reference(ws_calc, min_col=12, min_row=6, max_row=9), titles_from_data=True)
col_ch.set_categories(Reference(ws_calc, min_col=11, min_row=7, max_row=9))
style_chart(col_ch, "Revenue by sales channel (region filter only)")
col_ch.series[0].graphicalProperties.solidFill = "4B5B7A"
col_ch.y_axis.numFmt = '[=0]€0;[<10000]€0.0,"k";€#,##0,"k"'
col_ch.height, col_ch.width = 7.5, 15.8
d.add_chart(col_ch, "B54")

# Monthly table on the dashboard (values linked from Calc)
d["J54"] = "Month-by-month"
d["J54"].font = f(11, True, NAVY)
for j, lab in enumerate(["Month", "Revenue", "Orders", "AOV", "MoM"]):
    cell = d.cell(55, 10 + j, lab)
    cell.font = f(9, True, WHITE)
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(horizontal="center")
for k in range(12):
    r, src = 56 + k, 7 + k
    vals = [(f"=Calc!A{src}", "mmm"), (f"=Calc!B{src}", "€#,##0"), (f"=Calc!C{src}", "#,##0"),
            (f"=Calc!D{src}", "€#,##0.00"), (f"=Calc!E{src}" if k else "", "+0.0%;-0.0%;-")]
    for j, (v, fmt) in enumerate(vals):
        cell = d.cell(r, 10 + j, v)
        cell.number_format = fmt
        cell.font = f(9)
        cell.fill = fill(WHITE)
        cell.border = Border(bottom=thin)
d.conditional_formatting.add("K56:K67", DataBarRule(start_type="min", end_type="max", color="9DB9F2"))

# ---------------------------------------------------------------- Cleaning log
L = ws_log
L["A1"] = "Data cleaning log — raw export ➜ clean table"
L["A1"].font = f(14, True, NAVY)
L["A2"] = "Every step was scripted (scripts/clean_data.py) and can be repeated in Power Query (see REBUILD-IN-EXCEL.md)."
L["A2"].font = f(10, italic=True, color=GREY)
header(L, 4, 1, ["#", "Step", "Rows before", "Rows after", "What was found / fixed", "Power Query equivalent"])
for k, e in enumerate(log):
    r = 5 + k
    for j, v in enumerate([k, e["step"], e["rows_before"], e["rows_after"], e["detail"], e["power_query_equivalent"]]):
        cell = L.cell(r, 1 + j, v)
        cell.font = f(10)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if j in (2, 3):
            cell.number_format = "#,##0"
last_log = 4 + len(log)
L.cell(last_log + 2, 2, "Rows removed in total").font = f(10, True)
L.cell(last_log + 2, 4, f"=C5-D{last_log}").number_format = "#,##0"
L.cell(last_log + 3, 2, "Clean rows (check vs Data sheet)").font = f(10, True)
L.cell(last_log + 3, 4, f"=COUNTA(Data!A2:A{n_last})").number_format = "#,##0"
for col, w in zip("ABCDEF", [4, 28, 12, 12, 60, 60]):
    L.column_dimensions[col].width = w

# ---------------------------------------------------------------- Raw export (as received)
ws_raw.append(list(raw.columns))
for row in raw.itertuples(index=False):
    ws_raw.append(list(row))
for cell in ws_raw[1]:
    cell.font = f(10, True)
    cell.fill = fill("F4CCCC")
ws_raw.freeze_panes = "A2"
for i in range(1, raw.shape[1] + 1):
    ws_raw.column_dimensions[get_column_letter(i)].width = 15

# ---------------------------------------------------------------- About
A = ws_about
lines = [
    ("About this workbook", f(14, True, NAVY)),
    ("", None),
    ("Business question: how did our online shop perform in 2025, and where does revenue come from?", f(10)),
    ("Data: synthetic sales export of a fictional Greek home & kitchen e-shop (5,137 raw lines). No real customers.", f(10)),
    ("", None),
    ("How it works", f(11, True, NAVY)),
    ("• Raw Export — the file exactly as received: mixed date formats, duplicates, € signs, 26 region spellings.", f(10)),
    ("• Data — the cleaned Excel Table 'SalesData'. Month, Gross Sales and Revenue are formulas.", f(10)),
    ("• Calc — SUMIFS helper tables that read the Dashboard filters (Region / Channel).", f(10)),
    ("• Dashboard — KPI cards, 5 charts and a monthly table. Change the yellow drop-downs to filter.", f(10)),
    ("• Cleaning Log — every cleaning step with row counts before and after.", f(10)),
    ("", None),
    ("Definitions", f(11, True, NAVY)),
    ("Revenue = Unit Price × Quantity × (1 − Discount).  Orders = distinct Order IDs.  AOV = Revenue ÷ Orders.", f(10)),
    ("Avg Discount = 1 − Revenue ÷ Gross Sales.  Region 'Unknown' = blank region in the source system.", f(10)),
    ("", None),
    (f"Built by {AUTHOR} · {EMAIL} · Excel, Power Query logic, SUMIFS, INDEX/MATCH, data validation, charts", f(10, italic=True, color=GREY)),
]
for i, (txt, ft) in enumerate(lines, 1):
    A.cell(i, 1, txt)
    if ft:
        A.cell(i, 1).font = ft
A.column_dimensions["A"].width = 120

# ---------------------------------------------------------------- Start Here (plain-English cover)
RV, OD = R_REV, R_ORD
build_start_sheet(
    wb,
    title="Sales Performance Dashboard 2025",
    subtitle="Online home & kitchen shop, Greece  ·  5,137 messy order lines turned into one clear, interactive dashboard",
    question="How did the shop do in 2025, where does the money come from, and what should change in 2026?",
    findings=[
        (f"=SUM({RV})", "€#,##0",
         f'="in revenue from "&TEXT(SUM({OD}),"#,##0")&" orders. The average order was "&TEXT(SUM({RV})/SUM({OD}),"€0")&", after an average discount of "&TEXT(1-SUM({RV})/SUM({R_GROSS}),"0%")&"."'),
        (f'=SUMIFS({RV},{R_MONTH},">="&DATE(2025,11,1))/SUM({RV})', "0%",
         "of the whole year's sales came in just November and December. Stock and ad budget for Q4 should be booked by September."),
        (f'=SUMIFS({RV},{R_REGION},"Attica")/SUM({RV})', "0%",
         "of revenue comes from Attica alone. The rest of Greece is under-served: regional free-shipping offers are the clearest growth opportunity."),
        (f"=(LARGE(Calc!$V${p_first}:$V${p_last},1)+LARGE(Calc!$V${p_first}:$V${p_last},2)+LARGE(Calc!$V${p_first}:$V${p_last},3))/SUM({RV})", "0%",
         "of revenue depends on only 3 products (Floor Lamp, Cast Iron Pot, Wall Mirror). If one runs out of stock, sales drop sharply: keep safety stock."),
        (f'=SUMIFS({RV},{R_CHANNEL},"Mobile App")/SUMIFS({OD},{R_CHANNEL},"Mobile App")', "€0.00",
         f'="average order in the Mobile App, vs "&TEXT(SUMIFS({RV},{R_CHANNEL},"Website")/SUMIFS({OD},{R_CHANNEL},"Website"),"€0.00")&" on the website. Pushing app installs is worth testing."'),
    ],
    how_to=[
        "Open the Dashboard tab.",
        "Click a yellow box (Region or Channel) and pick from the list. Every number, chart and sentence updates instantly.",
        "Want the detail behind a number? The Data tab has every clean order; the Cleaning Log shows exactly what was fixed and why.",
    ],
    sheets=[
        ("Dashboard", "The one-page answer: KPI cards, plain-English insights, 5 charts and a month-by-month table, with 2 drop-down filters."),
        ("Data", "Every clean order line (5,011 rows) in an Excel Table. Revenue and Month are formulas, not typed numbers."),
        ("Cleaning Log", "Each cleaning step with row counts before and after, so every number can be traced back to the raw file."),
        ("Raw Export", "The original file exactly as received: mixed date formats, duplicates, € signs in prices, 26 spellings of regions."),
        ("Calc", "Behind-the-scenes formula tables that feed the charts. No need to touch anything here."),
        ("About", "Definitions of every metric (what 'Revenue', 'Orders' and 'Avg Discount' mean)."),
    ],
    data_note="Data note: synthetic demo data generated to look like a real Greek e-shop export, with realistic problems. No real customers. "
              "All findings above are live formulas on the Data tab.",
)
ws_dash.sheet_properties.tabColor = ACCENT
for w_ in (ws_calc, ws_data, ws_log, ws_raw, ws_about):
    w_.sheet_properties.tabColor = "B8C0CC"
wb.active = 0

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("Saved", OUT)
