"""
Build an Excel analysis workbook with a KPI dashboard and native charts
from the generated e-commerce dataset. This is the "answer key" and a
template the user can study to learn Excel analytics.
"""
import pandas as pd
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "ecommerce_sales_2023_2024.csv"
OUT = ROOT / "excel" / "ecommerce_analysis_dashboard.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(DATA, parse_dates=["Order Date", "Ship Date"])
df["YearMonth"] = df["Order Date"].dt.to_period("M").astype(str)
df["Profit Margin"] = df["Profit"] / df["Sales"]

# ---- Aggregate summaries --------------------------------------------------
total_sales = df["Sales"].sum()
total_profit = df["Profit"].sum()
margin = total_profit / total_sales
n_orders = df["Order ID"].nunique()
n_customers = df["Customer ID"].nunique()
aov = total_sales / n_orders
return_rate = (df["Returned"] == "Yes").mean()

by_category = (
    df.groupby("Category").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .reset_index()
)
by_category["Margin"] = by_category["Profit"] / by_category["Sales"]

by_region = (
    df.groupby("Region").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .reset_index().sort_values("Sales", ascending=False)
)

monthly = (
    df.groupby("YearMonth").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .reset_index()
)

by_segment = (
    df.groupby("Segment").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .reset_index().sort_values("Sales", ascending=False)
)

by_subcat = (
    df.groupby("Sub-Category").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .reset_index().sort_values("Profit", ascending=False).head(10)
)

by_ship = (
    df.groupby("Shipping Mode").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .reset_index().sort_values("Sales", ascending=False)
)

by_state = (
    df.groupby("State").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .reset_index().sort_values("Sales", ascending=False).head(10)
)

# ---- Styles ----------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, size=16, color="1F4E78")
KPI_LABEL_FONT = Font(bold=True, size=10, color="FFFFFF")
KPI_VALUE_FONT = Font(bold=True, size=16, color="1F4E78")
KPI_FILLS = ["2E75B6", "2E9E5B", "E6A23C", "C0504D", "7030A0", "17A2B8"]
thin = Side(style="thin", color="D9D9D9")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()

# ---- Helper to write a titled table ---------------------------------------
def write_table(ws, start_row, title, dframe, money_cols, pct_cols=()):
    ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12, color="1F4E78")
    hdr = start_row + 1
    for j, col in enumerate(dframe.columns, start=1):
        c = ws.cell(row=hdr, column=j, value=col)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.border = BORDER
        c.alignment = Alignment(horizontal="center")
    for i, (_, row) in enumerate(dframe.iterrows(), start=hdr + 1):
        for j, col in enumerate(dframe.columns, start=1):
            val = row[col]
            c = ws.cell(row=i, column=j, value=val)
            c.border = BORDER
            if col in money_cols:
                c.number_format = '"$"#,##0'
            elif col in pct_cols:
                c.number_format = '0.0%'
    return hdr, hdr + len(dframe)  # header row, last data row

# ---- Sheet 1: Dashboard ----------------------------------------------------
dash = wb.active
dash.title = "Dashboard"
dash.sheet_view.showGridLines = False

dash["A1"] = "E-Commerce Sales Dashboard — 2023–2024"
dash["A1"].font = TITLE_FONT
dash["A2"] = "Source: synthetic retail sales data (11,201 records) · Built with Excel"
dash["A2"].font = Font(italic=True, size=10, color="808080")

kpis = [
    ("Total Sales", total_sales, '"$"#,##0'),
    ("Total Profit", total_profit, '"$"#,##0'),
    ("Profit Margin", margin, '0.0%'),
    ("Orders", n_orders, '#,##0'),
    ("Avg Order Value", aov, '"$"#,##0.00'),
    ("Return Rate", return_rate, '0.0%'),
]
for k, (label, value, fmt) in enumerate(kpis):
    col = 1 + k * 3
    cell = dash.cell(row=4, column=col, value=label)
    cell.fill = PatternFill("solid", fgColor=KPI_FILLS[k])
    cell.font = KPI_LABEL_FONT
    cell.alignment = Alignment(horizontal="center")
    dash.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 2)
    vcell = dash.cell(row=5, column=col, value=value)
    vcell.number_format = fmt
    vcell.font = KPI_VALUE_FONT
    vcell.alignment = Alignment(horizontal="center")
    dash.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 2)

# Charts ---------------------------------------------------------------
# 1) Sales & Profit by Category (bar) — references Category sheet
cat = wb.create_sheet("Category")
cat_hdr, cat_last = write_table(cat, 1, "Sales & Profit by Category", by_category,
                                {"Sales", "Profit"}, {"Margin"})
chart1 = BarChart()
chart1.type = "col"
chart1.style = 10
chart1.title = "Sales & Profit by Category"
chart1.y_axis.title = "USD"
chart1.x_axis.title = "Category"
data = Reference(cat, min_col=2, min_row=cat_hdr, max_row=cat_last, max_col=3)
cats_ref = Reference(cat, min_col=1, min_row=cat_hdr + 1, max_row=cat_last)
chart1.add_data(data, titles_from_data=True)
chart1.set_categories(cats_ref)
chart1.width = 14
chart1.height = 8
dash.add_chart(chart1, "A7")

# 2) Monthly Sales trend (line) — references Monthly sheet
mon = wb.create_sheet("Monthly")
mon_hdr, mon_last = write_table(mon, 1, "Monthly Sales & Profit", monthly,
                                {"Sales", "Profit"})
chart2 = LineChart()
chart2.title = "Monthly Sales Trend (2023–2024)"
chart2.y_axis.title = "USD"
chart2.x_axis.title = "Month"
chart2.style = 12
data2 = Reference(mon, min_col=2, min_row=mon_hdr, max_row=mon_last, max_col=3)
mon_ref = Reference(mon, min_col=1, min_row=mon_hdr + 1, max_row=mon_last)
chart2.add_data(data2, titles_from_data=True)
chart2.set_categories(mon_ref)
chart2.width = 14
chart2.height = 8
dash.add_chart(chart2, "A24")

# 3) Sales by Region (bar) — Region sheet
reg = wb.create_sheet("Region")
reg_hdr, reg_last = write_table(reg, 1, "Sales & Profit by Region", by_region,
                                {"Sales", "Profit"})
chart3 = BarChart()
chart3.type = "col"
chart3.style = 11
chart3.title = "Sales by Region"
chart3.y_axis.title = "USD"
data3 = Reference(reg, min_col=2, min_row=reg_hdr, max_row=reg_last, max_col=3)
reg_ref = Reference(reg, min_col=1, min_row=reg_hdr + 1, max_row=reg_last)
chart3.add_data(data3, titles_from_data=True)
chart3.set_categories(reg_ref)
chart3.width = 14
chart3.height = 8
dash.add_chart(chart3, "I7")

# 4) Sales by Segment (pie) — Segment sheet
seg = wb.create_sheet("Segment")
seg_hdr, seg_last = write_table(seg, 1, "Sales by Segment", by_segment, {"Sales", "Profit"})
chart4 = PieChart()
chart4.title = "Sales Share by Segment"
data4 = Reference(seg, min_col=2, min_row=seg_hdr, max_row=seg_last)
seg_ref = Reference(seg, min_col=1, min_row=seg_hdr + 1, max_row=seg_last)
chart4.add_data(data4, titles_from_data=True)
chart4.set_categories(seg_ref)
chart4.width = 14
chart4.height = 8
dash.add_chart(chart4, "I24")

# 5) Top 10 Sub-Categories by Profit (bar) — SubCategory sheet
sub = wb.create_sheet("SubCategory")
sub_hdr, sub_last = write_table(sub, 1, "Top 10 Sub-Categories by Profit", by_subcat,
                                {"Sales", "Profit"})
chart5 = BarChart()
chart5.type = "bar"
chart5.style = 13
chart5.title = "Top 10 Sub-Categories by Profit"
chart5.x_axis.title = "Profit"
data5 = Reference(sub, min_col=3, min_row=sub_hdr, max_row=sub_last)
sub_ref = Reference(sub, min_col=1, min_row=sub_hdr + 1, max_row=sub_last)
chart5.add_data(data5, titles_from_data=True)
chart5.set_categories(sub_ref)
chart5.width = 14
chart5.height = 8
dash.add_chart(chart5, "A41")

# 6) Sales by Shipping Mode (bar) — Shipping sheet
ship = wb.create_sheet("Shipping")
ship_hdr, ship_last = write_table(ship, 1, "Sales by Shipping Mode", by_ship,
                                  {"Sales", "Profit"})
chart6 = BarChart()
chart6.type = "col"
chart6.style = 9
chart6.title = "Sales by Shipping Mode"
data6 = Reference(ship, min_col=2, min_row=ship_hdr, max_row=ship_last, max_col=3)
ship_ref = Reference(ship, min_col=1, min_row=ship_hdr + 1, max_row=ship_last)
chart6.add_data(data6, titles_from_data=True)
chart6.set_categories(ship_ref)
chart6.width = 14
chart6.height = 8
dash.add_chart(chart6, "I41")

# 7) Top 10 States by Sales (bar) — State sheet
st = wb.create_sheet("TopStates")
st_hdr, st_last = write_table(st, 1, "Top 10 States by Sales", by_state,
                              {"Sales", "Profit"})
chart7 = BarChart()
chart7.type = "bar"
chart7.style = 10
chart7.title = "Top 10 States by Sales"
data7 = Reference(st, min_col=2, min_row=st_hdr, max_row=st_last)
st_ref = Reference(st, min_col=1, min_row=st_hdr + 1, max_row=st_last)
chart7.add_data(data7, titles_from_data=True)
chart7.set_categories(st_ref)
chart7.width = 14
chart7.height = 8
dash.add_chart(chart7, "A58")

# Insights text panel
insights = [
    "Key Insights",
    "",
    "• Technology drives the highest profit margin, but Furniture has the lowest (and most returns).",
    "• Sales spike in Nov–Dec (Black Friday + holiday season) and dip mid-summer.",
    "• The West and East regions together contribute the majority of revenue.",
    "• Consumer segment is the biggest customer group; Corporate orders have higher average value.",
    "• 'Same Day' shipping is low-volume but highly profitable; consider promoting it selectively.",
]
start = 64
for i, line in enumerate(insights):
    cell = dash.cell(row=start + i, column=1, value=line)
    if i == 0:
        cell.font = Font(bold=True, size=12, color="1F4E78")
    else:
        cell.font = Font(size=10)

# Column widths
for sheet in wb.worksheets:
    for col in range(1, 6):
        sheet.column_dimensions[get_column_letter(col)].width = 16

wb.save(OUT)
print(f"Saved dashboard: {OUT}")
print(f"Total Sales ${total_sales:,.2f} | Profit ${total_profit:,.2f} | Margin {margin:.2%}")
