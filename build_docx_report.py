"""
Build a polished Word (.docx) project report for the e-commerce analysis.
This is a single, shareable document suitable for job applications.
"""
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "E-Commerce_Sales_Analysis_Report.docx"

ACCENT = RGBColor(0x1F, 0x4E, 0x78)
GRAY = RGBColor(0x59, 0x59, 0x59)

doc = Document()

# Base style
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(11)

def heading(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = ACCENT
    return h

def para(text, bold=False, color=None, size=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    if color:
        run.font.color.rgb = color
    if size:
        run.font.size = Pt(size)
    return p

def bullet(text):
    return doc.add_paragraph(text, style="List Bullet")

# ---- Title ----
t = doc.add_paragraph()
t.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = t.add_run("E-Commerce Sales Analysis")
run.bold = True
run.font.size = Pt(26)
run.font.color.rgb = ACCENT

s = doc.add_paragraph()
s.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = s.add_run("A Data Analyst Portfolio Project · Excel & Power BI")
run.font.size = Pt(13)
run.font.color.rgb = GRAY

para("", size=4)
para("Prepared as a complete portfolio case study. All data is synthetic.", color=GRAY, size=9)
doc.add_paragraph()

# ---- Executive Summary ----
heading("Executive Summary", 0)
para("I analyzed two years (2023–2024) of e-commerce sales — 11,201 order lines "
     "across 4,500 orders and 21 fields — totaling $14,231,221 in revenue and "
     "$3,862,964 in profit (27.1% margin). The analysis reveals that Technology "
     "drives 74% of revenue and 81% of profit, while deep discounts (30% or more) "
     "destroy margin: orders with a 45% discount average a -13.4% margin. Furniture "
     "combines the lowest margin (17.4%) with the highest return rate (6.1%). "
     "Recommended actions: cap discounts at 20–30%, rework the Furniture line, and "
     "bundle high-margin Office Supplies at checkout.")

# ---- Business Problem ----
heading("1. Business Problem", 1)
para("An online retailer wants to understand where revenue and profit come from, and "
     "how to grow profit without simply increasing sales volume. The guiding questions:")
for q in [
    "Which product categories and sub-categories drive the most sales and profit?",
    "Which regions and customer segments are the most valuable?",
    "How do discounts affect profitability?",
    "What is the sales trend, and where are the seasonal peaks?",
    "Which products have the highest return rates, and why does that matter?",
]:
    bullet(q)

# ---- Data & Methodology ----
heading("2. Data & Methodology", 1)
para("Dataset: ecommerce_sales_2023_2024.csv (11,201 rows × 21 columns). "
     "Key fields include Order ID, Order/Ship Date, Customer, Segment, Region, "
     "Category, Sub-Category, Sales, Quantity, Discount, Profit, Shipping Mode, "
     "Payment Method, and Returned.", bold=False)

para("Tools & workflow:", bold=True)
for t in [
    "Excel — data cleaning, calculated columns (profit margin, year, month), "
    "SUMIFS/XLOOKUP formulas, pivot tables, native charts, and a KPI dashboard.",
    "Power BI — star-schema data model (fact + dimension tables), a Calendar date "
    "table, DAX measures including time intelligence, and an interactive dashboard.",
]:
    bullet(t)

# ---- Findings ----
heading("3. Findings", 1)

heading("3.1 Technology is the revenue engine", 2)
table = doc.add_table(rows=1, cols=4)
table.style = "Light Grid Accent 1"
hdr = table.rows[0].cells
for i, h in enumerate(["Category", "Sales", "Profit", "Margin"]):
    hdr[i].text = h
    for r in hdr[i].paragraphs[0].runs:
        r.bold = True
for row in [
    ("Technology", "$10,553,853", "$3,118,044", "29.5%"),
    ("Furniture", "$3,274,809", "$570,473", "17.4%"),
    ("Office Supplies", "$402,560", "$174,446", "43.3%"),
]:
    cells = table.add_row().cells
    for i, v in enumerate(row):
        cells[i].text = v

para("Technology contributes 74% of sales and 81% of profit. Within it, Machines "
     "($1.67M profit) and Phones ($789K) are the top profit drivers. Office Supplies, "
     "while only 3% of sales, has the best margin (43.3%).")

heading("3.2 Deep discounts destroy profit", 2)
para("The strongest insight: as discount rises, margin collapses and turns negative.")
table2 = doc.add_table(rows=1, cols=2)
table2.style = "Light Grid Accent 1"
hdr2 = table2.rows[0].cells
hdr2[0].text = "Discount"
hdr2[1].text = "Avg Profit Margin"
for r in hdr2[0].paragraphs[0].runs + hdr2[1].paragraphs[0].runs:
    r.bold = True
for row in [("0%", "37.7%"), ("10%", "30.7%"), ("20%", "22.3%"),
            ("30%", "10.6%"), ("45%", "-13.4%")]:
    cells = table2.add_row().cells
    cells[0].text = row[0]
    cells[1].text = row[1]

para("At 45% discount the company loses money on every sale — the single most "
     "impactful lever for improving profitability.")

heading("3.3 Seasonal sales pattern", 2)
para("Sales peak in December 2023 ($1.07M, holiday season) and trough in February "
     "2023 ($341K). Year-over-year growth is modest at ~1% ($7.08M → $7.15M), "
     "signaling the business is flat and needs a growth strategy.")

heading("3.4 Geography & customer mix", 2)
for r in [
    "Regions — East leads ($4.31M), then West ($3.94M), Central ($3.28M), South ($2.71M).",
    "Segments — Consumer is the largest ($7.13M, 2,236 orders); Corporate has the "
    "highest average order value.",
    "Top states — Massachusetts, Pennsylvania, Connecticut, Nevada, New Jersey.",
    "Returns — Furniture has the highest return rate (6.1%), above Office Supplies "
    "and Technology (5.4% each).",
]:
    bullet(r)

# ---- Recommendations ----
heading("4. Recommendations", 1)
table3 = doc.add_table(rows=1, cols=3)
table3.style = "Light Grid Accent 1"
hdr3 = table3.rows[0].cells
for i, h in enumerate(["#", "Recommendation", "Expected Impact"]):
    hdr3[i].text = h
    for r in hdr3[i].paragraphs[0].runs:
        r.bold = True
for row in [
    ("1", "Cap discounts at 20–30%; stop 45% loss-making promos", "Recover margin directly"),
    ("2", "Rework Furniture: pricing, shipping cost, drop worst sub-categories", "Higher margin, fewer returns"),
    ("3", "Bundle Office Supplies at checkout with Technology orders", "Raise blended margin cheaply"),
    ("4", "Build a Corporate segment program", "Grow high-value orders"),
    ("5", "Shift marketing to East/West and the Q4 peak", "Better marketing ROI"),
]:
    cells = table3.add_row().cells
    for i, v in enumerate(row):
        cells[i].text = v

# ---- Conclusion ----
heading("5. Conclusion", 1)
para("This project demonstrates a full analyst workflow — cleaning and validating "
     "data, aggregating it with Excel formulas and pivot tables, modeling it in a "
     "star schema in Power BI, and translating the numbers into concrete, "
     "prioritized business recommendations.")

# ---- Appendix ----
heading("Appendix — Repository Contents", 1)
for r in [
    "data/ — dataset in CSV and Excel formats",
    "excel/ecommerce_analysis_dashboard.xlsx — finished Excel dashboard (7 charts + KPIs)",
    "docs/ — data dictionary, Excel guide, Power BI guide, DAX reference, insights, and dataset links",
    "scripts/ — the Python scripts that generated the dataset and built the dashboard",
]:
    bullet(r)

para("", size=4)
para("More free datasets: see docs/06-dataset-download-links.md", color=GRAY, size=9)

doc.save(OUT)
print("Saved report:", OUT)
