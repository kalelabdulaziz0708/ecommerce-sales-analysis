# 📊 E-Commerce Sales Analysis — Data Analyst Portfolio Project

A complete, end-to-end data analysis project using **Excel** and **Power BI**.
This repository contains a realistic e-commerce sales dataset, a finished
Excel dashboard, and step-by-step guides that walk you from raw data to
insights and a business presentation.

> **Why this project works for a portfolio:** it is self-contained (you bring
> your own data), it answers clear business questions, and it demonstrates the
> exact skills recruiters look for — data cleaning, aggregation, formulas,
> pivot tables, DAX, data visualization, and storytelling.

---

## 🎯 Business Problem

You are a data analyst for an online retail company. The business team wants to
understand **where revenue and profit come from**, and **how to grow profit**
without simply increasing sales volume. You must answer:

1. Which **product categories and sub-categories** drive the most sales and profit?
2. Which **regions and customer segments** are the most valuable?
3. How do **discounts** affect profitability?
4. What is the **sales trend** over time, and where are the seasonal peaks?
5. Which products have the **highest return rates** and why does that matter?

---

## 🧰 Tools & Skills Demonstrated

| Tool | What you will do |
|------|------------------|
| **Excel** | Data cleaning, calculated columns, `SUMIFS` / `XLOOKUP` / `IF`, pivot tables, native charts, KPI dashboard |
| **Power BI** | Data modeling (star schema), DAX measures, time intelligence, interactive dashboard, publishing to Power BI Service |

**Skills for your resume:** data cleaning · exploratory data analysis (EDA) ·
pivot tables · Excel formulas · DAX · data modeling · data visualization ·
business storytelling · KPI reporting.

---

## 📁 Repository Structure

```
ecommerce-sales-analysis-portfolio/
├── README.md                          ← this file
├── data/
│   ├── ecommerce_sales_2023_2024.csv  ← raw dataset (11,201 records)
│   └── ecommerce_sales_2023_2024.xlsx ← same data as an Excel table
├── excel/
│   └── ecommerce_analysis_dashboard.xlsx ← finished Excel dashboard (KPI + 7 charts)
├── docs/
│   ├── 01-data-dictionary.md          ← every column explained
│   ├── 02-excel-analysis-guide.md     ← step-by-step Excel walkthrough
│   ├── 03-powerbi-dashboard-guide.md  ← step-by-step Power BI walkthrough
│   ├── 04-dax-formulas-reference.md   ← every DAX measure you need
│   ├── 05-insights-and-storytelling.md← findings + how to present them
│   └── 06-dataset-download-links.md   ← free public datasets to expand your portfolio
└── scripts/
    ├── generate_dataset.py            ← how the dataset was created
    └── build_excel_dashboard.py       ← how the Excel dashboard was built
```

---

## 📦 The Dataset at a Glance

- **Records:** 11,201 order line items · **Orders:** 4,500 · **Customers:** ~4,400
- **Period:** January 2023 – December 2024
- **21 columns:** order info, customer, product, sales, discount, profit, shipping, returns
- **Total Sales:** **$14,231,221** · **Total Profit:** **$3,862,964** · **Margin:** **27.1%**

Full column definitions are in [`docs/01-data-dictionary.md`](docs/01-data-dictionary.md).

---

## 🔎 Key Findings (Preview)

1. **Technology is the revenue engine** — **$10.55M** in sales (74% of total) and
   **$3.12M** in profit. But **Office Supplies** has the best profit margin at
   **43.3%**, despite its small sales volume.
2. **Furniture is the problem child** — the lowest margin (**17.4%**) and the
   highest return rate (**6.1%**).
3. **Deep discounts destroy profit.** Orders with a **45% discount** average a
   **-13.4%** margin — the company *loses money* on those sales.
4. **Sales are seasonal** — the best month is **December 2023 ($1.07M)**; the
   worst is **February 2023 ($340K)**.
5. **The East region leads revenue ($4.31M)**, followed by West ($3.94M).
   Year-over-year growth is modest at **~1%**.

The full narrative and recommendations are in
[`docs/05-insights-and-storytelling.md`](docs/05-insights-and-storytelling.md).

---

## 🚀 How to Use This Project

### Option A — Study the finished work
1. Open `excel/ecommerce_analysis_dashboard.xlsx` to see the final dashboard.
2. Read the guides in `docs/` to understand *how* each result was produced.

### Option B — Reproduce it yourself (recommended for learning)
1. Start with [`docs/01-data-dictionary.md`](docs/01-data-dictionary.md) to understand the data.
2. Follow [`docs/02-excel-analysis-guide.md`](docs/02-excel-analysis-guide.md) to rebuild the analysis in Excel.
3. Follow [`docs/03-powerbi-dashboard-guide.md`](docs/03-powerbi-dashboard-guide.md) to build the interactive dashboard.

### Option C — Present it
Use [`docs/05-insights-and-storytelling.md`](docs/05-insights-and-storytelling.md)
to structure your presentation and practice interview answers.

---

## 🔗 More Free Datasets

Want to add more projects to your portfolio? See
[`docs/06-dataset-download-links.md`](docs/06-dataset-download-links.md) for a
curated list of free, high-quality datasets (Superstore, Olist, UK Retail, and more).

---

## 📬 Author

Replace this section with your name, role, and links (GitHub, LinkedIn, portfolio site).

*Generated dataset — no real customer data is used.*
