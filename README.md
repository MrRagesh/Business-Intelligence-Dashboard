# Business Intelligence Dashboard

An interactive sales, customer and regional performance dashboard built in **Microsoft Excel**, with data cleaning in Python. No macros or add-ins required.

![Dashboard preview](screenshots/dashboard.png)

## Objectives covered

| Objective | Implementation |
|---|---|
| Build an interactive BI dashboard | `dashboard/Business_Intelligence_Dashboard.xlsx` |
| Connect and clean data | `data/raw/` → `scripts/2_clean_data.py` → `data/cleaned/` |
| Sales visualizations | Monthly trend, sales by category, profit by sub-category |
| Customer visualizations | Top 10 customers, sales by segment |
| Regional visualizations | Sales by region, state-level analysis table |
| Filters and interactivity | Dropdown filters for Year, Region, Category, Segment |
| Highlight key insights | Insights panel that recalculates with the filters |
| Workbook, datasets, docs on GitHub | This repository |

> The original brief names Tableau Public. This version is implemented in Excel; see [docs/TABLEAU_OPTIONAL.md](docs/TABLEAU_OPTIONAL.md) to recreate it in Tableau Public.

## Tools
Excel, CSV, Python (pandas, openpyxl)

## Dataset
Synthetic sample data created for this project: 4,000 orders, 300 customers, 4 regions of India, Jan 2023 to Dec 2025. The raw file has 4,120 rows with deliberate quality issues (duplicates, inconsistent case, extra spaces, blank values).

## Key insights (no filters applied)
- Total sales: **₹17.42 crore**; total profit: **₹1.86 crore**; profit margin: **10.7%**
- **South** is the highest-selling region (₹5.41 crore)
- **Technology** is the top category (₹13.20 crore)
- **October** is the peak sales month (₹2.37 crore, all years combined)
- **Laptops** generate the most profit (₹1.04 crore)
- **Tables** are loss-making (-₹11.56 lakh), so pricing and discounts need review

## Project structure
```
Business-Intelligence-Dashboard/
├── dashboard/   Business_Intelligence_Dashboard.xlsx
├── data/
│   ├── raw/     sales_raw.csv
│   └── cleaned/ sales_clean.csv
├── scripts/     data generation, cleaning, dashboard build
├── docs/        run guide, Tableau notes
├── screenshots/ dashboard.png
├── requirements.txt
└── README.md
```

## Quick start
1. Download or clone the repository.
2. Open `dashboard/Business_Intelligence_Dashboard.xlsx` in Excel.
3. Pick values in the yellow filter boxes.

Full steps: [docs/RUN_GUIDE.md](docs/RUN_GUIDE.md)
