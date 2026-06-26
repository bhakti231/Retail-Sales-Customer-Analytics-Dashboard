# Retail Sales & Customer Analytics Dashboard

A complete, production-ready data analytics portfolio project that demonstrates the full workflow from raw retail data to cleaned datasets, SQL analysis, visual exploration, dashboards, reports, and business recommendations.

![Monthly Sales Trend](images/monthly_sales_trend.png)

## Project Overview

This project analyzes a realistic synthetic retail dataset with more than 50,000 records. It is designed for Data Analyst, Business Analyst, and entry-level Data Science portfolio use.

## Objectives

- Clean and prepare raw retail sales data.
- Analyze sales, product, customer, regional, payment, profit, shipping, and rating patterns.
- Build SQL queries for common business questions.
- Create dashboard-ready assets for Excel and Power BI.
- Generate business insights, recommendations, report, presentation, and resume material.

## Key KPIs

- Total Sales: `$18,621,812.09`
- Total Profit: `$3,763,281.29`
- Orders: `56,623`
- Average Order Value: `$328.87`
- Average Rating: `4.01 / 5`
- Repeat Customer Rate: `95.7%`

## Dataset Description

The dataset includes order, customer, geography, product, pricing, discount, sales, profit, shipping, payment, date, and customer rating fields.

## Technology Stack

Python 3, Pandas, NumPy, Matplotlib, Seaborn, Plotly, SQLite, Excel, Power BI, Jupyter Notebook, VS Code, Git, and GitHub.

## Project Structure

```text
Retail-Sales-Customer-Analytics/
├── data/
│   ├── retail_sales.csv
│   └── cleaned_sales.csv
├── notebooks/
│   ├── data_cleaning.ipynb
│   └── exploratory_analysis.ipynb
├── sql/
│   ├── database.sql
│   ├── business_queries.sql
│   └── retail_sales.db
├── dashboard/
│   ├── Retail_Sales_Excel_Dashboard.xlsx
│   ├── PowerBI_Dashboard_Blueprint.md
│   └── PowerBI.pbix
├── python/
│   ├── cleaning.py
│   ├── analysis.py
│   └── visualization.py
├── images/
├── docs/
├── reports/
├── presentation/
├── README.md
├── requirements.txt
├── LICENSE
└── .gitignore
```

## Installation Guide

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python python/cleaning.py
python python/analysis.py
python python/visualization.py
```

## SQL Queries

See [`sql/business_queries.sql`](sql/business_queries.sql) for 30+ business queries covering total sales, top customers, top products, revenue by region, monthly growth, customer segmentation, repeat customers, discount impact, and profitability.

## Dashboard Images

![Category Sales](images/category_sales.png)
![Top Products](images/top_products.png)
![State Sales](images/state_sales.png)

## Power BI Dashboard

The `dashboard/PowerBI_Dashboard_Blueprint.md` file defines pages, KPIs, charts, slicers, DAX measures, and layout guidance. A `PowerBI.pbix` placeholder file is included because `.pbix` files must be authored in Power BI Desktop from the cleaned CSV or SQLite database.

## Business Insights

- Best-selling product: `Smart Watch Fit`
- Most profitable product: `Smartphone X1`
- Most profitable state: `California`
- Peak sales month: `2024-08`

More insights are available in [`docs/business_insights.md`](docs/business_insights.md).

## Future Enhancements

- Sales forecasting using time-series models.
- Customer lifetime value and churn risk modeling.
- Market basket analysis.
- Automated data refresh pipeline.
- Published Power BI Service dashboard.

## Resume Description

Built an end-to-end retail analytics dashboard using Python, SQL, Excel, and Power BI-ready assets to clean 50k+ transactions, analyze sales and customer behavior, and deliver executive recommendations.
