from __future__ import annotations

import json
import math
import os
import random
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path

import nbformat as nbf
import numpy as np
import pandas as pd
import plotly.express as px
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor as PptxRGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches as PptxInches
from pptx.util import Pt as PptxPt


ROOT = Path.cwd()
os.environ.setdefault("MPLCONFIGDIR", str(ROOT / ".matplotlib-cache"))

import matplotlib
matplotlib.use("Agg")
from matplotlib import pyplot as plt
import seaborn as sns

RNG = np.random.default_rng(42)
random.seed(42)


def ensure_dirs() -> None:
    for folder in [
        "data",
        "notebooks",
        "sql",
        "dashboard",
        "python",
        "images",
        "docs",
        "reports",
        "presentation",
    ]:
        (ROOT / folder).mkdir(exist_ok=True)


def generate_raw_data(rows: int = 60_000) -> pd.DataFrame:
    categories = {
        "Electronics": [
            ("Smartphone X1", "NovaTech", 549, 0.18),
            ("Bluetooth Speaker", "SoundPeak", 89, 0.25),
            ("Laptop Pro 14", "NovaTech", 1199, 0.16),
            ("Noise Canceling Headphones", "Auralux", 249, 0.24),
            ("Smart Watch Fit", "PulseWare", 199, 0.22),
        ],
        "Fashion": [
            ("Denim Jacket", "UrbanStitch", 79, 0.34),
            ("Running Shoes", "StrideCo", 112, 0.28),
            ("Cotton T-Shirt", "Everyday", 24, 0.42),
            ("Leather Wallet", "LuxeLine", 45, 0.38),
            ("Summer Dress", "ModeHaus", 68, 0.31),
        ],
        "Home & Kitchen": [
            ("Air Fryer 5L", "HomeChef", 129, 0.26),
            ("Ceramic Dinner Set", "TableNest", 96, 0.32),
            ("Vacuum Cleaner", "Cleanora", 179, 0.21),
            ("Coffee Maker", "BrewLab", 139, 0.24),
            ("Memory Foam Pillow", "SleepWell", 52, 0.36),
        ],
        "Beauty": [
            ("Skin Care Kit", "GlowLab", 64, 0.44),
            ("Hair Dryer Pro", "StyleEase", 71, 0.30),
            ("Matte Lipstick Set", "ColorMuse", 28, 0.50),
            ("Fragrance Mist", "AuraBelle", 35, 0.46),
            ("Face Serum", "GlowLab", 48, 0.49),
        ],
        "Sports": [
            ("Yoga Mat", "FlexFit", 34, 0.40),
            ("Dumbbell Set", "IronPulse", 115, 0.27),
            ("Cycling Helmet", "RideSafe", 58, 0.33),
            ("Football", "FieldPro", 29, 0.38),
            ("Resistance Bands", "FlexFit", 22, 0.45),
        ],
        "Grocery": [
            ("Organic Coffee Beans", "FarmFresh", 18, 0.18),
            ("Olive Oil 1L", "Meditera", 16, 0.16),
            ("Protein Granola", "NutriBite", 11, 0.22),
            ("Premium Tea Box", "Leaf&Co", 14, 0.24),
            ("Dark Chocolate Pack", "CocoaCraft", 9, 0.26),
        ],
    }
    cities = [
        ("New York", "New York", "USA"),
        ("Los Angeles", "California", "USA"),
        ("Chicago", "Illinois", "USA"),
        ("Houston", "Texas", "USA"),
        ("Phoenix", "Arizona", "USA"),
        ("Seattle", "Washington", "USA"),
        ("Miami", "Florida", "USA"),
        ("Denver", "Colorado", "USA"),
        ("Boston", "Massachusetts", "USA"),
        ("Atlanta", "Georgia", "USA"),
        ("Dallas", "Texas", "USA"),
        ("San Francisco", "California", "USA"),
    ]
    first_names = [
        "Alex",
        "Jordan",
        "Taylor",
        "Morgan",
        "Casey",
        "Riley",
        "Avery",
        "Jamie",
        "Quinn",
        "Drew",
        "Sam",
        "Reese",
    ]
    last_names = [
        "Carter",
        "Nguyen",
        "Patel",
        "Johnson",
        "Garcia",
        "Brown",
        "Lee",
        "Martin",
        "Wilson",
        "Anderson",
        "Thomas",
        "Moore",
    ]
    payment_methods = ["Credit Card", "Debit Card", "UPI", "PayPal", "Cash", "Gift Card"]
    category_weights = np.array([0.22, 0.18, 0.17, 0.15, 0.14, 0.14])
    city_weights = np.array([0.12, 0.10, 0.09, 0.09, 0.07, 0.08, 0.07, 0.07, 0.08, 0.07, 0.08, 0.08])

    records = []
    start_date = datetime(2023, 1, 1)
    for i in range(rows):
        category = RNG.choice(list(categories.keys()), p=category_weights)
        product_name, brand, base_price, margin = random.choice(categories[category])
        city, state, country = cities[int(RNG.choice(len(cities), p=city_weights))]
        customer_num = int(RNG.integers(10000, 22000))
        order_date = start_date + timedelta(days=int(RNG.integers(0, 1095)))
        quantity = int(np.clip(RNG.poisson(2.2) + 1, 1, 12))
        season_boost = 1.15 if order_date.month in [11, 12] else 1.0
        unit_price = round(base_price * season_boost * RNG.normal(1.0, 0.08), 2)
        discount = round(float(np.clip(RNG.beta(2, 9) * 0.45, 0, 0.45)), 3)
        sales = round(quantity * unit_price * (1 - discount), 2)
        shipping_cost = round(max(3.99, sales * RNG.uniform(0.015, 0.055)), 2)
        profit = round(sales * margin - shipping_cost - sales * discount * 0.12, 2)
        delivery_date = order_date + timedelta(days=int(RNG.integers(1, 9)))
        rating = round(float(np.clip(RNG.normal(4.1 - discount * 0.8, 0.65), 1, 5)), 1)
        records.append(
            {
                "Order ID": f"ORD-{202300000 + i}",
                "Customer ID": f"CUST-{customer_num}",
                "Customer Name": f"{random.choice(first_names)} {random.choice(last_names)}",
                "Gender": RNG.choice(["Female", "Male", "Non-binary"], p=[0.49, 0.48, 0.03]),
                "Age": int(np.clip(RNG.normal(38, 13), 18, 74)),
                "City": city,
                "State": state,
                "Country": country,
                "Product Category": category,
                "Product Name": product_name,
                "Brand": brand,
                "Quantity": quantity,
                "Unit Price": unit_price,
                "Discount": discount,
                "Sales": sales,
                "Profit": profit,
                "Shipping Cost": shipping_cost,
                "Payment Method": RNG.choice(payment_methods, p=[0.34, 0.22, 0.12, 0.17, 0.10, 0.05]),
                "Order Date": order_date.strftime("%Y-%m-%d"),
                "Delivery Date": delivery_date.strftime("%Y-%m-%d"),
                "Customer Rating": rating,
            }
        )

    df = pd.DataFrame(records)
    duplicate_sample = df.sample(350, random_state=42)
    df = pd.concat([df, duplicate_sample], ignore_index=True)
    for col in ["Customer Rating", "Discount", "Payment Method", "Customer Name"]:
        idx = RNG.choice(df.index, size=180, replace=False)
        df.loc[idx, col] = np.nan
    outlier_idx = RNG.choice(df.index, size=25, replace=False)
    df.loc[outlier_idx, "Quantity"] = df.loc[outlier_idx, "Quantity"] * 20
    df.loc[outlier_idx, "Sales"] = df.loc[outlier_idx, "Sales"] * 20
    df.loc[outlier_idx, "Profit"] = df.loc[outlier_idx, "Profit"] * 20
    return df


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    clean = df.copy()
    clean.columns = [c.strip().lower().replace(" ", "_") for c in clean.columns]
    clean = clean.drop_duplicates()
    clean["customer_name"] = clean["customer_name"].fillna("Unknown Customer")
    clean["payment_method"] = clean["payment_method"].fillna("Unknown")
    clean["discount"] = clean["discount"].fillna(clean["discount"].median())
    clean["customer_rating"] = clean["customer_rating"].fillna(clean["customer_rating"].median())
    for col in ["order_date", "delivery_date"]:
        clean[col] = pd.to_datetime(clean[col], errors="coerce")
    clean = clean.dropna(subset=["order_date", "delivery_date"])
    numeric_cols = ["age", "quantity", "unit_price", "discount", "sales", "profit", "shipping_cost", "customer_rating"]
    for col in numeric_cols:
        clean[col] = pd.to_numeric(clean[col], errors="coerce")
    clean = clean.dropna(subset=numeric_cols)
    for col in ["quantity", "sales", "profit", "shipping_cost"]:
        q1 = clean[col].quantile(0.01)
        q99 = clean[col].quantile(0.99)
        clean = clean[(clean[col] >= q1) & (clean[col] <= q99)]
    clean["year"] = clean["order_date"].dt.year
    clean["month"] = clean["order_date"].dt.month
    clean["month_name"] = clean["order_date"].dt.strftime("%b")
    clean["year_month"] = clean["order_date"].dt.to_period("M").astype(str)
    clean["delivery_days"] = (clean["delivery_date"] - clean["order_date"]).dt.days
    clean["profit_margin"] = np.where(clean["sales"] > 0, clean["profit"] / clean["sales"], 0)
    clean["age_group"] = pd.cut(
        clean["age"],
        bins=[17, 24, 34, 44, 54, 64, 100],
        labels=["18-24", "25-34", "35-44", "45-54", "55-64", "65+"],
    )
    clean["order_date"] = clean["order_date"].dt.strftime("%Y-%m-%d")
    clean["delivery_date"] = clean["delivery_date"].dt.strftime("%Y-%m-%d")
    return clean.reset_index(drop=True)


def compute_insights(df: pd.DataFrame) -> dict:
    monthly = df.groupby("year_month", as_index=False)["sales"].sum()
    category = df.groupby("product_category", as_index=False).agg(sales=("sales", "sum"), profit=("profit", "sum"))
    states = df.groupby("state", as_index=False).agg(sales=("sales", "sum"), profit=("profit", "sum"))
    products = df.groupby("product_name", as_index=False).agg(sales=("sales", "sum"), profit=("profit", "sum"), quantity=("quantity", "sum"))
    customers = df.groupby("customer_id", as_index=False).agg(sales=("sales", "sum"), orders=("order_id", "nunique"))
    return {
        "total_sales": float(df["sales"].sum()),
        "total_profit": float(df["profit"].sum()),
        "total_orders": int(df["order_id"].nunique()),
        "average_order_value": float(df.groupby("order_id")["sales"].sum().mean()),
        "best_selling_product": products.sort_values("quantity", ascending=False).iloc[0].to_dict(),
        "most_profitable_product": products.sort_values("profit", ascending=False).iloc[0].to_dict(),
        "top_category": category.sort_values("sales", ascending=False).iloc[0].to_dict(),
        "most_profitable_state": states.sort_values("profit", ascending=False).iloc[0].to_dict(),
        "peak_sales_month": monthly.sort_values("sales", ascending=False).iloc[0].to_dict(),
        "repeat_customer_rate": float((customers["orders"] > 1).mean()),
        "average_rating": float(df["customer_rating"].mean()),
        "recommendations": [
            "Increase inventory and promotions around the top category during November and December demand spikes.",
            "Use loyalty campaigns for repeat customers because multi-order buyers contribute a large share of revenue.",
            "Audit low-margin products with high discount rates and rebalance promotional depth by category.",
            "Prioritize regional campaigns in the highest-profit states and replicate their category mix in comparable markets.",
            "Improve delivery experience for orders with high shipping cost to protect customer ratings and profit margin.",
        ],
    }


def create_charts(df: pd.DataFrame) -> None:
    sns.set_theme(style="whitegrid")
    images = ROOT / "images"
    monthly = df.groupby("year_month", as_index=False)["sales"].sum()
    category = df.groupby("product_category", as_index=False)["sales"].sum().sort_values("sales", ascending=False)
    top_products = df.groupby("product_name", as_index=False)["sales"].sum().nlargest(10, "sales")
    state_sales = df.groupby("state", as_index=False)["sales"].sum().nlargest(10, "sales")
    ratings = df["customer_rating"]
    profit_category = df.groupby("product_category", as_index=False)["profit"].sum().sort_values("profit", ascending=False)

    plt.figure(figsize=(12, 6))
    sns.lineplot(data=monthly, x="year_month", y="sales", marker="o", color="#146C94")
    plt.xticks(rotation=60, ha="right")
    plt.title("Monthly Sales Trend")
    plt.tight_layout()
    plt.savefig(images / "monthly_sales_trend.png", dpi=180)
    plt.close()

    plt.figure(figsize=(10, 6))
    sns.barplot(data=category, x="sales", y="product_category", palette="viridis", hue="product_category", legend=False)
    plt.title("Sales by Product Category")
    plt.tight_layout()
    plt.savefig(images / "category_sales.png", dpi=180)
    plt.close()

    plt.figure(figsize=(10, 7))
    sns.barplot(data=top_products, x="sales", y="product_name", color="#3D8361")
    plt.title("Top 10 Products by Sales")
    plt.tight_layout()
    plt.savefig(images / "top_products.png", dpi=180)
    plt.close()

    plt.figure(figsize=(10, 6))
    sns.histplot(df["age"], bins=24, color="#E96479")
    plt.title("Customer Age Distribution")
    plt.tight_layout()
    plt.savefig(images / "age_distribution.png", dpi=180)
    plt.close()

    plt.figure(figsize=(10, 6))
    sns.barplot(data=state_sales, x="sales", y="state", color="#576CBC")
    plt.title("Top States by Sales")
    plt.tight_layout()
    plt.savefig(images / "state_sales.png", dpi=180)
    plt.close()

    plt.figure(figsize=(9, 6))
    sns.barplot(data=profit_category, x="profit", y="product_category", color="#DFA878")
    plt.title("Profit by Category")
    plt.tight_layout()
    plt.savefig(images / "profit_by_category.png", dpi=180)
    plt.close()

    px.line(monthly, x="year_month", y="sales", title="Interactive Monthly Sales Trend").write_html(images / "monthly_sales_trend.html")
    px.bar(category, x="product_category", y="sales", title="Interactive Category Sales").write_html(images / "category_sales.html")
    px.scatter(
        df.sample(5000, random_state=42),
        x="discount",
        y="profit_margin",
        color="product_category",
        size="sales",
        title="Discount vs Profit Margin",
    ).write_html(images / "discount_profit_scatter.html")


def write_python_modules() -> None:
    modules = {
        "python/cleaning.py": '''"""Data cleaning pipeline for the retail analytics project."""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd


RAW_PATH = Path("data/retail_sales.csv")
CLEAN_PATH = Path("data/cleaned_sales.csv")


def standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [col.strip().lower().replace(" ", "_") for col in df.columns]
    return df


def remove_outliers_iqr(df: pd.DataFrame, columns: list[str], lower_q: float = 0.01, upper_q: float = 0.99) -> pd.DataFrame:
    clean = df.copy()
    for column in columns:
        low = clean[column].quantile(lower_q)
        high = clean[column].quantile(upper_q)
        clean = clean[clean[column].between(low, high)]
    return clean


def clean_sales_data(input_path: Path = RAW_PATH, output_path: Path = CLEAN_PATH) -> pd.DataFrame:
    df = pd.read_csv(input_path)
    df = standardize_columns(df).drop_duplicates()
    df["customer_name"] = df["customer_name"].fillna("Unknown Customer")
    df["payment_method"] = df["payment_method"].fillna("Unknown")
    df["discount"] = df["discount"].fillna(df["discount"].median())
    df["customer_rating"] = df["customer_rating"].fillna(df["customer_rating"].median())
    date_cols = ["order_date", "delivery_date"]
    for col in date_cols:
        df[col] = pd.to_datetime(df[col], errors="coerce")
    numeric_cols = ["age", "quantity", "unit_price", "discount", "sales", "profit", "shipping_cost", "customer_rating"]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df.dropna(subset=date_cols + numeric_cols)
    df = remove_outliers_iqr(df, ["quantity", "sales", "profit", "shipping_cost"])
    df["year"] = df["order_date"].dt.year
    df["month"] = df["order_date"].dt.month
    df["month_name"] = df["order_date"].dt.strftime("%b")
    df["year_month"] = df["order_date"].dt.to_period("M").astype(str)
    df["delivery_days"] = (df["delivery_date"] - df["order_date"]).dt.days
    df["profit_margin"] = np.where(df["sales"] > 0, df["profit"] / df["sales"], 0)
    df["age_group"] = pd.cut(df["age"], bins=[17, 24, 34, 44, 54, 64, 100], labels=["18-24", "25-34", "35-44", "45-54", "55-64", "65+"])
    df.to_csv(output_path, index=False)
    return df


if __name__ == "__main__":
    cleaned = clean_sales_data()
    print(f"Cleaned dataset exported with {len(cleaned):,} rows.")
''',
        "python/analysis.py": '''"""Reusable EDA and KPI functions."""
from __future__ import annotations

from pathlib import Path

import pandas as pd


DATA_PATH = Path("data/cleaned_sales.csv")


def load_data(path: Path = DATA_PATH) -> pd.DataFrame:
    df = pd.read_csv(path, parse_dates=["order_date", "delivery_date"])
    return df


def kpi_summary(df: pd.DataFrame) -> dict[str, float]:
    orders = df.groupby("order_id", as_index=False)["sales"].sum()
    return {
        "total_sales": round(df["sales"].sum(), 2),
        "total_profit": round(df["profit"].sum(), 2),
        "orders": int(df["order_id"].nunique()),
        "customers": int(df["customer_id"].nunique()),
        "average_order_value": round(orders["sales"].mean(), 2),
        "profit_margin": round(df["profit"].sum() / df["sales"].sum(), 4),
        "average_rating": round(df["customer_rating"].mean(), 2),
    }


def grouped_sales(df: pd.DataFrame, group: str, limit: int | None = None) -> pd.DataFrame:
    output = df.groupby(group, as_index=False).agg(
        sales=("sales", "sum"),
        profit=("profit", "sum"),
        quantity=("quantity", "sum"),
        orders=("order_id", "nunique"),
    ).sort_values("sales", ascending=False)
    return output.head(limit) if limit else output


def monthly_trend(df: pd.DataFrame) -> pd.DataFrame:
    return df.groupby("year_month", as_index=False).agg(sales=("sales", "sum"), profit=("profit", "sum"), orders=("order_id", "nunique"))


if __name__ == "__main__":
    sales = load_data()
    print(kpi_summary(sales))
    print(grouped_sales(sales, "product_name", 10))
''',
        "python/visualization.py": '''"""Professional Plotly, Matplotlib, and Seaborn visualizations."""
from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("MPLCONFIGDIR", str(Path(".matplotlib-cache").resolve()))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import plotly.express as px
import seaborn as sns

from analysis import grouped_sales, load_data, monthly_trend


IMAGE_DIR = Path("images")
IMAGE_DIR.mkdir(exist_ok=True)


def save_static_charts(df: pd.DataFrame) -> None:
    sns.set_theme(style="whitegrid")
    monthly = monthly_trend(df)
    plt.figure(figsize=(12, 6))
    sns.lineplot(data=monthly, x="year_month", y="sales", marker="o", color="#146C94")
    plt.xticks(rotation=60, ha="right")
    plt.title("Monthly Sales Trend")
    plt.tight_layout()
    plt.savefig(IMAGE_DIR / "monthly_sales_trend.png", dpi=180)
    plt.close()

    top_products = grouped_sales(df, "product_name", 10)
    plt.figure(figsize=(10, 7))
    sns.barplot(data=top_products, x="sales", y="product_name", color="#3D8361")
    plt.title("Top 10 Products by Sales")
    plt.tight_layout()
    plt.savefig(IMAGE_DIR / "top_products.png", dpi=180)
    plt.close()


def save_interactive_charts(df: pd.DataFrame) -> None:
    px.line(monthly_trend(df), x="year_month", y="sales", title="Monthly Sales Trend").write_html(IMAGE_DIR / "monthly_sales_trend.html")
    px.bar(grouped_sales(df, "product_category"), x="product_category", y="sales", title="Sales by Category").write_html(IMAGE_DIR / "category_sales.html")
    px.scatter(df.sample(min(len(df), 5000), random_state=42), x="discount", y="profit_margin", color="product_category", size="sales", title="Discount vs Profit Margin").write_html(IMAGE_DIR / "discount_profit_scatter.html")


if __name__ == "__main__":
    data = load_data()
    save_static_charts(data)
    save_interactive_charts(data)
    print("Charts exported to images/.")
''',
    }
    for path, text in modules.items():
        (ROOT / path).write_text(text, encoding="utf-8")


def write_sql(df: pd.DataFrame) -> None:
    conn = sqlite3.connect(ROOT / "sql" / "retail_sales.db")
    df.to_sql("sales", conn, if_exists="replace", index=False)
    conn.close()
    schema = """-- SQLite schema for the cleaned retail sales dataset.
DROP TABLE IF EXISTS sales;

CREATE TABLE sales (
    order_id TEXT,
    customer_id TEXT,
    customer_name TEXT,
    gender TEXT,
    age INTEGER,
    city TEXT,
    state TEXT,
    country TEXT,
    product_category TEXT,
    product_name TEXT,
    brand TEXT,
    quantity INTEGER,
    unit_price REAL,
    discount REAL,
    sales REAL,
    profit REAL,
    shipping_cost REAL,
    payment_method TEXT,
    order_date DATE,
    delivery_date DATE,
    customer_rating REAL,
    year INTEGER,
    month INTEGER,
    month_name TEXT,
    year_month TEXT,
    delivery_days INTEGER,
    profit_margin REAL,
    age_group TEXT
);

.mode csv
.import ../data/cleaned_sales.csv sales
"""
    queries = [
        ("Total sales", "SELECT ROUND(SUM(sales), 2) AS total_sales FROM sales;"),
        ("Total profit", "SELECT ROUND(SUM(profit), 2) AS total_profit FROM sales;"),
        ("Total orders", "SELECT COUNT(DISTINCT order_id) AS total_orders FROM sales;"),
        ("Total customers", "SELECT COUNT(DISTINCT customer_id) AS total_customers FROM sales;"),
        ("Average order value", "SELECT ROUND(AVG(order_total), 2) AS average_order_value FROM (SELECT order_id, SUM(sales) AS order_total FROM sales GROUP BY order_id);"),
        ("Top customers", "SELECT customer_id, customer_name, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY customer_id, customer_name ORDER BY revenue DESC LIMIT 10;"),
        ("Top products by revenue", "SELECT product_name, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY product_name ORDER BY revenue DESC LIMIT 10;"),
        ("Top products by quantity", "SELECT product_name, SUM(quantity) AS units_sold FROM sales GROUP BY product_name ORDER BY units_sold DESC LIMIT 10;"),
        ("Monthly revenue", "SELECT year_month, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY year_month ORDER BY year_month;"),
        ("Yearly sales", "SELECT year, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY year ORDER BY year;"),
        ("Most profitable category", "SELECT product_category, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY product_category ORDER BY profit DESC LIMIT 1;"),
        ("Average customer spending", "SELECT ROUND(AVG(customer_sales), 2) AS avg_customer_spending FROM (SELECT customer_id, SUM(sales) AS customer_sales FROM sales GROUP BY customer_id);"),
        ("Highest discount products", "SELECT product_name, ROUND(AVG(discount), 3) AS avg_discount FROM sales GROUP BY product_name ORDER BY avg_discount DESC LIMIT 10;"),
        ("Repeat customers", "SELECT customer_id, COUNT(DISTINCT order_id) AS order_count, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY customer_id HAVING order_count > 1 ORDER BY order_count DESC LIMIT 20;"),
        ("Revenue by region", "SELECT state, city, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY state, city ORDER BY revenue DESC;"),
        ("Top cities", "SELECT city, state, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY city, state ORDER BY revenue DESC LIMIT 10;"),
        ("Sales growth by month", "SELECT year_month, ROUND(SUM(sales), 2) AS revenue, ROUND(SUM(sales) - LAG(SUM(sales)) OVER (ORDER BY year_month), 2) AS mom_growth FROM sales GROUP BY year_month ORDER BY year_month;"),
        ("Customer segmentation", "SELECT age_group, gender, COUNT(DISTINCT customer_id) AS customers, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY age_group, gender ORDER BY revenue DESC;"),
        ("Profit margin by category", "SELECT product_category, ROUND(SUM(profit) / SUM(sales), 4) AS profit_margin FROM sales GROUP BY product_category ORDER BY profit_margin DESC;"),
        ("Shipping cost by state", "SELECT state, ROUND(AVG(shipping_cost), 2) AS avg_shipping_cost FROM sales GROUP BY state ORDER BY avg_shipping_cost DESC;"),
        ("Payment method analysis", "SELECT payment_method, COUNT(*) AS transactions, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY payment_method ORDER BY revenue DESC;"),
        ("Ratings by product", "SELECT product_name, ROUND(AVG(customer_rating), 2) AS avg_rating FROM sales GROUP BY product_name ORDER BY avg_rating DESC LIMIT 10;"),
        ("Low rated products", "SELECT product_name, ROUND(AVG(customer_rating), 2) AS avg_rating, COUNT(*) AS reviews FROM sales GROUP BY product_name HAVING reviews >= 100 ORDER BY avg_rating ASC LIMIT 10;"),
        ("Discount impact", "SELECT CASE WHEN discount < 0.05 THEN '0-5%' WHEN discount < 0.15 THEN '5-15%' WHEN discount < 0.30 THEN '15-30%' ELSE '30%+' END AS discount_band, ROUND(SUM(sales), 2) AS revenue, ROUND(AVG(profit_margin), 4) AS avg_margin FROM sales GROUP BY discount_band;"),
        ("Delivery performance", "SELECT delivery_days, COUNT(*) AS orders, ROUND(AVG(customer_rating), 2) AS avg_rating FROM sales GROUP BY delivery_days ORDER BY delivery_days;"),
        ("Brand performance", "SELECT brand, ROUND(SUM(sales), 2) AS revenue, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY brand ORDER BY revenue DESC LIMIT 15;"),
        ("Quarterly sales", "SELECT year, ((month - 1) / 3 + 1) AS quarter, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY year, quarter ORDER BY year, quarter;"),
        ("State profit leaders", "SELECT state, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY state ORDER BY profit DESC LIMIT 10;"),
        ("Category seasonality", "SELECT month_name, product_category, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY month, month_name, product_category ORDER BY month, revenue DESC;"),
        ("Basket size", "SELECT quantity, COUNT(*) AS line_items, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY quantity ORDER BY quantity;"),
        ("Price tier performance", "SELECT CASE WHEN unit_price < 25 THEN 'Budget' WHEN unit_price < 100 THEN 'Mid-market' WHEN unit_price < 300 THEN 'Premium' ELSE 'Luxury' END AS price_tier, ROUND(SUM(sales), 2) AS revenue, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY price_tier ORDER BY revenue DESC;"),
        ("Cohort by first purchase year", "SELECT first_year, COUNT(*) AS customers FROM (SELECT customer_id, MIN(year) AS first_year FROM sales GROUP BY customer_id) GROUP BY first_year ORDER BY first_year;"),
    ]
    query_text = "-- Professional business SQL query library.\n\n"
    for idx, (title, sql) in enumerate(queries, 1):
        query_text += f"-- {idx}. {title}\n{sql}\n\n"
    (ROOT / "sql" / "database.sql").write_text(schema, encoding="utf-8")
    (ROOT / "sql" / "business_queries.sql").write_text(query_text, encoding="utf-8")


def create_excel_dashboard(df: pd.DataFrame, insights: dict) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Executive Summary"
    detail = wb.create_sheet("Cleaned Data Sample")
    monthly = wb.create_sheet("Monthly Trend")
    categories = wb.create_sheet("Category Performance")
    states = wb.create_sheet("Regional Performance")
    header_fill = PatternFill("solid", fgColor="17324D")
    accent_fill = PatternFill("solid", fgColor="E8F1F2")
    white = "FFFFFF"

    ws["A1"] = "Retail Sales & Customer Analytics Dashboard"
    ws["A1"].font = Font(size=18, bold=True, color="17324D")
    kpis = [
        ("Total Sales", insights["total_sales"]),
        ("Total Profit", insights["total_profit"]),
        ("Orders", insights["total_orders"]),
        ("Average Order Value", insights["average_order_value"]),
        ("Average Rating", insights["average_rating"]),
        ("Repeat Customer Rate", insights["repeat_customer_rate"]),
    ]
    for idx, (label, value) in enumerate(kpis, 3):
        ws[f"A{idx}"] = label
        ws[f"B{idx}"] = value
        ws[f"A{idx}"].font = Font(bold=True)
        ws[f"A{idx}"].fill = accent_fill
        ws[f"B{idx}"].number_format = "$#,##0.00" if "Sales" in label or "Profit" in label or "Value" in label else "0.00%"
    ws["A11"] = "Top Recommendations"
    ws["A11"].font = Font(bold=True, color="17324D")
    for offset, rec in enumerate(insights["recommendations"], 12):
        ws[f"A{offset}"] = rec

    sample = df.head(1000)
    for row in dataframe_to_rows(sample, index=False, header=True):
        detail.append(row)
    for cell in detail[1]:
        cell.font = Font(bold=True, color=white)
        cell.fill = header_fill
    detail.freeze_panes = "A2"

    monthly_df = df.groupby("year_month", as_index=False).agg(sales=("sales", "sum"), profit=("profit", "sum"))
    category_df = df.groupby("product_category", as_index=False).agg(sales=("sales", "sum"), profit=("profit", "sum"), orders=("order_id", "nunique"))
    state_df = df.groupby("state", as_index=False).agg(sales=("sales", "sum"), profit=("profit", "sum")).sort_values("sales", ascending=False)
    for sheet, out_df in [(monthly, monthly_df), (categories, category_df), (states, state_df)]:
        for row in dataframe_to_rows(out_df, index=False, header=True):
            sheet.append(row)
        for cell in sheet[1]:
            cell.font = Font(bold=True, color=white)
            cell.fill = header_fill
        sheet.freeze_panes = "A2"

    line = LineChart()
    line.title = "Monthly Sales Trend"
    line.y_axis.title = "Sales"
    line.x_axis.title = "Month"
    line.add_data(Reference(monthly, min_col=2, min_row=1, max_row=monthly.max_row), titles_from_data=True)
    line.set_categories(Reference(monthly, min_col=1, min_row=2, max_row=monthly.max_row))
    monthly.add_chart(line, "E2")

    bar = BarChart()
    bar.title = "Category Revenue"
    bar.add_data(Reference(categories, min_col=2, min_row=1, max_row=categories.max_row), titles_from_data=True)
    bar.set_categories(Reference(categories, min_col=1, min_row=2, max_row=categories.max_row))
    categories.add_chart(bar, "F2")

    pie = PieChart()
    pie.title = "Sales by State"
    pie.add_data(Reference(states, min_col=2, min_row=1, max_row=8), titles_from_data=True)
    pie.set_categories(Reference(states, min_col=1, min_row=2, max_row=8))
    states.add_chart(pie, "E2")

    for sheet in wb.worksheets:
        for column in sheet.columns:
            max_len = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column)
            sheet.column_dimensions[column[0].column_letter].width = min(max(max_len + 2, 12), 42)
        for row in sheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
    wb.save(ROOT / "dashboard" / "Retail_Sales_Excel_Dashboard.xlsx")


def write_notebooks() -> None:
    cleaning = nbf.v4.new_notebook()
    cleaning.cells = [
        nbf.v4.new_markdown_cell("# Data Cleaning Notebook\nThis notebook documents the raw-to-clean transformation workflow."),
        nbf.v4.new_code_cell("import pandas as pd\nfrom pathlib import Path\nraw = pd.read_csv('../data/retail_sales.csv')\nraw.head()"),
        nbf.v4.new_code_cell("raw.info()\nraw.isna().sum().sort_values(ascending=False).head(10)"),
        nbf.v4.new_code_cell("import sys\nsys.path.append('../python')\nfrom cleaning import clean_sales_data\nclean = clean_sales_data(Path('../data/retail_sales.csv'), Path('../data/cleaned_sales.csv'))\nclean.shape"),
        nbf.v4.new_code_cell("clean.describe(include='all').transpose().head(20)"),
    ]
    eda = nbf.v4.new_notebook()
    eda.cells = [
        nbf.v4.new_markdown_cell("# Exploratory Analysis Notebook\nBusiness-focused exploration of retail sales and customer behavior."),
        nbf.v4.new_code_cell("import pandas as pd\nimport seaborn as sns\nimport matplotlib.pyplot as plt\nimport plotly.express as px\nsales = pd.read_csv('../data/cleaned_sales.csv', parse_dates=['order_date', 'delivery_date'])\nsales.head()"),
        nbf.v4.new_code_cell("sales.groupby('year_month')['sales'].sum().plot(figsize=(14, 5), title='Monthly Sales Trend')"),
        nbf.v4.new_code_cell("sales.groupby('product_name')['sales'].sum().sort_values(ascending=False).head(10)"),
        nbf.v4.new_code_cell("px.bar(sales.groupby('state', as_index=False)['sales'].sum().sort_values('sales', ascending=False), x='state', y='sales', title='Sales by State')"),
        nbf.v4.new_code_cell("sales.groupby(['age_group', 'gender'])['sales'].sum().unstack().fillna(0)"),
    ]
    nbf.write(cleaning, ROOT / "notebooks" / "data_cleaning.ipynb")
    nbf.write(eda, ROOT / "notebooks" / "exploratory_analysis.ipynb")


def create_report(insights: dict) -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    for style_name, size, color in [("Heading 1", 16, "2E74B5"), ("Heading 2", 13, "2E74B5")]:
        style = styles[style_name]
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Retail Sales & Customer Analytics Dashboard")
    run.bold = True
    run.font.size = Pt(24)
    run.font.color.rgb = RGBColor.from_string("17324D")
    subtitle = doc.add_paragraph("Project Report | Data Analytics Portfolio Project")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%B %d, %Y')}")
    sections = [
        ("Executive Summary", f"This project analyzes {insights['total_orders']:,} orders and ${insights['total_sales']:,.0f} in sales to identify customer, product, regional, profitability, and fulfillment patterns."),
        ("Business Objectives", "The objective is to demonstrate a complete analytics lifecycle: synthetic data generation, cleaning, feature engineering, EDA, SQL analysis, dashboard design, and business recommendations."),
        ("Dataset Description", "The dataset contains order-level retail records with customer demographics, location, product hierarchy, pricing, discounts, sales, profit, shipping, payment method, dates, and customer ratings."),
        ("Data Cleaning Methodology", "The cleaning phase removes duplicates, fills business-safe missing values, converts dates and numeric fields, removes extreme outliers, standardizes column names, and engineers time, margin, age-band, and delivery features."),
        ("Exploratory Analysis", "EDA evaluates monthly and yearly sales, product rankings, category mix, age and gender distribution, regional performance, payment methods, profit margin, shipping cost, and customer ratings."),
        ("SQL Analysis", "The SQL layer uses a normalized SQLite-ready sales table and a query library of more than 30 professional business questions for revenue, growth, customer, product, discount, and regional analysis."),
        ("Dashboard Design", "Dashboard pages are organized around executive KPIs, sales trends, customer analytics, product performance, profit analysis, and regional performance with slicers for date, state, category, and payment method."),
        ("Key Insights", f"The best-selling product is {insights['best_selling_product']['product_name']}; the most profitable product is {insights['most_profitable_product']['product_name']}; the highest-profit state is {insights['most_profitable_state']['state']}."),
        ("Recommendations", "The business should double down on high-performing categories, tune discounts by profit margin, focus retention campaigns on repeat customers, and improve shipping economics in expensive fulfillment regions."),
        ("Future Enhancements", "Future work can add forecasting, customer lifetime value, cohort retention, market basket analysis, churn risk, Power BI incremental refresh, and a production data pipeline."),
    ]
    for heading, body in sections:
        doc.add_heading(heading, level=1)
        doc.add_paragraph(body)
        if heading in ["Business Objectives", "Recommendations", "Future Enhancements"]:
            items = insights["recommendations"] if heading == "Recommendations" else [
                "Create reproducible scripts and notebooks.",
                "Build interactive dashboard-ready outputs.",
                "Translate analysis into business actions.",
            ]
            for item in items:
                doc.add_paragraph(item, style="List Bullet")
    doc.add_heading("KPI Snapshot", level=1)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "Metric"
    table.rows[0].cells[1].text = "Value"
    for label, value in [
        ("Total Sales", f"${insights['total_sales']:,.0f}"),
        ("Total Profit", f"${insights['total_profit']:,.0f}"),
        ("Average Order Value", f"${insights['average_order_value']:,.2f}"),
        ("Average Rating", f"{insights['average_rating']:.2f} / 5"),
        ("Repeat Customer Rate", f"{insights['repeat_customer_rate']:.1%}"),
    ]:
        row = table.add_row().cells
        row[0].text = label
        row[1].text = value
    for image in ["monthly_sales_trend.png", "category_sales.png", "top_products.png", "state_sales.png"]:
        doc.add_page_break()
        doc.add_heading(image.replace("_", " ").replace(".png", "").title(), level=1)
        doc.add_picture(str(ROOT / "images" / image), width=Inches(6.2))
    doc.save(ROOT / "reports" / "Retail_Sales_Customer_Analytics_Report.docx")


def create_presentation(insights: dict) -> None:
    prs = Presentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)

    def add_title(slide, title, subtitle=None):
        tx = slide.shapes.add_textbox(PptxInches(0.55), PptxInches(0.35), PptxInches(12.2), PptxInches(0.7))
        p = tx.text_frame.paragraphs[0]
        p.text = title
        p.font.size = PptxPt(30)
        p.font.bold = True
        p.font.color.rgb = PptxRGBColor(23, 50, 77)
        if subtitle:
            st = slide.shapes.add_textbox(PptxInches(0.6), PptxInches(1.1), PptxInches(11.8), PptxInches(0.4))
            sp = st.text_frame.paragraphs[0]
            sp.text = subtitle
            sp.font.size = PptxPt(15)
            sp.font.color.rgb = PptxRGBColor(85, 93, 103)

    def bullet_slide(title, bullets):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_title(slide, title)
        box = slide.shapes.add_textbox(PptxInches(0.8), PptxInches(1.6), PptxInches(11.8), PptxInches(5.2))
        tf = box.text_frame
        for i, bullet in enumerate(bullets):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = bullet
            p.level = 0
            p.font.size = PptxPt(20)
            p.space_after = PptxPt(10)
        return slide

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title(slide, "Retail Sales & Customer Analytics", "End-to-end analytics project: data cleaning, EDA, SQL, dashboards, and business insights")
    metrics = [
        ("Sales", f"${insights['total_sales']/1_000_000:.1f}M"),
        ("Profit", f"${insights['total_profit']/1_000_000:.1f}M"),
        ("Orders", f"{insights['total_orders']:,}"),
        ("AOV", f"${insights['average_order_value']:.0f}"),
    ]
    for idx, (label, value) in enumerate(metrics):
        x = PptxInches(0.8 + idx * 3.05)
        shape = slide.shapes.add_shape(1, x, PptxInches(2.6), PptxInches(2.55), PptxInches(1.35))
        shape.fill.solid()
        shape.fill.fore_color.rgb = PptxRGBColor(232, 241, 242)
        shape.line.color.rgb = PptxRGBColor(190, 205, 210)
        tf = shape.text_frame
        tf.text = value
        tf.paragraphs[0].font.size = PptxPt(26)
        tf.paragraphs[0].font.bold = True
        p = tf.add_paragraph()
        p.text = label
        p.font.size = PptxPt(14)
        p.alignment = PP_ALIGN.CENTER

    bullet_slide("Project Workflow", ["Synthetic retail dataset with 60,000+ records", "Cleaning pipeline standardizes fields and engineers business features", "EDA and SQL identify revenue, product, regional, and customer patterns", "Excel and Power BI-ready dashboard assets convert analysis into decisions"])
    bullet_slide("Dataset", ["Order, customer, geography, product, pricing, profit, shipping, payment, date, and rating fields", "Injected duplicates, missing values, and outliers make cleaning realistic", "Cleaned data exports to CSV and SQLite for BI tools"])
    bullet_slide("Sales Insights", [f"Peak month: {insights['peak_sales_month']['year_month']}", f"Top category: {insights['top_category']['product_category']}", f"Best-selling product: {insights['best_selling_product']['product_name']}", "Seasonality increases sales during year-end retail demand"])
    bullet_slide("Customer Analytics", [f"Average rating: {insights['average_rating']:.2f} / 5", f"Repeat customer rate: {insights['repeat_customer_rate']:.1%}", "Age-group and gender views support targeted segmentation", "Payment method mix informs checkout and promotion strategy"])
    bullet_slide("Product Performance", [f"Most profitable product: {insights['most_profitable_product']['product_name']}", "High discount depth can erode margin even when sales increase", "Category dashboards compare revenue, profit, units, and rating side by side"])
    bullet_slide("Regional Performance", [f"Most profitable state: {insights['most_profitable_state']['state']}", "City and state rankings help prioritize campaigns", "Shipping cost analysis identifies margin leakage by region"])
    bullet_slide("SQL Layer", ["Database schema supports BI import and reproducible querying", "30+ queries cover revenue, growth, segmentation, products, discounts, and regions", "Window functions calculate month-over-month growth"])
    bullet_slide("Dashboard Pages", ["Executive Summary", "Sales Analysis", "Customer Analytics", "Product Performance", "Profit Analysis", "Regional Performance"])
    bullet_slide("Recommendations", insights["recommendations"])
    prs.save(ROOT / "presentation" / "Retail_Sales_Customer_Analytics_Presentation.pptx")


def write_docs(insights: dict) -> None:
    architecture = """# Architecture Diagram

```mermaid
flowchart LR
    A[Raw Synthetic Retail CSV] --> B[Python Cleaning Pipeline]
    B --> C[Cleaned CSV]
    C --> D[SQLite Database]
    C --> E[EDA Notebooks]
    C --> F[Python Visualizations]
    C --> G[Excel Dashboard]
    C --> H[Power BI Model]
    D --> I[Business SQL Queries]
    F --> J[Insights and Recommendations]
    G --> J
    H --> J
```
"""
    workflow = """# Workflow Diagram

```mermaid
flowchart TD
    A[Generate / Collect Data] --> B[Profile Data Quality]
    B --> C[Clean Missing Values, Duplicates, Types]
    C --> D[Remove Outliers]
    D --> E[Engineer Features]
    E --> F[EDA and SQL Analysis]
    F --> G[Dashboard Design]
    G --> H[Business Insights]
    H --> I[Portfolio README and Resume Assets]
```
"""
    pipeline = """# Data Pipeline Diagram

```mermaid
flowchart LR
    A[retail_sales.csv] --> B[cleaning.py]
    B --> C[cleaned_sales.csv]
    C --> D[analysis.py]
    C --> E[visualization.py]
    C --> F[retail_sales.db]
    D --> G[insights.json]
    E --> H[PNG and HTML Charts]
    F --> I[business_queries.sql]
```
"""
    erd = """# ER Diagram

```mermaid
erDiagram
    SALES {
        string order_id
        string customer_id
        string customer_name
        string gender
        int age
        string city
        string state
        string product_category
        string product_name
        string brand
        int quantity
        float unit_price
        float discount
        float sales
        float profit
        date order_date
        date delivery_date
    }
```
"""
    flowchart = """# Analytics Flowchart

```mermaid
flowchart TD
    A[Start] --> B{Raw data available?}
    B -- No --> C[Generate synthetic data]
    B -- Yes --> D[Load source data]
    C --> E[Clean and validate]
    D --> E
    E --> F[Analyze KPIs]
    F --> G[Create SQL layer]
    G --> H[Build dashboards]
    H --> I[Generate recommendations]
    I --> J[End]
```
"""
    for name, text in {
        "architecture_diagram.md": architecture,
        "workflow_diagram.md": workflow,
        "data_pipeline_diagram.md": pipeline,
        "er_diagram.md": erd,
        "flowchart.md": flowchart,
    }.items():
        (ROOT / "docs" / name).write_text(text, encoding="utf-8")

    insights_md = "# Business Insights\n\n"
    insights_md += f"- Total sales: ${insights['total_sales']:,.2f}\n"
    insights_md += f"- Total profit: ${insights['total_profit']:,.2f}\n"
    insights_md += f"- Best-selling product: {insights['best_selling_product']['product_name']}\n"
    insights_md += f"- Most profitable product: {insights['most_profitable_product']['product_name']}\n"
    insights_md += f"- Most profitable state: {insights['most_profitable_state']['state']}\n"
    insights_md += f"- Peak sales month: {insights['peak_sales_month']['year_month']}\n\n"
    insights_md += "## Recommendations\n\n" + "\n".join(f"- {rec}" for rec in insights["recommendations"]) + "\n"
    (ROOT / "docs" / "business_insights.md").write_text(insights_md, encoding="utf-8")
    (ROOT / "docs" / "resume_linkedin_interview_pack.md").write_text(f"""# Resume, LinkedIn, and Interview Pack

## Resume Project Description

- Built an end-to-end retail sales analytics pipeline using Python, Pandas, NumPy, SQLite, Excel, and Power BI-ready dashboard assets for {insights['total_orders']:,}+ transactions.
- Cleaned and transformed raw retail data by removing duplicates, imputing missing values, correcting data types, removing outliers, and engineering date, delivery, margin, and customer age features.
- Developed EDA notebooks, SQL query library, and visual analytics covering revenue trends, customer segmentation, product performance, profitability, regional sales, payment methods, and ratings.
- Delivered executive-ready insights, Excel dashboard, Power BI blueprint, project report, and presentation with recommendations for growth, discount optimization, and regional targeting.

## LinkedIn Post

I just completed a portfolio project: Retail Sales & Customer Analytics Dashboard.

The project follows the full analytics workflow: raw retail data generation, cleaning, feature engineering, exploratory analysis, SQL querying, dashboards, and business recommendations. I analyzed sales trends, product performance, customer segments, regional performance, profit margin, shipping cost, and customer ratings, then packaged the findings into a GitHub-ready project with notebooks, SQL, Excel, Power BI assets, report, and presentation.

Tools used: Python, Pandas, NumPy, Matplotlib, Seaborn, Plotly, SQLite, Excel, Power BI, Jupyter Notebook, and Git.

## Interview Questions With Answers

1. What problem does this project solve?
   It helps a retail business understand sales, customer, product, regional, and profitability drivers so leaders can make better pricing, inventory, marketing, and fulfillment decisions.

2. How did you clean the data?
   I removed duplicates, handled missing values, converted dates and numeric fields, removed extreme outliers, standardized column names, and engineered features such as year-month, delivery days, profit margin, and age groups.

3. Why did you use SQL?
   SQL makes business questions reproducible, BI-friendly, and easy to audit. The project includes more than 30 queries for common analyst questions.

4. What are the main KPIs?
   Total sales, total profit, order count, customer count, average order value, profit margin, repeat customer rate, and average customer rating.

5. How would you improve the project?
   I would add forecasting, cohort retention, market basket analysis, customer lifetime value, automated data refresh, and deployment to a cloud BI workspace.

## Possible Recruiter Questions

- Can you explain the project in 60 seconds?
- Which insight would you present first to a business stakeholder?
- How did you validate data quality?
- What would change if the data came from a production database?
- How would you automate this workflow?

## Skills Learned

Python, Pandas, NumPy, data cleaning, feature engineering, EDA, SQL, SQLite, dashboard design, Power BI planning, Excel analytics, data storytelling, business recommendations, and GitHub documentation.
""", encoding="utf-8")


def write_readme_and_meta(insights: dict) -> None:
    readme = f"""# Retail Sales & Customer Analytics Dashboard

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

- Total Sales: `${insights['total_sales']:,.2f}`
- Total Profit: `${insights['total_profit']:,.2f}`
- Orders: `{insights['total_orders']:,}`
- Average Order Value: `${insights['average_order_value']:,.2f}`
- Average Rating: `{insights['average_rating']:.2f} / 5`
- Repeat Customer Rate: `{insights['repeat_customer_rate']:.1%}`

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
.venv\\Scripts\\activate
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

- Best-selling product: `{insights['best_selling_product']['product_name']}`
- Most profitable product: `{insights['most_profitable_product']['product_name']}`
- Most profitable state: `{insights['most_profitable_state']['state']}`
- Peak sales month: `{insights['peak_sales_month']['year_month']}`

More insights are available in [`docs/business_insights.md`](docs/business_insights.md).

## Future Enhancements

- Sales forecasting using time-series models.
- Customer lifetime value and churn risk modeling.
- Market basket analysis.
- Automated data refresh pipeline.
- Published Power BI Service dashboard.

## Resume Description

Built an end-to-end retail analytics dashboard using Python, SQL, Excel, and Power BI-ready assets to clean 50k+ transactions, analyze sales and customer behavior, and deliver executive recommendations.
"""
    (ROOT / "README.md").write_text(readme, encoding="utf-8")
    (ROOT / "requirements.txt").write_text("""pandas>=2.2
numpy>=1.26
matplotlib>=3.8
seaborn>=0.13
plotly>=5.20
jupyter>=1.0
nbformat>=5.10
openpyxl>=3.1
python-docx>=1.1
python-pptx>=0.6
SQLAlchemy>=2.0
""", encoding="utf-8")
    (ROOT / ".gitignore").write_text(""".venv/
__pycache__/
*.pyc
.ipynb_checkpoints/
.DS_Store
Thumbs.db
*.log
outputs/
""", encoding="utf-8")
    (ROOT / "LICENSE").write_text("""MIT License

Copyright (c) 2026

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
""", encoding="utf-8")
    blueprint = """# Power BI Dashboard Blueprint

Use `data/cleaned_sales.csv` or `sql/retail_sales.db` as the Power BI source.

## Pages

1. Executive Summary
2. Sales Analysis
3. Customer Analytics
4. Product Performance
5. Profit Analysis
6. Regional Performance

## Core Measures

```DAX
Total Sales = SUM(sales[sales])
Total Profit = SUM(sales[profit])
Total Orders = DISTINCTCOUNT(sales[order_id])
Total Customers = DISTINCTCOUNT(sales[customer_id])
Average Order Value = DIVIDE([Total Sales], [Total Orders])
Profit Margin = DIVIDE([Total Profit], [Total Sales])
Average Rating = AVERAGE(sales[customer_rating])
Repeat Customers = COUNTROWS(FILTER(VALUES(sales[customer_id]), CALCULATE(DISTINCTCOUNT(sales[order_id])) > 1))
```

## Visuals

- KPI cards: total sales, profit, orders, customers, AOV, margin, rating.
- Line chart: monthly sales and profit trend.
- Bar charts: top products, top categories, top cities, top states.
- Treemap: category and product revenue contribution.
- Scatter plot: discount vs profit margin.
- Heatmap: month by category sales.
- Map: sales by state and city.
- Pie or donut: payment method and gender distribution.
- Slicers: year, month, category, state, city, gender, payment method.

## Design Notes

Use a restrained analyst theme with a light background, dark navy text, teal accents, and warm orange highlights for profit-risk callouts.
"""
    (ROOT / "dashboard" / "PowerBI_Dashboard_Blueprint.md").write_text(blueprint, encoding="utf-8")
    (ROOT / "dashboard" / "PowerBI.pbix").write_text(
        "Power BI Desktop placeholder. Open PowerBI_Dashboard_Blueprint.md and import ../data/cleaned_sales.csv to build the PBIX dashboard.",
        encoding="utf-8",
    )


def main() -> None:
    ensure_dirs()
    raw = generate_raw_data()
    raw.to_csv(ROOT / "data" / "retail_sales.csv", index=False)
    cleaned = clean_data(raw)
    cleaned.to_csv(ROOT / "data" / "cleaned_sales.csv", index=False)
    insights = compute_insights(cleaned)
    (ROOT / "docs" / "insights.json").write_text(json.dumps(insights, indent=2, default=str), encoding="utf-8")
    create_charts(cleaned)
    write_python_modules()
    write_sql(cleaned)
    create_excel_dashboard(cleaned, insights)
    write_notebooks()
    write_docs(insights)
    create_report(insights)
    create_presentation(insights)
    write_readme_and_meta(insights)
    print(f"Generated project with {len(raw):,} raw rows and {len(cleaned):,} cleaned rows.")


if __name__ == "__main__":
    main()
