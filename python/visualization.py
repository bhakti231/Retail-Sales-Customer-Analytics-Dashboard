"""Professional Plotly, Matplotlib, and Seaborn visualizations."""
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
