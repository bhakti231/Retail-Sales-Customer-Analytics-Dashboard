"""Reusable EDA and KPI functions."""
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
