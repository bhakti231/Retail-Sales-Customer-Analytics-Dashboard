"""Data cleaning pipeline for the retail analytics project."""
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
