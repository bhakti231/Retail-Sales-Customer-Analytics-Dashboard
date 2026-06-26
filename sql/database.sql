-- SQLite schema for the cleaned retail sales dataset.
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
