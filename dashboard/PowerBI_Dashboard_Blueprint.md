# Power BI Dashboard Blueprint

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
