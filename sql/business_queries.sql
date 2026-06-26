-- Professional business SQL query library.

-- 1. Total sales
SELECT ROUND(SUM(sales), 2) AS total_sales FROM sales;

-- 2. Total profit
SELECT ROUND(SUM(profit), 2) AS total_profit FROM sales;

-- 3. Total orders
SELECT COUNT(DISTINCT order_id) AS total_orders FROM sales;

-- 4. Total customers
SELECT COUNT(DISTINCT customer_id) AS total_customers FROM sales;

-- 5. Average order value
SELECT ROUND(AVG(order_total), 2) AS average_order_value FROM (SELECT order_id, SUM(sales) AS order_total FROM sales GROUP BY order_id);

-- 6. Top customers
SELECT customer_id, customer_name, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY customer_id, customer_name ORDER BY revenue DESC LIMIT 10;

-- 7. Top products by revenue
SELECT product_name, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY product_name ORDER BY revenue DESC LIMIT 10;

-- 8. Top products by quantity
SELECT product_name, SUM(quantity) AS units_sold FROM sales GROUP BY product_name ORDER BY units_sold DESC LIMIT 10;

-- 9. Monthly revenue
SELECT year_month, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY year_month ORDER BY year_month;

-- 10. Yearly sales
SELECT year, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY year ORDER BY year;

-- 11. Most profitable category
SELECT product_category, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY product_category ORDER BY profit DESC LIMIT 1;

-- 12. Average customer spending
SELECT ROUND(AVG(customer_sales), 2) AS avg_customer_spending FROM (SELECT customer_id, SUM(sales) AS customer_sales FROM sales GROUP BY customer_id);

-- 13. Highest discount products
SELECT product_name, ROUND(AVG(discount), 3) AS avg_discount FROM sales GROUP BY product_name ORDER BY avg_discount DESC LIMIT 10;

-- 14. Repeat customers
SELECT customer_id, COUNT(DISTINCT order_id) AS order_count, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY customer_id HAVING order_count > 1 ORDER BY order_count DESC LIMIT 20;

-- 15. Revenue by region
SELECT state, city, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY state, city ORDER BY revenue DESC;

-- 16. Top cities
SELECT city, state, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY city, state ORDER BY revenue DESC LIMIT 10;

-- 17. Sales growth by month
SELECT year_month, ROUND(SUM(sales), 2) AS revenue, ROUND(SUM(sales) - LAG(SUM(sales)) OVER (ORDER BY year_month), 2) AS mom_growth FROM sales GROUP BY year_month ORDER BY year_month;

-- 18. Customer segmentation
SELECT age_group, gender, COUNT(DISTINCT customer_id) AS customers, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY age_group, gender ORDER BY revenue DESC;

-- 19. Profit margin by category
SELECT product_category, ROUND(SUM(profit) / SUM(sales), 4) AS profit_margin FROM sales GROUP BY product_category ORDER BY profit_margin DESC;

-- 20. Shipping cost by state
SELECT state, ROUND(AVG(shipping_cost), 2) AS avg_shipping_cost FROM sales GROUP BY state ORDER BY avg_shipping_cost DESC;

-- 21. Payment method analysis
SELECT payment_method, COUNT(*) AS transactions, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY payment_method ORDER BY revenue DESC;

-- 22. Ratings by product
SELECT product_name, ROUND(AVG(customer_rating), 2) AS avg_rating FROM sales GROUP BY product_name ORDER BY avg_rating DESC LIMIT 10;

-- 23. Low rated products
SELECT product_name, ROUND(AVG(customer_rating), 2) AS avg_rating, COUNT(*) AS reviews FROM sales GROUP BY product_name HAVING reviews >= 100 ORDER BY avg_rating ASC LIMIT 10;

-- 24. Discount impact
SELECT CASE WHEN discount < 0.05 THEN '0-5%' WHEN discount < 0.15 THEN '5-15%' WHEN discount < 0.30 THEN '15-30%' ELSE '30%+' END AS discount_band, ROUND(SUM(sales), 2) AS revenue, ROUND(AVG(profit_margin), 4) AS avg_margin FROM sales GROUP BY discount_band;

-- 25. Delivery performance
SELECT delivery_days, COUNT(*) AS orders, ROUND(AVG(customer_rating), 2) AS avg_rating FROM sales GROUP BY delivery_days ORDER BY delivery_days;

-- 26. Brand performance
SELECT brand, ROUND(SUM(sales), 2) AS revenue, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY brand ORDER BY revenue DESC LIMIT 15;

-- 27. Quarterly sales
SELECT year, ((month - 1) / 3 + 1) AS quarter, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY year, quarter ORDER BY year, quarter;

-- 28. State profit leaders
SELECT state, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY state ORDER BY profit DESC LIMIT 10;

-- 29. Category seasonality
SELECT month_name, product_category, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY month, month_name, product_category ORDER BY month, revenue DESC;

-- 30. Basket size
SELECT quantity, COUNT(*) AS line_items, ROUND(SUM(sales), 2) AS revenue FROM sales GROUP BY quantity ORDER BY quantity;

-- 31. Price tier performance
SELECT CASE WHEN unit_price < 25 THEN 'Budget' WHEN unit_price < 100 THEN 'Mid-market' WHEN unit_price < 300 THEN 'Premium' ELSE 'Luxury' END AS price_tier, ROUND(SUM(sales), 2) AS revenue, ROUND(SUM(profit), 2) AS profit FROM sales GROUP BY price_tier ORDER BY revenue DESC;

-- 32. Cohort by first purchase year
SELECT first_year, COUNT(*) AS customers FROM (SELECT customer_id, MIN(year) AS first_year FROM sales GROUP BY customer_id) GROUP BY first_year ORDER BY first_year;

