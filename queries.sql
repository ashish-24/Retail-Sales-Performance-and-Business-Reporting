-- Table: sales (import clean_sales.csv). SQLite syntax.
-- 1. Overall KPIs
SELECT COUNT(DISTINCT order_id) orders, SUM(quantity) units, SUM(sales) revenue, ROUND(AVG(sales),2) avg_order_value FROM sales;
-- 2. Monthly trend
SELECT substr(order_date,1,7) month, COUNT(*) orders, SUM(sales) revenue FROM sales GROUP BY month ORDER BY month;
-- 3. Product performance
SELECT product, category, COUNT(*) orders, SUM(quantity) units, SUM(sales) revenue FROM sales GROUP BY product, category ORDER BY revenue DESC;
-- 4. Region performance
SELECT region, COUNT(*) orders, SUM(sales) revenue FROM sales GROUP BY region ORDER BY revenue DESC;
-- 5. Filter: Q4 products with revenue above 100000
SELECT product, SUM(sales) revenue FROM sales WHERE order_date BETWEEN '2025-10-01' AND '2025-12-31' GROUP BY product HAVING SUM(sales)>100000 ORDER BY revenue DESC;
-- 6. Year-on-year growth (CTE + window)
WITH y AS (SELECT year, SUM(sales) revenue, SUM(profit) profit FROM sales GROUP BY year)
SELECT year, revenue, profit, ROUND(100.0*(revenue/LAG(revenue) OVER (ORDER BY year)-1),1) yoy_pct FROM y;
-- 7. Month-on-month growth
WITH m AS (SELECT substr(order_date,1,7) month, SUM(sales) revenue FROM sales GROUP BY month)
SELECT month, revenue, ROUND(100.0*(revenue/LAG(revenue) OVER (ORDER BY month)-1),1) mom_pct FROM m;
-- 8. Top 3 products in each region
WITH p AS (SELECT region, product, SUM(sales) revenue, RANK() OVER (PARTITION BY region ORDER BY SUM(sales) DESC) rnk FROM sales GROUP BY region, product)
SELECT * FROM p WHERE rnk<=3;
-- 9. Discount impact on margin
SELECT discount_pct, COUNT(*) orders, ROUND(100.0*SUM(profit)/SUM(sales),1) margin_pct FROM sales GROUP BY discount_pct;
-- 10. Repeat customer rate
WITH c AS (SELECT customer_id, COUNT(*) n FROM sales GROUP BY customer_id)
SELECT ROUND(100.0*SUM(n>1)/COUNT(*),1) repeat_pct FROM c;
