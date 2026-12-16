-- =====================================================================
-- SQL Business Questions: solutions (SQLite)
-- Try each question in questions.md yourself FIRST, then compare.
-- Revenue of a line = unit_price * quantity * (1 - discount)
-- =====================================================================

-- Q1: What were total revenue, number of orders and average order value in 2025?
SELECT ROUND(SUM(unit_price * quantity * (1 - discount)), 2)                                   AS revenue,
       COUNT(DISTINCT order_id)                                                                AS orders,
       ROUND(SUM(unit_price * quantity * (1 - discount)) / COUNT(DISTINCT order_id), 2)        AS avg_order_value
FROM sales;

-- Q2: Revenue and orders per month.
SELECT strftime('%m', order_date)                                AS month,
       ROUND(SUM(unit_price * quantity * (1 - discount)), 0)     AS revenue,
       COUNT(DISTINCT order_id)                                  AS orders
FROM sales
GROUP BY month
ORDER BY month;

-- Q3: Top 5 products by revenue.
SELECT p.product_name,
       p.category,
       ROUND(SUM(s.unit_price * s.quantity * (1 - s.discount)), 0) AS revenue
FROM sales s
JOIN products p ON p.product_id = s.product_id
GROUP BY p.product_name, p.category
ORDER BY revenue DESC
LIMIT 5;

-- Q4: Revenue by category, with each category's share of the total.
SELECT p.category,
       ROUND(SUM(s.unit_price * s.quantity * (1 - s.discount)), 0)                    AS revenue,
       ROUND(100.0 * SUM(s.unit_price * s.quantity * (1 - s.discount))
             / (SELECT SUM(unit_price * quantity * (1 - discount)) FROM sales), 1)    AS pct_of_total
FROM sales s
JOIN products p ON p.product_id = s.product_id
GROUP BY p.category
ORDER BY revenue DESC;

-- Q5: Average order value by sales channel.
WITH orders AS (
    SELECT order_id, channel_id, SUM(unit_price * quantity * (1 - discount)) AS order_value
    FROM sales
    GROUP BY order_id, channel_id
)
SELECT c.channel_name,
       COUNT(*)                     AS orders,
       ROUND(AVG(o.order_value), 2) AS avg_order_value
FROM orders o
JOIN channels c ON c.channel_id = o.channel_id
GROUP BY c.channel_name
ORDER BY avg_order_value DESC;

-- Q6: Which regions bring the most revenue? Include Unknown and sort high to low.
SELECT r.region_name,
       ROUND(SUM(s.unit_price * s.quantity * (1 - s.discount)), 0) AS revenue,
       COUNT(DISTINCT s.customer_id)                                AS customers
FROM sales s
JOIN regions r ON r.region_id = s.region_id
GROUP BY r.region_name
ORDER BY revenue DESC;

-- Q7: How many customers ordered more than once (repeat customers), and what % is that?
WITH per_customer AS (
    SELECT customer_id, COUNT(DISTINCT order_id) AS n_orders
    FROM sales
    GROUP BY customer_id
)
SELECT COUNT(*)                                                      AS customers,
       SUM(CASE WHEN n_orders > 1 THEN 1 ELSE 0 END)                 AS repeat_customers,
       ROUND(100.0 * SUM(CASE WHEN n_orders > 1 THEN 1 ELSE 0 END) / COUNT(*), 1) AS repeat_rate_pct
FROM per_customer;

-- Q8: Month-over-month revenue growth (%). Uses the LAG window function.
WITH monthly AS (
    SELECT strftime('%m', order_date) AS month,
           SUM(unit_price * quantity * (1 - discount)) AS revenue
    FROM sales
    GROUP BY month
)
SELECT month,
       ROUND(revenue, 0)                                                        AS revenue,
       ROUND(100.0 * (revenue - LAG(revenue) OVER (ORDER BY month))
             / LAG(revenue) OVER (ORDER BY month), 1)                           AS mom_growth_pct
FROM monthly
ORDER BY month;

-- Q9: Running (cumulative) revenue through the year.
WITH monthly AS (
    SELECT strftime('%m', order_date) AS month,
           SUM(unit_price * quantity * (1 - discount)) AS revenue
    FROM sales
    GROUP BY month
)
SELECT month,
       ROUND(revenue, 0)                                  AS revenue,
       ROUND(SUM(revenue) OVER (ORDER BY month), 0)       AS running_total
FROM monthly;

-- Q10: Rank products by revenue WITHIN each category (best product per category = rank 1).
WITH prod AS (
    SELECT p.category, p.product_name,
           SUM(s.unit_price * s.quantity * (1 - s.discount)) AS revenue
    FROM sales s
    JOIN products p ON p.product_id = s.product_id
    GROUP BY p.category, p.product_name
)
SELECT category, product_name, ROUND(revenue, 0) AS revenue,
       RANK() OVER (PARTITION BY category ORDER BY revenue DESC) AS rank_in_category
FROM prod
ORDER BY category, rank_in_category;

-- Q11: Best-selling product (by revenue) in each region.
WITH rp AS (
    SELECT r.region_name, p.product_name,
           SUM(s.unit_price * s.quantity * (1 - s.discount)) AS revenue,
           ROW_NUMBER() OVER (PARTITION BY r.region_name
                              ORDER BY SUM(s.unit_price * s.quantity * (1 - s.discount)) DESC) AS rn
    FROM sales s
    JOIN regions r  ON r.region_id = s.region_id
    JOIN products p ON p.product_id = s.product_id
    GROUP BY r.region_name, p.product_name
)
SELECT region_name, product_name, ROUND(revenue, 0) AS revenue
FROM rp
WHERE rn = 1
ORDER BY revenue DESC;

-- Q12: Weekend vs weekday: average revenue PER DAY.
WITH daily AS (
    SELECT c.date, c.is_weekend,
           COALESCE(SUM(s.unit_price * s.quantity * (1 - s.discount)), 0) AS revenue
    FROM calendar c
    LEFT JOIN sales s ON s.order_date = c.date
    GROUP BY c.date, c.is_weekend
)
SELECT CASE is_weekend WHEN 1 THEN 'Weekend' ELSE 'Weekday' END AS day_type,
       COUNT(*)              AS days,
       ROUND(AVG(revenue), 0) AS avg_revenue_per_day
FROM daily
GROUP BY is_weekend;

-- Q13: Black Friday week (24–30 Nov) vs an average 2025 week: revenue and discount.
SELECT 'Black Friday week' AS period,
       ROUND(SUM(unit_price * quantity * (1 - discount)), 0) AS revenue,
       ROUND(100.0 * AVG(discount), 1)                         AS avg_discount_pct
FROM sales
WHERE order_date BETWEEN '2025-11-24' AND '2025-11-30'
UNION ALL
SELECT 'Average week',
       ROUND(SUM(unit_price * quantity * (1 - discount)) / (365.0 / 7), 0),
       ROUND(100.0 * AVG(discount), 1)
FROM sales;

-- Q14: Monthly cohorts: customers by first-order month, and how many ordered again later.
WITH firsts AS (
    SELECT customer_id, MIN(order_date) AS first_date
    FROM sales
    GROUP BY customer_id
),
later AS (
    SELECT DISTINCT f.customer_id
    FROM firsts f
    JOIN sales s ON s.customer_id = f.customer_id AND s.order_date > f.first_date
)
SELECT strftime('%m', f.first_date)                        AS cohort_month,
       COUNT(*)                                            AS new_customers,
       COUNT(l.customer_id)                                AS came_back,
       ROUND(100.0 * COUNT(l.customer_id) / COUNT(*), 1)   AS came_back_pct
FROM firsts f
LEFT JOIN later l ON l.customer_id = f.customer_id
GROUP BY cohort_month
ORDER BY cohort_month;

-- Q15: Average days between a customer's 1st and 2nd order.
WITH orders AS (
    SELECT DISTINCT customer_id, order_id, order_date FROM sales
),
numbered AS (
    SELECT customer_id, order_date,
           ROW_NUMBER() OVER (PARTITION BY customer_id ORDER BY order_date, order_id) AS n
    FROM orders
)
SELECT COUNT(*)                                                           AS customers_with_2nd_order,
       ROUND(AVG(julianday(b.order_date) - julianday(a.order_date)), 1)   AS avg_days_to_2nd_order
FROM numbered a
JOIN numbered b ON b.customer_id = a.customer_id AND a.n = 1 AND b.n = 2;

-- Q16: Top 10% of customers by revenue (NTILE): how much of total revenue do they bring?
WITH cust AS (
    SELECT customer_id, SUM(unit_price * quantity * (1 - discount)) AS revenue
    FROM sales
    GROUP BY customer_id
),
tiles AS (
    SELECT customer_id, revenue, NTILE(10) OVER (ORDER BY revenue DESC) AS decile
    FROM cust
)
SELECT COUNT(*)                                                         AS top10pct_customers,
       ROUND(SUM(revenue), 0)                                           AS their_revenue,
       ROUND(100.0 * SUM(revenue) / (SELECT SUM(revenue) FROM cust), 1) AS pct_of_total
FROM tiles
WHERE decile = 1;

-- Q17: Revenue by age group, and the share of each age group that opted in to marketing.
-- Careful: compute revenue per customer FIRST, otherwise AVG(opt_in) is weighted by order lines, not people.
WITH per_customer AS (
    SELECT c.customer_id, c.age_group, c.marketing_opt_in,
           SUM(s.unit_price * s.quantity * (1 - s.discount)) AS revenue
    FROM customers c
    JOIN sales s ON s.customer_id = c.customer_id
    GROUP BY c.customer_id, c.age_group, c.marketing_opt_in
)
SELECT age_group,
       COUNT(*)                               AS customers,
       ROUND(SUM(revenue), 0)                 AS revenue,
       ROUND(AVG(revenue), 2)                 AS revenue_per_customer,
       ROUND(100.0 * AVG(marketing_opt_in), 1) AS opt_in_pct
FROM per_customer
GROUP BY age_group
ORDER BY age_group;

-- Q18: Data quality check: lines with Unknown region or Unknown payment method, and their revenue.
SELECT SUM(CASE WHEN r.region_name = 'Unknown' THEN 1 ELSE 0 END)   AS unknown_region_lines,
       SUM(CASE WHEN s.payment_method = 'Unknown' THEN 1 ELSE 0 END) AS unknown_payment_lines,
       ROUND(SUM(CASE WHEN r.region_name = 'Unknown'
                      THEN s.unit_price * s.quantity * (1 - s.discount) ELSE 0 END), 2) AS unknown_region_revenue
FROM sales s
JOIN regions r ON r.region_id = s.region_id;
