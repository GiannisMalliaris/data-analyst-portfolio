# 18 SQL business questions (Weeks 3–5 practice)

Database: `shop.db` (SQLite), the same online shop as projects 01 and 04.
Revenue of a line = `unit_price * quantity * (1 - discount)`.

**How to work:** open `shop.db` in **DB Browser for SQLite** (free: sqlitebrowser.org) → *Execute SQL* tab.
Write your answer, then compare with `answers.md`. Only look at `solutions.sql` when you're stuck for over 20 minutes.

## Schema
```
sales      line_id, order_id, order_date, customer_id, product_id, region_id, channel_id,
           unit_price, quantity, discount, payment_method          (5,011 rows, 1 row = 1 order line)
products   product_id, product_name, category, list_price          (21)
regions    region_id, region_name, area                            (8)
channels   channel_id, channel_name, channel_type                  (3)
customers  customer_id, signup_date, age_group, marketing_opt_in   (1,916)
calendar   date, year, quarter, month_number, month_name, weekday_name, weekday_number, is_weekend (365)
```

## Level 1: SELECT, WHERE, GROUP BY (week 3)
1. What were total revenue, number of orders and average order value in 2025?
2. Revenue and orders per month.
3. Top 5 products by revenue.
4. Revenue by category, with each category's share of the total.
5. Average order value by sales channel. *(Hint: first build one row per order.)*
6. Which regions bring the most revenue? Include Unknown and sort high to low.

## Level 2: CTEs, CASE, subqueries (week 4)
7. How many customers ordered more than once (repeat customers), and what % is that?
12. Weekend vs weekday: average revenue **per day**. *(Hint: days with no sales count too. Start from `calendar`.)*
13. Black Friday week (24–30 Nov) vs an average 2025 week: revenue and average discount.
17. Revenue by age group, and the % of customers in each age group who opted in to marketing. *(Trap: count people, not lines.)*
18. Data quality check: how many lines have Unknown region or Unknown payment method, and what revenue is at stake?

## Level 3: Window functions (week 5, the interview favourites)
8. Month-over-month revenue growth % (`LAG`).
9. Running (cumulative) revenue through the year (`SUM() OVER`).
10. Rank products by revenue **within** each category (`RANK() OVER (PARTITION BY …)`).
11. Best-selling product in each region (`ROW_NUMBER`).
14. Monthly cohorts: customers by first-order month, and how many ordered again later.
15. Average days between a customer's 1st and 2nd order.
16. Top 10% of customers by revenue (`NTILE`): what share of total revenue do they bring?

## Bonus (write your own)
- Which payment method has the highest average order value?
- Which product is most often bought together with "Cast Iron Pot"? *(self-join on order_id)*
- Do customers who started on the Mobile App come back more often?
