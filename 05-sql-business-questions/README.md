# SQL Business Questions: E-shop Sales Database

*By Giannis Malliaris · giannismalliaris1@gmail.com*

**18 business questions answered with SQL (SQLite), from simple GROUP BYs to window functions, cohorts and NTILE segmentation.**

Same online shop as [project 01](../01-sales-dashboard/) (Excel) and [project 04](../04-powerbi-sales-report/) (Power BI).
The SQL results **reconcile exactly** with the Excel dashboard (revenue €291,051 · 3,466 orders · AOV €83.97).

## Database
`shop.db`: a star schema with 1 fact table (`sales`, 5,011 order lines) and 5 dimensions (products, regions, channels, customers, calendar).

## What the queries found
| Question | Answer | So what? |
|---|---|---|
| Repeat customers | **52%** ordered more than once | A healthy base. Re-order emails could push it higher. |
| Days to 2nd order | **111 days** on average | Send the "come back" offer at about 90 days, before customers drift away. |
| Top 10% of customers | bring **29%** of revenue | A VIP programme for about 190 people is worth testing. |
| Black Friday week | **€6.6k** revenue at **25%** off vs **€5.6k** in a normal week at 4% off | Only about 18% more revenue for a 6× deeper discount, so Black Friday is probably unprofitable. Test 15%. |
| Weekend vs weekday | **€886 vs €762** per day | Schedule campaigns for Friday evening. |
| Mobile App AOV | **€87.08** vs €82.50 website | Push app installs. |
| Cohort return rate | falls from **73–76%** (Jan–Feb cohorts) to **11%** (Dec) | Mostly *not* a real decline: later cohorts simply had less time to come back. A fair comparison uses a fixed window (e.g. *returned within 90 days*). |

## SQL skills shown
`JOIN` · `GROUP BY` · `CASE WHEN` · subqueries · CTEs (`WITH`) · `LEFT JOIN` from a calendar table (so days with zero sales count) ·
window functions: `LAG`, `SUM() OVER`, `RANK`, `ROW_NUMBER`, `NTILE` · date functions (`strftime`, `julianday`) · cohort analysis

## Files
```
shop.db                   the database
questions.md              the 18 questions (no answers), for practice
solutions.sql             all answers, commented
answers.md                expected results for every question
scripts/build_db.py       builds shop.db from project 04's star schema
scripts/run_solutions.py  runs solutions.sql → answers.md  (or: run_solutions.py my.sql)
```
