# Giannis Malliaris · Data Analyst

📧 **giannismalliaris1@gmail.com**

I turn messy business data into clear answers: clean tables, dashboards people actually understand, and a short list of what to do next.

**Excel · Data cleaning · SQL · Python (pandas, web scraping) · Power BI · Greek & English**

![Dashboard](01-sales-dashboard/screenshots/dashboard_top.png)

## Projects (most impressive first)

| Project | The problem | The result |
|---|---|---|
| **[Sales dashboard that explains itself](01-sales-dashboard/)** · Excel | A 5,137-line shop export with 4 date formats, 26 spellings of regions and duplicates | Interactive dashboard; insight sentences rewrite themselves when you filter. 26% of sales come in Nov–Dec, 35% depend on 3 products |
| **[3 messy customer lists ➜ 1](02-customer-data-cleaning/)** · Python + Excel | CRM (Greek encoding) + e-shop + newsletter, never connected | 2,527 records = 1,344 real customers. Only 48% can legally be emailed. Tested: 0 wrong merges |
| **[18 business questions in SQL](05-sql-business-questions/)** · SQL | Who are the best customers, do they come back, did Black Friday pay off? | Black Friday's 25% discount bought only 18% more revenue. Totals match the Excel to the cent |
| **[A whole online shop scraped & checked](03-web-scraping-analysis/)** · Python | Can this shop's product data be trusted? | 1,000 products collected; 22% have no real category and the ratings look fake |
| **[Power BI sales report](04-powerbi-sales-report/)** · *in progress* | Same data as the dashboard, as a proper data model | Star schema + 17 DAX measures ready |

**Every Excel file opens on a "Start Here" page**: the question, what I found (live numbers), how to use the file, and clickable links to each tab.

## How I work
- **Your raw data stays untouched.** Every cleaning step is logged with row counts before and after.
- **Numbers are double-checked.** Each workbook was recalculated and compared with an independent calculation.
- **A human decides the risky calls.** For example, same-name customers go to a review queue instead of being merged blindly.

*Data notes: projects 01–02 use realistic synthetic data (no real people); the scraping project uses books.toscrape.com, a public site built for scraping practice.*
