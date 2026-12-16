# Sales Performance Dashboard (Excel)

**From a messy 5,137-line sales export to an interactive KPI dashboard: Power Query-style cleaning, SUMIFS models, drop-down filters.**

*By Giannis Malliaris · giannismalliaris1@gmail.com*

> **Open the Excel and it starts on a "Start Here" page:** the question, the 5 key findings as live numbers, and how to use the file. The dashboard has a "What this tells us" box whose sentences rewrite themselves when you change the filters.

![Dashboard](screenshots/dashboard_all.png)

![Start Here](screenshots/start_here.png)

## The business problem
A small Greek online home-goods shop exports its orders from the e-shop platform every month.
The export can't be used as it is: dates come in 4 formats, regions are spelled 26 different ways,
prices are text with `€` signs and Greek decimal commas, and there are duplicates.
The owner wants to know **how 2025 went, where revenue comes from, and what to do in 2026**,
without scrolling through rows.

## What I built
| Sheet | What it does |
|---|---|
| **Start Here** | Plain-English cover: the question, 5 key findings (live formulas), how to use the file, clickable sheet links. |
| **Dashboard** | 5 KPI cards, 5 charts, a month-by-month table. **Region** and **Channel** drop-downs filter everything. |
| **Calc** | Helper tables built only with formulas (`SUMIFS`, `INDEX/MATCH`, `LARGE`) that feed the charts. |
| **Data** | Clean Excel Table `SalesData` (5,011 rows). Month, Gross Sales and Revenue are formulas. |
| **Cleaning Log** | Every cleaning step with rows before and after, plus the matching Power Query step. |
| **Raw Export** | The original file, untouched, for before/after comparison. |

Filtered to Crete + Website:
![Filtered](screenshots/dashboard_crete_website.png)

## Data cleaning (5,137 → 5,011 rows)
![Cleaning log](screenshots/cleaning_log.png)

- Trimmed 1,436 cells with stray spaces
- Removed 120 exact duplicate lines
- Unified 4 date formats (`2025-03-01`, `01/03/2025`, `01.03.2025`, `01 Mar 2025`)
- Fixed 1,779 prices (`€42.50`, `42,50 €` → `42.50`)
- Unified discounts written as `10%` or `0.1`
- Mapped 26 region spellings, city names included (`Athens`, `Thessaloniki`, `Kriti`), to 7 regions plus *Unknown*
- Removed 6 test/cancelled lines with quantity 0

## Key findings (2025)
1. **€291k revenue from 3,466 orders, AOV €84.** The average discount was 4%, which cost €12.2k in margin.
2. **Nov + Dec brought 26% of the year's revenue.** December was the best month (€42.6k). Black Friday week ran at 25% off. Stock and ad budget should be planned around Q4.
3. **Attica is 43% of revenue**, Central Macedonia 19%, Crete 11%. The rest of Greece is under-served, so regional shipping offers are an opportunity.
4. **Living Room (32%) and Kitchen (29%) drive revenue.** The top 3 products (Floor Lamp, Cast Iron Pot, Wall Mirror) make up 35% of revenue on their own, which is a concentration risk.
5. **The Mobile App has the highest AOV (€87 vs €82.50 on the website).** Pushing app installs is worth testing.
6. **Weekend days sell about 16% more** than weekdays (€886 vs €762 per day), so promos and emails should go out Friday.

## Tools & skills
Excel Tables · Power Query logic (also scripted in Python/pandas for repeatability) · `SUMIFS` with wildcard filters · `INDEX/MATCH` + `LARGE` for a dynamic Top 10 · data validation drop-downs · conditional formatting · charts · KPI design

## Files
```
Sales_Dashboard_2025.xlsx      the deliverable
data/raw_sales_export.csv      raw input
data/clean_sales.csv           cleaned output
data/cleaning_log.json         step log
scripts/make_raw_data.py       generates the synthetic raw data
scripts/clean_data.py          cleaning pipeline (pandas)
scripts/build_workbook.py      builds the workbook (openpyxl)
```

> Data note: the dataset is **synthetic**. It was generated to look like a real e-shop export, with realistic problems. No real customer data is used.
