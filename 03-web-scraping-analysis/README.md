# Web Scraping & Catalogue Analysis

**Every product (1,000) scraped from an online book catalogue, then cleaned, analysed and written up as an insights report that flags 2 serious data-quality problems.**

*By Giannis Malliaris · giannismalliaris1@gmail.com*

> **Open the Excel and it starts on a "Start Here" page** with the key findings and how to use each tab.

![Start Here](screenshots/start_here.png)

📄 **[Open the report](report.html)** (download it and open in a browser; GitHub shows HTML as code)

![Average price by category](screenshots/avg_price_by_category.png)

## The brief
*"Get me every product from this catalogue into Excel (title, category, price, rating, stock), and tell me what you see."*
This is the typical Fiverr/Upwork data-extraction job, done end to end.

## The scraper (`scripts/scrape.py`)
- Follows **pagination** across 50 catalogue pages, then visits **all 1,000 product pages** for details (UPC, stock count, description)
- **Polite:** one request at a time, a pause between requests, retries with exponential back-off, an honest User-Agent
- **Resumable:** if it stops halfway, re-running skips what's already done
- **Re-runnable as a tracker:** every row has a `scraped_at` timestamp, so running it weekly builds a price & stock history

## Cleaning
| Raw | Clean |
|---|---|
| `£51.77` | `51.77` |
| `In stock (22 available)` | `22` |
| `<p class="star-rating Three">` | `3` |
| category `Default` / `Add a comment` | `Uncategorised` (flagged) |
| title `Saga (Saga #1)` | series = Yes |

## Findings
1. **22% of the catalogue has no real category.** 152 books sit in "Default" and 67 in "Add a comment" (placeholder text that leaked into the category field).
   The biggest "category" in the shop is a data error, and shoppers browsing categories never see these books. **This is the #1 fix.**
2. **Price says nothing about rating** (correlation r = 0.03).
3. **The ratings look unreliable:** each star level holds about 20% of books. Real reviews skew strongly toward 4–5★,
   so these look generated or imported. **No decisions should be based on them** until the source is checked.
4. **Category price gaps:** Travel is the most expensive large category (avg £39.79), Food and Drink the cheapest (£31.41).
5. **Long tail:** 25 of 48 real categories have fewer than 10 books. Merging near-duplicates ("Christian" + "Christian Fiction") would clean up navigation.
6. **Stock:** everything is in stock. 8,585 units are worth about £300k at retail price.

![Ratings](screenshots/ratings.png)
![Stock value](screenshots/stock_value.png)

> Why findings 1 and 3 matter: a client asking for "data into Excel" usually doesn't know their data has problems.
> Telling them, with numbers, is what turns a €40 scraping job into a repeat client.

## Deliverables
```
report.html                      one-page insights report (charts embedded, opens anywhere)
Books_Catalogue_Analysis.xlsx    clean Books table + formula-driven Category Summary (COUNTIF, AVERAGEIF, AGGREGATE, CORREL)
data/books_raw.csv               raw scrape
data/books_clean.csv             clean data
scripts/scrape.py                the scraper
scripts/analyze.py               cleaning + analysis + charts + Excel + report
```

## Run it
```
pip install -r ../requirements.txt
python scripts/scrape.py      # ~30-40 min, polite
python scripts/analyze.py
```

## Tools & skills
Python · requests · BeautifulSoup (CSS selectors) · pandas · regex · matplotlib · openpyxl · HTML report · data-quality auditing

> Source: [books.toscrape.com](https://books.toscrape.com), a public sandbox website built for scraping practice. Prices are fictional.
> I don't scrape sites whose terms forbid it. For client work I check robots.txt and the terms first, or use an official API or export.
