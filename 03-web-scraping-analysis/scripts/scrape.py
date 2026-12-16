"""Scrape every book (1,000) from books.toscrape.com — a sandbox site built for scraping practice.

Re-runnable: `python scripts/scrape.py` writes data/books_raw.csv with a timestamp column, so you
can run it on a schedule and track price/stock changes over time (the 'premium' gig tier).

Polite by design: one request at a time, a pause between requests, retries with back-off,
a clear User-Agent, and resumable (already-scraped URLs are skipped).
"""
import csv
import re
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

BASE = "https://books.toscrape.com/"
OUT = Path(__file__).resolve().parent.parent / "data" / "books_raw.csv"
OUT.parent.mkdir(parents=True, exist_ok=True)
DELAY = 0.3
session = requests.Session()
session.headers["User-Agent"] = "portfolio-scraper/1.0 (learning project)"
FIELDS = ["upc", "title", "category", "price_raw", "availability_raw", "rating_raw", "num_reviews",
          "description", "url", "scraped_at"]


def get(url, tries=4):
    for i in range(tries):
        try:
            r = session.get(url, timeout=20)
            if r.status_code == 200:
                r.encoding = "utf-8"
                time.sleep(DELAY)
                return BeautifulSoup(r.text, "html.parser")
            print(f"  HTTP {r.status_code} {url}")
        except requests.RequestException as e:
            print(f"  error {e} {url}")
        time.sleep(2 ** i)
    raise RuntimeError(f"failed: {url}")


# 1. Collect product URLs from the 50 catalogue pages
product_urls = []
page = urljoin(BASE, "catalogue/page-1.html")
while page:
    soup = get(page)
    for a in soup.select("article.product_pod h3 a"):
        product_urls.append(urljoin(page, a["href"]))
    nxt = soup.select_one("li.next a")
    page = urljoin(page, nxt["href"]) if nxt else None
    print(f"catalogue: {len(product_urls)} urls", end="\r")
print(f"\n{len(product_urls)} product URLs found")

# 2. Resume support
done = set()
if OUT.exists():
    with OUT.open(encoding="utf-8") as f:
        done = {r["url"] for r in csv.DictReader(f)}
new_file = not OUT.exists()

# 3. Scrape each product page
with OUT.open("a", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=FIELDS)
    if new_file:
        w.writeheader()
    for i, url in enumerate(product_urls, 1):
        if url in done:
            continue
        s = get(url)
        table = {tr.th.text.strip(): tr.td.text.strip() for tr in s.select("table.table-striped tr")}
        desc = s.select_one("#product_description + p")
        w.writerow({
            "upc": table.get("UPC", ""),
            "title": s.select_one("div.product_main h1").text.strip(),
            "category": s.select("ul.breadcrumb li a")[-1].text.strip(),
            "price_raw": table.get("Price (incl. tax)", ""),
            "availability_raw": table.get("Availability", ""),
            "rating_raw": " ".join(s.select_one("p.star-rating")["class"]),
            "num_reviews": table.get("Number of reviews", ""),
            "description": desc.text.strip() if desc else "",
            "url": url,
            "scraped_at": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"),
        })
        if i % 50 == 0:
            f.flush()
            print(f"scraped {i}/{len(product_urls)}")
print("done ->", OUT)
