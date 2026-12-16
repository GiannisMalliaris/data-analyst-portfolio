"""Clean the scraped catalogue, analyse it, and produce:
  - data/books_clean.csv
  - Books_Catalogue_Analysis.xlsx  (clean data + formula-driven category summary + charts)
  - report.html                    (one-page insights report, charts embedded, opens anywhere)
"""
import base64
import io
import json
import re
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from start_sheet import AUTHOR, EMAIL, build_start_sheet

ROOT = Path(__file__).resolve().parent.parent
raw = pd.read_csv(ROOT / "data" / "books_raw.csv", dtype=str, keep_default_na=False)

# ------------------------------------------------------------ clean
log = []
df = raw.drop_duplicates("upc").copy()
log.append(f"{len(raw)} rows scraped, {len(raw) - len(df)} duplicate UPCs removed")
PLACEHOLDER_CATS = {"Default", "Add a comment"}  # not real categories: site defaults / CMS placeholder text
df["category_raw"] = df["category"]
df["category"] = df["category"].where(~df["category"].isin(PLACEHOLDER_CATS), "Uncategorised")
uncat_n = int((df["category"] == "Uncategorised").sum())
log.append(f"{uncat_n} books had placeholder categories ('Default', 'Add a comment') -> grouped as 'Uncategorised'")
df["price_gbp"] = df["price_raw"].str.replace(r"[^\d.]", "", regex=True).astype(float)
df["stock"] = df["availability_raw"].str.extract(r"\((\d+) available\)").astype(float).fillna(0).astype(int)
df["in_stock"] = df["availability_raw"].str.startswith("In stock")
RATING = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
df["rating"] = df["rating_raw"].str.split().str[-1].map(RATING)
df["num_reviews"] = df["num_reviews"].astype(int)
df["description_words"] = df["description"].str.split().str.len().fillna(0).astype(int)
df["is_series"] = df["title"].str.contains(r"\(.*#\d+\)", regex=True)  # e.g. "(The Expanse #1)"
df["price_band"] = pd.cut(df["price_gbp"], [0, 20, 30, 40, 50, 100], labels=["< £20", "£20–30", "£30–40", "£40–50", "£50+"], right=False)
df["stock_value_gbp"] = df["price_gbp"] * df["stock"]
assert df["rating"].notna().all() and df["price_gbp"].gt(0).all()
log.append("price '£51.77' -> 51.77 · 'In stock (22 available)' -> 22 · CSS class 'star-rating Three' -> 3")
clean_cols = ["upc", "title", "category", "price_gbp", "rating", "stock", "stock_value_gbp", "price_band", "is_series",
              "description_words", "url", "scraped_at"]
clean = df[clean_cols].sort_values(["category", "title"]).reset_index(drop=True)
clean.to_csv(ROOT / "data" / "books_clean.csv", index=False, encoding="utf-8-sig")

# ------------------------------------------------------------ analysis
N = len(clean)
cat = clean.groupby("category").agg(books=("upc", "count"), avg_price=("price_gbp", "mean"),
                                    avg_rating=("rating", "mean"), stock_units=("stock", "sum"),
                                    stock_value=("stock_value_gbp", "sum")).sort_values("books", ascending=False)
big = cat[(cat.books >= 10) & (cat.index != "Uncategorised")]
real = cat[cat.index != "Uncategorised"]
corr = clean["price_gbp"].corr(clean["rating"])
by_rating = clean.groupby("rating")["price_gbp"].agg(["count", "mean"])
by_band = clean["price_band"].value_counts().sort_index()
top_value = clean[(clean.rating == 5)].nsmallest(10, "price_gbp")[["title", "category", "price_gbp", "stock"]]
low_stock = clean.nsmallest(5, "stock")[["title", "stock"]]
series_share = clean["is_series"].mean()
series_rating = clean.groupby("is_series")["rating"].mean()
facts = {
    "books": N, "categories": int(clean.category.nunique()),
    "avg_price": round(clean.price_gbp.mean(), 2), "median_price": round(clean.price_gbp.median(), 2),
    "min_price": clean.price_gbp.min(), "max_price": clean.price_gbp.max(),
    "corr_price_rating": round(corr, 3), "stock_units": int(clean.stock.sum()),
    "stock_value": round(clean.stock_value_gbp.sum(), 2),
    "five_star_share": round((clean.rating == 5).mean(), 3), "one_star_share": round((clean.rating == 1).mean(), 3),
    "priciest_big_cat": big.avg_price.idxmax(), "priciest_big_cat_avg": round(big.avg_price.max(), 2),
    "cheapest_big_cat": big.avg_price.idxmin(), "cheapest_big_cat_avg": round(big.avg_price.min(), 2),
    "best_rated_big_cat": big.avg_rating.idxmax(), "best_rated_big_cat_avg": round(big.avg_rating.max(), 2),
    "worst_rated_big_cat": big.avg_rating.idxmin(), "worst_rated_big_cat_avg": round(big.avg_rating.min(), 2),
    "uncategorised": uncat_n, "uncategorised_share": round(uncat_n / N, 3),
    "uncat_default": int((df.category_raw == "Default").sum()), "uncat_comment": int((df.category_raw == "Add a comment").sum()),
    "largest_cat": real.index[0], "largest_cat_n": int(real.books.iloc[0]),
    "top3_value_share": round(real.stock_value.nlargest(3).sum() / cat.stock_value.sum(), 3),
    "top3_value_cats": list(real.stock_value.nlargest(3).index),
    "rating_shares": {int(k): round(v, 3) for k, v in clean.rating.value_counts(normalize=True).sort_index().items()},
    "series_share": round(series_share, 3),
    "series_rating": round(series_rating.get(True, 0), 2), "standalone_rating": round(series_rating.get(False, 0), 2),
    "small_cats": int((real.books < 10).sum()), "real_cats": int(len(real)),
    "all_in_stock": bool(df["in_stock"].all()),
}
(ROOT / "data" / "facts.json").write_text(json.dumps(facts, indent=2, default=str), encoding="utf-8")
print(json.dumps(facts, indent=2, default=str))

# ------------------------------------------------------------ charts (matplotlib, for report + README)
plt.rcParams.update({"font.family": "Arial", "font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": "#9AA3AF", "axes.titleweight": "bold", "axes.titlesize": 12})
BLUE, NAVY, GREY = "#2F6FDE", "#1F2A44", "#9AA3AF"
charts = {}
(ROOT / "screenshots").mkdir(exist_ok=True)


def save(name, fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
    fig.savefig(ROOT / "screenshots" / f"{name}.png", dpi=150, bbox_inches="tight")
    charts[name] = base64.b64encode(buf.getvalue()).decode()
    plt.close(fig)


fig, ax = plt.subplots(figsize=(8, 5.2))
b = big.sort_values("avg_price")
colors = [NAVY if c in (facts["priciest_big_cat"],) else BLUE for c in b.index]
ax.barh(b.index, b.avg_price, color=colors)
ax.axvline(clean.price_gbp.mean(), color=GREY, ls="--", lw=1)
ax.text(clean.price_gbp.mean() + 0.3, -0.9, f"catalogue avg £{clean.price_gbp.mean():.2f}", color="#6B7280", fontsize=8)
ax.set_title("Average price by category (categories with 10+ books)", loc="left")
ax.set_xlabel("£")
for i, v in enumerate(b.avg_price):
    ax.text(v + 0.3, i, f"£{v:.1f}", va="center", fontsize=8)
save("avg_price_by_category", fig)

fig, ax = plt.subplots(figsize=(8, 4.2))
parts = [clean.loc[clean.rating == r, "price_gbp"] for r in range(1, 6)]
bp = ax.boxplot(parts, tick_labels=["1 star", "2 stars", "3 stars", "4 stars", "5 stars"], patch_artist=True, widths=0.55,
                medianprops={"color": NAVY, "lw": 2})
for p in bp["boxes"]:
    p.set_facecolor("#DCE7FB")
    p.set_edgecolor(BLUE)
ax.set_title(f"Price vs. rating: no relationship (correlation r = {corr:.2f})", loc="left")
ax.set_ylabel("Price £")
save("price_vs_rating", fig)

fig, ax = plt.subplots(figsize=(8, 3.6))
ax.bar(by_band.index.astype(str), by_band.values, color=BLUE)
for i, v in enumerate(by_band.values):
    ax.text(i, v + 5, f"{v}\n({v / N:.0%})", ha="center", fontsize=8)
ax.set_title("How many books in each price band", loc="left")
ax.set_ylim(0, by_band.max() * 1.25)
save("price_bands", fig)

fig, ax = plt.subplots(figsize=(8, 3.6))
rc = clean.rating.value_counts().sort_index()
ax.bar([f"{i} star" + ("s" if i > 1 else "") for i in rc.index], rc.values, color=BLUE)
for i, v in enumerate(rc.values):
    ax.text(i, v + 4, str(v), ha="center", fontsize=8)
ax.axhline(N / 5, color=GREY, ls="--", lw=1)
ax.text(-0.45, N / 5 + 6, "20% line", color="#6B7280", fontsize=8, ha="left")
ax.set_ylim(0, rc.max() * 1.15)
ax.set_title("Rating distribution: almost flat, unlike real reviews", loc="left")
save("ratings", fig)

fig, ax = plt.subplots(figsize=(8, 4.6))
sv = cat.stock_value.nlargest(10).sort_values()
sv_colors = [GREY if c == "Uncategorised" else BLUE for c in sv.index]
ax.barh(sv.index, sv.values / 1000, color=sv_colors)
for i, v in enumerate(sv.values):
    ax.text(v / 1000 + 0.2, i, f"£{v / 1000:.1f}k", va="center", fontsize=8)
ax.set_title("Inventory value by category: top 10 (£k)", loc="left")
save("stock_value", fig)

# ------------------------------------------------------------ Excel
FONT, NAVYX, WHITE = "Arial", "1F2A44", "FFFFFF"
wb = Workbook()
S = wb.active
S.title = "Category Summary"
D = wb.create_sheet("Books")
P = wb.create_sheet("Pivot-ready Notes")

D.append(["UPC", "Title", "Category", "Price £", "Rating", "Stock", "Stock Value £", "Price Band", "Series?",
          "Description Words", "URL", "Scraped At (UTC)"])
for i, r in enumerate(clean.itertuples(index=False), start=2):
    D.append([r.upc, r.title, r.category, r.price_gbp, r.rating, r.stock, f"=D{i}*F{i}", str(r.price_band),
              "Yes" if r.is_series else "No", r.description_words, r.url, r.scraped_at])
nd = N + 1
t = Table(displayName="Books", ref=f"A1:L{nd}")
t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
D.add_table(t)
for row in D.iter_rows(min_row=1, max_row=nd):
    for c in row:
        c.font = Font(name=FONT, size=10, bold=c.row == 1, color=WHITE if c.row == 1 else "000000")
    row[3].number_format = row[6].number_format = "£#,##0.00"
for i, w in enumerate([18, 48, 20, 9, 8, 8, 13, 11, 9, 12, 50, 19], 1):
    D.column_dimensions[get_column_letter(i)].width = w
D.freeze_panes = "C2"

S.sheet_view.showGridLines = False
S["A1"] = "Online Book Catalogue: Category Analysis"
S["A1"].font = Font(name=FONT, size=16, bold=True, color=NAVYX)
S["A2"] = f"{N:,} books scraped from books.toscrape.com (a sandbox site built for scraping practice). Every number below is a formula on the Books sheet."
S["A2"].font = Font(name=FONT, size=9, italic=True, color="6B7280")
hdr = ["Category", "Books", "Avg Price £", "Min £", "Max £", "Avg Rating", "5★ Books", "Stock Units", "Stock Value £", "Share of Value"]
for j, h in enumerate(hdr, 1):
    c = S.cell(4, j, h)
    c.font = Font(name=FONT, size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=NAVYX)
    c.alignment = Alignment(horizontal="center", wrap_text=True)
R = lambda col: f"Books!${col}$2:${col}${nd}"
cats_sorted = list(cat.index)  # by book count desc
for k, cname in enumerate(cats_sorted):
    r = 5 + k
    S.cell(r, 1, cname)
    S.cell(r, 2, f"=COUNTIF({R('C')},A{r})")
    S.cell(r, 3, f"=AVERAGEIF({R('C')},A{r},{R('D')})").number_format = "£#,##0.00"
    S.cell(r, 4, f"=_xlfn.AGGREGATE(15,6,{R('D')}/({R('C')}=A{r}),1)").number_format = "£#,##0.00"
    S.cell(r, 5, f"=_xlfn.AGGREGATE(14,6,{R('D')}/({R('C')}=A{r}),1)").number_format = "£#,##0.00"
    S.cell(r, 6, f"=AVERAGEIF({R('C')},A{r},{R('E')})").number_format = "0.00"
    S.cell(r, 7, f"=COUNTIFS({R('C')},A{r},{R('E')},5)")
    S.cell(r, 8, f"=SUMIF({R('C')},A{r},{R('F')})").number_format = "#,##0"
    S.cell(r, 9, f"=SUMIF({R('C')},A{r},{R('G')})").number_format = "£#,##0"
    S.cell(r, 10, f"=I{r}/$I${5 + len(cats_sorted)}").number_format = "0.0%"
tr = 5 + len(cats_sorted)
S.cell(tr, 1, "TOTAL")
S.cell(tr, 2, f"=SUM(B5:B{tr - 1})")
S.cell(tr, 3, f"=AVERAGE({R('D')})").number_format = "£#,##0.00"
S.cell(tr, 4, f"=MIN({R('D')})").number_format = "£#,##0.00"
S.cell(tr, 5, f"=MAX({R('D')})").number_format = "£#,##0.00"
S.cell(tr, 6, f"=AVERAGE({R('E')})").number_format = "0.00"
S.cell(tr, 7, f"=COUNTIF({R('E')},5)")
S.cell(tr, 8, f"=SUM(H5:H{tr - 1})").number_format = "#,##0"
S.cell(tr, 9, f"=SUM(I5:I{tr - 1})").number_format = "£#,##0"
S.cell(tr, 10, f"=SUM(J5:J{tr - 1})").number_format = "0.0%"
for row in S.iter_rows(min_row=5, max_row=tr):
    for c in row:
        c.font = Font(name=FONT, size=10, bold=(c.row == tr))
        if c.row == tr:
            c.fill = PatternFill("solid", start_color="E5E9F2")
S.column_dimensions["A"].width = 22
for col in "BCDEFGHIJ":
    S.column_dimensions[col].width = 11
S.freeze_panes = "B5"
S["L4"] = "Correlation price ↔ rating"
S["L4"].font = Font(name=FONT, size=10, bold=True)
S["L5"] = f"=CORREL({R('D')},{R('E')})"
S["L5"].number_format = "0.000"
S["L6"] = "≈ 0 means price tells you nothing about rating"
S["L6"].font = Font(name=FONT, size=9, italic=True, color="6B7280")
S.column_dimensions["L"].width = 28

top_n = min(15, len(cats_sorted))
ch = BarChart()
ch.type = "bar"
ch.title = f"Books per category (top {top_n})"
ch.add_data(Reference(S, min_col=2, min_row=4, max_row=4 + top_n), titles_from_data=True)
ch.set_categories(Reference(S, min_col=1, min_row=5, max_row=4 + top_n))
ch.legend = None
ch.roundedCorners = False
ch.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.x_axis.scaling.orientation = "maxMin"
ch.y_axis.crosses = "max"
ch.y_axis.majorGridlines = None
ch.series[0].graphicalProperties.solidFill = "2F6FDE"
ch.height, ch.width = 10, 14
S.add_chart(ch, "L9")

P["A1"] = "How this file was made"
P["A1"].font = Font(name=FONT, size=13, bold=True, color=NAVYX)
notes = ["Source: https://books.toscrape.com (sandbox website made for scraping practice; prices are fictional, in £).",
         "Scraper: scripts/scrape.py (Python requests + BeautifulSoup). 50 catalogue pages + 1,000 product pages, polite delay, retries, resumable.",
         "Re-run it any time: scraped_at timestamps let you track price and stock changes over time.",
         *[f"Cleaning: {x}" for x in log],
         "Try it: Insert > PivotTable on the Books table, Rows = Category, Values = Average of Price, Filter = Rating."]
for i, n_ in enumerate(notes, 3):
    P.cell(i, 1, n_).font = Font(name=FONT, size=10)
P.column_dimensions["A"].width = 130


BK = lambda col: f"Books!${col}$2:${col}${nd}"
build_start_sheet(
    wb,
    title="Online Book Catalogue: Scraped & Analysed",
    subtitle="Every product on a 1,000-book online shop collected automatically, cleaned, and checked for problems",
    question="What does this shop's catalogue really look like, and can its data be trusted for pricing and merchandising decisions?",
    findings=[
        (f'=COUNTIF({BK("C")},"Uncategorised")/COUNTA({BK("A")})', "0%",
         "of the catalogue has no real category: the category field holds placeholder text like 'Default' or 'Add a comment'. Shoppers who browse by category never see these books."),
        (f'=CORREL({BK("D")},{BK("E")})', "0.00",
         "is the correlation between price and star rating: practically zero. Expensive books are not rated better, so price is not a quality signal in this shop."),
        (f'=COUNTIF({BK("E")},5)/COUNTA({BK("A")})', "0%",
         "of books have 5 stars, and every star level (1 to 5) holds about 20%. Real customer ratings are never this flat, so the ratings look unreliable: don't base decisions on them."),
        (f'=SUM({BK("G")})', "£#,##0",
         f'="of stock at retail price ("&TEXT(SUM({BK("F")}),"#,##0")&" units). Every book is in stock. Top 3 categories by value: Nonfiction, Sequential Art, Fiction."'),
        (f'=COUNTA({BK("A")})', "#,##0",
         "products collected by a polite, automatic scraper (50 listing pages + 1,000 product pages). It can be re-run any time to track price and stock changes."),
    ],
    how_to=[
        "Read the Category Summary tab: one row per category with prices, ratings and stock value, plus a chart.",
        "Use the Books tab to filter or sort any product (it's an Excel Table, so the filter arrows are ready).",
        "Want more? Open report.html in the same folder for the full report with charts.",
    ],
    sheets=[
        ("Category Summary", "Per-category books, average / min / max price, rating, stock and share of value. All formulas on the Books tab."),
        ("Books", "All 1,000 products: title, category, price, rating, stock, stock value, link and the time it was collected."),
        ("Pivot-ready Notes", "How the data was collected and cleaned, and how to build your own PivotTable from it."),
    ],
    data_note="Data note: source is books.toscrape.com, a public website made for scraping practice (prices are fictional, in £). "
              "On a real client project the same scraper is pointed at the client's or a competitor's site, within its terms of use.",
)
S.sheet_properties.tabColor = "2F6FDE"
for w_ in (D, P):
    w_.sheet_properties.tabColor = "B8C0CC"
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(ROOT / "Books_Catalogue_Analysis.xlsx")

# ------------------------------------------------------------ HTML report
def img(name, alt):
    return f'<img src="data:image/png;base64,{charts[name]}" alt="{alt}">'


tv_rows = "".join(f"<tr><td>{r.title}</td><td>{r.category}</td><td>£{r.price_gbp:.2f}</td><td>{r.stock}</td></tr>"
                  for r in top_value.itertuples())
html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Book Catalogue: Scrape &amp; Analysis</title>
<style>
:root{{--navy:#1F2A44;--blue:#2F6FDE;--grey:#6B7280;--bg:#F6F7FA}}
*{{box-sizing:border-box}} body{{margin:0;font-family:Arial,Helvetica,sans-serif;color:#1b1f29;background:var(--bg);line-height:1.55}}
main{{max-width:900px;margin:0 auto;padding:48px 24px 80px}}
h1{{color:var(--navy);font-size:30px;margin:0 0 6px}} .sub{{color:var(--grey);margin:0 0 32px}}
h2{{color:var(--navy);font-size:19px;margin:44px 0 10px;border-bottom:2px solid var(--blue);padding-bottom:6px}}
.kpis{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}}
.kpi{{background:#fff;border-radius:8px;padding:16px;border-bottom:3px solid var(--blue)}}
.kpi b{{display:block;font-size:24px;color:var(--navy)}} .kpi span{{font-size:12px;color:var(--grey);text-transform:uppercase;letter-spacing:.04em}}
.card{{background:#fff;border-radius:8px;padding:20px;margin:14px 0}} img{{max-width:100%;display:block;margin:auto}}
ol li{{margin-bottom:8px}} table{{border-collapse:collapse;width:100%;font-size:14px}}
td,th{{padding:7px 8px;border-bottom:1px solid #E5E7EB;text-align:left}} th{{color:var(--grey);font-weight:600}}
.note{{font-size:13px;color:var(--grey)}} code{{background:#EEF1F6;padding:1px 5px;border-radius:4px}}
@media(max-width:640px){{.kpis{{grid-template-columns:repeat(2,1fr)}}}}
</style></head><body><main>
<h1>Online Book Catalogue: Scrape &amp; Analysis</h1>
<p class="sub">{N:,} products scraped from 50 catalogue pages and {N:,} product pages, cleaned and analysed with Python + Excel</p>
<p class="sub">Prepared by <b>{AUTHOR}</b> · Data Analyst · <a href="mailto:{EMAIL}">{EMAIL}</a></p>

<div class="kpis">
<div class="kpi"><span>Books</span><b>{N:,}</b></div>
<div class="kpi"><span>Categories</span><b>{facts['categories']}</b></div>
<div class="kpi"><span>Avg price</span><b>£{facts['avg_price']:.2f}</b></div>
<div class="kpi"><span>Inventory value</span><b>£{facts['stock_value'] / 1000:,.1f}k</b></div>
</div>

<h2>Key findings</h2>
<div class="card"><ol>
<li><b>{facts['uncategorised_share']:.0%} of the catalogue has no real category.</b> {facts['uncat_default']} books sit in "Default" and
{facts['uncat_comment']} in "Add a comment", which looks like placeholder text that leaked into the category field. Shoppers browsing by category never see these books.
This is the #1 fix: the biggest "category" in the shop is a data error.</li>
<li><b>Price says nothing about quality.</b> The correlation between price and star rating is r = {facts['corr_price_rating']:.2f}, effectively zero.
A 5-star book costs about the same as a 1-star one.</li>
<li><b>The ratings themselves look unreliable.</b> Each star level holds about 20% of books ({', '.join(f"{k}★ {v:.0%}" for k, v in facts['rating_shares'].items())}).
Real customer reviews almost always skew toward 4–5★, so a flat distribution suggests generated or imported placeholder ratings.
I would not base any decision on them until the source is checked.</li>
<li><b>Category price gaps:</b> {facts['priciest_big_cat']} is the most expensive category with 10+ books (avg £{facts['priciest_big_cat_avg']:.2f}),
{facts['cheapest_big_cat']} the cheapest (£{facts['cheapest_big_cat_avg']:.2f}). Prices overall run evenly from £{facts['min_price']:.0f} to £{facts['max_price']:.0f}
(median £{facts['median_price']:.2f}), with no clear pricing tiers.</li>
<li><b>Long tail:</b> {facts['small_cats']} of {facts['real_cats']} real categories have fewer than 10 books, and many have just 1.
Merging them (e.g. "Christian" + "Christian Fiction", "Historical" + "Historical Fiction") would simplify navigation.</li>
<li><b>Stock:</b> every book is in stock. {facts['stock_units']:,} units are worth £{facts['stock_value']/1000:,.0f}k at retail price.
The largest real categories by value are {', '.join(facts['top3_value_cats'])} ({facts['top3_value_share']:.0%} of the total).</li>
</ol></div>

<h2>Price by category</h2><div class="card">{img('avg_price_by_category', 'Average price by category')}</div>
<h2>Price vs rating</h2><div class="card">{img('price_vs_rating', 'Price vs rating box plot')}</div>
<h2>Price bands &amp; ratings</h2><div class="card">{img('price_bands', 'Price bands')}</div>
<div class="card">{img('ratings', 'Rating distribution')}</div>
<h2>Where the stock value sits</h2><div class="card">{img('stock_value', 'Stock value by category')}</div>

<h2>10 cheapest 5-star books</h2>
<div class="card"><table><tr><th>Title</th><th>Category</th><th>Price</th><th>Stock</th></tr>{tv_rows}</table></div>

<h2>How it was built</h2>
<div class="card">
<p><b>Scraping</b>: Python <code>requests</code> + <code>BeautifulSoup</code>. The scraper follows pagination, then visits every product page for UPC,
stock count, rating and description. It is polite (one request at a time, delay, retries with back-off) and resumable. Each row carries a
<code>scraped_at</code> timestamp, so a scheduled re-run becomes a <b>price &amp; stock tracker</b>.</p>
<p><b>Cleaning</b>: placeholder categories → "Uncategorised" · <code>£51.77</code> → 51.77 · <code>In stock (22 available)</code> → 22 · CSS class <code>star-rating Three</code> → 3 ·
series detected from titles · price bands · stock value.</p>
<p><b>Deliverables</b>: <code>Books_Catalogue_Analysis.xlsx</code> (clean table + formula-driven category summary), <code>books_clean.csv</code>, this report.</p>
<p class="note">Source: books.toscrape.com, a public sandbox website built for scraping practice. Prices and ratings are fictional,
so findings show the method, not a real market. The same pipeline works on any catalogue site that permits scraping.</p>
</div>
</main></body></html>"""
(ROOT / "report.html").write_text(html, encoding="utf-8")
print("report + workbook written")
