"""Clean the raw sales export -> analysis-ready table + cleaning log.

Each step mirrors a Power Query step you can do in Excel
(see REBUILD-IN-EXCEL.md). Every step records rows before/after.
"""
import json
import re
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw_sales_export.csv"
OUT = ROOT / "data" / "clean_sales.csv"
LOG = ROOT / "data" / "cleaning_log.json"

REGION_MAP = {
    "attica": "Attica", "athens": "Attica", "attiki": "Attica",
    "central macedonia": "Central Macedonia", "c. macedonia": "Central Macedonia", "thessaloniki": "Central Macedonia",
    "crete": "Crete", "kriti": "Crete",
    "thessaly": "Thessaly", "thesaly": "Thessaly",
    "western greece": "Western Greece", "w. greece": "Western Greece",
    "central greece": "Central Greece", "sterea ellada": "Central Greece",
    "peloponnese": "Peloponnese", "peloponnisos": "Peloponnese",
}

log = []


def step(name, df_before_len, df, detail, pq):
    log.append({"step": name, "rows_before": df_before_len, "rows_after": len(df),
                "detail": detail, "power_query_equivalent": pq})


df = pd.read_csv(RAW, dtype=str, keep_default_na=False, encoding="utf-8-sig")
raw_rows = len(df)
log.append({"step": "Load raw export", "rows_before": raw_rows, "rows_after": raw_rows,
            "detail": f"{raw_rows:,} rows, {df.shape[1]} columns, all read as text",
            "power_query_equivalent": "Data > From Text/CSV > Transform Data"})

# 1. Trim whitespace everywhere
n = len(df)
changed = int(sum((df[c] != df[c].str.strip()).sum() for c in df.columns))
df = df.apply(lambda s: s.str.strip())
step("Trim spaces", n, df, f"{changed} cells had leading/trailing spaces", "Select all columns > Transform > Format > Trim")

# 2. Remove exact duplicates
n = len(df)
df = df.drop_duplicates()
step("Remove duplicate rows", n, df, f"{n - len(df)} exact duplicate lines removed",
     "Select all columns > Home > Remove Rows > Remove Duplicates")

# 3. Parse mixed date formats
n = len(df)


def parse_date(s):
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d %b %Y"):
        try:
            return pd.to_datetime(s, format=fmt)
        except ValueError:
            continue
    return pd.NaT


fmt_counts = {
    "YYYY-MM-DD": int(df["Order Date"].str.match(r"^\d{4}-\d{2}-\d{2}$").sum()),
    "DD/MM/YYYY": int(df["Order Date"].str.match(r"^\d{2}/\d{2}/\d{4}$").sum()),
    "DD.MM.YYYY": int(df["Order Date"].str.match(r"^\d{2}\.\d{2}\.\d{4}$").sum()),
    "DD Mon YYYY": int(df["Order Date"].str.match(r"^\d{2} [A-Za-z]{3} \d{4}$").sum()),
}
df["Order Date"] = df["Order Date"].map(parse_date)
bad_dates = int(df["Order Date"].isna().sum())
step("Standardise dates", n, df,
     "4 date formats found " + str(fmt_counts) + f"; {bad_dates} unparseable",
     "Change Type > Using Locale > Date, English (Greece) — then fix the rest with a custom column")

# 4. Prices: remove €, convert decimal comma
n = len(df)
odd_prices = int((~df["Unit Price"].str.match(r"^\d+\.\d{2}$")).sum())
df["Unit Price"] = df["Unit Price"].str.replace("€", "", regex=False).str.replace(",", ".", regex=False).str.strip().astype(float)
step("Fix prices", n, df, f"{odd_prices} prices had € signs or Greek decimal commas",
     "Replace Values '€' -> '' and ',' -> '.', then Change Type > Decimal Number")

# 5. Discount: '10%' and '0.1' -> 0.10
n = len(df)
pct_style = int(df["Discount %"].str.endswith("%").sum())
df["Discount %"] = df["Discount %"].map(lambda s: float(s.rstrip("%")) / 100 if s.endswith("%") else float(s))
step("Fix discounts", n, df, f"{pct_style} written as '10%', the rest as 0.1 — unified to decimals",
     "Add Conditional Column: if Text.EndsWith([Discount %], \"%\") then Number.From(Text.TrimEnd(...,\"%\"))/100 else Number.From(...)")

# 6. Standardise category casing
n = len(df)
before_variants = df["Category"].nunique()
df["Category"] = df["Category"].str.title()
step("Fix category spelling", n, df, f"{before_variants} spellings -> {df['Category'].nunique()} categories",
     "Transform > Format > Capitalize Each Word")

# 7. Map region variants; blanks -> Unknown
n = len(df)
before_variants = df["Region"].nunique()
blank_regions = int((df["Region"] == "").sum())
df["Region"] = df["Region"].map(lambda s: REGION_MAP.get(s.lower(), "Unknown") if s else "Unknown")
assert set(df["Region"]) - set(REGION_MAP.values()) <= {"Unknown"}
step("Fix region names", n, df,
     f"{before_variants} spellings (incl. city names) -> {df['Region'].nunique()} regions; {blank_regions} blanks set to 'Unknown'",
     "Merge Queries with a small Region Mapping table (variant -> clean name), then expand")

# 8. Blank payment method
n = len(df)
blank_pay = int((df["Payment Method"] == "").sum())
df.loc[df["Payment Method"] == "", "Payment Method"] = "Unknown"
step("Fill blank payment method", n, df, f"{blank_pay} blanks set to 'Unknown'", "Replace Values '' -> 'Unknown'")

# 9. Quantity to number; remove 0-quantity lines
n = len(df)
df["Quantity"] = df["Quantity"].astype(int)
zero = int((df["Quantity"] <= 0).sum())
df = df[df["Quantity"] > 0]
step("Remove zero-quantity lines", n, df, f"{zero} cancelled/test lines with quantity 0 removed",
     "Change Type > Whole Number, then Filter Quantity > 0")

df = df.sort_values(["Order Date", "Order ID"]).reset_index(drop=True)
# Flag first line of each order so 'Orders' can be counted with SUMIFS
df["Order Count"] = (~df["Order ID"].duplicated()).astype(int)

OUT.parent.mkdir(exist_ok=True)
df.to_csv(OUT, index=False, date_format="%Y-%m-%d")
LOG.write_text(json.dumps(log, indent=2), encoding="utf-8")

for e in log:
    print(f"{e['step']:<30} {e['rows_before']:>6} -> {e['rows_after']:>6}  {e['detail']}")
print(f"\nClean rows: {len(df):,} | orders: {df['Order Count'].sum():,}")
