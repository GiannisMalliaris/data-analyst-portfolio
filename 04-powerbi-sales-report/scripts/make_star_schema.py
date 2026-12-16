"""Turn project 1's clean sales table into a star schema for Power BI.

FactSales (one row per order line) + DimDate, DimProduct, DimRegion, DimChannel.
A star schema is what interviewers mean by "data modelling" in Power BI.
"""
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT.parent / "01-sales-dashboard" / "data" / "clean_sales.csv"
OUT = ROOT / "data"
OUT.mkdir(exist_ok=True)

s = pd.read_csv(SRC, parse_dates=["Order Date"])

dim_product = (s[["Product", "Category", "Unit Price"]].drop_duplicates("Product").sort_values(["Category", "Product"])
               .reset_index(drop=True))
dim_product.insert(0, "ProductKey", range(1, len(dim_product) + 1))
dim_product = dim_product.rename(columns={"Unit Price": "List Price"})

dim_region = pd.DataFrame({"Region": sorted(s["Region"].unique())})
dim_region.insert(0, "RegionKey", range(1, len(dim_region) + 1))
dim_region["Area"] = dim_region["Region"].map({
    "Attica": "Attica", "Central Macedonia": "Northern Greece", "Thessaly": "Central Greece & Thessaly",
    "Central Greece": "Central Greece & Thessaly", "Western Greece": "Western Greece & Peloponnese",
    "Peloponnese": "Western Greece & Peloponnese", "Crete": "Islands", "Unknown": "Unknown"})

dim_channel = pd.DataFrame({"Channel": ["Website", "Mobile App", "Marketplace"], "Channel Type": ["Own", "Own", "Third-party"]})
dim_channel.insert(0, "ChannelKey", [1, 2, 3])

dates = pd.date_range("2025-01-01", "2025-12-31", freq="D")
dim_date = pd.DataFrame({"Date": dates})
dim_date["Year"] = dim_date.Date.dt.year
dim_date["Quarter"] = "Q" + dim_date.Date.dt.quarter.astype(str)
dim_date["Month Number"] = dim_date.Date.dt.month
dim_date["Month"] = dim_date.Date.dt.strftime("%b")
dim_date["Week Day"] = dim_date.Date.dt.strftime("%a")
dim_date["Week Day Number"] = dim_date.Date.dt.day_of_week + 1
dim_date["Is Weekend"] = dim_date["Week Day Number"] >= 6

fact = s.merge(dim_product[["ProductKey", "Product"]], on="Product") \
        .merge(dim_region[["RegionKey", "Region"]], on="Region") \
        .merge(dim_channel[["ChannelKey", "Channel"]], on="Channel")
fact = fact.rename(columns={"Order Date": "Date"})[
    ["Order ID", "Date", "Customer ID", "ProductKey", "RegionKey", "ChannelKey", "Unit Price", "Quantity", "Discount %",
     "Payment Method"]]
assert len(fact) == len(s)

fact.to_csv(OUT / "FactSales.csv", index=False, date_format="%Y-%m-%d")
dim_date.to_csv(OUT / "DimDate.csv", index=False, date_format="%Y-%m-%d")
dim_product.to_csv(OUT / "DimProduct.csv", index=False)
dim_region.to_csv(OUT / "DimRegion.csv", index=False)
dim_channel.to_csv(OUT / "DimChannel.csv", index=False)
print({n: len(d) for n, d in [("FactSales", fact), ("DimDate", dim_date), ("DimProduct", dim_product),
                               ("DimRegion", dim_region), ("DimChannel", dim_channel)]})
