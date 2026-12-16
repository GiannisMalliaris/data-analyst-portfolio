"""Build shop.db (SQLite) from project 04's star schema + a customer table.

Tables: sales (order lines), products, regions, channels, customers, calendar
"""
import random
import sqlite3
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT.parent / "04-powerbi-sales-report" / "data"
DB = ROOT / "shop.db"
if DB.exists():
    DB.unlink()  # rebuilt from source every time (it's a generated file)

fact = pd.read_csv(SRC / "FactSales.csv")
products = pd.read_csv(SRC / "DimProduct.csv")
regions = pd.read_csv(SRC / "DimRegion.csv")
channels = pd.read_csv(SRC / "DimChannel.csv")
cal = pd.read_csv(SRC / "DimDate.csv")

# customers: synthetic attributes for every customer id seen in sales
random.seed(3)
first_order = fact.groupby("Customer ID")["Date"].min()
cust = pd.DataFrame({"customer_id": first_order.index})
cust["signup_date"] = [
    (pd.Timestamp(d) - pd.Timedelta(days=random.choice([0, 0, 0, 3, 14, 60, 200, 400]))).strftime("%Y-%m-%d")
    for d in first_order.values]
cust["age_group"] = random.choices(["18-24", "25-34", "35-44", "45-54", "55+"], weights=[8, 30, 28, 20, 14], k=len(cust))
cust["marketing_opt_in"] = random.choices([1, 0], weights=[55, 45], k=len(cust))

sales = fact.rename(columns={"Order ID": "order_id", "Date": "order_date", "Customer ID": "customer_id",
                             "ProductKey": "product_id", "RegionKey": "region_id", "ChannelKey": "channel_id",
                             "Unit Price": "unit_price", "Quantity": "quantity", "Discount %": "discount",
                             "Payment Method": "payment_method"})
sales.insert(0, "line_id", range(1, len(sales) + 1))
products = products.rename(columns={"ProductKey": "product_id", "Product": "product_name", "Category": "category",
                                    "List Price": "list_price"})
regions = regions.rename(columns={"RegionKey": "region_id", "Region": "region_name", "Area": "area"})
channels = channels.rename(columns={"ChannelKey": "channel_id", "Channel": "channel_name", "Channel Type": "channel_type"})
cal.columns = ["date", "year", "quarter", "month_number", "month_name", "weekday_name", "weekday_number", "is_weekend"]
cal["is_weekend"] = cal["is_weekend"].astype(int)

con = sqlite3.connect(DB)
con.executescript("""
CREATE TABLE products  (product_id INTEGER PRIMARY KEY, product_name TEXT NOT NULL, category TEXT NOT NULL, list_price REAL);
CREATE TABLE regions   (region_id INTEGER PRIMARY KEY, region_name TEXT NOT NULL, area TEXT);
CREATE TABLE channels  (channel_id INTEGER PRIMARY KEY, channel_name TEXT NOT NULL, channel_type TEXT);
CREATE TABLE customers (customer_id TEXT PRIMARY KEY, signup_date TEXT, age_group TEXT, marketing_opt_in INTEGER);
CREATE TABLE calendar  (date TEXT PRIMARY KEY, year INTEGER, quarter TEXT, month_number INTEGER, month_name TEXT,
                        weekday_name TEXT, weekday_number INTEGER, is_weekend INTEGER);
CREATE TABLE sales (
  line_id INTEGER PRIMARY KEY, order_id TEXT NOT NULL, order_date TEXT NOT NULL,
  customer_id TEXT REFERENCES customers(customer_id), product_id INTEGER REFERENCES products(product_id),
  region_id INTEGER REFERENCES regions(region_id), channel_id INTEGER REFERENCES channels(channel_id),
  unit_price REAL, quantity INTEGER, discount REAL, payment_method TEXT);
CREATE INDEX ix_sales_date ON sales(order_date);
CREATE INDEX ix_sales_customer ON sales(customer_id);
""")
for name, df in [("products", products), ("regions", regions), ("channels", channels), ("customers", cust),
                 ("calendar", cal), ("sales", sales)]:
    df.to_sql(name, con, if_exists="append", index=False)
con.commit()
for t in ["sales", "products", "regions", "channels", "customers", "calendar"]:
    print(t, con.execute(f"select count(*) from {t}").fetchone()[0])
con.close()
