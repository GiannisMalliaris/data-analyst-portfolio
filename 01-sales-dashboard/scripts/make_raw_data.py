"""Generate a realistic, deliberately MESSY sales export (synthetic data).

The data is fictional: a Greek online shop selling home & kitchen goods, 2025.
Problems are injected on purpose so the cleaning step has real work to do:
mixed date formats, duplicate rows, inconsistent region/category spelling,
prices stored as text with currency symbols, blanks and stray spaces.
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(42)
OUT = Path(__file__).resolve().parent.parent / "data" / "raw_sales_export.csv"
OUT.parent.mkdir(parents=True, exist_ok=True)

PRODUCTS = {
    "Kitchen": [("Chef Knife 20cm", 34.90), ("Non-stick Pan 28cm", 42.50), ("Cutting Board Oak", 24.00),
                ("Espresso Cups Set", 18.90), ("Olive Oil Dispenser", 12.50), ("Cast Iron Pot", 79.00)],
    "Bedroom": [("Cotton Sheets Double", 49.90), ("Memory Foam Pillow", 29.90), ("Linen Duvet Cover", 64.00),
                ("Wool Throw Blanket", 55.00)],
    "Bathroom": [("Towel Set 4pc", 32.00), ("Bamboo Bath Mat", 19.90), ("Soap Dispenser Ceramic", 14.50)],
    "Living Room": [("Floor Lamp Brass", 119.00), ("Cushion Cover Set", 22.90), ("Scented Candle Fig", 16.00),
                    ("Ceramic Vase", 38.00), ("Wall Mirror Round", 89.00)],
    "Outdoor": [("Balcony Planter", 27.50), ("Folding Chair Teak", 69.00), ("Solar String Lights", 21.90)],
}
# (clean name, weight, messy variants)
REGIONS = [
    ("Attica", 0.42, ["Attica", "attica", "ATTICA", " Attica", "Athens", "Attiki"]),
    ("Central Macedonia", 0.20, ["Central Macedonia", "C. Macedonia", "Thessaloniki", "central macedonia"]),
    ("Crete", 0.10, ["Crete", "crete", "Kriti", "CRETE "]),
    ("Thessaly", 0.08, ["Thessaly", "thessaly", "Thesaly"]),
    ("Western Greece", 0.08, ["Western Greece", "W. Greece", "western greece"]),
    ("Central Greece", 0.07, ["Central Greece", "Sterea Ellada", "central greece"]),
    ("Peloponnese", 0.05, ["Peloponnese", "Peloponnisos", "peloponnese"]),
]
CHANNELS = ["Website", "Website", "Website", "Mobile App", "Mobile App", "Marketplace"]
PAYMENTS = ["Card", "Card", "Card", "PayPal", "Cash on Delivery", "Bank Transfer"]
SEASON = {1: 0.8, 2: 0.7, 3: 0.85, 4: 0.95, 5: 1.0, 6: 1.05, 7: 1.0, 8: 0.85, 9: 0.95, 10: 1.05, 11: 1.45, 12: 1.7}


def messy_date(d: date) -> str:
    r = random.random()
    if r < 0.55:
        return d.strftime("%Y-%m-%d")
    if r < 0.85:
        return d.strftime("%d/%m/%Y")
    if r < 0.97:
        return d.strftime("%d.%m.%Y")
    return d.strftime("%d %b %Y")


def messy_price(p: float) -> str:
    r = random.random()
    if r < 0.6:
        return f"{p:.2f}"
    if r < 0.8:
        return f"€{p:.2f}"
    if r < 0.95:
        return f"{p:.2f}".replace(".", ",") + " €"  # Greek decimal comma
    return f" {p:.2f} "


def messy_category(c: str) -> str:
    r = random.random()
    if r < 0.8:
        return c
    if r < 0.9:
        return c.lower()
    return c.upper() + " "


rows = []
order_id = 100000
day = date(2025, 1, 1)
while day <= date(2025, 12, 31):
    n_orders = int(random.gauss(9, 2.5) * SEASON[day.month] * (1.2 if day.weekday() >= 5 else 1.0))
    for _ in range(max(n_orders, 1)):
        order_id += 1
        region = random.choices(REGIONS, weights=[r[1] for r in REGIONS])[0]
        channel = random.choice(CHANNELS)
        payment = random.choice(PAYMENTS)
        customer = f"C{random.randint(1, 2600):05d}"
        for _line in range(random.choices([1, 2, 3], weights=[0.65, 0.25, 0.10])[0]):
            cat = random.choices(list(PRODUCTS), weights=[0.32, 0.2, 0.14, 0.24, 0.10])[0]
            prod, price = random.choice(PRODUCTS[cat])
            qty = random.choices([1, 2, 3, 4], weights=[0.7, 0.2, 0.07, 0.03])[0]
            discount = random.choices([0, 0.1, 0.2], weights=[0.75, 0.18, 0.07])[0]
            if day.month == 11 and day.day >= 24:  # Black Friday week
                discount = max(discount, 0.25)
            rows.append({
                "Order ID": f"ORD-{order_id}",
                "Order Date": messy_date(day),
                "Customer ID": customer,
                "Region": random.choice(region[2]),
                "Channel": channel,
                "Category": messy_category(cat),
                "Product": prod if random.random() > 0.03 else "  " + prod,
                "Unit Price": messy_price(price),
                "Quantity": str(qty),
                "Discount %": f"{int(discount * 100)}%" if random.random() < 0.7 else str(discount),
                "Payment Method": payment,
            })
    day += timedelta(days=1)

# Inject problems: blanks, exact duplicates, bad quantity values
for r in random.sample(rows, 40):
    r["Region"] = ""
for r in random.sample(rows, 25):
    r["Payment Method"] = ""
for r in random.sample(rows, 6):
    r["Quantity"] = "0"  # test/cancelled lines
dupes = [dict(r) for r in random.sample(rows, 120)]
rows.extend(dupes)
random.shuffle(rows)

with OUT.open("w", newline="", encoding="utf-8-sig") as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0]))
    w.writeheader()
    w.writerows(rows)
print(f"Wrote {len(rows):,} rows -> {OUT}")
