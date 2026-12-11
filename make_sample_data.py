"""Create the fictional sample data used in the demo.

Every name, price and order here is made up. Run it again to get the
same files (the random seed is fixed).
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(42)
HERE = Path(__file__).parent / "sample"
HERE.mkdir(exist_ok=True)

PRICES = [
    ("TEA", "Doodh Patti Tea", 60),
    ("GRN", "Green Tea", 50),
    ("COF", "Coffee", 120),
    ("SAM", "Samosa", 40),
    ("SND", "Club Sandwich", 220),
    ("BIS", "Biscuits (pack)", 30),
    ("WTR", "Water (small)", 50),
    ("LCH", "Lunch Box", 350),
]
CUSTOMERS = [
    ("C001", "Northgate Traders", "Accounts Office", 0),
    ("C002", "Bluebell Textiles", "Admin Block", 5),
    ("C003", "Sunrise Logistics", "Dispatch", 0),
    ("C004", "Crescent Pharma", "Sales Floor", 10),
    ("C005", "Al-Noor Printers", "Front Desk", 0),
    ("C006", "Kite & Co. Studio", "Design Room", 5),
]

with open(HERE / "price_list.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["item_code", "item_name", "rate"])
    w.writerows(PRICES)

with open(HERE / "customers.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["customer_id", "customer_name", "location", "discount_pct"])
    w.writerows(CUSTOMERS)

rows = []
start = date(2026, 11, 1)
for day in range(30):
    d = start + timedelta(days=day)
    if d.weekday() == 6:  # closed on Sundays
        continue
    for cid, *_ in CUSTOMERS:
        for code in random.sample([p[0] for p in PRICES], random.randint(0, 3)):
            rows.append([d.isoformat(), cid, code, random.randint(1, 6)])

# A few realistic mistakes, so the checker has something to catch.
rows.append(["2026-11-14", "C002", "TEA", 2])          # exact duplicate below
rows.append(["2026-11-14", "C002", "TEA", 2])
rows.append(["2026-11-18", "C003", "PIZ", 3])          # item not on the price list
rows.append(["2026-11-20", "C009", "COF", 1])          # unknown customer
rows.append(["2026-11-22", "C004", "SAM", -4])         # negative quantity
rows.append(["2026-12-01", "C001", "TEA", 5])          # outside the billing month

with open(HERE / "orders_2026-11.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["date", "customer_id", "item_code", "qty"])
    w.writerows(rows)

print(f"Wrote {len(rows)} order lines to {HERE}")
