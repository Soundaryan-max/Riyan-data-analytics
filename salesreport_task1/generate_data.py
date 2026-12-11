"""Create a sample raw sales export (data/sales_raw.csv)."""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(42)
PRODUCTS = {"Laptop": 55000, "Monitor": 12000, "Keyboard": 1500, "Mouse": 700, "Headset": 2500,
            "Webcam": 3000, "Printer": 14000, "Router": 2800, "SSD": 5500, "Pen Drive": 600,
            "Speaker": 3500, "Tablet": 22000, "UPS": 4500}
REGIONS = ["North", "South", "East", "West"]
REPS = ["Arun", "Priya", "Karthik", "Divya", "Vijay", "Meena", "Suresh", "Anitha"]

start = date(2026, 1, 1)
out = Path(__file__).parent / "data" / "sales_raw.csv"
out.parent.mkdir(exist_ok=True)
with out.open("w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["order_id", "order_date", "region", "salesperson", "product", "quantity", "unit_price"])
    for i in range(1, 3001):
        product = random.choice(list(PRODUCTS))
        day = start + timedelta(days=random.randrange(334))  # Jan to Nov 2026
        w.writerow([f"ORD{i:05d}", day, random.choice(REGIONS), random.choice(REPS),
                    product, random.randint(1, 5), PRODUCTS[product]])
print("Created", out)
