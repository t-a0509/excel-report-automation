"""Generate a realistic, deliberately messy sales CSV for demo purposes.

All data is synthetic. A fixed seed makes the output reproducible.

Example:
    python generate_sample_data.py --rows 500 --seed 42
"""

from __future__ import annotations

import argparse
import csv
import random
from datetime import date, timedelta
from pathlib import Path

PRODUCTS = {
    # product: (category, base unit price in USD)
    "Wireless Mouse": ("Accessories", 24.99),
    "Mechanical Keyboard": ("Accessories", 89.00),
    "USB-C Hub": ("Accessories", 39.50),
    "27in Monitor": ("Displays", 279.00),
    "34in Ultrawide Monitor": ("Displays", 549.00),
    "Laptop Stand": ("Office", 45.00),
    "Ergonomic Chair": ("Office", 329.00),
    "Standing Desk": ("Office", 499.00),
}

REPS = {
    "North": ["Alex Morgan", "Jamie Lee"],
    "South": ["Chris Diaz", "Taylor Brooks"],
    "East": ["Jordan Kim", "Casey Patel"],
    "West": ["Riley Chen", "Morgan Shaw"],
}

# Messy spellings that real exports often contain.
REGION_VARIANTS = {
    "North": ["North", "north", "NORTH", " North ", "N."],
    "South": ["South", "south", "SOUTH", "South ", "S."],
    "East": ["East", "east", "EAST", " East", "E."],
    "West": ["West", "west", "WEST", "West  ", "W."],
}

YEAR = 2025
MONTH_WEIGHTS = [8, 7, 8, 8, 8, 7, 6, 7, 8, 9, 11, 13]

DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%b %d, %Y", "%Y/%m/%d"]

FIRST = ["Acme", "Blue Harbor", "Northwind", "Brightline", "Summit", "Cedar", "Orbit",
         "Pinecrest", "Redwood", "Silverline", "Lakeside", "Ironbridge"]
SECOND = ["Studio", "Labs", "Logistics", "Consulting", "Design", "Supplies", "Media", "Group"]


def messy_product(name: str, rng: random.Random) -> str:
    roll = rng.random()
    if roll < 0.10:
        return name.lower()
    if roll < 0.16:
        return name.upper()
    if roll < 0.24:
        return f"  {name} "
    return name


def messy_price(price: float, rng: random.Random) -> str:
    roll = rng.random()
    if roll < 0.25:
        return f"${price:,.2f}"
    if roll < 0.35:
        return f"USD {price:.2f}"
    if roll < 0.40:
        return f"{price:.0f}" if price.is_integer() else f"{price:.2f}"
    return f"{price:.2f}"


def messy_discount(discount: float, rng: random.Random) -> str:
    if discount == 0:
        return rng.choice(["", "0", "0%", "0"])
    return rng.choice([f"{discount:.0%}", f"{discount:.2f}", f"{discount * 100:.0f}%"])


def generate(rows: int, seed: int) -> list[dict[str, str]]:
    rng = random.Random(seed)
    customers = [f"{a} {b}" for a in FIRST for b in SECOND]
    records: list[dict[str, str]] = []

    for i in range(rows):
        order_id = f"SO-{10001 + i}"
        # Mild seasonality: a summer dip and a Q4 holiday bump.
        month = rng.choices(range(1, 13), weights=MONTH_WEIGHTS)[0]
        order_date = date(YEAR, month, 1) + timedelta(days=rng.randrange(28))
        region = rng.choices(list(REPS), weights=[30, 20, 28, 22])[0]
        product = rng.choice(list(PRODUCTS))
        _category, base_price = PRODUCTS[product]
        qty = rng.choices([1, 2, 3, 4, 5, 10, 20], weights=[35, 25, 15, 8, 8, 6, 3])[0]
        price = round(base_price * rng.uniform(0.95, 1.05), 2)
        discount = rng.choices([0, 0.05, 0.10, 0.15, 0.20, 0.25], weights=[50, 15, 15, 8, 8, 4])[0]

        record = {
            "Order ID": order_id,
            "Order Date": order_date.strftime(rng.choice(DATE_FORMATS)),
            "Region": rng.choice(REGION_VARIANTS[region]),
            "Sales Rep": rng.choice(REPS[region]),
            "Product": messy_product(product, rng),
            "Qty": str(qty) if rng.random() > 0.05 else f" {qty}.0 ",
            "Unit Price": messy_price(price, rng),
            "Discount": messy_discount(discount, rng),
            "Customer": rng.choice(customers),
        }

        # Inject the kinds of problems a real export has.
        roll = rng.random()
        if roll < 0.02:
            record["Qty"] = ""  # missing quantity
        elif roll < 0.035:
            record["Unit Price"] = "N/A"  # unparseable price
        elif roll < 0.045:
            record["Order Date"] = ""  # missing date
        elif roll < 0.06:
            record["Customer"] = ""  # missing customer (kept, filled as Unknown)
        elif roll < 0.07:
            record["Qty"] = str(-qty)  # negative quantity (invalid)

        records.append(record)

    # Duplicate a few rows, as happens when exports are appended twice.
    for _ in range(max(1, rows // 40)):
        records.insert(rng.randrange(len(records)), dict(rng.choice(records)))

    return records


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate a messy synthetic sales CSV.")
    parser.add_argument("--rows", type=int, default=488, help="unique orders (default: 488)")
    parser.add_argument("--seed", type=int, default=42, help="random seed (default: 42)")
    parser.add_argument("--output", type=Path, default=Path("sample_data/sales_raw.csv"))
    args = parser.parse_args()

    records = generate(args.rows, args.seed)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(records[0]))
        writer.writeheader()
        writer.writerows(records)
    print(f"Wrote {len(records)} rows to {args.output}")


if __name__ == "__main__":
    main()
