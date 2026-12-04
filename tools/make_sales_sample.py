"""Generate a deliberately messy, fully synthetic sales CSV for the demo.

Every customer, product and number here is invented. The mess mirrors what
real client exports tend to contain: duplicate rows, three date formats,
amounts stored as text, inconsistent country names and stray whitespace.
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(42)

OUT = Path(__file__).resolve().parents[1] / "01-sales-csv-cleanup" / "data" / "raw_sales.csv"

CUSTOMERS = {
    "Northwind Traders": ["Northwind Traders", "NORTHWIND TRADERS", " northwind traders", "Northwind Traders."],
    "Blue Harbor Cafe": ["Blue Harbor Cafe", "Blue Harbor Café", "blue harbor cafe ", "BLUE HARBOR CAFE"],
    "Kestrel Outdoor": ["Kestrel Outdoor", "Kestrel  Outdoor", "kestrel outdoor"],
    "Maple & Pine Studio": ["Maple & Pine Studio", "Maple and Pine Studio", "MAPLE & PINE STUDIO"],
    "Orbit Labs": ["Orbit Labs", "Orbit Labs ", "orbit labs"],
    "Riverside Books": ["Riverside Books", "Riverside books", " Riverside Books"],
}
COUNTRY = {
    "Northwind Traders": ["USA", "U.S.", "United States", "us"],
    "Blue Harbor Cafe": ["UK", "United Kingdom", "U.K."],
    "Kestrel Outdoor": ["Germany", "DE", "germany"],
    "Maple & Pine Studio": ["Canada", "CA", "canada"],
    "Orbit Labs": ["USA", "United States"],
    "Riverside Books": ["UK", "united kingdom"],
}
PRODUCTS = {
    "Wireless Mouse": 24.90,
    "USB-C Hub": 39.50,
    "Laptop Stand": 54.00,
    "Mechanical Keyboard": 89.99,
    "Webcam HD": 64.75,
}


def messy_date(d: date) -> str:
    style = random.choice(["iso", "dmy", "mon"])
    if style == "iso":
        return d.strftime("%Y-%m-%d")
    if style == "dmy":
        return d.strftime("%d/%m/%Y")
    return d.strftime("%b %d, %Y")


def messy_amount(x: float) -> str:
    style = random.choice(["plain", "dollar", "usd", "comma"])
    if style == "plain":
        return f"{x:.2f}"
    if style == "dollar":
        return f"${x:,.2f}"
    if style == "usd":
        return f"USD {x:.2f}"
    return f"{x:,.2f}"


def main() -> None:
    rows = []
    start = date(2026, 7, 1)
    for i in range(1, 241):
        canon = random.choice(list(CUSTOMERS))
        product = random.choice(list(PRODUCTS))
        qty = random.randint(1, 12)
        price = PRODUCTS[product]
        d = start + timedelta(days=random.randint(0, 152))
        row = {
            "Order ID": f"SO-{10000 + i}",
            "Order Date": messy_date(d),
            "Customer": random.choice(CUSTOMERS[canon]),
            "Country": random.choice(COUNTRY[canon]),
            "Product": random.choice([product, product.upper(), f" {product.lower()} "]),
            "Qty": str(qty),
            "Unit Price": messy_amount(price),
            "Total": messy_amount(round(qty * price, 2)),
        }
        rows.append(row)

    # Missing quantities: the cleaner must flag these, never invent a value.
    for r in random.sample(rows, 4):
        r["Qty"] = ""
    # Exact duplicate rows, as produced by a double export.
    rows += [dict(r) for r in random.sample(rows, 14)]
    random.shuffle(rows)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    with OUT.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)
    print(f"wrote {len(rows)} rows to {OUT}")


if __name__ == "__main__":
    main()
