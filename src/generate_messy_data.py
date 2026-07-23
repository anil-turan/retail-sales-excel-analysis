"""Generate a synthetic-but-realistic messy retail sales export.

Every messiness pattern injected here is deliberate and documented — this
mirrors a real multi-branch POS/ERP export where each branch's till system,
manual re-entries, and CSV round-trips have each introduced their own
flavour of inconsistency. Nothing here is random noise for its own sake;
each pattern is one a real data-cleaning exercise would need to handle.

Patterns injected into ``Raw_Data`` (rate given is the fraction of the
~3,000 order rows affected):

1. Inconsistent date formats mixed within the same column — some rows
   DD/MM/YYYY text, some MM-DD-YY text, some Excel serial numbers (stored
   as plain integers), some spelled-out ("3 Jan 2026").
2. Duplicate customers with realistic name variants — typos, trailing
   whitespace, inconsistent casing — so the same underlying person appears
   under 2-4 different spellings across orders.
3. Blank cells in quantity / unit_price_raw / branch_code (~4% each,
   independently).
4. Inconsistent category / branch-name casing and spacing.
5. Mixed currency/number formatting in the raw unit-price text column
   ("£12.50", "12.5", "12,50", "GBP 12.50").
6. A handful of exact duplicate order rows (double-entry error) and a
   handful of impossible values (negative quantity, zero unit price).

``products`` and ``branches`` are clean master/lookup tables — the point
of reference every dirty row in ``Raw_Data`` should resolve against.
"""

from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

RNG_SEED = 42
N_ORDERS = 3000
DATA_DIR = Path(__file__).resolve().parent.parent / "data"

# --- Clean master data -------------------------------------------------

PRODUCTS = [
    # product_id, product_name, category, list_price
    ("P001", "Wireless Mouse", "Electronics", 14.99),
    ("P002", "USB-C Charging Cable", "Electronics", 8.50),
    ("P003", "Bluetooth Speaker", "Electronics", 34.99),
    ("P004", "Desk Lamp", "Home & Garden", 22.00),
    ("P005", "Ceramic Mug Set", "Home & Garden", 15.50),
    ("P006", "Throw Blanket", "Home & Garden", 28.99),
    ("P007", "Running Shoes", "Sports & Outdoors", 64.99),
    ("P008", "Yoga Mat", "Sports & Outdoors", 19.99),
    ("P009", "Water Bottle 1L", "Sports & Outdoors", 11.00),
    ("P010", "Notebook A5", "Stationery", 3.50),
    ("P011", "Fountain Pen", "Stationery", 12.99),
    ("P012", "Desk Organiser", "Stationery", 9.99),
    ("P013", "Wool Jumper", "Clothing", 39.99),
    ("P014", "Cotton T-Shirt", "Clothing", 16.00),
    ("P015", "Rain Jacket", "Clothing", 54.99),
]

BRANCHES = [
    # branch_code, branch_name, region
    ("BR-LDN", "London Oxford Street", "London"),
    ("BR-MAN", "Manchester Arndale", "North West"),
    ("BR-BIR", "Birmingham Bullring", "West Midlands"),
    ("BR-LEE", "Leeds Trinity", "Yorkshire"),
    ("BR-GLA", "Glasgow Buchanan", "Scotland"),
    ("BR-BRI", "Bristol Cabot Circus", "South West"),
]

# Underlying (clean) customers — each will surface under 2-4 messy variants.
BASE_CUSTOMERS = [
    "John Smith", "Sarah Jones", "Mohammed Khan", "Emily Clarke",
    "David Wilson", "Olivia Taylor", "James Brown", "Sophie Evans",
    "Daniel Roberts", "Grace Walker", "Thomas Hughes", "Amelia Green",
    "Ryan Patel", "Chloe Baker", "Liam O'Connor", "Isla Murray",
    "Jack Thompson", "Freya Campbell", "Noah Edwards", "Ella Morgan",
]


def _name_variants(name: str) -> list[str]:
    """Produce 2-4 realistic messy variants of a clean customer name."""
    variants = {name}
    parts = name.split()
    if len(parts) == 2:
        first, last = parts
        # Common typo: drop a letter from the first name.
        if len(first) > 3:
            variants.add(first[:-2] + first[-1] + " " + last)
        variants.add(name.upper())
        variants.add(name.lower())
        variants.add("  " + name + "  ")  # stray whitespace from copy-paste
    return list(variants)[:4]


def _messy_date(order_date: date, rng: random.Random) -> str | int:
    """Render a date in one of four inconsistent formats."""
    fmt = rng.choice(["dmy_slash", "mdy_dash", "serial", "spelled"])
    if fmt == "dmy_slash":
        return order_date.strftime("%d/%m/%Y")
    if fmt == "mdy_dash":
        return order_date.strftime("%m-%d-%y")
    if fmt == "serial":
        # Excel's date epoch: serial 1 == 1900-01-01, with the well-known
        # (deliberately reproduced, not "fixed") 1900 leap-year bug meaning
        # day counts line up with Excel's own SERIALNUMBER() from 1900-03-01.
        epoch = date(1899, 12, 30)
        return (order_date - epoch).days
    return order_date.strftime("%-d %b %Y")  # "3 Jan 2026"


def _messy_price_text(price: float, rng: random.Random) -> str:
    fmt = rng.choice(["gbp_symbol", "plain", "comma_decimal", "gbp_code"])
    if fmt == "gbp_symbol":
        return f"£{price:.2f}"
    if fmt == "plain":
        return f"{price:.2f}"
    if fmt == "comma_decimal":
        return f"{price:.2f}".replace(".", ",")
    return f"GBP {price:.2f}"


def _messy_category(category: str, rng: random.Random) -> str:
    variant = rng.choice(["exact", "lower_space", "upper"])
    if variant == "exact":
        return category
    if variant == "lower_space":
        return category.lower() + " "
    return category.upper()


def _messy_branch_name(branch_name: str, rng: random.Random) -> str:
    variant = rng.choice(["exact", "lower_space", "upper"])
    if variant == "exact":
        return branch_name
    if variant == "lower_space":
        return " " + branch_name.lower()
    return branch_name.upper()


def generate(seed: int = RNG_SEED, n_orders: int = N_ORDERS) -> None:
    rng = random.Random(seed)
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    # Write clean master tables first.
    with open(DATA_DIR / "products.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["product_id", "product_name", "category", "list_price"])
        w.writerows(PRODUCTS)

    with open(DATA_DIR / "branches.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["branch_code", "branch_name", "region"])
        w.writerows(BRANCHES)

    # Pre-compute each customer's messy-name pool.
    customer_variants = {name: _name_variants(name) for name in BASE_CUSTOMERS}

    start = date(2025, 9, 1)
    rows: list[dict] = []
    order_id_counter = 1

    for _ in range(n_orders):
        order_id = f"ORD{order_id_counter:05d}"
        order_id_counter += 1

        product = rng.choice(PRODUCTS)
        branch = rng.choice(BRANCHES)
        customer = rng.choice(BASE_CUSTOMERS)
        customer_display = rng.choice(customer_variants[customer])

        order_date = start + timedelta(days=rng.randint(0, 240))
        quantity = rng.randint(1, 5)
        unit_price = product[3] * rng.uniform(0.9, 1.1)  # small real price drift

        # ~4% blank quantity
        quantity_cell = "" if rng.random() < 0.04 else quantity
        # ~4% blank price
        price_cell = "" if rng.random() < 0.04 else _messy_price_text(unit_price, rng)
        # ~4% blank branch code
        branch_code_cell = "" if rng.random() < 0.04 else branch[0]

        rows.append({
            "order_id": order_id,
            "order_date_raw": _messy_date(order_date, rng),
            "customer_name_raw": customer_display,
            "product_id": product[0],
            "category_raw": _messy_category(product[2], rng),
            "branch_code_raw": branch_code_cell,
            "branch_name_raw": _messy_branch_name(branch[1], rng),
            "quantity_raw": quantity_cell,
            "unit_price_raw": price_cell,
        })

    # A handful of exact duplicate rows — real double-entry error, not
    # random noise: pick 25 existing rows and re-append them verbatim with
    # a fresh order_id (a re-scan of the same paper receipt, say) EXCEPT
    # 10 of them keep the same order_id too — a genuine duplicate submission.
    dup_sample = rng.sample(rows, 25)
    for i, row in enumerate(dup_sample):
        dup = dict(row)
        if i >= 15:
            # true duplicate: same order_id and everything else
            pass
        else:
            dup["order_id"] = f"ORD{order_id_counter:05d}"
            order_id_counter += 1
        rows.append(dup)

    # A handful of impossible values — real data-entry errors.
    error_rows = rng.sample(rows, 12)
    for row in error_rows:
        if rng.random() < 0.5 and row["quantity_raw"] != "":
            qty_str = str(row["quantity_raw"])
            qty = int(qty_str) if qty_str.lstrip("-").isdigit() else 1
            row["quantity_raw"] = -abs(qty)
        elif row["unit_price_raw"] != "":
            row["unit_price_raw"] = "0.00"

    rng.shuffle(rows)

    fieldnames = list(rows[0].keys())
    with open(DATA_DIR / "raw_orders.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)

    print(f"Generated {len(rows)} order rows -> {DATA_DIR / 'raw_orders.csv'}")
    print(f"Products master -> {DATA_DIR / 'products.csv'} ({len(PRODUCTS)} rows)")
    print(f"Branches master -> {DATA_DIR / 'branches.csv'} ({len(BRANCHES)} rows)")


if __name__ == "__main__":
    generate()
