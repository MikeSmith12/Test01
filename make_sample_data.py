"""Create messy, made-up sample files in data/input:  python make_sample_data.py"""
import csv
import datetime as dt
import random
from pathlib import Path

from openpyxl import Workbook

FOLDER = Path(__file__).resolve().parent / "data" / "input"
PRODUCTS = {"Desk Lamp": 34.5, "Office Chair": 149.0, "Notebook": 4.25, "Monitor": 219.99}


def orders(prefix, count, rng):
    for n in range(1, count + 1):
        product = rng.choice(list(PRODUCTS))
        qty = rng.randint(1, 9)
        yield [f"{prefix}-{n:03d}", dt.date(2026, 8, 1) + dt.timedelta(days=rng.randint(0, 91)),
               rng.choice(["East", "West", "North", "South"]), product, qty,
               round(qty * PRODUCTS[product], 2)]


def main():
    rng = random.Random(7)  # fixed seed: the same files every time
    FOLDER.mkdir(parents=True, exist_ok=True)

    # 1. Comma CSV with mixed date styles, money signs, duplicates and gaps.
    rows = list(orders("N", 40, rng))
    styles = ["%Y-%m-%d", "%m/%d/%Y", "%d %b %Y", "%B %d, %Y"]
    out = []
    for i, r in enumerate(rows):
        region = [r[2], r[2].upper(), f" {r[2]} ", r[2]][i % 4]
        out.append([r[0], r[1].strftime(styles[i % 4]), region, r[3], r[4], f"${r[5]:,.2f}"])
    out[5][2], out[9][1], out[14][5], out[20][1] = "", "", "pending", "31/08/2026"
    out += [out[2], out[7]]
    with open(FOLDER / "north_office.csv", "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows([["Order ID", "Order Date", "Region", "Product", "Quantity",
                                  "Amount"], *out])

    # 2. Semicolon CSV, older Windows encoding, different headings, a broken row.
    out = [[r[0], r[1].isoformat(), r[2], r[3], r[4], f"{r[5]:.2f}"]
           for r in orders("W", 30, rng)]
    out[3][3], out[8][5], out[11][2] = "Café Table", "(45.00)", "n/a"
    with open(FOLDER / "web_orders.csv", "w", newline="", encoding="cp1252") as f:
        w = csv.writer(f, delimiter=";")
        w.writerows([["Order No", "Date", "Area", "Item", "Qty", "Total"], *out])
        w.writerow(["W-031", "2026-10-02", "East"])

    # 3. Excel with two sheets, real dates, an extra column and a repeated order.
    book = Workbook()
    for i, title in enumerate(["Store 1", "Store 2"]):
        sheet = book.active if i == 0 else book.create_sheet()
        sheet.title = title
        sheet.append(["Order Number", "Sold On", "Territory", "Product Name", "Units", "Sales",
                      "Salesperson"])
        for r in orders(f"S{i + 1}", 25, rng):
            sheet.append([*r, "Sample Person"])
    changed = [c.value for c in sheet[2]]
    changed[5] += 10  # same order number, different amount
    sheet.append(changed)
    book.save(FOLDER / "south_office.xlsx")
    print("Sample files saved in", FOLDER)


if __name__ == "__main__":
    main()
