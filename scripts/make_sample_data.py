"""Create the invented sales files in sample_data/. The shop does not exist."""

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

CATALOGUE = [
    ("Stoneware Vase", "Vases", 34.50),
    ("Bud Vase Set", "Vases", 22.00),
    ("Terracotta Pot 12 cm", "Planters", 9.90),
    ("Hanging Planter", "Planters", 27.40),
    ("Linen Cushion", "Textiles", 31.00),
    ("Cotton Throw", "Textiles", 58.00),
    ("Soy Candle", "Candles", 14.50),
    ("Beeswax Pillar", "Candles", 11.20),
    ("Oak Serving Board", "Kitchen", 42.00),
    ("Ceramic Mug", "Kitchen", 13.80),
]
HEADERS = ["Order ID", "Date", "Product", "Category", "Quantity", "Unit Price"]
Line = tuple[int, date, str, str, int, float]


def make_lines(rng: random.Random, start: date, days: int, orders: int, first: int) -> list[Line]:
    lines: list[Line] = []
    dates = sorted(start + timedelta(days=rng.randrange(days)) for _ in range(orders))
    for number, day in enumerate(dates, start=first):
        for product, category, price in rng.sample(CATALOGUE, rng.choice([1, 1, 2, 3])):
            lines.append((number, day, product, category, rng.choice([1, 1, 2, 3, 4]), price))
    return lines


def main() -> None:
    folder = Path(__file__).resolve().parent.parent / "sample_data"
    folder.mkdir(exist_ok=True)
    rng = random.Random(7)

    # File 1: commas, ISO dates, a "$" in prices, uneven spacing and letter case
    rows: list[list[object]] = [
        [n, d.isoformat(), p, c, q, f"${u:.2f}"]
        for n, d, p, c, q, u in make_lines(rng, date(2026, 1, 3), 56, 45, 1001)
    ]
    rows[2][2] = f"  {str(rows[2][2]).upper()} "
    rows[5][3] = str(rows[5][3]).lower()
    rows.insert(9, list(rows[4]))
    rows.insert(14, [""] * 6)
    rows[20][4] = ""
    rows.append(["", "", "TOTAL", "", "", "$3,900.00"])
    with (folder / "shop_jan-feb.csv").open("w", newline="", encoding="utf-8") as file:
        csv.writer(file).writerows([HEADERS, *rows])

    # File 2: semicolons, European dates and decimal commas, other header names
    rows = [
        [n, f"{d:%d.%m.%Y}", p, c, q, f"{u:.2f}".replace(".", ",")]
        for n, d, p, c, q, u in make_lines(rng, date(2026, 3, 1), 61, 55, 1046)
    ]
    rows[7][1] = "31.02.2026"
    rows[12][5] = "ask Anna"
    rows.insert(30, list(rows[22]))
    with (folder / "market_mar-apr.csv").open("w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file, delimiter=";")
        writer.writerows([["Order_No", "Sold on", "Item", "Group", "Qty", "Price"], *rows])

    # File 3: an Excel export with real dates and text dates side by side
    rows = [
        [n, d, p, c, q, u] for n, d, p, c, q, u in make_lines(rng, date(2026, 5, 1), 61, 62, 1101)
    ]
    for index in (3, 11, 19):
        rows[index][1] = f"{rows[index][1]:%d/%m/%Y}"
    rows[16][4] = -1
    rows.insert(26, list(rows[25]))
    workbook = Workbook()
    sheet = workbook.worksheets[0]
    sheet.title = "Export"
    for row in [HEADERS, *rows]:
        sheet.append(row)
    workbook.save(folder / "online_may-jun.xlsx")


if __name__ == "__main__":
    main()
