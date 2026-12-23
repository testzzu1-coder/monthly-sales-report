"""Makes the sample exports of an invented coffee equipment shop.

The correct sales are made first, in whole cents. Only then are they written to files in
different styles and mixed with bad rows. The correct totals go to tests/sample_totals.json,
so they never pass through the code that they are used to check.

    python tools/make_sample_data.py
"""

import csv
import json
import random
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

ROOT = Path(__file__).resolve().parent.parent
FOLDER = ROOT / "sample_data"

# Price in cents and how often the product sells
PRODUCTS = {
    "Burr Grinder": (12900, 7),
    "Pour-over Kettle": (6400, 10),
    "French Press": (3600, 12),
    "Espresso Cups, set of 4": (2850, 11),
    "Milk Frother": (4200, 8),
    "Digital Scale": (2490, 9),
    "House Blend 1 kg": (2200, 22),
    "Filter Papers, 100 pack": (850, 18),
}
# Share of the dollar price, and the value of 100 units in dollars as in settings.toml
CURRENCIES = {"USD": (100, 100), "EUR": (95, 110), "GBP": (80, 130)}
SEASON = {1: 0.8, 2: 0.75, 3: 0.95, 4: 1.0, 5: 1.15, 6: 1.1, 7: 0.9, 8: 0.85, 9: 1.3}

rng = random.Random(2026)


class Truth:
    """Adds up what the report should say."""

    def __init__(self):
        self.net = defaultdict(int)
        self.refunds = defaultdict(int)
        self.units = defaultdict(int)
        self.counted = 0
        self.problems = Counter()

    def add(self, sale):
        rate = CURRENCIES[sale["currency"]][1]
        cents = sale["cents"]
        converted = (abs(cents) * rate + 50) // 100 * (-1 if cents < 0 else 1)
        month = f"{sale['date']:%Y-%m}"
        self.net[f"{month}|{sale['product']}"] += converted
        self.units[month] += sale["quantity"]
        if cents < 0:
            self.refunds[month] += converted
        self.counted += 1

    def save(self, path):
        months = defaultdict(int)
        for key, cents in self.net.items():
            months[key.split("|")[0]] += cents
        left_out = sum(self.problems.values())
        path.write_text(json.dumps({
            "net_cents": sum(self.net.values()),
            "rows": self.counted + left_out,
            "counted": self.counted,
            "left_out": left_out,
            "problems": dict(sorted(self.problems.items())),
            "net_cents_by_month": dict(sorted(months.items())),
            "refund_cents_by_month": dict(sorted(self.refunds.items())),
            "units_by_month": dict(sorted(self.units.items())),
            "net_cents_by_month_and_product": dict(sorted(self.net.items())),
        }, indent=2) + "\n", encoding="utf-8", newline="\n")


def make_sales(count, first, last, currency, prefix, start_number, refund_share=0.03):
    """Makes sales in date order. Refunds repeat an earlier order with a negative amount."""
    days = [first + timedelta(days=offset) for offset in range((last - first).days + 1)]
    dates = sorted(rng.choices(days, [SEASON[day.month] for day in days], k=count))
    names = list(PRODUCTS)
    popularity = [PRODUCTS[name][1] for name in names]
    sales = []
    for number, day in enumerate(dates, start=start_number):
        if sales and rng.random() < refund_share:
            original = rng.choice(sales[-40:])
            if original["cents"] > 0 and not original["refunded"]:
                original["refunded"] = True
                sales.append(original | {"date": day, "quantity": -original["quantity"], "cents": -original["cents"]})
                continue
        name = rng.choices(names, popularity)[0]
        # A few orders come from cafes that buy in bulk.
        quantity = rng.randint(10, 30) if rng.random() < 0.02 else rng.choices([1, 2, 3, 4], [70, 20, 7, 3])[0]
        price = PRODUCTS[name][0] * CURRENCIES[currency][0] // 100
        sales.append({"order": f"{prefix}{number}", "date": day, "product": name, "quantity": quantity,
                      "price": price, "cents": price * quantity, "currency": currency, "refunded": False})
    return sales


def dollars(cents):
    return f"{'-' if cents < 0 else ''}${abs(cents) / 100:,.2f}"


def euros(cents):
    text = f"{abs(cents) / 100:,.2f}".translate(str.maketrans(",.", ".,"))
    return f"{'-' if cents < 0 else ''}{text} €"


def brackets(cents):
    return f"({abs(cents) / 100:,.2f})" if cents < 0 else f"{cents / 100:,.2f}"


def scatter(rows, extra):
    """Puts the bad rows at random places between the good ones."""
    for row in extra:
        rows.insert(rng.randint(0, len(rows)), row)
    return rows


def write_csv(name, rows, delimiter=",", encoding="utf-8"):
    with open(FOLDER / name, "w", encoding=encoding, newline="") as file:
        csv.writer(file, delimiter=delimiter).writerows(rows)


def web_shop(truth):
    """Two exports of the same shop. May and June are in both."""
    sales = make_sales(1150, date(2026, 1, 2), date(2026, 9, 30), "USD", "W", 10001)
    for sale in sales:
        truth.add(sale)

    first = [[s["order"], f"{s['date']:%m/%d/%Y}", s["product"], abs(s["quantity"]), dollars(s["price"]),
              dollars(abs(s["cents"])), "Refund" if s["cents"] < 0 else "Paid"]
             for s in sales if s["date"].month <= 6]
    repeated = [list(row) for row in rng.sample(first, 4)]
    first = scatter(first, [
        ["W19001", "", "French Press", 1, "$36.00", "$36.00", "Paid"],
        ["W19002", "02/30/2026", "Milk Frother", 1, "$42.00", "$42.00", "Paid"],
        ["W19003", "03/14/2026", "Digital Scale", 1, "", "n/a", "Paid"],
        ["W19004", "04/09/2026", "", 2, "$8.50", "$17.00", "Paid"],
        ["W19005", "05/21/2026", "Burr Grinder", 1, "$129.00", "$129.00", "Cancelled"],
        ["W19006", "05/28/2026", "Burr Grinder", 2, "$129.00", "$258.00", "Cancelled"],
        ["W19007", "06/11/2026", "House Blend 1 kg", 1, "$22.00", "$22.00", "On hold"],
    ])
    # Repeats go in after the originals, as they do when somebody pastes a block twice.
    first += repeated
    write_csv("webshop_jan-jun.csv",
              [["Order ID", "Order Date", "Product Name", "Qty", "Unit Price", "Line Total", "Status"]] + first)
    truth.problems.update({"Date is missing": 1, "Date can't be read": 1, "Amount can't be read": 1,
                           "Product is missing": 1, "Not a finished sale": 2, "Unknown type": 1, "Duplicate": 4})

    second = [[f"{s['date']:%Y-%m-%d}T{rng.randint(8, 20):02}:{rng.randint(0, 59):02}:00", f"#{s['order']}",
               rng.choice([s["product"], s["product"].upper(), f" {s['product']} "]), s["quantity"],
               f"{s['cents'] / 100:.2f}", s["currency"]]
              for s in sales if s["date"].month >= 5]
    truth.problems["Duplicate"] += sum(s["date"].month in (5, 6) for s in sales)
    second = scatter(second, [["2062-08-14T10:12:00", "#W19010", "French Press", 1, "36.00", "USD"],
                              ["2026-08-19T15:40:00", "#W19011", "French Press", 1, "31.00", "CHF"]])
    write_csv("webshop_may-sep.csv",
              [["Transaction date", "Order number", "Item", "Quantity", "Net amount", "Currency"]] + second)
    truth.problems.update({"Date is in the future": 1, "No exchange rate": 1})


def european_shop(truth):
    """Semicolons, decimal commas, German headings and the old Windows text encoding."""
    sales = make_sales(420, date(2026, 2, 2), date(2026, 9, 30), "EUR", "EU-", 501)
    rows = []
    for sale in sales:
        truth.add(sale)
        name = "Wasserkessel" if sale["product"] == "Pour-over Kettle" else sale["product"]
        rows.append([sale["order"], f"{sale['date']:%d.%m.%Y}", name, sale["quantity"], euros(sale["cents"])])
    scatter(rows, [["EU-9001", "31.06.2026", "French Press", 1, "34,20 €"],
                   ["EU-9002", "15.07.2026", "Milk Frother", 1, ""]])
    write_csv("eu_shop.csv", [["Bestellnummer", "Bestelldatum", "Artikel", "Menge", "Betrag"]] + rows, ";", "cp1252")
    truth.problems.update({"Date can't be read": 1, "Amount is missing": 1})


def british_workbook(truth):
    """An Excel file with a title above the headings, two sheets, some dates typed as text and total lines."""
    sales = make_sales(300, date(2026, 1, 5), date(2026, 9, 30), "GBP", "", 7001)
    book = Workbook()
    book.properties.creator = None
    for title, months in (("Jan to May", range(1, 6)), ("Jun to Sep", range(6, 10))):
        sheet = book.active if title == "Jan to May" else book.create_sheet()
        sheet.title = title
        sheet.append(["UK orders"])
        sheet["A1"].font = Font(bold=True, size=14)
        sheet.append([])
        sheet.append(["Order No.", "Date", "Description", "Units", "Total (GBP)"])
        for cell in sheet[3]:
            cell.font = Font(bold=True)
        total = 0
        for sale in sales:
            if sale["date"].month not in months:
                continue
            truth.add(sale)
            day = datetime.combine(sale["date"], datetime.min.time())
            typed = rng.random() < 0.1
            sheet.append([int(sale["order"]), f"{day:%d %b %Y}" if typed else day, sale["product"], sale["quantity"],
                          sale["cents"] / 100])
            sheet.cell(sheet.max_row, 2).number_format = "dd/mm/yyyy"
            total += sale["cents"]
        sheet.append(["Total", None, None, None, total / 100])
        truth.problems["Total line, not a sale"] += 1
        for column, width in zip("ABCDE", (12, 14, 28, 8, 14)):
            sheet.column_dimensions[column].width = width
    book.save(FOLDER / "uk_orders.xlsx")


def market_stall(truth):
    """No order numbers and no currency. Two people can buy the same thing on the same day."""
    sales = make_sales(260, date(2026, 4, 4), date(2026, 9, 27), "GBP", "", 1)
    rows = []
    for sale in sales:
        truth.add(sale)
        rows.append([f"{sale['date']:%d/%m/%Y}", sale["product"], sale["quantity"], brackets(sale["cents"])])
    write_csv("market_stall.csv", [["Sold on", "Item", "Qty", "Amount"]] + rows, "\t", "utf-16")


def main():
    FOLDER.mkdir(exist_ok=True)
    truth = Truth()
    web_shop(truth)
    european_shop(truth)
    british_workbook(truth)
    market_stall(truth)
    (FOLDER / "card_payments.csv").write_bytes(b"")     # an export that went wrong
    truth.save(ROOT / "tests" / "sample_totals.json")
    print(f"{truth.counted + sum(truth.problems.values()):,} rows written to {FOLDER}")
    print(f"The report should show net sales of {sum(truth.net.values()) / 100:,.2f} USD")


if __name__ == "__main__":
    main()
