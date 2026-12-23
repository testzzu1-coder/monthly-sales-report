"""Checks a finished report without using any of the cleaning code.

1. Opens the .xlsx as plain XML and adds up the Sales sheet again in SQLite, in whole cents.
2. Compares that with the numbers shown on the Month by product and Summary sheets.
3. With --expected, compares everything with totals that were known before the files were made.

    python tools/check_totals.py sample_report.xlsx --expected tests/sample_totals.json
"""

import argparse
import json
import re
import sqlite3
import sys
import zipfile
from datetime import date, timedelta
from pathlib import Path
from xml.etree import ElementTree

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
LINK = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def read_sheets(path):
    """Returns {sheet name: {row number: {column letters: value}}}, using the stored values of formulas."""
    with zipfile.ZipFile(path) as book:
        texts = ["".join(part.text or "" for part in item.iter(MAIN + "t"))
                 for item in ElementTree.fromstring(book.read("xl/sharedStrings.xml"))]
        targets = {link.get("Id"): link.get("Target")
                   for link in ElementTree.fromstring(book.read("xl/_rels/workbook.xml.rels"))}
        sheets = {}
        for sheet in ElementTree.fromstring(book.read("xl/workbook.xml")).iter(MAIN + "sheet"):
            rows = {}
            for cell in ElementTree.fromstring(book.read("xl/" + targets[sheet.get(LINK)])).iter(MAIN + "c"):
                value = cell.find(MAIN + "v")
                if value is None:
                    continue
                column, row = re.fullmatch(r"([A-Z]+)(\d+)", cell.get("r")).groups()
                kind = cell.get("t", "n")
                rows.setdefault(int(row), {})[column] = (
                    texts[int(value.text)] if kind == "s" else value.text if kind == "str" else float(value.text))
            sheets[sheet.get("name")] = rows
        return sheets


def cents(value):
    return round(value * 100)


def month_of(serial):
    return (date(1899, 12, 30) + timedelta(days=int(serial))).strftime("%Y-%m")


def main():
    parser = argparse.ArgumentParser(description="Checks the totals in a report by a second method.")
    parser.add_argument("report", type=Path)
    parser.add_argument("--expected", type=Path, help="JSON file with totals known in advance")
    options = parser.parse_args()

    sheets = read_sheets(options.report)
    if "Sales" not in sheets:
        sys.exit("This report has no Sales sheet, because its sales are in a CSV file.")
    database = sqlite3.connect(":memory:")
    database.execute("CREATE TABLE sales (month TEXT, product TEXT, units REAL, cents INTEGER)")
    database.executemany("INSERT INTO sales VALUES (?, ?, ?, ?)", (
        (month_of(row["A"]), row["C"], row.get("D", 0), cents(row["G"]))
        for number, row in sheets["Sales"].items() if number > 4))

    failures = 0

    def compare(name, found, wanted):
        nonlocal failures
        same = found == wanted
        failures += not same
        print(f"{'ok  ' if same else 'FAIL'}  {name}" + ("" if same else f"\n      {found}\n      {wanted}"))

    def query(text):
        return database.execute(text).fetchall()

    cells = {f"{month}|{product}": total for month, product, total in
             query("SELECT month, product, SUM(cents) FROM sales GROUP BY month, product")}
    months = dict(query("SELECT month, SUM(cents) FROM sales GROUP BY month ORDER BY month"))
    refunds = dict(query("SELECT month, SUM(cents) FROM sales WHERE cents < 0 GROUP BY month ORDER BY month"))
    units = dict(query("SELECT month, SUM(units) FROM sales GROUP BY month ORDER BY month"))
    (net, counted), = query("SELECT SUM(cents), COUNT(*) FROM sales")

    grid = sheets["Month by product"]
    heads = {column: month_of(value) for column, value in grid[4].items() if isinstance(value, float)}
    shown = {f"{heads[column]}|{row['A']}": cents(value) for number, row in grid.items()
             if number > 4 and row["A"] != "Total" for column, value in row.items() if column in heads}
    compare("Month by product matches the Sales sheet", {key: value for key, value in shown.items() if value},
            {key: value for key, value in cells.items() if value})

    summary = [row for number, row in sorted(sheets["Summary"].items()) if number > 9]
    end = next(index for index, row in enumerate(summary) if row.get("A") == "Total")
    compare("Summary months match the Sales sheet",
            {month_of(row["A"]): cents(row["D"]) for row in summary[:end] if row["D"]}, months)
    compare("Summary refunds match the Sales sheet",
            {month_of(row["A"]): cents(row["C"]) for row in summary[:end] if row["C"]}, refunds)
    compare("Summary total matches the Sales sheet", cents(summary[end]["D"]), net)

    if options.expected:
        wanted = json.loads(options.expected.read_text(encoding="utf-8"))
        compare("Net sales match the known total", net, wanted["net_cents"])
        compare("Every month and product matches the known totals", dict(sorted(cells.items())),
                wanted["net_cents_by_month_and_product"])
        compare("Refunds match the known totals", refunds, wanted["refund_cents_by_month"])
        compare("Units match the known totals", units, wanted["units_by_month"])
        compare("Counted rows match", counted, wanted["counted"])
        files = sheets["Files"]
        start = next(number for number, row in files.items() if row.get("A") == "Reason") + 1
        reasons = {}
        while start in files:
            reasons[files[start]["A"]] = int(files[start]["C"])
            start += 1
        compare("Rows left out match, reason by reason", dict(sorted(reasons.items())), wanted["problems"])

    print("All checks passed." if not failures else f"{failures} checks failed.")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
