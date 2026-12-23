"""Makes one large CSV file, times a complete run on it and checks the total.

    python tools/benchmark.py --rows 1000000
"""

import argparse
import csv
import platform
import random
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def write_export(path, rows):
    """Writes sales with decimal commas. Every 50th row repeats the one before, every 97th has no date.

    Returns the correct total in cents, added up without the report code.
    """
    rng = random.Random(1)
    total, line = 0, None
    with open(path, "w", encoding="utf-8", newline="") as file:
        writer = csv.writer(file, delimiter=";")
        writer.writerow(["Order ID", "Date", "Product", "Quantity", "Amount"])
        for number in range(1, rows + 1):
            if number % 50 == 0 and (number - 1) % 97:
                writer.writerow(line)
                continue
            cents = rng.randint(100, 250_000)
            day = "" if number % 97 == 0 else f"{rng.randint(1, 28):02}/{rng.randint(1, 11):02}/2026"
            line = [number, day, f"Product {rng.randint(1, 400)}", rng.randint(1, 5),
                    f"${cents / 100:,.2f}".translate(str.maketrans(",.", ".,"))]
            writer.writerow(line)
            if day:
                total += cents
    return total


def main():
    parser = argparse.ArgumentParser(description="Times the report on one large generated CSV file.")
    parser.add_argument("--rows", type=int, default=1_000_000)
    options = parser.parse_args()
    with tempfile.TemporaryDirectory() as work:
        work = Path(work)
        (work / "exports").mkdir()
        source = work / "exports" / "large.csv"
        total = write_export(source, options.rows)
        size = source.stat().st_size / 1_000_000
        print(f"{options.rows:,} rows, {size:.0f} MB, Python {platform.python_version()}")

        started = time.perf_counter()
        run = subprocess.run([sys.executable, "-m", "sales_report", work / "exports", "-o", work / "report.xlsx"],
                             cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
        seconds = time.perf_counter() - started
        print(run.stdout + run.stderr)
        found = re.search(r"Net sales: ([\d,.]+)", run.stdout)
        correct = bool(found) and round(float(found[1].replace(",", "")) * 100) == total
        print(f"{seconds:.1f} seconds, {options.rows / seconds:,.0f} rows a second")
        print("The total is correct." if correct else f"The total is WRONG. It should be {total / 100:,.2f}")
    return 0 if correct else 1


if __name__ == "__main__":
    sys.exit(main())
