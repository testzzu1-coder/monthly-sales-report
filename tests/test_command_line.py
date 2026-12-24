import contextlib
import csv
import io
import json
import random
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

from sales_report.__main__ import DEFAULT_SETTINGS, ReportError, main, make_report
from sales_report.settings import SettingsError, build_settings, load_settings
from tests.helpers import FolderTest

ROOT = Path(__file__).resolve().parent.parent
GOOD = "Order ID,Date,Product,Amount\n1,2026-04-25,Mug,$3.00\n"


class CommandLine(FolderTest):
    def run_main(self, *arguments):
        output, errors = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(output), contextlib.redirect_stderr(errors):
            code = main([str(argument) for argument in arguments])
        return code, output.getvalue(), errors.getvalue()

    def test_good_run(self):
        self.write("a.csv", GOOD)
        code, output, _ = self.run_main(self.folder, "-o", self.output)
        self.assertEqual(code, 0)
        self.assertIn("Net sales: 3.00 USD", output)
        self.assertTrue(self.output.exists())

    def test_unreadable_file_gives_exit_code_1(self):
        self.write("a.csv", GOOD)
        self.write("b.xls", "old format")
        code, output, _ = self.run_main(self.folder, "-o", self.output)
        self.assertEqual(code, 1)
        self.assertIn(".xls files aren't supported", output)

    def test_inputs_never_change(self):
        paths = [self.write("a.csv", GOOD),
                 self.write_excel("b.xlsx", [["Date", "Product", "Amount"], ["2026-04-25", "Mug", 3]])]
        before = [(path.read_bytes(), path.stat().st_mtime_ns) for path in paths]
        self.report()
        self.assertEqual(before, [(path.read_bytes(), path.stat().st_mtime_ns) for path in paths])
        self.assertEqual(sorted(path.name for path in self.root.iterdir()), ["exports", "report.xlsx"])

    def test_report_inside_the_exports_folder_is_refused(self):
        source = self.write_excel("a.xlsx", [["Date", "Product", "Amount"], ["2026-04-25", "Mug", 3]])
        before = source.read_bytes()
        code, _, errors = self.run_main(self.folder, "-o", source, "--replace")
        self.assertEqual(code, 2)
        self.assertIn("outside the folder", errors)
        self.assertEqual(source.read_bytes(), before)

    def test_existing_report_needs_replace(self):
        self.write("a.csv", GOOD)
        self.output.write_text("keep me")
        code, _, errors = self.run_main(self.folder, "-o", self.output)
        self.assertEqual(code, 2)
        self.assertIn("--replace", errors)
        self.assertEqual(self.output.read_text(), "keep me")
        self.assertEqual(self.run_main(self.folder, "-o", self.output, "--replace")[0], 0)

    def test_clear_errors(self):
        self.write("a.csv", "Date,Product,Amount\n,,\n")
        cases = [([self.root / "missing"], "doesn't exist"),
                 ([self.folder / "a.csv"], "is a file"),
                 ([self.folder, "-o", self.root / "report.pdf"], "must end in .xlsx"),
                 ([self.folder, "-o", self.root / "missing" / "report.xlsx"], "can't be saved there"),
                 ([self.folder, "-o", self.output, "-s", self.root / "missing.toml"], "settings file"),
                 ([self.folder, "-o", self.output], "No usable sales")]
        for arguments, message in cases:
            with self.subTest(message):
                code, _, errors = self.run_main(*arguments)
                self.assertEqual(code, 2)
                self.assertIn(message, errors)
        self.assertFalse(self.output.exists())

    def test_folder_without_exports(self):
        with self.assertRaisesRegex(ReportError, "no .csv or .xlsx files"):
            self.report()


class SettingsFile(FolderTest):
    COLUMNS = {"date": ["date"], "product": ["product"], "amount": ["amount"]}

    def test_mistakes_are_explained(self):
        cases = [({"colums": {}}, "isn't a setting"),
                 ({"report": {"date_order": "american"}}, "must be one of"),
                 ({"currency": {"rates": {"EUR": 0}}}, "above zero"),
                 ({"currency": {"rates": {"USD": 2}}}, "must be 1"),
                 ({"currency": {"report": "dollars"}}, "three-letter"),
                 ({"columns": {"date": "date"}}, "list of words"),
                 ({"columns": {"date": ["date"], "product": ["product"]}}, "names for amount"),
                 ({"columns": self.COLUMNS, "file": [{"currency": "GBP"}]}, "needs a name")]
        for data, message in cases:
            with self.subTest(message), self.assertRaisesRegex(SettingsError, message):
                build_settings(data)

    def test_broken_file(self):
        path = self.write("settings.toml", "[report\n")
        with self.assertRaisesRegex(SettingsError, "has a mistake"):
            load_settings(path)

    def test_own_column_names(self):
        self.settings.columns["amount"].append("what they paid")
        self.write("a.csv", "Date,Product,What_they_PAID\n2026-04-25,Mug,3.00\n")
        self.assertEqual(self.clean()[0][0].converted, 3)


class WholeRuns(FolderTest):
    def test_sample_data_matches_the_known_totals(self):
        result = make_report(ROOT / "sample_data", self.output, load_settings(DEFAULT_SETTINGS))
        wanted = json.loads((ROOT / "tests" / "sample_totals.json").read_text(encoding="utf-8"))
        self.assertEqual(result.net * 100, wanted["net_cents"])
        self.assertEqual({f"{month:%Y-%m}|{result.product_names[key]}": int(cell.net * 100)
                          for (month, key), cell in result.totals.items()}, wanted["net_cents_by_month_and_product"])
        self.assertEqual(self.problems(result), wanted["problems"])

    def test_large_file(self):
        """150,000 rows. The totals are added up in whole cents while the file is written."""
        rng = random.Random(7)
        cents = [rng.randint(1, 500_000) for _ in range(150_000)]
        with open(self.folder / "large.csv", "w", encoding="utf-8", newline="") as file:
            writer = csv.writer(file)
            writer.writerow(["Order ID", "Date", "Product", "Qty", "Amount"])
            for number, amount in enumerate(cents):
                writer.writerow([number, f"{number % 28 + 1:02}/{number % 11 + 1:02}/2026", f"Item {number % 300}", 1,
                                 f"${amount / 100:,.2f}"])
        result = self.report()
        self.assertEqual(result.net, Decimal(sum(cents)) / 100)
        self.assertEqual(result.rows_used, 150_000)
        self.assertNotIn("Sales", load_workbook(self.output, read_only=True).sheetnames)
        with open(self.root / "report_rows.csv", encoding="utf-8-sig", newline="") as file:
            saved = [Decimal(row["Converted"]) for row in csv.DictReader(file)]
        self.assertEqual((len(saved), sum(saved)), (150_000, result.net))

    def test_text_that_looks_like_a_formula_stays_text(self):
        """An export can contain =HYPERLINK(...) as a product name. It must never run when the report is opened."""
        (self.folder / "shop.csv").write_text('Order ID,Date,Product,Qty,Amount\n'
                                              '=1+1,2026-02-13,"=HYPERLINK(""http://example.com"",""x"")",1,10.00\n'
                                              '@A2,2026-02-14,+Tea,1,10.00\n', encoding="utf-8")
        self.report()
        sheet = load_workbook(self.output)["Sales"]
        self.assertFalse([cell.value for row in sheet.iter_rows() for cell in row
                          if cell.data_type == "f" and "HYPERLINK" in str(cell.value)])
        self.assertIn("=HYPERLINK", " ".join(str(cell.value) for row in sheet.iter_rows() for cell in row))
        self.output.unlink()
        self.report(sheet_limit=1)
        with open(self.root / "report_rows.csv", encoding="utf-8-sig", newline="") as file:
            cells = [cell for row in csv.reader(file) for cell in row]
        self.assertIn('\'=HYPERLINK("http://example.com","x")', cells)
        self.assertFalse([cell for cell in cells if cell.startswith(("=", "+", "@"))])
