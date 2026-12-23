import shutil
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook

from sales_report.__main__ import DEFAULT_SETTINGS, make_report
from sales_report.cleaning import Cleaner
from sales_report.settings import load_settings

TODAY = date(2026, 12, 1)


class FolderTest(unittest.TestCase):
    """Gives each test an empty exports folder and settings to change freely."""

    def setUp(self):
        self.root = Path(tempfile.mkdtemp(prefix="sales_report_test_"))
        self.addCleanup(shutil.rmtree, self.root)
        self.folder = self.root / "exports"
        self.folder.mkdir()
        self.output = self.root / "report.xlsx"
        self.settings = load_settings(DEFAULT_SETTINGS)

    def write(self, name, text, encoding="utf-8"):
        path = self.folder / name
        path.write_bytes(text.encode(encoding))
        return path

    def write_excel(self, name, rows, sheet="Sheet1"):
        book = Workbook()
        book.active.title = sheet
        for row in rows:
            book.active.append(row)
        path = self.folder / name
        book.save(path)
        return path

    def clean(self):
        """Cleans every file in the folder. Returns the sales and the result."""
        cleaner = Cleaner(self.settings, TODAY)
        sales = [sale for path in sorted(self.folder.iterdir()) for sale in cleaner.clean_file(path)]
        self.assertEqual(cleaner.result.rows_read, cleaner.result.rows_used + cleaner.result.rows_left_out)
        self.assertEqual(cleaner.result.net, sum((sale.converted for sale in sales), Decimal(0)))
        return sales, cleaner.result

    def report(self, **options):
        return make_report(self.folder, self.output, self.settings, today=TODAY, **options)

    @staticmethod
    def problems(result):
        return {problem: count for (_, problem), count in result.problems.items()}
