import zipfile
from datetime import date, datetime
from decimal import Decimal

from openpyxl import Workbook, load_workbook

from sales_report.cleaning import Cleaner
from tests.helpers import TODAY, FolderTest


class DayAndMonth(FolderTest):
    HEAD = "Order ID,Date,Product,Amount\n"

    def test_one_clear_date_settles_the_file(self):
        self.write("a.csv", self.HEAD + "1,03/04/2026,Mug,10.00\n2,25/04/2026,Mug,10.00\n")
        sales, _ = self.clean()
        self.assertEqual(sales[0].date, date(2026, 4, 3))

    def test_each_file_is_judged_alone(self):
        self.write("a.csv", self.HEAD + "1,03/04/2026,Mug,10.00\n2,25/04/2026,Mug,10.00\n")
        self.write("b.csv", self.HEAD + "3,03/04/2026,Mug,10.00\n4,04/25/2026,Mug,10.00\n")
        sales, _ = self.clean()
        self.assertEqual([sale.date.month for sale in sales], [4, 4, 3, 4])

    def test_default_is_used_with_a_warning(self):
        self.write("a.csv", self.HEAD + "1,03/04/2026,Mug,10.00\n")
        sales, result = self.clean()
        self.assertEqual(sales[0].date, date(2026, 3, 4))
        self.assertIn("Nothing in the file shows its date order", result.tables[0].notes[0])

    def test_leave_out_instead_of_guessing(self):
        self.settings.date_order = "leave-out"
        self.write("a.csv", self.HEAD + "1,03/04/2026,Mug,10.00\n2,05/05/2026,Mug,10.00\n")
        sales, result = self.clean()
        self.assertEqual(len(sales), 1)
        self.assertEqual(result.notes[0].details, "03/04/2026 could be 03 April or 04 March")

    def test_mixed_file_leaves_out_only_the_unclear_rows(self):
        self.write("a.csv", self.HEAD + "1,25/04/2026,Mug,1.00\n2,04/25/2026,Mug,1.00\n3,03/04/2026,Mug,1.00\n")
        sales, result = self.clean()
        self.assertEqual(len(sales), 2)
        self.assertEqual(self.problems(result), {"Date is unclear": 1})

    def test_file_setting_wins(self):
        self.settings.files.append({"name": "uk*.csv", "date_order": "day-first"})
        self.write("UK_shop.csv", self.HEAD + "1,03/04/2026,Mug,10.00\n")
        self.assertEqual(self.clean()[0][0].date, date(2026, 4, 3))

    def test_warns_when_excel_may_have_swapped_dates(self):
        self.write_excel("a.xlsx", [["Order ID", "Date", "Product", "Amount"],
                                    [1, datetime(2026, 4, 3), "Mug", 10], [2, "25/04/2026", "Mug", 10]])
        self.assertIn("Excel may have swapped", self.clean()[1].tables[0].notes[0])

    def test_dates_outside_the_limits(self):
        self.write("a.csv", self.HEAD + "1,2062-04-03,Mug,1.00\n2,1926-04-03,Mug,1.00\n3,2026-12-01,Mug,1.00\n")
        sales, result = self.clean()
        self.assertEqual(len(sales), 1)
        self.assertEqual(self.problems(result), {"Date is in the future": 1, "Date is too early": 1})


class Money(FolderTest):
    HEAD = "Order ID;Date;Product;Quantity;Amount\n"

    def amounts(self, *texts):
        rows = "".join(f"{number};2026-04-03;Mug;1;{text}\n" for number, text in enumerate(texts))
        self.write("a.csv", self.HEAD + rows)
        sales, result = self.clean()
        return [sale.converted for sale in sales], result

    def test_decimal_comma_settles_thousands(self):
        found, _ = self.amounts("12,50", "1.234", "1.234,56")
        self.assertEqual(found, [Decimal("12.50"), Decimal("1234.00"), Decimal("1234.56")])

    def test_unclear_thousands_use_the_default_with_a_warning(self):
        found, result = self.amounts("1,234")
        self.assertEqual(found, [Decimal("1234.00")])
        self.assertIn("decimal mark", result.tables[0].notes[0])

    def test_mixed_marks_leave_out_the_unclear_amount(self):
        found, result = self.amounts("12,50", "12.50", "1,234")
        self.assertEqual(found, [Decimal("12.50"), Decimal("12.50")])
        self.assertEqual(self.problems(result), {"Amount is unclear": 1})

    def test_currencies_are_converted_and_rounded_to_cents(self):
        found, _ = self.amounts("€10.05", "10.05 EUR", "£10.05", "$10.05")
        self.assertEqual(found, [Decimal("11.06"), Decimal("11.06"), Decimal("13.07"), Decimal("10.05")])

    def test_currency_without_a_rate_is_left_out(self):
        found, result = self.amounts("10.00 CHF", "¥100")
        self.assertEqual(found, [])
        self.assertEqual(self.problems(result), {"No exchange rate": 2})

    def test_currency_column_and_heading(self):
        self.write("a.csv", "Date,Product,Amount,Currency\n2026-04-03,Mug,10.00,EUR\n2026-04-03,Mug,$10.00,EUR\n")
        self.write("b.csv", "Date,Product,Total (GBP)\n2026-04-03,Cup,10.00\n")
        sales, result = self.clean()
        self.assertEqual([sale.currency for sale in sales], ["EUR", "GBP"])
        self.assertEqual(self.problems(result), {"Two currencies": 1})

    def test_other_dollars(self):
        self.settings.rates["CAD"] = Decimal("0.75")
        self.settings.files.append({"name": "canada.csv", "currency": "CAD"})
        self.write("canada.csv", "Date,Product,Amount\n2026-04-03,Mug,$10.00\n")
        self.write("other.csv", "Date,Product,Amount\n2026-04-03,Cup,$10.00 CAD\n2026-04-03,Cup,$10.00\n")
        self.assertEqual([sale.currency for sale in self.clean()[0]], ["CAD", "CAD", "USD"])

    def test_assumed_currency_is_reported(self):
        _, result = self.amounts("10.00")
        self.assertIn("No currency was found for 1 row.", result.tables[0].notes[-1])

    def test_amount_from_price_and_quantity(self):
        self.write("a.csv", "Date,Product,Qty,Unit price\n2026-04-03,Mug,3,2.50\n2026-04-03,Mug,,2.50\n")
        sales, result = self.clean()
        self.assertEqual(sales[0].converted, Decimal("7.50"))
        self.assertEqual(self.problems(result), {"Amount is missing": 1})


class Refunds(FolderTest):
    def test_every_way_to_write_a_refund(self):
        self.write("a.csv", "Order ID,Date,Product,Qty,Amount,Type\n"
                            "1,2026-04-03,Mug,2,20.00,Sale\n"
                            "2,2026-04-03,Mug,1,5.00,Refund\n"
                            "3,2026-04-03,Mug,-1,-5.00,Refund\n"
                            "4,2026-04-03,Mug,1,(5.00),\n"
                            "5,2026-04-03,Mug,-1,5.00,\n"
                            "6,2026-04-03,Mug,1,5.00,Swapped\n")
        sales, result = self.clean()
        self.assertEqual([sale.converted for sale in sales], [20, -5, -5, -5])
        self.assertEqual([sale.quantity for sale in sales], [2, -1, -1, -1])
        self.assertEqual(self.problems(result), {"Signs don't match": 1, "Unknown type": 1})
        total = result.totals[date(2026, 4, 1), "mug"]
        self.assertEqual((total.sales, total.refunds, total.net, total.units), (20, -15, 5, -1))

    def test_refund_is_not_a_duplicate_of_the_sale(self):
        self.write("a.csv", "Order ID,Date,Product,Amount\n1,2026-04-03,Mug,5.00\n1,2026-04-03,Mug,-5.00\n")
        self.assertEqual(len(self.clean()[0]), 2)


class Duplicates(FolderTest):
    def test_same_order_in_two_styles(self):
        self.write("a.csv", "Order ID,Date,Product,Amount\n1001,04/25/2026,Blue Mug,$10.00\n")
        self.write_excel("b.xlsx", [["Order no", "Sale date", "Item", "Total"],
                                    [1001.0, datetime(2026, 4, 25), " BLUE  mug", 10]])
        sales, result = self.clean()
        self.assertEqual(len(sales), 1)
        self.assertEqual(result.notes[0].details, "Same as a.csv, row 2")

    def test_rows_without_order_number_are_kept(self):
        row = "2026-04-25,Coffee,3.00\n"
        self.write("a.csv", "Date,Product,Amount\n" + row * 3)
        sales, result = self.clean()
        self.assertEqual(len(sales), 3)
        self.assertFalse(result.problems)

    def test_possible_duplicate_across_files_is_counted_and_listed(self):
        self.write("a.csv", "Date,Product,Amount\n2026-04-25,Coffee,3.00\n")
        self.write("b.csv", "Date,Item,Amount\n2026-04-25,Coffee,3.00\n")
        sales, result = self.clean()
        self.assertEqual(len(sales), 2)
        self.assertEqual(self.problems(result), {"Possible duplicate": 1})

    def test_changed_order_is_counted_and_listed(self):
        self.write("a.csv", "Order ID,Date,Product,Amount\n1,2026-04-25,Mug,3.00\n")
        self.write("b.csv", "Order ID,Date,Product,Amount\n1,2026-04-25,Mug,4.00\n")
        sales, result = self.clean()
        self.assertEqual(len(sales), 2)
        self.assertEqual(self.problems(result), {"Order differs between files": 1})

    def test_copied_file_is_counted_once(self):
        for name in ("a.csv", "a - Copy.csv"):
            self.write(name, "Date,Product,Amount\n2026-04-25,Coffee,3.00\n")
        sales, result = self.clean()
        self.assertEqual(len(sales), 1)
        self.assertIn("exact copy", " ".join(note for table in result.tables for note in table.notes))


class Files(FolderTest):
    ROW = "2026-04-25,Café crème,3.00\n"
    HEAD = "Date,Product,Amount\n"

    def test_text_encodings(self):
        for encoding in ("utf-8", "utf-8-sig", "utf-16", "cp1252"):
            with self.subTest(encoding):
                path = self.write("a.csv", self.HEAD + self.ROW, encoding)
                self.assertEqual(self.clean()[0][0].product, "Café crème")
                path.unlink()

    def test_damaged_letters_do_not_stop_the_run(self):
        (self.folder / "a.csv").write_bytes(self.HEAD.encode() + b"2026-04-25,Caf\x81 \xe9,3.00\n")
        self.assertEqual(self.clean()[0][0].product, "Caf\ufffd é")

    def test_damaged_workbook(self):
        path = self.write_excel("a.xlsx", [["Date", "Product", "Amount"], ["2026-04-25", "Mug", 3]])
        with zipfile.ZipFile(path) as old:
            parts = {name: old.read(name) for name in old.namelist()}
        parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"][:-60]
        with zipfile.ZipFile(path, "w") as new:
            for name, data in parts.items():
                new.writestr(name, data)
        self.assertIn("isn't a working Excel file", self.clean()[1].tables[0].notes[0])

    def test_separators(self):
        for separator in ",;\t|":
            with self.subTest(separator):
                self.write("a.csv", (self.HEAD + self.ROW).replace(",", separator))
                self.assertEqual(self.clean()[0][0].converted, 3)

    def test_empty_and_useless_files(self):
        self.write("empty.csv", "")
        self.write("blank.csv", "\n\n  \n")
        self.write("notes.csv", "Call the supplier\nBuy stamps\n")
        self.write("broken.xlsx", "this is not a workbook")
        self.write("headings only.csv", self.HEAD)
        self.write_excel("empty.xlsx", [])
        sales, result = self.clean()
        self.assertEqual(sales, [])
        notes = {table.file: (table.failed, " ".join(table.notes)) for table in result.tables}
        self.assertEqual(notes["empty.csv"], (True, "The file is empty."))
        self.assertEqual(notes["blank.csv"], (True, "The file is empty."))
        self.assertEqual(notes["empty.xlsx"], (True, "The file is empty."))
        self.assertIn("No heading row", notes["notes.csv"][1])
        self.assertIn("isn't a working Excel file", notes["broken.xlsx"][1])
        self.assertFalse(notes["headings only.csv"][0])

    def test_title_total_and_repeated_headings(self):
        self.write("a.csv", "Export of 1 May\n\n" + self.HEAD + self.ROW + "\n" + self.HEAD + self.ROW + "Total,,6.00\n")
        sales, result = self.clean()
        self.assertEqual([sale.row for sale in sales], [4, 7])
        self.assertEqual(self.problems(result), {"Repeated heading row": 1, "Total line, not a sale": 1})

    def test_unquoted_decimal_comma_shifts_the_row(self):
        self.write("a.csv", "Date,Product,Amount\n2026-04-25,Coffee,12,50\n")
        self.assertEqual(self.problems(self.clean()[1]), {"Too many cells": 1})

    def test_row_number_after_a_cell_with_two_lines(self):
        self.write("a.csv", self.HEAD + '2026-04-25,"Coffee\nlarge",3.00\n,Coffee,3.00\n')
        sales, result = self.clean()
        self.assertEqual(sales[0].product, "Coffee large")
        self.assertEqual(result.notes[0].row, 4)

    def test_excel_sheets(self):
        book = Workbook()
        book.active.append(["Date", "Product", "Amount"])
        book.active.append([datetime(2026, 4, 25), "Mug", 3])
        book.create_sheet("Notes").append(["Call the supplier"])
        hidden = book.create_sheet("Old")
        hidden.append(["Date", "Product", "Amount"])
        hidden.append([datetime(2026, 4, 26), "Mug", 3])
        hidden.sheet_state = "hidden"
        book.save(self.folder / "a.xlsx")
        sales, result = self.clean()
        self.assertEqual(len(sales), 1)
        self.assertIn('"Old" is hidden', " ".join(result.tables[0].notes))
        self.assertIn('"Notes" was skipped', " ".join(result.tables[0].notes))

    def test_list_of_rows_has_a_limit_for_each_problem(self):
        self.write("a.csv", self.HEAD + ",Mug,1.00\n" * 5 + "2026-04-25,,1.00\n")
        cleaner = Cleaner(self.settings, TODAY, note_limit=2)
        list(cleaner.clean_file(self.folder / "a.csv"))
        self.assertEqual(len(cleaner.result.notes), 3)
        self.assertEqual(self.problems(cleaner.result), {"Date is missing": 5, "Product is missing": 1})


class ReportFile(FolderTest):
    def test_text_that_looks_like_a_formula_stays_text(self):
        self.write("a.csv", 'Date,Product,Amount\n2026-04-25,"=1+1",3.00\n2026-04-25,"=HYPERLINK(""x"")",n/a\n')
        self.report()
        book = load_workbook(self.output)
        cell = book["Month by product"]["A5"]
        self.assertEqual((cell.value, cell.data_type), ("=1+1", "s"))
        self.assertEqual(book["Rows to check"]["G5"].data_type, "s")

    def test_formulas_have_stored_values(self):
        self.write("a.csv", "Date,Product,Amount\n2026-01-25,Mug,3.00\n2026-03-25,Cup,-1.00\n")
        self.report()
        formulas = load_workbook(self.output)["Summary"]
        values = load_workbook(self.output, data_only=True)["Summary"]
        self.assertEqual(formulas["D13"].value, "=SUM(D10:D12)")
        self.assertEqual([values[f"D{row}"].value for row in range(10, 14)], [3, 0, -1, 2])

    def test_strange_characters_and_long_text(self):
        self.write("a.csv", "Date,Product,Amount\n2026-04-25,Mug \x0b\x01 blue,3.00\n2026-04-25," + "x" * 40_000 + ",3\n")
        self.report()
        self.assertEqual(len(load_workbook(self.output)["Sales"]["C6"].value), 1_000)
