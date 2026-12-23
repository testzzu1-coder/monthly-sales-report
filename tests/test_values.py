import unittest
from datetime import date, datetime
from decimal import Decimal

from sales_report.values import date_readings, number_readings


class Dates(unittest.TestCase):
    def test_clear_dates(self):
        wanted = date(2026, 3, 14)
        for text in ("2026-03-14", "2026/3/14", "20260314", "14.03.2026", "14/03/2026", "03/14/2026", "14/3/26",
                     "14 Mar 2026", "14-Mar-26", "March 14, 2026", "Mar 14 2026", "14th March 2026", "Sat, 14 Mar 2026",
                     "2026-03-14T23:59:00Z", "14/03/2026 08:15", "03/14/2026, 8:15 PM"):
            with self.subTest(text):
                self.assertEqual({found for found in date_readings(text) if found}, {wanted})

    def test_unclear_date_gives_both_readings(self):
        self.assertEqual(date_readings("03/04/2026"), (date(2026, 4, 3), date(2026, 3, 4)))

    def test_same_day_and_month_is_clear(self):
        self.assertEqual(date_readings("05/05/2026"), (date(2026, 5, 5), date(2026, 5, 5)))

    def test_dots_mean_day_first(self):
        self.assertEqual(date_readings("03.04.2026"), (date(2026, 4, 3), None))

    def test_leap_days(self):
        self.assertEqual(date_readings("29/02/2024")[0], date(2024, 2, 29))
        self.assertEqual(date_readings("29/02/2026"), (None, None))

    def test_excel_values(self):
        self.assertEqual(date_readings(datetime(2026, 3, 14, 9, 30))[0], date(2026, 3, 14))
        self.assertEqual(date_readings(46095)[0], date(2026, 3, 14))
        self.assertEqual(date_readings(12), (None, None))

    def test_not_dates(self):
        for text in ("", "soon", "2026", "31/04/2026", "00/01/2026", "14/03", "1/2/3/2026", "14 Foo 2026", "#REF!"):
            with self.subTest(text):
                self.assertEqual(date_readings(text), (None, None))


class Numbers(unittest.TestCase):
    def check(self, text, with_dot, with_comma, marks=()):
        with self.subTest(text):
            wanted = tuple(None if value is None else Decimal(value) for value in (with_dot, with_comma))
            self.assertEqual(number_readings(text), (*wanted, marks))

    def test_decimal_marks(self):
        self.check("12.50", "12.50", None)
        self.check("12,50", None, "12.50")
        self.check("1,234.50", "1234.50", None)
        self.check("1.234,50", None, "1234.50")
        self.check("1,234,567", "1234567", None)
        self.check("0,500", None, "0.500")
        self.check(".5", "0.5", None)
        self.check("1234", "1234", "1234")

    def test_unclear_thousands(self):
        self.check("1,234", "1234", "1.234")
        self.check("1.234", "1.234", "1234")

    def test_spaces_and_apostrophes(self):
        self.check("1 234,50", None, "1234.50")
        self.check("1\u00a0234,50 €", None, "1234.50", ("€",))
        self.check("1'234.50", "1234.50", None)
        self.check("1 234", "1234", "1234")

    def test_negative_amounts(self):
        for text in ("-12.50", "12.50-", "(12.50)", "\u221212.50", "-$12.50", "$-12.50", "($12.50)", "$(12.50)"):
            with self.subTest(text):
                self.assertEqual(number_readings(text)[0], Decimal("-12.50"))

    def test_currency_marks(self):
        self.check("$12.50", "12.50", None, ("$",))
        self.check("12.50 usd", "12.50", None, ("USD",))
        self.check("$12.50 CAD", "12.50", None, ("$", "CAD"))
        self.check("£1,000.00", "1000.00", None, ("£",))

    def test_not_numbers(self):
        for value in ("", "n/a", "free", "12-13", "1/2", "12.50.30", "1,23,4", "12 34", "#DIV/0!", True, None,
                      float("nan"), float("inf")):
            with self.subTest(value):
                self.assertEqual(number_readings(value)[:2], (None, None))

    def test_excel_numbers(self):
        self.assertEqual(number_readings(12.1)[0], Decimal("12.1"))


if __name__ == "__main__":
    unittest.main()
