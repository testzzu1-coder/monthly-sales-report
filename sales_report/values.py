"""Reads single cells: dates, numbers and currency marks.

Some text can be read in two ways. 03/04/2026 is 3 April or 4 March, and 1,234
is a thousand or one and a bit. The functions here return both readings.
The caller compares all the cells in a file to find out which one is right.
"""

import re
from datetime import date, datetime, timedelta
from decimal import Decimal
from functools import lru_cache

DAY_FIRST, MONTH_FIRST = "day-first", "month-first"
DOT, COMMA = ".", ","

DOLLARS = {"USD", "CAD", "AUD", "NZD", "SGD", "HKD"}
MONTHS = {name: number for number, name in enumerate(
    "jan feb mar apr may jun jul aug sep oct nov dec".split(), start=1)}

SPACES = str.maketrans({"\u00a0": " ", "\u202f": " ", "\u2009": " ", "\u2212": "-", "\u2013": "-",
                        "\u2019": "'"})


class Unreadable(ValueError):
    """A cell or row that can't be used. `problem` is short, `details` says more."""

    def __init__(self, problem, details=""):
        super().__init__(details or problem)
        self.problem = problem
        self.details = details


def count(number, name):
    """count(1, "row") is "1 row" and count(2000, "row") is "2,000 rows"."""
    return f"{number:,} {name}" + ("" if number == 1 else "s")


def is_blank(value):
    return value is None or value == "" or (isinstance(value, str) and value.isspace())


def as_text(value):
    """The text of a cell with odd spaces and dashes replaced by plain ones."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # Excel stores order number 1001 as 1001.0
    text = str(value)
    return text.strip() if text.isascii() else text.translate(SPACES).strip()


# Dates

TIME = r"(?:[T ,]+\d{1,2}:\d{2}.*)?$"
YEAR_FIRST_DATE = re.compile(r"(\d{4})([-/.])(\d{1,2})\2(\d{1,2})" + TIME)
COMPACT_DATE = re.compile(r"((?:19|20)\d{2})(\d{2})(\d{2})$")
NUMBER_DATE = re.compile(r"(\d{1,2})([-/.])(\d{1,2})\2(\d{4}|\d{2})" + TIME)
DAY_NAME = re.compile(r"(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s+", re.IGNORECASE)
DAY_MONTH_NAME = re.compile(r"(\d{1,2})(?:st|nd|rd|th)?[-. /]+([a-z]{3,9})\.?[-, /]+(\d{4}|\d{2})" + TIME,
                            re.IGNORECASE)
MONTH_NAME_DAY = re.compile(r"([a-z]{3,9})\.?[- ]+(\d{1,2})(?:st|nd|rd|th)?[-, ]+(\d{4}|\d{2})" + TIME,
                            re.IGNORECASE)


def date_readings(value):
    """Returns the date read day-first and month-first. A reading that isn't a real date is None."""
    if isinstance(value, datetime):
        return value.date(), value.date()
    if isinstance(value, date):
        return value, value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # An Excel date that lost its formatting is a count of days.
        found = date(1899, 12, 30) + timedelta(days=int(value)) if 30000 <= value < 80000 else None
        return found, found
    return _text_date_readings(as_text(value))


@lru_cache(maxsize=100_000)
def _text_date_readings(text):
    if match := YEAR_FIRST_DATE.match(text):
        found = _real_date(match[1], match[3], match[4])
        return found, found
    if match := COMPACT_DATE.match(text):
        found = _real_date(match[1], match[2], match[3])
        return found, found
    if match := NUMBER_DATE.match(text):
        first, separator, second, year = match.groups()
        day_first = _real_date(year, second, first)
        month_first = _real_date(year, first, second)
        if separator == "." and day_first:
            month_first = None  # Dates with dots are written day-first.
        return day_first, month_first

    text = DAY_NAME.sub("", text, count=1)
    if match := DAY_MONTH_NAME.match(text):
        day, month, year = match.groups()
    elif match := MONTH_NAME_DAY.match(text):
        month, day, year = match.groups()
    else:
        return None, None
    found = _real_date(year, MONTHS.get(month[:3].lower(), 0), day)
    return found, found


def _real_date(year, month, day):
    year = int(year)
    if year < 100:
        year += 2000
    try:
        return date(year, int(month), int(day))
    except ValueError:
        return None


# Numbers

AMOUNT = re.compile(r"(\D*?)([.,]?\d(?:[\d., ']*\d)?)(\D*)$")
DOT_NUMBER = re.compile(r"(?:\d*|[1-9]\d{0,2}(?:,\d{3})+)(?:\.\d+)?$")
COMMA_NUMBER = re.compile(r"(?:\d*|[1-9]\d{0,2}(?:\.\d{3})+)(?:,\d+)?$")
NOT_CURRENCY = re.compile(r"[#%/!?:;=*]")      # such as the marks around 0 in #DIV/0!
SPACED_NUMBER = re.compile(r"\d{1,3}(?:[ ']\d{3})+(?:[.,]\d+)?$")


def number_readings(value):
    """Returns the number read with a decimal dot and with a decimal comma, and any currency marks.

    A reading that isn't a number is None. The marks are a tuple such as ("$",) or ("EUR",).
    """
    if isinstance(value, bool) or isinstance(value, (date, datetime)):
        return None, None, ()
    if isinstance(value, (int, float)):
        number = Decimal(str(value))
        return (number, number, ()) if number.is_finite() else (None, None, ())
    return _text_number_readings(as_text(value))


@lru_cache(maxsize=100_000)
def _text_number_readings(text):
    match = AMOUNT.match(text)
    if not match:
        return None, None, ()
    before, digits, after = match.groups()

    in_brackets = "(" in before and ")" in after
    negative = in_brackets or "-" in before or "-" in after
    marks = tuple(mark for mark in (_currency_mark(before), _currency_mark(after)) if mark)

    if any(NOT_CURRENCY.search(mark) for mark in marks):
        return None, None, ()

    if " " in digits or "'" in digits:
        if not SPACED_NUMBER.match(digits):
            return None, None, marks
        digits = digits.replace(" ", "").replace("'", "")
        # The gaps mark the thousands, so a dot or comma here is always the decimal mark.
        with_dot = None if "," in digits else Decimal(digits)
        with_comma = None if "." in digits else Decimal(digits.replace(",", "."))
    else:
        with_dot = Decimal(digits.replace(",", "")) if DOT_NUMBER.match(digits) else None
        with_comma = Decimal(digits.replace(".", "").replace(",", ".")) if COMMA_NUMBER.match(digits) else None

    if negative:
        with_dot = None if with_dot is None else -with_dot
        with_comma = None if with_comma is None else -with_comma
    return with_dot, with_comma, marks


@lru_cache(maxsize=1_000)
def _currency_mark(text):
    return re.sub(r"[\s()+.-]", "", text).upper()
