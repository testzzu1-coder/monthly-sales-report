"""Loads and checks settings.toml."""

import re
import tomllib
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from fnmatch import fnmatch
from functools import lru_cache
from pathlib import Path

from .values import COMMA, DAY_FIRST, DOT, MONTH_FIRST

LEAVE_OUT = "leave-out"
DATE_ORDERS = (DAY_FIRST, MONTH_FIRST, LEAVE_OUT)
DECIMAL_MARKS = (DOT, COMMA, LEAVE_OUT)
FIELDS = ("date", "product", "amount", "quantity", "unit_price", "order_id", "currency", "type")
TYPE_GROUPS = ("sale", "refund", "leave_out")


class SettingsError(Exception):
    pass


@dataclass
class Settings:
    title: str = "Monthly sales report"
    date_order: str = MONTH_FIRST
    decimal_mark: str = DOT
    earliest_date: date = date(2015, 1, 1)
    allow_future_dates: bool = False
    report_currency: str = "USD"
    default_currency: str = "USD"
    symbols: dict = field(default_factory=lambda: {"$": "USD", "€": "EUR", "£": "GBP"})
    rates: dict = field(default_factory=dict)
    columns: dict = field(default_factory=dict)      # field -> list of tidy column names
    types: dict = field(default_factory=dict)        # tidy word -> "sale", "refund" or "leave_out"
    products: dict = field(default_factory=dict)     # product key -> name in the report
    files: list = field(default_factory=list)

    def for_file(self, name):
        """The settings that apply to one file, for example {"currency": "GBP"}."""
        chosen = {}
        for entry in self.files:
            if fnmatch(name.lower(), entry["name"].lower()):
                chosen.update(entry)
        return chosen


@lru_cache(maxsize=10_000)
def tidy(text):
    """Makes names comparable: "Order_Date " and "order date" give the same result."""
    return re.sub(r"[\W_]+", " ", str(text)).strip().casefold()


def product_key(name):
    return " ".join(name.split()).casefold()


def load_settings(path):
    path = Path(path)
    try:
        # utf-8-sig, because Notepad can add a marker at the start of the file.
        data = tomllib.loads(path.read_text(encoding="utf-8-sig"), parse_float=Decimal)
    except FileNotFoundError:
        raise SettingsError(f"The settings file {path} doesn't exist.") from None
    except (tomllib.TOMLDecodeError, UnicodeDecodeError) as error:
        raise SettingsError(f"The settings file {path} has a mistake in it: {error}") from None
    except OSError as error:
        raise SettingsError(f"The settings file {path} couldn't be opened: {error.strerror}.") from None
    try:
        return build_settings(data)
    except SettingsError as error:
        raise SettingsError(f"{path}: {error}") from None


def build_settings(data):
    _known_names("the file", data, {"report", "currency", "columns", "types", "products", "file"})
    report = _section(data, "report")
    currency = _section(data, "currency")
    columns = _section(data, "columns")
    types = _section(data, "types")
    _known_names("[report]", report, {"title", "date_order", "decimal_mark", "earliest_date", "allow_future_dates"})
    _known_names("[currency]", currency, {"report", "default", "symbols", "rates"})
    _known_names("[columns]", columns, FIELDS)
    _known_names("[types]", types, TYPE_GROUPS)

    settings = Settings()
    settings.title = str(report.get("title", settings.title))
    settings.date_order = _one_of("date_order", report.get("date_order", settings.date_order), DATE_ORDERS)
    settings.decimal_mark = _one_of("decimal_mark", report.get("decimal_mark", settings.decimal_mark), DECIMAL_MARKS)
    settings.earliest_date = report.get("earliest_date", settings.earliest_date)
    if not isinstance(settings.earliest_date, date) or isinstance(settings.earliest_date, datetime):
        raise SettingsError("earliest_date must be a date without quotes, such as 2015-01-01.")
    settings.allow_future_dates = report.get("allow_future_dates", False)
    if not isinstance(settings.allow_future_dates, bool):
        raise SettingsError("allow_future_dates must be true or false.")

    settings.report_currency = _currency_code(currency.get("report", settings.report_currency))
    settings.default_currency = _currency_code(currency.get("default", settings.report_currency))
    for symbol, code in _section(currency, "symbols").items():
        settings.symbols[symbol.upper()] = _currency_code(code)
    for code, rate in _section(currency, "rates").items():
        if isinstance(rate, bool) or not isinstance(rate, (int, Decimal)) or not Decimal(rate).is_finite() or rate <= 0:
            raise SettingsError(f"The rate for {code} must be a number above zero.")
        settings.rates[_currency_code(code)] = Decimal(rate)
    if settings.rates.setdefault(settings.report_currency, Decimal(1)) != 1:
        raise SettingsError(f"The rate for {settings.report_currency} must be 1, because it's the report currency.")

    settings.columns = {name: [tidy(text) for text in _word_list(name, columns.get(name, []))] for name in FIELDS}
    if not settings.columns["date"] or not settings.columns["product"]:
        raise SettingsError("[columns] needs at least one name for date and one for product.")
    if not settings.columns["amount"] and not (settings.columns["unit_price"] and settings.columns["quantity"]):
        raise SettingsError("[columns] needs names for amount, or for both unit_price and quantity.")

    settings.types = {tidy(word): group for group in TYPE_GROUPS for word in _word_list(group, types.get(group, []))}
    settings.products = {product_key(name): str(shown) for name, shown in _section(data, "products").items()}

    files = data.get("file", [])
    if not isinstance(files, list):
        raise SettingsError("Write [[file]] with two brackets on each side.")
    for entry in files:
        _known_names("[[file]]", entry, {"name", "currency", "date_order", "decimal_mark"})
        if not isinstance(entry.get("name"), str):
            raise SettingsError("Each [[file]] needs a name.")
        checked = {"name": entry["name"]}
        if "currency" in entry:
            checked["currency"] = _currency_code(entry["currency"])
        if "date_order" in entry:
            checked["date_order"] = _one_of("date_order", entry["date_order"], DATE_ORDERS)
        if "decimal_mark" in entry:
            checked["decimal_mark"] = _one_of("decimal_mark", entry["decimal_mark"], DECIMAL_MARKS)
        settings.files.append(checked)
    return settings


def _section(data, name):
    section = data.get(name, {})
    if not isinstance(section, dict):
        raise SettingsError(f"{name} must be a section with its own lines.")
    return section


def _known_names(place, section, allowed):
    for name in section:
        if name not in allowed:
            raise SettingsError(f'"{name}" isn\'t a setting in {place}. Use one of: {", ".join(sorted(allowed))}.')


def _one_of(name, value, allowed):
    if value not in allowed:
        raise SettingsError(f'{name} is "{value}", but it must be one of: {", ".join(allowed)}.')
    return value


def _currency_code(value):
    code = str(value).strip().upper()
    if not re.fullmatch("[A-Z]{3}", code):
        raise SettingsError(f'"{value}" isn\'t a three-letter currency code such as USD.')
    return code


def _word_list(name, value):
    if not isinstance(value, list) or not all(isinstance(word, str) for word in value):
        raise SettingsError(f'{name} must be a list of words, such as ["one", "two"].')
    return value
