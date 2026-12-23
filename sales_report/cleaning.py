"""Cleans the rows of every file, removes duplicates and adds up the totals."""

import hashlib
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal

from .readers import CannotRead, Table, open_tables
from .settings import FIELDS, LEAVE_OUT, product_key, tidy
from .values import (COMMA, DAY_FIRST, DOLLARS, DOT, MONTH_FIRST, Unreadable, as_text, count, date_readings, is_blank,
                     number_readings)

CENT = Decimal("0.01")
TOTAL_LINE = re.compile(r"(?:grand |sub ?)?totals?\b|summe\b|gesamt", re.IGNORECASE)
LARGEST_AMOUNT = Decimal(10) ** 12

LEFT_OUT, COUNTED = "Left out", "Counted, please check"
DUPLICATE = "Duplicate"


@dataclass(slots=True)
class Sale:
    date: date
    order_id: str
    product: str
    key: str                    # the product name without differences in capitals and spaces
    quantity: Decimal | None
    amount: Decimal             # as written in the file
    currency: str
    converted: Decimal          # in the report currency
    is_refund: bool
    file: str
    row: int


@dataclass(slots=True)
class RowNote:
    """A row to list in the report, with the reason."""
    result: str
    problem: str
    details: str
    file: str
    sheet: str
    row: int
    contents: str


@dataclass
class TableSummary:
    file: str
    sheet: str = ""
    read: int = 0
    used: int = 0
    left_out: int = 0
    dates: str = ""
    decimals: str = ""
    currency: str = ""
    columns: str = ""
    notes: list = field(default_factory=list)
    failed: bool = False


@dataclass
class ProductMonth:
    sales: Decimal = Decimal(0)
    refunds: Decimal = Decimal(0)
    units: Decimal = Decimal(0)

    @property
    def net(self):
        return self.sales + self.refunds


class Result:
    """Everything the report needs. The list of rows stops at a limit for each problem, the totals never do."""

    def __init__(self, note_limit=10_000):
        self.note_limit = note_limit
        self.totals = defaultdict(ProductMonth)     # (first day of month, product key) -> amounts
        self.product_names = {}                     # product key -> name to show
        self.tables = []
        self.notes = []
        self.problems = Counter()                   # (result, problem) -> number of rows
        self.without_quantity = 0

    @property
    def rows_read(self):
        return sum(table.read for table in self.tables)

    @property
    def rows_used(self):
        return sum(table.used for table in self.tables)

    @property
    def rows_left_out(self):
        return sum(table.left_out for table in self.tables)

    @property
    def net(self):
        return sum((cell.net for cell in self.totals.values()), Decimal(0))

    @property
    def months(self):
        """Every month from first to last. Quiet months count too, unless the gap is years long."""
        found = sorted({month for month, _ in self.totals})
        if not found:
            return []
        months = [found[0]]
        while months[-1] < found[-1]:
            months.append((months[-1] + timedelta(days=32)).replace(day=1))
        return months if len(months) <= 60 else found

    def add_note(self, note):
        self.problems[note.result, note.problem] += 1
        if self.problems[note.result, note.problem] <= self.note_limit:
            self.notes.append(note)


class Cleaner:
    def __init__(self, settings, today=None, note_limit=10_000):
        self.settings = settings
        self.today = today or date.today()
        self.result = Result(note_limit)
        self._file_hashes = {}
        self._lines = {}            # full details of a sale -> (table number, row)
        self._orders = {}           # (order, product) -> (table number, row)
        self._products = {}         # name in a file -> (name in the report, key)
        self._places = []           # table number -> file and sheet name

    def clean_file(self, path):
        """Yields the usable sales of one file and records everything else in the result."""
        try:
            copy_of = self._same_contents(path)
            if copy_of:
                note = f"This is an exact copy of {copy_of}, so it wasn't counted again."
                self.result.tables.append(TableSummary(path.name, notes=[note]))
                return
            tables, notes = open_tables(path, self.settings)
        except CannotRead as error:
            self.result.tables.append(TableSummary(path.name, notes=[str(error)], failed=True))
            return
        except OSError as error:
            message = f"The file couldn't be opened: {error.strerror}. Close it in other programs and try again."
            self.result.tables.append(TableSummary(path.name, notes=[message], failed=True))
            return
        for position, table in enumerate(tables):
            summary = TableSummary(table.file, table.sheet, notes=notes if position == 0 else [])
            self.result.tables.append(summary)
            try:
                yield from self._clean_table(table, summary)
            except CannotRead as error:
                summary.failed = True
                summary.notes.append(f"Reading stopped early. {error}")

    def add_unsupported(self, path):
        note = f"{path.suffix} files aren't supported. Save it as .xlsx or .csv first."
        self.result.tables.append(TableSummary(path.name, notes=[note], failed=True))

    def _same_contents(self, path):
        with open(path, "rb") as file:
            digest = hashlib.file_digest(file, "sha256").digest()
        if path.stat().st_size == 0:
            return None
        first = self._file_hashes.setdefault(digest, path.name)
        return first if first != path.name else None

    def _clean_table(self, table, summary):
        self._places.append(table.place)
        style = TableStyle(table, self.settings)
        summary.dates, summary.decimals = style.date_note, style.decimal_note
        summary.columns = ", ".join(f"{name.replace('_', ' ')}: {table.headings[position]}"
                                    for name, position in table.columns.items())
        summary.notes.extend(style.warnings)
        currencies = set()

        for row, cells in table.rows():
            if all(map(is_blank, cells)):
                continue
            summary.read += 1
            try:
                sale = self._read_row(table, style, row, cells)
                self._check_duplicate(sale)
            except Unreadable as reason:
                summary.left_out += 1
                self.result.add_note(RowNote(LEFT_OUT, reason.problem, reason.details, table.file, table.sheet, row,
                                             _contents(cells)))
                continue
            warning = self._check_similar(sale)
            if warning:
                self.result.add_note(RowNote(COUNTED, *warning, table.file, table.sheet, row, _contents(cells)))
            summary.used += 1
            currencies.add(sale.currency)
            summary.currency = ", ".join(sorted(currencies))
            self._add_to_totals(sale)
            yield sale
        if style.assumed_currency:
            summary.notes.append(f"No currency was found for {count(style.assumed_currency, 'row')}. "
                                 f"The default in the settings, {style.currency}, was used.")

    def _read_row(self, table, style, row, cells):
        settings = self.settings
        width = len(table.headings)
        if len(cells) > width and not all(is_blank(extra) for extra in cells[width:]):
            raise Unreadable("Too many cells", "The row has more cells than the headings, so its values may have shifted")

        # Short rows are filled up. The extra None at the end stands for columns that the table doesn't have.
        cells = [*cells[:width], *[None] * (width - len(cells)), None]
        raw_date, raw_product, raw_amount, raw_quantity, raw_price, raw_order, raw_currency, raw_type = (
            cells[table.columns.get(name, width)] for name in FIELDS)

        date_text = as_text(raw_date)
        if date_text and date_text == table.headings[table.columns["date"]]:
            raise Unreadable("Repeated heading row")
        if TOTAL_LINE.match(date_text) or not date_text and any(TOTAL_LINE.match(as_text(value)) for value in cells):
            raise Unreadable("Total line, not a sale")
        if not date_text:
            raise Unreadable("Date is missing")
        sold_on = style.read_date(raw_date)
        if sold_on < settings.earliest_date:
            raise Unreadable("Date is too early", f"{sold_on:%d %B %Y} is before the earliest date in the settings")
        if sold_on > self.today and not settings.allow_future_dates:
            raise Unreadable("Date is in the future", f"{sold_on:%d %B %Y}")

        product, key = self._product(raw_product)
        if not product:
            raise Unreadable("Product is missing")

        group = "sale"
        kind = as_text(raw_type)
        if kind:
            group = settings.types.get(tidy(kind))
            if group is None:
                raise Unreadable("Unknown type", f'"{kind}" isn\'t in the [types] settings')
            if group == "leave_out":
                raise Unreadable("Not a finished sale", f'The type is "{kind}"')

        quantity = None
        if not is_blank(raw_quantity):
            quantity, marks = style.read_number(raw_quantity, "quantity")
            if marks:
                raise Unreadable("Quantity can't be read", f'"{as_text(raw_quantity)}" isn\'t a plain number')

        amount, marks = self._read_amount(style, raw_amount, raw_price, quantity)
        currency = style.pick_currency(marks, as_text(raw_currency).upper())
        rate = settings.rates.get(currency)
        if rate is None:
            raise Unreadable("No exchange rate", f"Add a rate for {currency} to the settings")
        if abs(amount) >= LARGEST_AMOUNT:
            raise Unreadable("Amount is too large", f"{amount:,f}")

        if amount > 0 and quantity is not None and quantity < 0 and group != "refund":
            raise Unreadable("Signs don't match", "The quantity is negative but the amount isn't")
        is_refund = group == "refund" or amount < 0
        if is_refund:
            amount = -abs(amount)
            quantity = None if quantity is None else -abs(quantity)
        converted = (amount * rate).quantize(CENT, ROUND_HALF_UP)

        order_id = as_text(raw_order).lstrip("#").strip()
        return Sale(sold_on, order_id, product, key, quantity, amount, currency, converted,
                    is_refund, table.place, row)

    def _product(self, value):
        if value not in self._products:
            name = " ".join(as_text(value).split())
            name = self.settings.products.get(product_key(name), name)
            self._products[value] = name, product_key(name)
        return self._products[value]

    @staticmethod
    def _read_amount(style, raw_amount, raw_price, quantity):
        if not is_blank(raw_amount):
            return style.read_number(raw_amount, "amount")
        if not is_blank(raw_price) and quantity is not None:
            price, marks = style.read_number(raw_price, "unit price")
            return price * abs(quantity) if price < 0 else price * quantity, marks
        raise Unreadable("Amount is missing")

    def _check_duplicate(self, sale):
        """With an order number, an identical line is a duplicate. Without one, it may be a second customer."""
        line = (sale.order_id.casefold(), sale.date.toordinal(), sale.key, sale.quantity, sale.amount, sale.currency)
        here = (len(self._places) - 1, sale.row)
        first = self._lines.setdefault(line, here)
        if first is not here and sale.order_id:
            raise Unreadable(DUPLICATE, f"Same as {self._name(first)}")
        self._first_line = first

    def _check_similar(self, sale):
        """Finds sales that are counted but that somebody should look at."""
        table = len(self._places) - 1
        if not sale.order_id:
            if self._first_line[0] != table:
                return "Possible duplicate", f"No order number, and the same details as {self._name(self._first_line)}"
            return None
        if sale.is_refund:
            return None
        first = self._orders.setdefault((sale.order_id.casefold(), sale.key), (table, sale.row))
        if first[0] != table:
            return "Order differs between files", f"Same order and product as {self._name(first)}, with other details"
        return None

    def _name(self, place):
        table, row = place
        return f"{self._places[table]}, row {row}"

    def _add_to_totals(self, sale):
        self.result.product_names.setdefault(sale.key, sale.product)
        total = self.result.totals[sale.date.replace(day=1), sale.key]
        if sale.is_refund:
            total.refunds += sale.converted
        else:
            total.sales += sale.converted
        if sale.quantity is None:
            self.result.without_quantity += 1
        else:
            total.units += sale.quantity


class TableStyle:
    """Works out how one table writes its dates and numbers.

    It looks at every row first. A cell that can only be read one way, such as 25/03/2026,
    shows how the unclear ones, such as 03/04/2026, must be read.
    """

    def __init__(self, table: Table, settings):
        own = settings.for_file(table.file)
        self.settings = settings
        self.warnings = []
        self.dollar_currency = settings.symbols["$"]
        named = table.heading_currency or own.get("currency")
        self.currency = named or settings.default_currency
        self.currency_is_named = bool(named)
        self.assumed_currency = 0       # rows that had to use the default currency
        if named in DOLLARS:
            self.dollar_currency = self.currency

        dates, decimals = Counter(), Counter()
        latest_real_day = 0         # highest day of the month among real Excel dates
        date_column = table.columns["date"]
        number_columns = [table.columns[name] for name in ("amount", "unit_price", "quantity") if name in table.columns]
        for _, cells in table.rows():
            if date_column < len(cells) and cells[date_column] is not None:
                value = cells[date_column]
                dates[_vote(*date_readings(value))] += 1
                if isinstance(value, date):
                    latest_real_day = max(latest_real_day, value.day)
            for column in number_columns:
                if column < len(cells) and isinstance(cells[column], str):
                    decimals[_vote(*number_readings(cells[column])[:2])] += 1

        self.day_first, self.date_note = self._decide(
            dates, own.get("date_order"), settings.date_order, (DAY_FIRST, MONTH_FIRST), "date order")
        self.dot, self.decimal_note = self._decide(
            decimals, own.get("decimal_mark"), settings.decimal_mark, (DOT, COMMA), "decimal mark")
        if 0 < latest_real_day <= 12 and dates["first"] + dates["second"]:
            self.warnings.append("Some dates are real Excel dates and others are text. Excel may have swapped day and "
                                 "month in the real ones when the file was opened, so compare a few with the source.")

    def _decide(self, votes, own_choice, default, names, subject):
        """Returns True for the first way, False for the second and None for "don't guess"."""
        def answer(choice):
            return None if choice == LEAVE_OUT else choice == names[0]

        def shown(choice):
            return {DOT: "dot", COMMA: "comma"}.get(choice, choice)

        if own_choice:
            return answer(own_choice), f"{shown(own_choice)} (set for this file)"
        if votes["first"] and votes["second"]:
            if votes["unclear"]:
                self.warnings.append(f"The file mixes two kinds of {subject}. Rows that could be read both ways "
                                     f"were left out ({count(votes['unclear'], 'cell')}).")
            return None, "mixed"
        if votes["first"] or votes["second"]:
            choice = names[0] if votes["first"] else names[1]
            return answer(choice), f"{shown(choice)} (shown by the data)"
        if votes["unclear"]:
            if default == LEAVE_OUT:
                return None, "unclear"
            self.warnings.append(f"Nothing in the file shows its {subject}. {count(votes['unclear'], 'cell')} could be "
                                 f"read both ways, so the default in the settings ({shown(default)}) was used. Please check.")
            return answer(default), f"{shown(default)} (assumed)"
        return answer(default), "clear in every row"

    def read_date(self, value):
        day_first, month_first = date_readings(value)
        if day_first == month_first or day_first is None or month_first is None:
            found = day_first or month_first
            if found is None:
                raise Unreadable("Date can't be read", f'"{as_text(value)}" isn\'t a date')
            return found
        if self.day_first is None:
            raise Unreadable("Date is unclear", f"{as_text(value)} could be {day_first:%d %B} or {month_first:%d %B}")
        return day_first if self.day_first else month_first

    def read_number(self, value, name):
        with_dot, with_comma, marks = number_readings(value)
        if with_dot == with_comma or with_dot is None or with_comma is None:
            found = with_comma if with_dot is None else with_dot
            if found is None:
                raise Unreadable(f"{name.capitalize()} can't be read", f'"{as_text(value)}" isn\'t a number')
            return found, marks
        if self.dot is None:
            raise Unreadable(f"{name.capitalize()} is unclear", f"{as_text(value)} could be {with_dot} or {with_comma}")
        return with_dot if self.dot else with_comma, marks

    def pick_currency(self, marks, column_text):
        """Combines the sign next to the amount, the currency column and the default for the file."""
        marks = {mark for mark in (*marks, column_text) if mark}
        if not marks:
            self.assumed_currency += not self.currency_is_named
            return self.currency
        codes = {self.settings.symbols.get(mark, mark) for mark in marks if mark != "$"}
        if "$" in marks:
            if not codes:
                return self.dollar_currency
            codes = codes if codes <= DOLLARS else codes | {self.dollar_currency}
        if len(codes) > 1:
            raise Unreadable("Two currencies", "The row names " + " and ".join(sorted(codes)))
        return codes.pop()


def _vote(first, second):
    if first == second:
        return "none" if first is None else "same"
    if second is None:
        return "first"
    if first is None:
        return "second"
    return "unclear"


def _contents(cells):
    return " | ".join(as_text(cell) for cell in cells)
