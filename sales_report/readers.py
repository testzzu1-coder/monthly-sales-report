"""Opens CSV and XLSX files and finds the table of sales inside. Files are only ever read."""

import codecs
import csv
import re
import zipfile
import zlib
from dataclasses import dataclass
from itertools import islice
from typing import Callable
from xml.etree.ElementTree import ParseError

from openpyxl import load_workbook

from .settings import tidy
from .values import as_text

CSV_TYPES = {".csv", ".txt", ".tsv"}
EXCEL_TYPES = {".xlsx", ".xlsm"}
OLD_TYPES = {".xls", ".ods", ".xlsb", ".numbers"}
HEADING_SEARCH_ROWS = 25

csv.field_size_limit(10_000_000)


class CannotRead(Exception):
    pass


@dataclass
class Table:
    file: str
    sheet: str                 # empty for CSV files
    columns: dict              # field -> position of its column
    headings: list             # every heading as written in the file
    heading_currency: str      # "EUR" when the amount column is called "Total (EUR)"
    rows: Callable             # gives (row number, cells) for each row under the headings

    @property
    def place(self):
        return f"{self.file}, sheet {self.sheet}" if self.sheet else self.file


def find_files(folder):
    """Splits the files in a folder into those to read and those in a format that isn't supported."""
    files = sorted((path for path in folder.iterdir() if path.is_file()), key=lambda path: path.name.lower())
    files = [path for path in files if not path.name.startswith(("~$", "."))]
    readable = [path for path in files if path.suffix.lower() in CSV_TYPES | EXCEL_TYPES]
    unsupported = [path for path in files if path.suffix.lower() in OLD_TYPES]
    return readable, unsupported


def open_tables(path, settings):
    """Returns the tables in a file and notes about any sheets that were skipped."""
    if path.stat().st_size == 0:
        raise CannotRead("The file is empty.")
    if path.suffix.lower() in EXCEL_TYPES:
        return _open_excel(path, settings)
    return [_open_csv(path, settings)], []


def _open_csv(path, settings):
    encoding = _find_encoding(path)
    best = None
    seen_any_text = False
    for delimiter in ",;\t|":
        with open(path, encoding=encoding, errors="replace", newline="") as file:
            rows = list(islice(_csv_rows(file, delimiter), HEADING_SEARCH_ROWS))
        seen_any_text = seen_any_text or any(any(cell.strip() for cell in cells) for _, cells in rows)
        found = find_headings(rows, settings)
        if found and (best is None or len(found.columns) > len(best[1].columns)):
            best = delimiter, found
    if best is None:
        raise CannotRead(_no_headings(settings) if seen_any_text else "The file is empty.")
    delimiter, found = best

    def rows():
        with open(path, encoding=encoding, errors="replace", newline="") as file:
            for number, cells in _csv_rows(file, delimiter):
                if number > found.row:
                    yield number, cells

    return Table(path.name, "", found.columns, found.headings, found.currency, rows)


def _csv_rows(file, delimiter):
    reader = csv.reader(file, delimiter=delimiter)
    line = 1
    try:
        for cells in reader:
            yield line, cells
            line = reader.line_num + 1
    except csv.Error as error:
        raise CannotRead(f"Line {line} is damaged: {error}.") from None


def _find_encoding(path):
    with open(path, "rb") as file:
        start = file.read(4)
        if start.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
            return "utf-16"
        file.seek(0)
        decoder = codecs.getincrementaldecoder("utf-8")()
        try:
            while block := file.read(1 << 20):
                decoder.decode(block)
            decoder.decode(b"", final=True)
        except UnicodeDecodeError:
            return "cp1252"  # what older Windows programs write
    return "utf-8-sig"


def _open_excel(path, settings):
    try:
        return _read_sheets(path, settings)
    except (zipfile.BadZipFile, zlib.error, ParseError, KeyError, ValueError, EOFError):
        raise CannotRead("This isn't a working Excel file. It may be damaged or protected by a password.") from None


def _read_sheets(path, settings):
    workbook = load_workbook(path, read_only=True, data_only=True)
    tables, notes = [], []
    try:
        for sheet in workbook.worksheets:
            if sheet.sheet_state != "visible":
                notes.append(f'Sheet "{sheet.title}" is hidden, so it wasn\'t read.')
                continue
            sheet.reset_dimensions()  # some programs save a wrong sheet size
            rows = [(number, cells) for number, cells in enumerate(sheet.iter_rows(values_only=True), start=1)
                    if any(cell is not None for cell in cells)]
            if not rows:
                continue
            found = find_headings(rows[:HEADING_SEARCH_ROWS], settings)
            if not found:
                notes.append(f'Sheet "{sheet.title}" was skipped. {_no_headings(settings)}')
                continue
            body = [row for row in rows if row[0] > found.row]
            tables.append(Table(path.name, sheet.title, found.columns, found.headings, found.currency,
                                lambda body=body: iter(body)))
    finally:
        workbook.close()
    if not tables:
        raise CannotRead(" ".join(notes) or "The file is empty.")
    return tables, notes


@dataclass
class Headings:
    row: int
    columns: dict
    headings: list
    currency: str


def find_headings(rows, settings):
    """Finds the first row that names a date, a product and an amount."""
    for number, cells in rows:
        names, currencies = [], []
        for cell in cells:
            name, currency = _split_heading(as_text(cell), settings)
            names.append(name)
            currencies.append(currency)
        columns = {}
        for field, accepted in settings.columns.items():
            position = next((names.index(name) for name in accepted if name in names), None)
            if position is not None:
                columns[field] = position
        has_amount = "amount" in columns or {"unit_price", "quantity"} <= columns.keys()
        if "date" in columns and "product" in columns and has_amount:
            money_column = columns.get("amount", columns.get("unit_price"))
            return Headings(number, columns, [as_text(cell) for cell in cells], currencies[money_column])
    return None


def _split_heading(text, settings):
    """Splits "Total (EUR)" into "total" and "EUR"."""
    if match := re.fullmatch(r"(.+?)\s*[(\[]\s*(\S{1,4})\s*[)\]]", text):
        mark = match[2]
        if mark.upper() in settings.symbols:
            return tidy(match[1]), settings.symbols[mark.upper()]
        if re.fullmatch("[A-Z]{3}", mark):
            return tidy(match[1]), mark
    elif match := re.fullmatch(r"(.+?)\s+(\S{1,4})", text):
        mark = match[2].upper()
        code = settings.symbols.get(mark) or (mark if mark in settings.rates else "")
        if code:
            return tidy(match[1]), code
    return tidy(text), ""


def _no_headings(settings):
    return ("No heading row with a date, a product and an amount was found. "
            "If the columns have other names, add them to the settings file.")
