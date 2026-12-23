"""Command line: python -m sales_report FOLDER -o REPORT.xlsx"""

import argparse
import csv
import os
import sys
import tempfile
from pathlib import Path

from .cleaning import COUNTED, Cleaner
from .readers import find_files
from .settings import SettingsError, load_settings
from .values import count
from .workbook import SALES_HEADINGS, Report, sales_cells

SHEET_LIMIT = 100_000       # more sales than this go to a CSV file next to the report
DEFAULT_SETTINGS = Path(__file__).resolve().parent.parent / "settings.toml"

DONE, SOME_FILES_FAILED, NO_REPORT = 0, 1, 2


class ReportError(Exception):
    """A problem that stops the run, written for the person at the keyboard."""


def make_report(folder, output, settings, replace=False, today=None, sheet_limit=SHEET_LIMIT):
    """Reads every export in the folder, writes the report and returns the result."""
    folder, output = Path(folder), Path(output)
    rows_file = output.with_name(output.stem + "_rows.csv")
    _check_paths(folder, output, rows_file, replace)

    readable, unsupported = find_files(folder)
    if not readable:
        hint = " Save the old Excel files as .xlsx first." if unsupported else ""
        raise ReportError(f"There are no .csv or .xlsx files in {folder}.{hint}")

    cleaner = Cleaner(settings, today)
    # Everything is written to a temporary folder first, so a failed run never leaves half a report.
    with tempfile.TemporaryDirectory(prefix=".sales_report_", dir=output.parent) as work:
        work = Path(work)
        sales = _collect((sale for path in readable for sale in cleaner.clean_file(path)), cleaner.result,
                         work / "rows.csv", sheet_limit)
        for path in unsupported:
            cleaner.add_unsupported(path)
        if not cleaner.result.rows_used:
            raise ReportError("No usable sales were found.\n" + "\n".join(describe(cleaner.result)))
        Report(work / "report.xlsx", cleaner.result, settings, sales, rows_file if sales is None else None).write()
        _move(work / "report.xlsx", output)
        if sales is None:
            _move(work / "rows.csv", rows_file)
    return cleaner.result


def _check_paths(folder, output, rows_file, replace):
    if not folder.exists():
        raise ReportError(f"The folder {folder} doesn't exist.")
    if not folder.is_dir():
        raise ReportError(f"{folder} is a file. Give the folder that contains the exports.")
    if output.suffix.lower() != ".xlsx":
        raise ReportError(f"The report name must end in .xlsx, but it is {output.name}.")
    if not output.parent.is_dir():
        raise ReportError(f"The folder {output.parent} doesn't exist, so the report can't be saved there.")
    if folder.resolve() in output.resolve().parents:
        raise ReportError("Save the report outside the folder with the exports, so it's never mixed up with them.")
    for path in (output, rows_file):
        if path.exists() and not replace:
            raise ReportError(f"{path} already exists. Choose another name, or add --replace to write over it.")


def _collect(sales, result, spill_path, limit):
    """Returns the sales as a list, or writes them to a CSV file and returns None if there are too many."""
    kept = []
    for sale in sales:
        kept.append(sale)
        if len(kept) > limit:
            break
    else:
        return kept
    with open(spill_path, "w", encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file)
        writer.writerow(SALES_HEADINGS)
        writer.writerows(sales_cells(sale, result.product_names) for sale in kept)
        kept.clear()
        writer.writerows(sales_cells(sale, result.product_names) for sale in sales)
    return None


def _move(source, target):
    try:
        os.replace(source, target)
    except PermissionError:
        raise ReportError(f"{target} couldn't be saved. If it's open in Excel, close it and try again.") from None


def describe(result):
    """The lines printed after a run."""
    lines = [f"{count(result.rows_read, 'row')} in {count(len({table.file for table in result.tables}), 'file')}"]
    width = max(len(table.file) + (len(table.sheet) + 3 if table.sheet else 0) for table in result.tables)
    for table in result.tables:
        name = f"{table.file} [{table.sheet}]" if table.sheet else table.file
        if not table.columns:
            lines.append(f"  {name:<{width}}  not read")
        else:
            lines.append(f"  {name:<{width}}  {table.used:>9,} counted  {table.left_out:>7,} left out")
        lines.extend(f"      {note}" for note in table.notes)
    to_check = sum(rows for (kind, _), rows in result.problems.items() if kind == COUNTED)
    if to_check:
        lines.append(f"Counted, but may need a look: {count(to_check, 'row')}")
    return lines


def build_parser():
    parser = argparse.ArgumentParser(
        prog="python -m sales_report",
        description="Cleans and merges the CSV and XLSX sales exports in a folder and writes one Excel report.",
        epilog="Exit codes: 0 the report is complete, 1 the report was made but some files couldn't be read, "
               "2 no report was made. Your exports are never changed.")
    parser.add_argument("folder", type=Path, help="folder with the exports")
    parser.add_argument("-o", "--output", type=Path, default=Path("sales_report.xlsx"),
                        help="name of the report (default: sales_report.xlsx in the current folder)")
    parser.add_argument("-s", "--settings", type=Path, default=DEFAULT_SETTINGS,
                        help="settings file with column names and exchange rates (default: settings.toml)")
    parser.add_argument("--replace", action="store_true", help="write over an earlier report with the same name")
    return parser


def main(arguments=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")    # file names can contain letters the console can't show
    options = build_parser().parse_args(arguments)
    try:
        settings = load_settings(options.settings)
        result = make_report(options.folder, options.output, settings, options.replace)
    except (ReportError, SettingsError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return NO_REPORT
    except OSError as error:
        print(f"Error: {error.strerror or error} {error.filename or ''}".rstrip(), file=sys.stderr)
        return NO_REPORT
    print("\n".join(describe(result)))
    print(f"Net sales: {result.net:,.2f} {settings.report_currency}")
    print(f"Report: {options.output}")
    return SOME_FILES_FAILED if any(table.failed for table in result.tables) else DONE


if __name__ == "__main__":
    sys.exit(main())
