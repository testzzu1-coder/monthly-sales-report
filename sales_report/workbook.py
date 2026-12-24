"""Writes the Excel report. Totals are formulas, stored with their values so any viewer shows them."""

from collections import defaultdict
from datetime import datetime
from decimal import Decimal

import xlsxwriter
from xlsxwriter.utility import xl_range, xl_rowcol_to_cell

from .cleaning import DUPLICATE, LEFT_OUT
from .values import count

INK, ACCENT, SECOND = "#1F2A37", "#0F6E6E", "#C9783A"
MUTED, LINE, SHADE = "#5B6673", "#D5DBE1", "#F1F5F6"
WHOLE = "#,##0"
MONEY = "#,##0.00"
TOP_PRODUCTS = 10
CELL_TEXT_LIMIT = 1_000


class Report:
    def __init__(self, path, result, settings, sales, rows_file=None):
        """`sales` is the list for the sales sheet, or None when they were saved to `rows_file` instead."""
        self.result, self.settings, self.sales, self.rows_file = result, settings, sales, rows_file
        self.currency = settings.report_currency
        self.months = result.months
        self.book = xlsxwriter.Workbook(str(path), {"strings_to_formulas": False, "strings_to_urls": False})
        self.book.set_calc_mode("auto")
        self._formats = {}

        self.by_month = defaultdict(lambda: [Decimal(0), Decimal(0), Decimal(0)])
        self.by_product = defaultdict(lambda: [Decimal(0), Decimal(0)])
        for (month, key), cell in result.totals.items():
            for total, value in enumerate((cell.sales, cell.refunds, cell.units)):
                self.by_month[month][total] += value
            self.by_product[key][0] += cell.net
            self.by_product[key][1] += cell.units
        # Shops that sell by weight need decimals, the others don't.
        whole = all(cell.units == int(cell.units) for cell in result.totals.values())
        self.units_format = WHOLE if whole else "#,##0.0##"
        self.products = sorted(self.by_product, key=lambda key: (-self.by_product[key][0], key))

    def write(self):
        summary = self.book.add_worksheet("Summary")
        grid = self.book.add_worksheet("Month by product")
        check = self.book.add_worksheet("Rows to check")
        files = self.book.add_worksheet("Files")
        self._write_grid(grid)
        self._write_check(check)
        self._write_files(files)
        if self.sales is not None:
            self._write_sales(self.book.add_worksheet("Sales"))
        self._write_summary(summary)
        self.book.close()

    def style(self, **options):
        """Returns a cell format, made once and reused."""
        key = tuple(sorted(options.items()))
        if key not in self._formats:
            self._formats[key] = self.book.add_format(
                {"font_name": "Calibri", "font_size": 11, "font_color": INK, "valign": "vcenter"} | options)
        return self._formats[key]

    def heading(self, align="left", **options):
        return self.style(bold=True, font_color="#FFFFFF", bg_color=ACCENT, align=align, **options)

    def body(self, **options):
        return self.style(bottom=1, bottom_color=LINE, **options)

    def total(self, **options):
        return self.style(bold=True, top=1, top_color=INK, bg_color=SHADE, **options)

    def _start_sheet(self, sheet, title, note, widths):
        sheet.hide_gridlines(2)
        sheet.set_default_row(18)
        for column, width in enumerate(widths):
            sheet.set_column(column, column, width, self.style())
        sheet.set_row(0, 30)
        sheet.write_string(0, 0, title, self.style(bold=True, font_size=18))
        sheet.write_string(1, 0, note, self.style(font_color=MUTED))
        sheet.set_landscape()
        sheet.set_paper(9)
        sheet.fit_to_pages(1, 0)
        sheet.set_footer("&L&A&RPage &P of &N")

    def _sum(self, sheet, row, column, cells, value, cell_format):
        sheet.write_formula(row, column, f"=SUM({cells})", cell_format, float(value))

    # Summary

    def _write_summary(self, sheet):
        result = self.result
        period = _period(self.months)
        self._start_sheet(sheet, self.settings.title, f"{period}. All amounts in {self.currency}.",
                          [22, 15, 15, 15, 11, 12, 3] + [10.5] * 7)

        table = 8
        last = table + len(self.months)
        cards = [
            ("Net sales", f"=D{last + 2}", result.net, MONEY),
            ("Refunds", f"=C{last + 2}", sum((c.refunds for c in result.totals.values()), Decimal(0)), MONEY),
            ("Units sold", f"=E{last + 2}", sum((c.units for c in result.totals.values()), Decimal(0)), self.units_format),
            ("Rows counted", None, result.rows_used, WHOLE),
            ("Rows left out", None, result.rows_left_out, WHOLE),
        ]
        sheet.set_row(3, 22)
        sheet.set_row(4, 30)
        sheet.set_row(5, 24)
        # The cards sit above the table and the charts, on pairs of columns where those are narrow.
        for (label, formula, value, number), columns in zip(cards, [(0, 0), (1, 2), (3, 4), (7, 9), (10, 13)]):
            top = self.style(font_color=MUTED, bg_color=SHADE, align="left", indent=1)
            big = self.style(bold=True, font_size=17, font_color=ACCENT, bg_color=SHADE, align="left", indent=1,
                             num_format=number)
            for column in range(columns[0], columns[1] + 1):
                sheet.write_blank(3, column, None, top)
                sheet.write_blank(4, column, None, big)
            if columns[0] != columns[1]:
                sheet.merge_range(3, columns[0], 3, columns[1], "", top)
                sheet.merge_range(4, columns[0], 4, columns[1], "", big)
            sheet.write_string(3, columns[0], label, top)
            if formula:
                sheet.write_formula(4, columns[0], formula, big, float(value))
            else:
                sheet.write_number(4, columns[0], value, big)

        link = self.style(font_color=ACCENT, underline=1)
        if result.problems:
            duplicates = result.problems[LEFT_OUT, DUPLICATE]
            counted = sum(result.problems.values()) - result.rows_left_out
            parts = [f"{count(duplicates, 'duplicate')} removed" if duplicates else "",
                     f"{count(result.rows_left_out - duplicates, 'other row')} left out",
                     f"{count(counted, 'counted row')} to check" if counted else ""]
            sheet.write_url(5, 0, "internal:'Rows to check'!A1", link,
                            f"{', '.join(part for part in parts if part)}. See the list with reasons.")

        for column, name in enumerate(["Month", "Sales", "Refunds", "Net sales", "Units", "Change"]):
            sheet.write_string(table, column, name, self.heading("left" if column == 0 else "right"))
        money, units = self.body(num_format=MONEY), self.body(num_format=self.units_format)
        change = self.body(num_format="+0.0%;-0.0%;0.0%", align="right")
        previous = None
        for row, month in enumerate(self.months, start=table + 1):
            sold, refunds, quantity = self.by_month[month]
            net = sold + refunds
            sheet.write_datetime(row, 0, _midnight(month), self.body(num_format="mmmm yyyy", align="left"))
            sheet.write_number(row, 1, float(sold), money)
            sheet.write_number(row, 2, float(refunds), money)
            sheet.write_formula(row, 3, f"=B{row + 1}+C{row + 1}", money, float(net))
            sheet.write_number(row, 4, float(quantity), units)
            if previous is None:
                sheet.write_blank(row, 5, None, change)
            else:
                value = float((net - previous) / previous) if previous > 0 else ""
                sheet.write_formula(row, 5, f'=IF(D{row}>0,(D{row + 1}-D{row})/D{row},"")', change, value)
            previous = net
        row = last + 1
        sheet.write_string(row, 0, "Total", self.total())
        for column in range(1, 5):
            value = sum((total[part] for total in self.by_month.values() for part in _parts(column)), Decimal(0))
            number = self.units_format if column == 4 else MONEY
            self._sum(sheet, row, column, xl_range(table + 1, column, last, column), value,
                      self.total(num_format=number))
        sheet.write_blank(row, 5, None, self.total())

        # Room for at least a normal chart, however short the month table is.
        products = max(row + 3, table + 14)
        self._column_chart(sheet, table, last)
        self._write_top_products(sheet, products)
        sheet.print_area(0, 0, products + 13, 13)
        sheet.fit_to_pages(1, 1)

    def _column_chart(self, sheet, table, last):
        chart = self.book.add_chart({"type": "column"})
        chart.add_series({
            "name": "Net sales",
            "categories": ["Summary", table + 1, 0, last, 0],
            "values": ["Summary", table + 1, 3, last, 3],
            "fill": {"color": ACCENT}, "gap": 55,
        })
        self._finish_chart(chart, f"Net sales by month ({self.currency})")
        chart.set_x_axis({"text_axis": True, "num_format": "mmm yy", "label_position": "low",
                          "num_font": {"color": MUTED, "size": 9}, "line": {"color": LINE}, "major_tick_mark": "none"})
        chart.set_y_axis({"num_format": "#,##0", "num_font": {"color": MUTED, "size": 9}, "line": {"none": True},
                          "major_gridlines": {"visible": True, "line": {"color": LINE, "width": 0.5}}})
        chart.set_size({"width": 546, "height": 288})
        sheet.insert_chart(table, 7, chart, {"description": "Column chart of net sales by month"})

    def _write_top_products(self, sheet, top):
        shown = self.products[:TOP_PRODUCTS]
        for column, name in enumerate(["Best products", "Net sales", "Share", "Units"]):
            sheet.write_string(top, column, name, self.heading("left" if column == 0 else "right"))
        grid_total = f"'Month by product'!{xl_rowcol_to_cell(4 + len(self.products), len(self.months) + 1)}"
        net_total = self.result.net
        for row, key in enumerate(shown, start=top + 1):
            net, quantity = self.by_product[key]
            source = f"='Month by product'!{xl_rowcol_to_cell(row - top + 3, len(self.months) + 1)}"
            sheet.write_string(row, 0, _clean(self.result.product_names[key]), self.body())
            sheet.write_formula(row, 1, source, self.body(num_format=MONEY), float(net))
            sheet.write_formula(row, 2, f'=IF({grid_total}>0,B{row + 1}/{grid_total},"")',
                                self.body(num_format="0.0%", align="right"),
                                float(net / net_total) if net_total > 0 else "")
            sheet.write_number(row, 3, float(quantity), self.body(num_format=self.units_format))
        if len(self.products) > len(shown):
            sheet.write_string(top + len(shown) + 1, 0,
                               f"{len(self.products) - len(shown):,} more on the sheet Month by product",
                               self.style(font_color=MUTED))

        chart = self.book.add_chart({"type": "bar"})
        chart.add_series({
            "name": "Net sales",
            "categories": ["Summary", top + 1, 0, top + len(shown), 0],
            "values": ["Summary", top + 1, 1, top + len(shown), 1],
            "fill": {"color": SECOND}, "gap": 45,
            "data_labels": {"value": True, "num_format": "#,##0", "font": {"color": INK, "size": 9}},
        })
        self._finish_chart(chart, f"Net sales by product ({self.currency})")
        chart.set_y_axis({"reverse": True, "num_font": {"color": INK, "size": 9}, "line": {"color": LINE},
                          "major_tick_mark": "none", "label_position": "low"})
        chart.set_x_axis({"visible": False, "major_gridlines": {"visible": False}})
        chart.set_size({"width": 546, "height": 288})
        sheet.insert_chart(top, 7, chart, {"description": "Bar chart of net sales by product"})

    @staticmethod
    def _finish_chart(chart, title):
        chart.set_title({"name": title, "overlay": False, "layout": {"x": 0.02, "y": 0.03},
                         "name_font": {"size": 12, "bold": True, "color": INK}})
        chart.set_legend({"none": True})
        chart.set_chartarea({"border": {"color": LINE}})

    # Month by product

    def _write_grid(self, sheet):
        months, products = self.months, self.products
        self._start_sheet(sheet, "Net sales by month and product", f"Sales minus refunds, in {self.currency}.",
                          [30] + [13] * len(months) + [15])
        sheet.write_string(3, 0, "Product", self.heading())
        for column, month in enumerate(months, start=1):
            sheet.write_datetime(3, column, _midnight(month),
                                 self.heading("right", num_format="mmm yyyy"))
        total_column = len(months) + 1
        sheet.write_string(3, total_column, "Total", self.heading("right"))

        money = self.body(num_format=MONEY)
        strong = self.body(num_format=MONEY, bold=True)
        for row, key in enumerate(products, start=4):
            sheet.write_string(row, 0, _clean(self.result.product_names[key]), self.body())
            for column, month in enumerate(months, start=1):
                cell = self.result.totals.get((month, key))
                sheet.write_number(row, column, float(cell.net) if cell else 0, money)
            self._sum(sheet, row, total_column, xl_range(row, 1, row, total_column - 1), self.by_product[key][0], strong)

        row = 4 + len(products)
        total = self.total(num_format=MONEY)
        sheet.write_string(row, 0, "Total", self.total())
        for column, month in enumerate(months, start=1):
            sold, refunds, _ = self.by_month[month]
            self._sum(sheet, row, column, xl_range(4, column, row - 1, column), sold + refunds, total)
        self._sum(sheet, row, total_column, xl_range(row, 1, row, total_column - 1), self.result.net, total)
        sheet.freeze_panes(4, 1)
        sheet.repeat_rows(3)

    # Rows to check

    def _write_check(self, sheet):
        notes = self.result.notes
        self._start_sheet(sheet, "Rows to check", "", [22, 27, 58, 30, 14, 9, 80])
        total = sum(self.result.problems.values())
        message = f"Left out of the totals: {count(self.result.rows_left_out, 'row')}."
        counted = total - self.result.rows_left_out
        if counted:
            message += f" Counted, but may need a look: {count(counted, 'row')}."
        if total > len(notes):
            message += f" This list shows {len(notes):,} of them: the first {self.result.note_limit:,} for each problem."
        sheet.write_string(1, 0, message, self.style(font_color=MUTED))
        for column, name in enumerate(["Result", "Problem", "Details", "File", "Sheet", "Row", "What the row says"]):
            sheet.write_string(3, column, name, self.heading("right" if name == "Row" else "left"))
        sheet.write_string(3, 6, "What the row says", self.heading(indent=1))
        text = self.body()
        amber = self.body(font_color="#8A4B12", bold=True)
        # Rows that need a decision come first. Duplicates are usually the longest and least urgent part.
        ordered = sorted(notes, key=lambda note: (note.result == LEFT_OUT, note.problem == DUPLICATE))
        for row, note in enumerate(ordered, start=4):
            sheet.write_string(row, 0, note.result, text if note.result == LEFT_OUT else amber)
            values = [note.problem, note.details, note.file, note.sheet]
            for column, value in enumerate(values, start=1):
                sheet.write_string(row, column, _clean(value), text)
            sheet.write_number(row, 5, note.row, text)
            sheet.write_string(row, 6, _clean(note.contents), self.body(indent=1))
        if notes:
            sheet.autofilter(3, 0, 3 + len(notes), 6)
        sheet.freeze_panes(4, 0)
        sheet.repeat_rows(3)

    # Files

    def _write_files(self, sheet):
        self._start_sheet(sheet, "Files", "How each file was read. Check that the right columns were used.",
                          [30, 13, 10, 10, 10, 27, 23, 11, 62, 72])
        names = ["File", "Sheet", "Rows", "Counted", "Left out", "Date order", "Decimal mark", "Currency",
                 "Columns used", "Notes"]
        for column, name in enumerate(names):
            sheet.write_string(3, column, name, self.heading("right" if 2 <= column <= 4 else "left"))
        sheet.write_string(3, 5, "Date order", self.heading(indent=1))
        text = self.body(text_wrap=True, valign="top")
        number = self.body(num_format=WHOLE, valign="top")
        warning = self.body(text_wrap=True, valign="top", font_color="#8A4B12")
        for row, table in enumerate(self.result.tables, start=4):
            sheet.write_string(row, 0, _clean(table.file), text)
            sheet.write_string(row, 1, _clean(table.sheet), text)
            for column, value in enumerate((table.read, table.used, table.left_out), start=2):
                sheet.write_number(row, column, value, number)
            for column, value in enumerate((table.dates, table.decimals, table.currency, table.columns), start=5):
                sheet.write_string(row, column, _clean(value),
                                   self.body(text_wrap=True, valign="top", indent=1) if column == 5 else text)
            sheet.write_string(row, 9, _clean(" ".join(table.notes)), warning)
            lines = max(len(table.columns) // 58, sum(map(len, table.notes)) // 66, len(table.file) // 29) + 1
            sheet.set_row(row, 16 * lines + 2)
        row = 4 + len(self.result.tables)
        first, last = 5, row
        sheet.write_string(row, 0, "Total", self.total())
        sheet.write_blank(row, 1, None, self.total())
        for column, value in enumerate((self.result.rows_read, self.result.rows_used, self.result.rows_left_out), 2):
            self._sum(sheet, row, column, xl_range(first - 1, column, last - 1, column), value,
                      self.total(num_format=WHOLE))

        row += 3
        sheet.write_string(row, 0, "Reason", self.heading())
        sheet.write_string(row, 1, "Result", self.heading())
        sheet.write_string(row, 2, "Rows", self.heading("right"))
        for (result, problem), rows in sorted(self.result.problems.items(), key=lambda item: (-item[1], item[0])):
            row += 1
            sheet.write_string(row, 0, problem, self.body())
            sheet.write_string(row, 1, "Left out" if result == LEFT_OUT else "Counted", self.body())
            sheet.write_number(row, 2, rows, self.body(num_format=WHOLE))

        row += 3
        sheet.write_string(row, 0, "Exchange rates from the settings", self.heading())
        sheet.write_string(row, 1, self.currency, self.heading("right"))
        for code, rate in self.settings.rates.items():
            row += 1
            sheet.write_string(row, 0, f"1 {code}", self.body())
            sheet.write_number(row, 1, float(rate), self.body(num_format="0.0000##"))

        row += 2
        remarks = []
        if self.result.without_quantity:
            remarks.append(f"No quantity was given for {count(self.result.without_quantity, 'counted row')}, "
                           "so the totals for units are incomplete.")
        if self.rows_file:
            remarks.append(f"There are too many sales for a sheet, so they are in {self.rows_file.name}.")
        for remark in remarks:
            sheet.write_string(row, 0, remark, self.style())
            row += 1
        sheet.freeze_panes(4, 1)

    # Sales

    def _write_sales(self, sheet):
        self._start_sheet(sheet, "Sales", f"Every counted row after cleaning. The last amount is in {self.currency}.",
                          [12, 14, 30, 11, 14, 11, 16, 11, 30, 9])
        for column, name in enumerate(SALES_HEADINGS):
            title = f"Amount in {self.currency}" if name == "Converted" else name
            sheet.write_string(3, column, title, self.heading("right") if column in (3, 4, 6, 9) else self.heading(
                indent=int(column in (5, 7))))
        # No borders here: a plain style keeps a sheet with many rows quick to open.
        text, spaced, day = self.style(), self.style(indent=1), self.style(num_format="yyyy-mm-dd", align="left")
        money, units = self.style(num_format=MONEY), self.style(num_format=self.units_format)
        for row, sale in enumerate(sorted(self.sales, key=lambda sale: sale.date), start=4):
            sheet.write_datetime(row, 0, _midnight(sale.date), day)
            sheet.write_string(row, 1, _clean(sale.order_id), text)
            sheet.write_string(row, 2, _clean(self.result.product_names[sale.key]), text)
            if sale.quantity is not None:
                sheet.write_number(row, 3, float(sale.quantity), units)
            sheet.write_number(row, 4, float(sale.amount), money)
            sheet.write_string(row, 5, sale.currency, spaced)
            sheet.write_number(row, 6, float(sale.converted), money)
            sheet.write_string(row, 7, "Refund" if sale.is_refund else "Sale", spaced)
            sheet.write_string(row, 8, _clean(sale.file), text)
            sheet.write_number(row, 9, sale.row, text)
        if self.sales:
            sheet.autofilter(3, 0, 3 + len(self.sales), 9)
        sheet.freeze_panes(4, 0)
        sheet.repeat_rows(3)


SALES_HEADINGS = ["Date", "Order", "Product", "Quantity", "Amount", "Currency", "Converted", "Type", "File", "Row"]


def sales_cells(sale, names):
    """One sale as plain values, in the order of SALES_HEADINGS."""
    return [sale.date.isoformat(), _plain(sale.order_id), _plain(names[sale.key]), "" if sale.quantity is None else f"{sale.quantity:f}",
            f"{sale.amount:f}", sale.currency, f"{sale.converted:f}", "Refund" if sale.is_refund else "Sale",
            _plain(sale.file), sale.row]


def _plain(text):
    """Text for a CSV file. A leading apostrophe stops Excel from running a product name as a formula."""
    text = str(text or "")
    return "'" + text if text.lstrip().startswith(("=", "+", "-", "@")) or text.startswith(("\t", "\r")) else text


def _parts(column):
    """Which of sales, refunds and units a column of the month table adds up."""
    return {1: (0,), 2: (1,), 3: (0, 1), 4: (2,)}[column]


def _midnight(day):
    return datetime(day.year, day.month, day.day)


def _period(months):
    if not months:
        return "No usable sales"
    first, last = months[0], months[-1]
    if first == last:
        return f"{first:%B %Y}"
    return f"{first:%B} to {last:%B %Y}" if first.year == last.year else f"{first:%B %Y} to {last:%B %Y}"


def _clean(text):
    """Removes characters that Excel can't store and shortens very long text."""
    text = "".join(" " if character < " " else character for character in str(text))
    return text if len(text) <= CELL_TEXT_LIMIT else text[:CELL_TEXT_LIMIT - 3] + "..."
