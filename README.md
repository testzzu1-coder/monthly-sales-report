# Monthly Sales Report

A command-line tool that turns a folder of messy sales exports into one Excel report. The files can have different column names, date formats, currencies and decimal marks, and they can overlap.

![Summary sheet made from the sample data](screenshot.png)

## Features
- Reads `.csv` and `.xlsx` files, including every visible sheet, and finds the heading row by itself
- Merges files that name their columns differently, using a list you can edit
- Removes orders that appear in more than one export
- Counts refunds, whether they're written as `-12.50`, `(12.50)` or a row marked "Refund"
- Converts currencies with the rates you set
- Lists every row it couldn't use, with the file, the row number and the reason
- Never changes the exports, and refuses to save the report in the same folder

The report has a summary with two charts, a table by month and product, the rows to check, notes on how each file was read, and all cleaned sales.

## Try it
You need Python 3.11 or newer.

```
pip install -r requirements.txt
python -m sales_report sample_data -o my_report.xlsx
```

`sample_data` holds exports from an invented shop with 2,486 rows, mistakes included. One file is empty on purpose, so the tool reports it and ends with exit code 1. `sample_report.xlsx` is the result.

For your own files, edit `settings.toml` first. It holds the column names, exchange rates and product names. The rates in it are only examples.

## Unclear dates and amounts
`03/04/2026` can be 3 April or 4 March, and `1,234` can be a thousand or a little over one. The tool reads the whole file first. One clear value, such as `25/04/2026`, settles the rest.

If nothing settles it, the default in the settings is used and the report says so. If a file mixes both styles, only the unclear rows are left out and listed.

Orders are matched by order number. Without one, identical rows are kept, because two customers can buy the same thing on the same day. If they come from different files, they're listed for you to check.

## Testing
- 64 of 64 tests pass. They cover decimal commas, day and month order, refunds, duplicates across files, empty and damaged files, and a file with 150,000 rows
- The sample report matches totals that were added up before the messy files were made: 131,506.79 USD, for every month and product
- A separate script adds up the finished report again in SQLite, without the cleaning code, and gets the same totals
- Excel recalculated all 61 formulas in the summary sheets with no errors and the same net sales, refunds and units

```
python -m unittest
python tools/check_totals.py sample_report.xlsx --expected tests/sample_totals.json
```

## Performance
One CSV file with a million rows took 2 minutes 18 seconds and about 660 MB of memory on a laptop with an Intel i7-13620H that was busy with other work. The total was correct. The sample data takes about 4 seconds. Run `python tools/benchmark.py` to time it on your computer.

## Limits
- Each currency has one rate for the whole report
- Month names in dates must be in English
- Older `.xls` files need to be saved as `.xlsx` first
- Above 100,000 sales, the cleaned rows go to a CSV file next to the report

**Case study:** [A folder of messy exports, one report you can trust](https://testzzu1-coder.github.io/work/sales-report.html)
