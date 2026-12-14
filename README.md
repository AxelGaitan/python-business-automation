# Python Business Automation | Sales reconciliation

I built this portfolio demo to answer a common reporting question. If three branches send Excel exports with overlapping orders, which sales should count? The program produces a clean order ledger, a branch breakdown and a review queue. Everything runs locally.

![Example report](portfolio/cover.png)

## Run the included example

Use Python 3.10 or newer (tested with 3.12). From the extracted project directory on macOS or Linux:

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python ledger.py sample my-run --demo
python -m unittest -v
```

On Windows use `py -m venv .venv` and `.venv\Scripts\activate.bat` in Command Prompt, then the same Python commands. Prebuilt files are in example/. To regenerate synthetic sources, run demo.py from a directory without an existing sample/ folder.

## Inspect the results

The fixture has 68 nonblank records. 60 accepted orders total USD 13,078.40. Three repeat rows, two conflicting rows for X-19 and three invalid rows are excluded. The values are simulated, not client results.

* **sales.xlsx** — Branch totals, Orders and Exceptions. Filter the last sheet by Reason. Source and Row refer to the input workbook and original Excel row.
* **summary.pdf** — accepted sales, date range, branch comparison and counts by exclusion category. With more than five branches the PDF groups the remainder after the top four. Excel retains all names and totals.

## Use your own exports

Run `python ledger.py incoming run-001` with a new output directory outside incoming/. Use trusted .xlsx exports with one worksheet per file. Place exactly these four unique headers in row 1 in any order.

| Header | Contract |
| --- | --- |
| Order ID | Globally unique text ID, 1–48 ASCII letters, digits, underscores or hyphens. Case sensitive. |
| Date | Excel date or YYYY-MM-DD. Time of day is ignored. |
| Branch | Text, 1–40 characters. Use consistent spelling and case. |
| Amount USD | Positive USD sale up to 999999999, at most two decimals. Use numeric cells or ungrouped decimal text with a period. |

One row represents one complete order. Line items, refunds, multiple currencies and formulas require preprocessing. Empty rows and Excel lock files are ignored. Formula and error cells are quarantined. After trimming and validation, identical orders keep the first valid occurrence in filename and row order. Conflicting valid records with the same ID are all excluded. Invalid rows are reviewed separately and do not invalidate other valid rows. Only the first validation error is reported per row.

The program stops for unexpected schemas rather than publishing a partial report. Correct issues in the source, then rerun into a fresh output folder. It reads into memory and is intended for ordinary office exports. The PDF uses Latin fonts and may shorten long labels. Excel is the detailed record. Only publish the synthetic example.

## Implementation

Python, openpyxl, Decimal and ReportLab. No external service, API key or Excel installation is needed after setup. The tests cover duplicate and conflict policy, invalid amounts, reordered columns, formula safety, input and output safeguards, and end-to-end reconciliation.

Axel Gaitan · Independent portfolio project
