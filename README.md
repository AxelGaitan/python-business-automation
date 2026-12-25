# Python Business Automation

Independent portfolio by Axel Gaitan. Two complementary tools for recurring Excel reporting workflows.

## Workbook Studio

A browser-based consolidation workspace that combines Excel snapshots, retains manual data by stable record ID, and archives records missing from a refresh.

### Browser edition

The static build reuses the same Python consolidation and validation functions through Pyodide (WebAssembly) in a dedicated Web Worker. No server-side workbook processing or sign-in is required. The first use downloads the pinned Python runtime and Excel libraries from public CDNs/package repositories; workbook payloads are processed in browser memory.

**[Live demo — Workbook Studio](https://axelgaitan.github.io/python-business-automation/)** · [Successful browser validation and deployment](https://github.com/AxelGaitan/python-business-automation/actions/runs/50880880109). First load requires network access to the pinned runtime and libraries.

To build and preview the site as a developer:

```sh
python build_web.py
python -m http.server 8000 --bind 127.0.0.1 --directory dist
```

Open http://127.0.0.1:8000. A visitor to the deployed static site will not need Python or these commands.

1. Select **Load sample data** (seven fictional Excel workbooks).
2. Continue to mapping; review the three required source fields.
3. Consolidate. The sample contains 14 sheets and 42 unique records.
4. Search, filter or sort the first 50 preview records. Edit Schedule, Travel and Notes.
5. Select **Refresh using this master** to demonstrate ID-based retention without downloading a file, or download the real .xlsx output.

The full export contains Master, Archived and Summary sheets. The browser preview and interactive editing are limited to the first 50 records; the full file is consolidated and exported. Inputs must use trusted .xlsx files, stable unique IDs and supported schemas. No real customer data is included.

### Local edition

```sh
python -m pip install openpyxl==3.1.5
python studio.py
```

Open http://127.0.0.1:8765. The local server is intentionally restricted to loopback.

### Verification

```sh
python -m unittest -v test_excel_consolidator test_studio
python -m pip install playwright==1.51.0
python -m playwright install chromium
python test_browser_studio.py
```

GitHub Actions runs the native test suite on Linux, Windows and macOS and a real Chromium browser regression. Release status is determined by the actual CI results, not by the existence of the tests.

See [Workbook Studio case study](docs/workbook-studio-case-study.md) and [consolidator design](docs/excel-workbook-consolidator.md).

---

## Sales reconciliation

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

## Selected work by Axel Gaitan

[View the complete software portfolio: live demonstrations, source code, case studies and test evidence](https://github.com/AxelGaitan/business-analytics-dashboard/blob/main/docs/portfolio.md).
