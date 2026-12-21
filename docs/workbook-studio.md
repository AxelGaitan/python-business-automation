# Workbook Studio — local Excel consolidation

Independent portfolio project by Axel Gaitan. Original responsive browser interface for the existing Python engine. No client data or commissioned client work.

## Run

From the repository root, use Python 3.10+ and a virtual environment.

```sh
python -m pip install openpyxl==3.1.5
python studio.py
```

Open http://127.0.0.1:8765/ in a browser. Load sample data (7 workbooks, 14 sheets, 42 rows) or select trusted .xlsx files. Optionally select the previous master. Map Record ID, Employee and Department in each included sheet, consolidate, review the preview and download the new master. Edit Schedule, Travel and Notes in Excel; save the file and select it as the previous master on the next run. IDs must remain unique and stable.

## QA

```sh
python -m unittest -v test_excel_consolidator test_studio
```

15 tests passed in the development environment. Browser workflow tested separately using a local test bridge to the actual Python engine (direct browser navigation to localhost was blocked by the environment). HTTP integration tested against a running loopback server. Desktop 1440px and mobile 390px visual checks passed. Microsoft Excel, Safari and native OS compatibility remain unverified.

## Scope and limitations

Local single-user application, no external service. Up to 30 trusted .xlsx files, 24 MB encoded request, 100,000 rows and 200 columns per inspected sheet. No public deployment, macros, live synchronization or arbitrary schema. Manual fields edited in Excel. Preview up to 50 rows; download includes full dataset. Keep backups. Synthetic fixture only; no client outcomes claimed. AI-assisted development and automated testing.
