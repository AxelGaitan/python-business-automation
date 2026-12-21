# Excel Workbook Consolidator

Independent portfolio demonstration by Axel Gaitan. This project is not a commissioned client implementation. It addresses a recurring business problem: combining multiple Excel workbooks without losing manually entered scheduling and travel details when source rows move.

## Quick start (Python 3.10+)

From the repository root, create and activate a virtual environment and install `openpyxl==3.1.5` (or use the existing requirements.txt for both portfolio modules).

```sh
python -m pip install openpyxl==3.1.5
python excel_consolidator.py demo workbook-demo
python -m unittest -v test_excel_consolidator
```

The demo creates seven fictional workbooks, two sheets each and 42 unique records. Open workbook-demo/master-v1.xlsx and edit only the green Schedule, Travel and Notes columns. Save and close the file. Reorder rows in a source workbook, then run:

```sh
python excel_consolidator.py merge workbook-demo/sources workbook-demo/manifest.json workbook-demo/master-v2.xlsx --previous workbook-demo/master-v1.xlsx
```

The new Master sheet is sorted by stable ID; edits follow IDs, not row numbers. Removed source IDs appear in Archived with their last snapshot and manual values. If an ID reappears, its manual values are restored. Summary counts active, new, retained and archived IDs. Source file, sheet and row give provenance.

## Configuration

The JSON manifest is a list of entries: each specifies a file name and a mapping of sheet names to canonical fields and their actual source headers. Example:

```json
[{"file":"branch-1.xlsx","sheets":{"Team 1":{"Record ID":"Code","Employee":"Staff","Department":"Unit"}}}]
```

Specify every intended source worksheet explicitly. Extra source columns are ignored. IDs must be globally unique, case-sensitive text (ASCII letters, digits, underscore or hyphen, 1–64 characters); numeric IDs and duplicates fail validation. Employee and Department must be nonempty text. Headers are exact and may appear in any order. Formula/error cells in selected columns are rejected; strings are written as literal text. IDs must never be reassigned to different people. Only Schedule, Travel and Notes are editable; do not change IDs, headers or trace columns.

## Reliability and scope

- Trusted .xlsx snapshots only; no macros, live links, external services or Excel installation required for the engine.
- Explicit refresh, not automatic live synchronization. Close the prior workbook before running. Always use the latest edited output as the previous snapshot; keep backups.
- The engine stops on invalid input or duplicate IDs instead of guessing. Existing files are never overwritten. Output is published from a staged workbook using a hard link, so the output filesystem must support hard links (e.g. typical local APFS, NTFS, ext4).
- The prior workbook is treated as trusted, with fixed Master and Archived schemas. Formatting, custom formulas and arbitrary extra sheets are not preserved; user-entered manual values must be literals.
- Loads records in memory; intended for ordinary office workbooks, not untrusted uploads or large-scale data processing. Test against representative client files before quoting or deployment.
- Python/openpyxl implementation; no Power Query integration or macro-enabled workbook support. Excel desktop compatibility must be verified separately.

## Acceptance criteria

Seven files / fourteen sheets consolidate into 42 rows in the synthetic fixture; user edits survive row reordering and a record disappearing and returning; duplicates, missing headers, invalid IDs and formulas fail without overwriting the previous result. Tests also cover missing source files and literal formula-like text.

AI-assisted development; independently reviewed and tested before any client deployment. Never publish actual client or student data. No client results or time savings are claimed.
