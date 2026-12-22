# Workbook Studio | Case study

**Author:** Axel Gaitan · Independent portfolio project

## Problem
Operations teams receive recurring Excel snapshots from multiple branches. Copying source rows into a master workbook risks losing scheduling, travel and notes maintained by staff when source records change position, disappear or return.

## Solution
Workbook Studio maps three source columns into a common schema, validates unique text identifiers, merges snapshots and preserves manual fields by ID rather than row number. Missing records move to Archived, and returning IDs recover their manual values. The engine exports a new workbook instead of overwriting source files.

## Architecture
- Python and openpyxl for schema validation, reconciliation, workbook generation and text-safe export.
- Shared Python operations in studio_core.py.
- Responsive HTML/CSS/JavaScript for source selection, mapping and results.
- Local HTTP mode restricted to loopback; browser edition uses Pyodide in a Web Worker.
- Native unit/HTTP tests and Chromium end-to-end regression in GitHub Actions.

## Reproducible example
The built-in fictional fixture generates seven workbooks with two sheets and three records per sheet: 42 unique records. First refresh: 42 active, 42 new, zero retained and archived. Edit E-111, refresh using the current master, and expect 42 retained, zero new and unchanged manual fields. The downloaded workbook contains Master, Archived and Summary. These are synthetic fixture expectations, not claimed customer impact.

## Evidence and limitations
The local edition was exercised on macOS with the fictional fixture and displayed 42 active records. The browser edition has a dedicated regression script that verifies the export, text-safe edits and refresh; consult the actual GitHub Actions result for pass/fail status. Screenshots are produced by that script after success. [Live demo](https://axelgaitan.github.io/python-business-automation/) · [Successful validation and Pages deployment](https://github.com/AxelGaitan/python-business-automation/actions/runs/50880880109). The browser preview covers only the first 50 active rows; uploads are intended for trusted workbooks. No measured time or cost savings are claimed.
