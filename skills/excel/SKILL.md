---
name: excel
description: Create, inspect, edit, recalculate, and audit Excel (.xlsx) workbooks and CSV data with explicit formulas, styling, native charts, and formula error scanning.
---

# Excel (`.xlsx` & `.csv`)

Use the standalone `document-skills` CLI or `document_skills.spreadsheet` Python API. See [workflows](references/workflows.md) for JSON schemas and flags.

## Pre-Flight Check

Run `document-skills doctor` to check whether LibreOffice is available for formula recalculation and page rendering.

## Standard Workflow

1. **Inspect existing sheets and ranges first**:
   ```sh
   document-skills inspect book.xlsx --sheet Summary --range A1:T50
   ```
   - Inspection reports **formula strings** and **cached values** separately. `openpyxl` does not evaluate formulas, and cached values can be missing or stale.
2. **Create or edit cleanly**:
   ```sh
   document-skills create spec.json out.xlsx
   document-skills edit book.xlsx out.xlsx --changes changes.json
   document-skills csv-import data.csv out.xlsx
   document-skills csv-export book.xlsx out.csv --sheet Data --range A1:H100
   ```
   - Store numeric quantities as native numbers with `number_format`; keep IDs, zip codes, and student numbers as strings.
   - Always declare formulas explicitly as `{"formula": "=SUM(B2:B10)"}`. Never fabricate financial assumptions or turn missing data into `0`.
3. **Recalculate & Audit formulas**:
   ```sh
   document-skills recalculate out.xlsx calc.xlsx
   document-skills audit calc.xlsx
   document-skills validate calc.xlsx
   ```
   - `audit` scans every sheet for Excel error tokens (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`) and missing cached formula values; exits non-zero (`2`) if any formula error is present.
   - Cross-check key totals independently against source data. Never claim calculation verification if LibreOffice did not run.
4. **Visual verification for print/report layouts**:
   ```sh
   document-skills render calc.xlsx calc.pdf
   document-skills contact-sheet calc.pdf sheet-qa.png --cols 2 --width 700
   ```
   - Verify readable column widths, text wrapping, frozen headers, chart series alignment, and fit-to-width pagination (`fitToWidth=1`, `fitToHeight=0`).

## Security & Known Boundaries

- Macros (`vbaProject`), ActiveX, external workbook links, and dangerous network/DDE formulas (`WEBSERVICE`, `IMPORTDATA`, `RTD`, `DDE`, `CALL`) are rejected by `_guard_ooxml`.
- Editing or recalculating complex existing workbooks via `openpyxl`/LibreOffice can alter unsupported features (slicers, pivot caches, newer dynamic-array formulas). Always preserve the original file and validate in the target spreadsheet app.
