# Excel (`.xlsx` & `.csv`) Workflows & Complete Edit Reference

## Commands

```sh
# 1. Inspect sheets, formulas, and cached values separately
document-skills inspect budget.xlsx --sheet Budget --range A1:T50

# 2. Create a workbook from JSON spec or CSV
document-skills create examples/budget.json budget.xlsx
document-skills csv-import raw.csv imported.xlsx
document-skills csv-export budget.xlsx exported.csv --sheet Budget --range A1:F50

# 3. Apply structured edits (see full operation list below)
document-skills edit budget.xlsx budget-v2.xlsx --changes changes.json

# 4. Recalculate formulas (LibreOffice), audit errors, validate, and visually verify
document-skills recalculate budget-v2.xlsx calc.xlsx
document-skills audit calc.xlsx
document-skills validate calc.xlsx
document-skills render calc.xlsx calc.pdf
document-skills contact-sheet calc.pdf sheet-qa.png --cols 2 --width 700
```

## Complete `changes.json` Edit Operations

`changes.json` is a JSON array of 1–1,000 operations. Formulas always use explicit `{"formula": "=SUM(B2:B10)"}` objects.

| `op` | Purpose | Required & Optional Fields |
| :--- | :--- | :--- |
| `set_cell` *(or legacy `{sheet, cell, value}`)* | Set one cell to a literal or `{"formula": "=..."}` | `sheet`, `cell`, `value` |
| `set_range` | Bulk-write a 2D array starting at `start_cell` | `sheet`, `start_cell` (e.g. `"A2"`), `rows` (2D array) |
| `style` *(or legacy `{sheet, style}`)* | Style a range of cells | `sheet`, `style`: `{range, bold?, italic?, font_size?, font_name?, font_color?, fill?, number_format?, wrap_text?, align?, valign?, border?}` |
| `add_sheet` | Create a new worksheet | `name`, optional `index`, `rows` (2D array) |
| `rename_sheet` | Rename an existing worksheet | `sheet`, `new_name` |
| `delete_sheet` | Remove a worksheet (cannot delete last sheet) | `sheet` |
| `copy_sheet` | Duplicate an existing worksheet | `sheet`, `new_name` |
| `insert_rows` / `delete_rows` | Insert or delete rows at 1-based `row` | `sheet`, `row`, optional `amount` (`1`) |
| `insert_cols` / `delete_cols` | Insert or delete columns at `col` (1-based or letter) | `sheet`, `col`, optional `amount` (`1`) |
| `merge_cells` / `unmerge_cells` | Merge or unmerge an A1 range | `sheet`, `range` |
| `set_column_widths` | Set explicit widths (`1..255`) | `sheet`, `widths`: `{"A": 24, "B": 14}` |
| `auto_fit_columns` | Auto-fit column widths (CJK-aware) | `sheet`, optional `min_width` (`8`), `max_width` (`50`) |
| `set_row_heights` | Set explicit row heights | `sheet`, `heights`: `{"1": 28}` |
| `freeze_panes` | Freeze header rows/cols (`null` to clear) | `sheet`, `cell` (e.g. `"A2"`) |
| `set_auto_filter` | Enable/disable auto-filter | `sheet`, optional `range`, `enabled` (`true`) |
| `add_chart` | Insert a native `bar`, `line`, `pie`, or `scatter` chart | `sheet`, `chart`: `{type, data, categories?, title?, anchor?}` |
| `find_replace` | Replace literal string values (skips formulas) | `find`, `replace`, optional `sheet` (all sheets if omitted) |

### Example `changes.json`

```json
[
  {"op": "add_sheet", "name": "Summary", "rows": [["Metric", "Amount"], ["Total", {"formula": "=SUM(Budget!B2:B10)"}]]},
  {"op": "style", "sheet": "Summary", "style": {"range": "A1:B1", "bold": true, "fill": "E2E8F0", "border": "thin", "align": "center"}},
  {"op": "style", "sheet": "Summary", "style": {"range": "B2:B2", "number_format": "#,##0.00"}},
  {"op": "freeze_panes", "sheet": "Summary", "cell": "A2"},
  {"op": "auto_fit_columns", "sheet": "Summary"},
  {"op": "add_chart", "sheet": "Budget", "chart": {"type": "bar", "data": "B1:B4", "categories": "A2:A4", "title": "Cost Breakdown", "anchor": "D2"}}
]
```
