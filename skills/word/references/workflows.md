# Word (`.docx`) Workflows & Complete Edit Reference

## Commands

```sh
# 1. Inspect paragraphs, runs, tables, headers/footers, and metadata
document-skills inspect input.docx

# 2. Create a native Word document from JSON spec
document-skills create examples/report.json report.docx

# 3. Apply structured edits (see full operation list below)
document-skills edit report.docx report-v2.docx --changes changes.json

# 4. Validate and visually verify
document-skills validate report-v2.docx
document-skills render report-v2.docx report-v2.pdf
document-skills contact-sheet report-v2.pdf qa-grid.png --cols 2 --width 600
document-skills preview report-v2.pdf page-1.png --page 1 --width 1200
```

## Complete `changes.json` Edit Operations

`changes.json` is a JSON array of 1–1,000 operation objects executed in order:

| `op` | Purpose | Required & Optional Fields |
| :--- | :--- | :--- |
| `replace_run` *(default)* | Edit a single text run without disturbing surrounding formatting | `paragraph` (0-based), `run` (0-based), `text`, optional `bold`, `italic`, `underline`, `font_size`, `font_name`, `color` (`#RRGGBB`) |
| `replace_paragraph` | Replace full paragraph text & formatting | `paragraph`, `text`, optional `style`, `alignment` (`left`/`center`/`right`/`justify`), `space_before`, `space_after`, run styles |
| `insert_paragraph` | Insert a paragraph or heading (`Heading 1`–`4`) | `text`, optional `index`, `position` (`before`/`after`/`append`), `level` (`1..4`), `style`, `alignment`, run styles |
| `delete_paragraph` | Remove a paragraph by index | `paragraph` (0-based) |
| `find_replace` | Search & replace across body, tables, and headers/footers | `find`, `replace`, optional `case_sensitive` (`true`), `include_tables` (`true`), `include_headers_footers` (`true`) |
| `edit_table_cell` | Update a specific table cell's text and shading | `table`, `row`, `col` (0-based), `text`, optional `bold`, `italic`, `color`, `fill` (`#RRGGBB`) |
| `add_table` | Append a native table | `rows` (2D array), optional `header_bold` (`true`), `header_fill`, `style` |
| `add_table_row` | Append a row to an existing table | `table`, `cells` (array of strings) |
| `delete_table_row` | Delete a row from an existing table | `table`, `row` (cannot delete last remaining row) |
| `add_image` | Insert a local image with optional centered caption | `path`, optional `width_inches` (`0.2..12.0`, default `5.5`), `caption` |
| `set_header_footer` | Update section header and/or footer | optional `section` (`0`), `header`, `footer` |
| `set_metadata` | Update core document properties | optional `title`, `author`, `subject`, `keywords`, `comments` |
| `add_page_break` | Append a manual page break | *(no extra fields)* |

### Example `changes.json`

```json
[
  {"op": "set_metadata", "title": "Q4 Lab Report", "author": "Research Team"},
  {"op": "set_header_footer", "section": 0, "header": "Q4 Lab Report", "footer": "Confidential"},
  {"op": "find_replace", "find": "Draft v1", "replace": "Final v2"},
  {"op": "insert_paragraph", "level": 2, "text": "3. Error Analysis", "position": "append"},
  {"op": "add_table", "header_fill": "EEF2F7", "rows": [["Metric", "Value"], ["Mean", "9.81"], ["StdDev", "0.04"]]},
  {"op": "edit_table_cell", "table": 0, "row": 1, "col": 1, "text": "9.806", "bold": true}
]
```
