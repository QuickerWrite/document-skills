# PowerPoint (`.pptx`) Workflows & Complete Edit Reference

## Commands

```sh
# 1. Inspect slide count, element IDs, percent geometry, tables, and speaker notes
document-skills inspect deck.pptx

# 2. Create a native PowerPoint presentation from JSON spec
document-skills create examples/deck.json deck.pptx

# 3. Apply element patches and/or slide-level edits
document-skills edit deck.pptx deck-v2.pptx --changes changes.json

# 4. Validate and visually verify every slide
document-skills validate deck-v2.pptx
document-skills render deck-v2.pptx deck-v2.pdf
document-skills contact-sheet deck-v2.pdf slides-qa.png --cols 2 --width 700
document-skills preview deck-v2.pdf slide-1.png --page 1 --width 1280
```

## Complete `changes.json` Edit Operations

`changes.json` is a JSON array of 1–200 operations. Pure element patches preserve all unchanged ZIP parts byte-for-byte.

| `op` | Purpose | Required & Optional Fields |
| :--- | :--- | :--- |
| `patch_element` *(default)* | Patch an existing top-level shape's geometry/text/style | `slide_number` (1-based), `element_id` (from `inspect`), `changes`: `{x?, y?, w?, h?, text?, font_size?, font_name?, color?, bold?, italic?}` |
| `add_slide` | Append a new slide | optional `layout` (index), `title`, `subtitle`, `background_color` (`#RRGGBB`), `notes` |
| `delete_slide` | Remove a slide cleanly | `slide_number` (1-based; cannot delete last slide) |
| `reorder_slides` | Reorder all slides | `order`: 1-based permutation, e.g. `[1, 3, 2, 4]` |
| `add_textbox` | Insert an editable textbox (percent geometry) | `slide_number`, `text`, optional `x`, `y`, `w`, `h`, `font_size`, `font_name`, `color`, `bold`, `italic`, `align`, `fill_color` |
| `add_table` | Insert a native editable table | `slide_number`, `rows` (2D array), optional `x`, `y`, `w`, `h`, `header_fill`, `font_size` |
| `edit_table_cell` | Edit a cell inside an existing table shape | `slide_number`, `element_id`, `row`, `col`, `text`, optional `bold`, `color` |
| `add_image` | Insert a local image onto a slide | `slide_number`, `path`, optional `x`, `y`, `w`, `h` |
| `delete_element` | Delete a shape from a slide | `slide_number`, `element_id` |
| `set_notes` | Set or update slide speaker notes | `slide_number`, `notes` |
| `find_replace` | Replace text across all slides, tables, and notes | `find`, `replace`, optional `include_notes` (`true`) |

### Example `changes.json`

```json
[
  {"slide_number": 1, "element_id": 2, "changes": {"text": "Q4 Architecture Review", "font_size": 34, "bold": true}},
  {"op": "set_notes", "slide_number": 1, "notes": "Welcome everyone. Walk through key milestones in 2 minutes."},
  {"op": "add_slide", "title": "Performance Benchmarks", "background_color": "#F8FAFC"},
  {"op": "add_table", "slide_number": 2, "x": 8, "y": 24, "w": 84, "h": 42, "header_fill": "#1E293B", "rows": [["Metric", "Before", "After"], ["P95 Latency", "420ms", "115ms"]]},
  {"op": "find_replace", "find": "2025", "replace": "2026"}
]
```
