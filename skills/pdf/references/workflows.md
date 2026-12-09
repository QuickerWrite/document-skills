# PDF Workflows & Complete Command Reference

All PDF commands run natively with `pypdfium2` and `Pillow` (no LibreOffice required).

## Inspect, Search & Validate

```sh
# Inspect metadata, TOC, page sizes, rotation, and text (auto-detects scanned PDFs)
document-skills inspect report.pdf
document-skills inspect report.pdf --pages 1-3,7

# Search text across all pages with context snippets
document-skills pdf-search report.pdf --query "uncertainty"

# Validate structure and check whether page 1 contains selectable text
document-skills validate report.pdf
```

## Merge, Split, Delete, Reorder & Rotate

```sh
# Merge 2..32 PDFs in order
document-skills pdf-merge combined.pdf cover.pdf body.pdf appendix.pdf

# Extract selected 1-based pages/ranges into a new PDF
document-skills pdf-split textbook.pdf ch2.pdf --pages 15-28,31

# Delete unwanted pages (e.g. blank pages or covers)
document-skills pdf-delete raw.pdf cleaned.pdf --pages 1,14-15

# Reorder pages by 1-based sequence
document-skills pdf-reorder draft.pdf reordered.pdf --order 3,1,2,4

# Rotate all pages or selected pages clockwise (90 / 180 / 270)
document-skills pdf-rotate sideways.pdf upright.pdf --degrees 90
document-skills pdf-rotate scan.pdf fixed.pdf --degrees 180 --pages 2,4-5
```

## Visual QA Previews & Contact Sheets

```sh
# Single-page high-res PNG preview
document-skills preview report.pdf page-1.png --page 1 --width 1200

# Multi-page tiled contact sheet (up to 24 pages, 1..6 columns)
document-skills contact-sheet report.pdf qa-sheet.png --pages 1-8 --cols 2 --width 600
```

`contact-sheet` also accepts `.docx`, `.pptx`, and `.xlsx` inputs directly when LibreOffice is installed.
