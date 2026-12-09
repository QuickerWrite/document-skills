---
name: pdf
description: Inspect PDF metadata, outline/TOC, page geometry and text layers; merge, split/extract, and rotate PDFs; and render individual PNGs or tiled contact sheets for visual QA.
---

# PDF (`.pdf`)

Use the standalone `document-skills` CLI or `document_skills.pdf` Python API (powered by `pypdfium2` + `Pillow` with zero LibreOffice dependency for PDF-native operations). See [workflows](references/workflows.md) for all commands and JSON output shapes.

## Standard Workflow

1. **Inspect structure, metadata, TOC, and text layer**:
   ```sh
   document-skills inspect input.pdf
   document-skills inspect input.pdf --pages 1-5
   document-skills validate input.pdf
   ```
   - Check `likely_scanned: true` in the output: if a PDF has zero extractable text across inspected pages, it is likely a scanned image PDF and requires visual inspection (or OCR) rather than text-only extraction.
2. **Visual inspection (text extraction never replaces visual QA)**:
   ```sh
   document-skills contact-sheet input.pdf overview.png --pages 1-8 --cols 2 --width 600
   document-skills preview input.pdf page-1.png --page 1 --width 1200
   ```
   - Use `contact-sheet` to review multi-page layout flow, headers/footers, margins, and figure placement in a single image, then zoom into specific pages with `preview`.
3. **Non-destructive page manipulation & search** (always outputs a new PDF; never overwrites input unless `--overwrite` is passed):
   ```sh
   document-skills pdf-search input.pdf --query "keyword"
   document-skills pdf-merge merged.pdf part1.pdf part2.pdf part3.pdf
   document-skills pdf-split textbook.pdf chapter1.pdf --pages 1-12
   document-skills pdf-delete raw.pdf cleaned.pdf --pages 1,10
   document-skills pdf-reorder draft.pdf reordered.pdf --order 3,1,2
   document-skills pdf-rotate scan.pdf fixed.pdf --degrees 90 --pages 2,4-6
   ```
   - After any split, merge, or rotation, re-run `validate` and `contact-sheet` / `preview` to verify page order and orientation.

## Safety & Known Boundaries

- Enforces strict bounds: max `80 MB` per file, max `200` pages per PDF, max `32` files per merge, max `24` pages per contact sheet.
- Does not perform OCR or interactive AcroForm/XFA signing; if a scanned PDF needs searchable text, route it through a dedicated OCR pipeline first.
- Never fabricate missing pages, citations, or text not present in the inspected PDF.
