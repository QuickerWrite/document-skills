---
name: word
description: Create native Word (.docx) documents, inspect paragraphs and tables, perform minimal run-level edits, and verify rendered page layouts with visual contact sheets.
---

# Word (`.docx`)

Use the standalone `document-skills` CLI or Python APIs (`document_skills.render_word`, `document_skills.word`). See [workflows](references/workflows.md) for JSON schemas and command flags.

## Pre-Flight Check

Run `document-skills doctor` first to verify whether LibreOffice is available for PDF rendering and visual verification.

## Standard Workflow

1. **Inspect before editing**:
   ```sh
   document-skills inspect input.docx
   ```
   - Paragraph and run indices are **0-based** and refer to body paragraphs—never guess indices or treat them as page numbers.
2. **Create or minimally edit** (always write to a new output file; pass `--overwrite` only when replacing an explicit artifact):
   ```sh
   document-skills create spec.json out.docx
   document-skills edit input.docx out.docx --changes changes.json
   ```
   - Edit individual runs to preserve surrounding bold/italic/font/color styling. Never rebuild an entire paragraph just to change a few words.
3. **Structural validation**:
   ```sh
   document-skills validate out.docx
   document-skills inspect out.docx
   ```
4. **Visual verification loop** (required whenever LibreOffice is installed):
   ```sh
   document-skills render out.docx out.pdf
   document-skills contact-sheet out.pdf qa-grid.png --cols 2 --width 600
   document-skills preview out.pdf page-1.png --page 1 --width 1200
   ```
   - Visually inspect the contact sheet and key pages for text clipping, broken table wrapping, orphan headings, missing CJK/math glyphs, and awkward page breaks.
   - If visual verification cannot run (LibreOffice unavailable), state that explicitly in your final report.

## Authoring Rules & Anti-Patterns

- Use semantic headings (`h1`–`h3`), native bullet/numbered lists, and real tables—avoid spacing paragraphs with empty blank lines.
- Never promise exact page counts from text inspection alone; pagination and TOC page numbers depend on the target layout engine and installed fonts.
- Never fabricate citations, signatures, dates, or missing facts.

## Known Boundaries

- Conservative run editing intentionally rejects runs containing Word fields (`fldChar`/`instrText`), drawings, or active embedded objects.
- Tracked changes (`w:ins`/`w:del`), comments, and complex field editing require a dedicated OOXML editor and are outside this toolkit's scope.
