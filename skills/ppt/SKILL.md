---
name: ppt
description: Generate editable PowerPoint (.pptx) presentations, inspect slide element IDs, patch targeted objects while preserving unchanged ZIP parts, and verify every slide visually.
---

# PowerPoint (`.pptx`)

Use the standalone `document-skills` CLI or Python APIs (`document_skills.render_ppt`, `document_skills.pptx_patch`). See [workflows](references/workflows.md) for JSON schemas and patch operations.

## Pre-Flight Check

Run `document-skills doctor` to confirm whether LibreOffice is available for slide rendering and visual QA.

## Standard Workflow

1. **Inspect element identities first**:
   ```sh
   document-skills inspect deck.pptx
   ```
   - Always use the exact returned `slide` number and element `id`. Never guess element IDs from text or visual order.
   - Geometry is expressed as percentages of slide dimensions; font sizes are in points (`pt`).
2. **Create or patch selectively**:
   ```sh
   document-skills create deck.json out.pptx
   document-skills edit deck.pptx out.pptx --changes patch.json
   ```
   - Patch only the requested objects. Unchanged ZIP members (themes, masters, media, relationships) are preserved untouched.
3. **Structural validation**:
   ```sh
   document-skills validate out.pptx
   document-skills inspect out.pptx
   ```
4. **Visual verification loop (mandatory for slide decks)**:
   ```sh
   document-skills render out.pptx out.pdf
   document-skills contact-sheet out.pdf slides-qa.png --cols 2 --width 700
   document-skills preview out.pdf slide-1.png --page 1 --width 1280
   ```
   - Inspect the contact sheet across **all** slides for text overflow, overlapping boxes, clipped labels, missing glyphs, low contrast, and inconsistent alignment.
   - Structural validation alone never proves a deck looks good. Fix layout collisions and re-render before delivering.

## Slide Design & Anti-Patterns

- Prefer native editable text boxes, shapes, and tables—never claim a pasted screenshot is an editable slide.
- Reuse the user's existing slide theme and hierarchy. Keep body text readable at presentation distance; split dense slides into two slides instead of shrinking everything to tiny fonts.

## Known Boundaries

- Text replacement adopts the first existing run's formatting and clears subsequent run text; mixed inline formatting inside a single patched text box is not preserved.
- Grouped shapes, inherited placeholder geometry, and empty text elements may require a dedicated editor—report unsupported objects explicitly.
