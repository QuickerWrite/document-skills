"""Comprehensive tests for all Word, PowerPoint, Excel, and PDF edit operations."""

from io import BytesIO
import json
from PIL import Image
import pypdfium2 as pdfium
from document_skills.cli import main
from document_skills.pdf import delete_pdf_pages, inspect_pdf, reorder_pdf_pages
from document_skills.pptx_patch import inspect_pptx, patch_pptx
from document_skills.render_ppt import render_ppt
from document_skills.render_word import render_word
from document_skills.spreadsheet import create_xlsx, edit_xlsx, inspect_xlsx
from document_skills.word import edit_docx, inspect_docx


def _make_png(path):
    img = Image.new("RGB", (120, 80), (45, 110, 180))
    img.save(path, format="PNG")


def test_word_comprehensive_edits(tmp_path):
    img_path = tmp_path / "fig.png"
    _make_png(img_path)

    doc_bytes = render_word(
        "Draft Report",
        [
            {"kind": "heading", "level": 1, "text": "Intro"},
            {"kind": "paragraph", "text": "Draft v1 content."},
        ],
        {},
        {},
    )
    edited = edit_docx(
        doc_bytes,
        [
            {"op": "set_metadata", "title": "Final Lab Report", "author": "QuickerWrite QA"},
            {"op": "set_header_footer", "section": 0, "header": "Lab Header", "footer": "Page Footer"},
            {"op": "find_replace", "find": "Draft v1", "replace": "Final v2"},
            {"op": "insert_paragraph", "level": 2, "text": "2. Results", "position": "append"},
            {"op": "insert_paragraph", "text": "Measured value is stable.", "bold": True, "alignment": "center"},
            {"op": "add_table", "header_fill": "EEF2F7", "rows": [["Metric", "Value"], ["Mean", "9.80"]]},
            {"op": "add_table_row", "table": 0, "cells": ["StdDev", "0.02"]},
            {"op": "edit_table_cell", "table": 0, "row": 1, "col": 1, "text": "9.81", "bold": True, "fill": "FEF3C7"},
            {"op": "delete_table_row", "table": 0, "row": 2},
            {"op": "add_image", "path": str(img_path), "width_inches": 3.0, "caption": "Figure 1"},
            {"op": "add_page_break"},
        ],
    )
    info = inspect_docx(edited)
    assert info["metadata"]["title"] == "Final Lab Report"
    assert info["metadata"]["author"] == "QuickerWrite QA"
    assert info["headers_footers"][0]["header"] == "Lab Header"
    assert info["headers_footers"][0]["footer"] == "Page Footer"
    all_text = "\n".join(p["text"] for p in info["paragraphs"])
    assert "Final v2 content." in all_text
    assert "2. Results" in all_text
    assert "Figure 1" in all_text
    assert info["table_count"] == 1
    assert info["tables"][0] == [["Metric", "Value"], ["Mean", "9.81"]]

    # Delete a paragraph cleanly
    before = info["paragraph_count"]
    shorter = edit_docx(edited, [{"op": "delete_paragraph", "paragraph": before - 1}])
    assert inspect_docx(shorter)["paragraph_count"] == before - 1


def test_ppt_comprehensive_edits(tmp_path):
    img_path = tmp_path / "chart.png"
    _make_png(img_path)

    ppt_bytes = render_ppt(
        "Demo Deck",
        [
            {"kind": "slide", "title": "Slide One", "bullets": ["Point A"]},
            {"kind": "slide", "title": "Slide Two", "bullets": ["Point B"]},
        ],
        {},
        {},
    )
    initial = inspect_pptx(ppt_bytes)
    assert initial["total_pages"] == 2

    edited = patch_pptx(
        ppt_bytes,
        [
            {"op": "set_notes", "slide_number": 1, "notes": "Opening notes for 2025."},
            {"op": "add_slide", "title": "Slide Three", "subtitle": "Benchmarks", "background_color": "#F8FAFC"},
            {"op": "add_textbox", "slide_number": 3, "x": 8, "y": 30, "w": 80, "h": 15, "text": "Key takeaway 2025", "font_size": 18, "bold": True, "color": "#1E293B"},
            {"op": "add_table", "slide_number": 3, "x": 8, "y": 50, "w": 80, "h": 30, "header_fill": "#E2E8F0", "rows": [["K", "V"], ["Speed", "2x"]]},
            {"op": "add_image", "slide_number": 3, "path": str(img_path), "x": 65, "y": 8, "w": 25},
            {"op": "find_replace", "find": "2025", "replace": "2026"},
        ],
    )
    info = inspect_pptx(edited)
    assert info["total_pages"] == 3
    assert "2026" in info["slides"][0]["notes"]
    slide3_els = info["slides"][2]["elements"]
    assert any("Key takeaway 2026" in el["text"] for el in slide3_els)
    tbl_el = next(el for el in slide3_els if "table" in el)
    assert tbl_el["table"] == [["K", "V"], ["Speed", "2x"]]

    # Edit table cell, reorder, and delete slide
    edited2 = patch_pptx(
        edited,
        [
            {"op": "edit_table_cell", "slide_number": 3, "element_id": tbl_el["element_id"], "row": 1, "col": 1, "text": "4x", "bold": True},
            {"op": "reorder_slides", "order": [3, 1, 2]},
            {"op": "delete_slide", "slide_number": 3},
        ],
    )
    info2 = inspect_pptx(edited2)
    assert info2["total_pages"] == 2
    first_tbl = next(el for el in info2["slides"][0]["elements"] if "table" in el)
    assert first_tbl["table"][1][1] == "4x"


def test_excel_comprehensive_edits():
    xlsx_bytes = create_xlsx(
        {
            "sheets": [
                {
                    "name": "Budget",
                    "rows": [["Item", "Cost"], ["Server", 100], ["Docs", 50]],
                }
            ]
        }
    )
    edited = edit_xlsx(
        xlsx_bytes,
        [
            {"op": "set_range", "sheet": "Budget", "start_cell": "A4", "rows": [["Total", {"formula": "=SUM(B2:B3)"}]]},
            {"op": "add_sheet", "name": "Summary", "rows": [["Title", "Draft"]]},
            {"op": "copy_sheet", "sheet": "Summary", "new_name": "Backup"},
            {"op": "rename_sheet", "sheet": "Backup", "new_name": "Archive"},
            {"op": "find_replace", "find": "Draft", "replace": "Final"},
            {"op": "insert_rows", "sheet": "Budget", "row": 1, "amount": 1},
            {"op": "set_cell", "sheet": "Budget", "cell": "A1", "value": "Q4 Budget"},
            {"op": "merge_cells", "sheet": "Budget", "range": "A1:B1"},
            {"op": "style", "sheet": "Budget", "style": {"range": "A1:B1", "bold": True, "font_size": 14, "align": "center", "border": "thin", "fill": "E2E8F0"}},
            {"op": "freeze_panes", "sheet": "Budget", "cell": "A3"},
            {"op": "set_auto_filter", "sheet": "Budget", "range": "A2:B5"},
            {"op": "auto_fit_columns", "sheet": "Budget"},
            {"op": "set_row_heights", "sheet": "Budget", "heights": {"1": 28}},
            {"op": "add_chart", "sheet": "Budget", "chart": {"type": "pie", "data": "B2:B4", "categories": "A3:A4", "title": "Share", "anchor": "D2"}},
            {"op": "delete_sheet", "sheet": "Archive"},
        ],
    )
    info = inspect_xlsx(edited)
    names = [s["name"] for s in info["sheets"]]
    assert names == ["Budget", "Summary"]
    summary_cells = {c["cell"]: c["value"] for c in info["sheets"][1]["cells"]}
    assert summary_cells["B1"] == "Final"


def test_pdf_delete_and_reorder_cli(tmp_path, capsys):
    doc = pdfium.PdfDocument.new()
    try:
        for _ in range(4):
            doc.new_page(width=595, height=842)
        buf = BytesIO()
        doc.save(buf)
        raw = buf.getvalue()
    finally:
        doc.close()

    trimmed = delete_pdf_pages(raw, "2,4")
    assert inspect_pdf(trimmed)["page_count"] == 2

    reordered = reorder_pdf_pages(raw, [4, 2, 1, 3])
    assert inspect_pdf(reordered)["page_count"] == 4

    src = tmp_path / "src.pdf"
    src.write_bytes(raw)
    del_out = tmp_path / "del.pdf"
    re_out = tmp_path / "re.pdf"
    assert main(["pdf-delete", str(src), str(del_out), "--pages", "1"]) == 0
    assert inspect_pdf(del_out.read_bytes())["page_count"] == 3
    assert main(["pdf-reorder", str(del_out), str(re_out), "--order", "3,1,2"]) == 0
    assert inspect_pdf(re_out.read_bytes())["page_count"] == 3
    assert main(["pdf-search", str(src), "--query", "missing"]) == 0
    found = json.loads(capsys.readouterr().out)
    assert found["match_count"] == 0
