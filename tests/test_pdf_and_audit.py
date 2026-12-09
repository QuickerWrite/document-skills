"""Unit tests for PDF workflows, visual QA contact sheet, and Excel formula audit."""

from io import BytesIO
import json
from PIL import Image
import pypdfium2 as pdfium
import pytest
from document_skills.cli import main
from document_skills.pdf import (
    contact_sheet_png,
    inspect_pdf,
    merge_pdfs,
    parse_page_ranges,
    rotate_pdf,
    split_pdf,
)
from document_skills.spreadsheet import audit_xlsx, create_xlsx


def _make_pdf(num_pages: int = 3) -> bytes:
    doc = pdfium.PdfDocument.new()
    try:
        for idx in range(num_pages):
            doc.new_page(width=595, height=842)
        out = BytesIO()
        doc.save(out)
        return out.getvalue()
    finally:
        doc.close()


def test_parse_page_ranges():
    assert parse_page_ranges("1-3, 5", 6) == [1, 2, 3, 5]
    assert parse_page_ranges(None, 3) == [1, 2, 3]
    with pytest.raises(ValueError):
        parse_page_ranges("0-2", 3)
    with pytest.raises(ValueError):
        parse_page_ranges("3-2", 5)
    with pytest.raises(ValueError):
        parse_page_ranges("1-9", 5)


def test_pdf_inspect_merge_split_rotate_and_contact_sheet():
    pdf_a = _make_pdf(2)
    pdf_b = _make_pdf(3)

    merged = merge_pdfs([pdf_a, pdf_b])
    info = inspect_pdf(merged)
    assert info["page_count"] == 5
    assert info["likely_scanned"] is True

    extracted = split_pdf(merged, "2-4")
    assert inspect_pdf(extracted)["page_count"] == 3

    rotated = rotate_pdf(extracted, 90, "1,3")
    rot_info = inspect_pdf(rotated)
    assert [p["rotation"] for p in rot_info["pages"]] == [90, 0, 90]

    sheet_bytes = contact_sheet_png(merged, page_spec="1-4", cols=2, thumb_width=320)
    with Image.open(BytesIO(sheet_bytes)) as img:
        assert img.format == "PNG"
        assert img.width > 640
        assert img.height > 400


def test_cli_pdf_commands_and_excel_audit(tmp_path, capsys):
    p1 = tmp_path / "a.pdf"
    p2 = tmp_path / "b.pdf"
    p1.write_bytes(_make_pdf(2))
    p2.write_bytes(_make_pdf(1))

    merged = tmp_path / "merged.pdf"
    assert main(["pdf-merge", str(merged), str(p1), str(p2)]) == 0
    assert main(["inspect", str(merged), "--pages", "1-2"]) == 0
    out = json.loads(capsys.readouterr().out)
    assert out["page_count"] == 3
    assert out["inspected_pages"] == 2

    split_out = tmp_path / "split.pdf"
    assert main(["pdf-split", str(merged), str(split_out), "--pages", "2-3"]) == 0
    assert inspect_pdf(split_out.read_bytes())["page_count"] == 2

    rot_out = tmp_path / "rot.pdf"
    assert main(["pdf-rotate", str(split_out), str(rot_out), "--degrees", "90"]) == 0
    assert inspect_pdf(rot_out.read_bytes())["pages"][0]["rotation"] == 90

    sheet_out = tmp_path / "qa.png"
    assert main(["contact-sheet", str(merged), str(sheet_out), "--cols", "2", "--width", "240"]) == 0
    assert sheet_out.read_bytes().startswith(b"\x89PNG")

    assert main(["validate", str(merged)]) == 0
    val_out = json.loads(capsys.readouterr().out)
    assert val_out["valid"] is True
    assert val_out["page_count"] == 3

    xlsx_bytes = create_xlsx(
        {
            "sheets": [
                {
                    "name": "Budget",
                    "rows": [
                        ["Item", "Cost"],
                        ["A", 10],
                        ["B", 20],
                        ["Total", {"formula": "=SUM(B2:B3)"}],
                        ["Broken", "#DIV/0!"],
                    ],
                }
            ]
        }
    )
    audit = audit_xlsx(xlsx_bytes)
    assert audit["formula_count"] == 1
    assert audit["missing_cache_count"] == 1
    assert audit["error_count"] == 1
    assert audit["clean"] is False
    assert audit["errors"][0]["error"] == "#DIV/0!"

    xlsx_path = tmp_path / "budget.xlsx"
    xlsx_path.write_bytes(xlsx_bytes)
    assert main(["audit", str(xlsx_path)]) == 2
    audit_cli = json.loads(capsys.readouterr().out)
    assert audit_cli["error_count"] == 1
