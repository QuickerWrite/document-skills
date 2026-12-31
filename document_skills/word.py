"""Comprehensive Word (.docx) inspection and editing toolkit."""

from io import BytesIO
from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from .render import _guard_ooxml

ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def _parse_rgb(value: str) -> RGBColor:
    cleaned = value.strip().lstrip("#")
    if len(cleaned) != 6 or any(ch not in "0123456789abcdefABCDEF" for ch in cleaned):
        raise ValueError(f"Expected 6-digit hex color, got: {value}")
    return RGBColor.from_string(cleaned.upper())


def _apply_run_style(run, spec: dict) -> None:
    if "bold" in spec:
        run.bold = bool(spec["bold"])
    if "italic" in spec:
        run.italic = bool(spec["italic"])
    if "underline" in spec:
        run.underline = bool(spec["underline"])
    if "font_size" in spec and spec["font_size"] is not None:
        run.font.size = Pt(float(spec["font_size"]))
    if "font_name" in spec and spec["font_name"]:
        run.font.name = str(spec["font_name"])
    if "color" in spec and spec["color"]:
        run.font.color.rgb = _parse_rgb(str(spec["color"]))


def _set_cell_shading(cell, fill_hex: str) -> None:
    color = fill_hex.strip().lstrip("#").upper()
    if len(color) != 6:
        raise ValueError(f"Expected 6-digit hex fill color, got: {fill_hex}")
    cell_properties = cell._tc.get_or_add_tcPr()
    for existing in cell_properties.findall(qn("w:shd")):
        cell_properties.remove(existing)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    cell_properties.append(shd)


def _apply_paragraph_format(paragraph, spec: dict) -> None:
    if "alignment" in spec and spec["alignment"]:
        key = str(spec["alignment"]).lower()
        if key not in ALIGN_MAP:
            raise ValueError(f"Unsupported alignment: {spec['alignment']}")
        paragraph.alignment = ALIGN_MAP[key]
    if "space_before" in spec and spec["space_before"] is not None:
        paragraph.paragraph_format.space_before = Pt(float(spec["space_before"]))
    if "space_after" in spec and spec["space_after"] is not None:
        paragraph.paragraph_format.space_after = Pt(float(spec["space_after"]))


def _insert_paragraph_after(paragraph, text: str = "", style: str | None = None):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    from docx.text.paragraph import Paragraph

    inserted = Paragraph(new_p, paragraph._parent)
    if style:
        inserted.style = style
    if text:
        inserted.add_run(text)
    return inserted


def _replace_in_paragraph(paragraph, needle: str, replacement: str, case_sensitive: bool) -> int:
    count = 0
    for run in paragraph.runs:
        if not run.text:
            continue
        if case_sensitive:
            if needle in run.text:
                count += run.text.count(needle)
                run.text = run.text.replace(needle, replacement)
        else:
            import re

            new_text, n = re.subn(re.escape(needle), lambda _: replacement, run.text, flags=re.IGNORECASE)
            if n:
                count += n
                run.text = new_text
    if count == 0 and paragraph.text:
        haystack = paragraph.text if case_sensitive else paragraph.text.lower()
        target = needle if case_sensitive else needle.lower()
        if target in haystack:
            import re

            flags = 0 if case_sensitive else re.IGNORECASE
            new_full, n = re.subn(re.escape(needle), lambda _: replacement, paragraph.text, flags=flags)
            if n and paragraph.runs:
                paragraph.runs[0].text = new_full
                for extra in paragraph.runs[1:]:
                    extra.text = ""
                count += n
    return count


def inspect_docx(data: bytes) -> dict:
    """Inspect paragraphs, runs, tables, headers/footers, and core metadata."""
    _guard_ooxml(data)
    doc = Document(BytesIO(data))
    props = doc.core_properties
    headers_footers = []
    for idx, section in enumerate(doc.sections):
        headers_footers.append(
            {
                "section": idx,
                "header": "\n".join(p.text for p in section.header.paragraphs if p.text.strip()),
                "footer": "\n".join(p.text for p in section.footer.paragraphs if p.text.strip()),
            }
        )
    return {
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "sections": len(doc.sections),
        "metadata": {
            "title": props.title or "",
            "author": props.author or "",
            "subject": props.subject or "",
            "keywords": props.keywords or "",
            "comments": props.comments or "",
        },
        "headers_footers": headers_footers,
        "paragraphs": [
            {
                "index": i,
                "text": p.text,
                "style": p.style.name if p.style else "",
                "runs": [
                    {
                        "index": j,
                        "text": r.text,
                        "bold": r.bold,
                        "italic": r.italic,
                        "font_size": r.font.size.pt if r.font.size else None,
                        "font_name": r.font.name,
                    }
                    for j, r in enumerate(p.runs)
                ],
            }
            for i, p in enumerate(doc.paragraphs)
        ],
        "tables": [
            [[cell.text for cell in row.cells] for row in table.rows]
            for table in doc.tables
        ],
    }


def edit_docx(data: bytes, changes: list[dict]) -> bytes:
    """Apply comprehensive, structured edits to a Word (.docx) document.

    Supported operations (`op` field; omitted defaults to `replace_run` for backward compatibility):
    - replace_run: {paragraph, run, text, bold?, italic?, underline?, font_size?, font_name?, color?}
    - replace_paragraph: {op: "replace_paragraph", paragraph, text, style?, alignment?, space_before?, space_after?, ...run style}
    - insert_paragraph: {op: "insert_paragraph", text, index?, position?: "before"|"after"|"append", level?, style?, alignment?, ...run style}
    - delete_paragraph: {op: "delete_paragraph", paragraph}
    - find_replace: {op: "find_replace", find, replace, case_sensitive?: true, include_tables?: true, include_headers_footers?: true}
    - edit_table_cell: {op: "edit_table_cell", table, row, col, text, bold?, italic?, color?, fill?}
    - add_table: {op: "add_table", rows: [[...]], header_bold?: true, header_fill?: "EEF2F7"}
    - add_table_row: {op: "add_table_row", table, cells: [...]}
    - delete_table_row: {op: "delete_table_row", table, row}
    - add_image: {op: "add_image", path, width_inches?: 5.5, caption?}
    - set_header_footer: {op: "set_header_footer", section?: 0, header?, footer?}
    - set_metadata: {op: "set_metadata", title?, author?, subject?, keywords?, comments?}
    - add_page_break: {op: "add_page_break"}
    """
    _guard_ooxml(data)
    if not isinstance(changes, list) or not 1 <= len(changes) <= 1000:
        raise ValueError("Expected 1 to 1000 document changes")
    doc = Document(BytesIO(data))
    allowed_run_children = {"rPr", "t", "br", "cr", "tab"}

    for change in changes:
        if not isinstance(change, dict):
            raise ValueError("Each change must be a JSON object")
        op = change.get("op", "replace_run")

        if op == "replace_run":
            p, r = change["paragraph"], change["run"]
            if type(p) is not int or not 0 <= p < len(doc.paragraphs):
                raise ValueError("Invalid paragraph index; inspect again")
            runs = doc.paragraphs[p].runs
            if type(r) is not int or not 0 <= r < len(runs):
                raise ValueError("Invalid run index; inspect again")
            if not isinstance(change["text"], str) or len(change["text"]) > 100000:
                raise ValueError("Invalid replacement text")
            if any(child.tag.rsplit("}", 1)[-1] not in allowed_run_children for child in runs[r]._r):
                raise ValueError("Complex run requires an OOXML-aware editor")
            runs[r].text = change["text"]
            _apply_run_style(runs[r], change)

        elif op == "replace_paragraph":
            p = change["paragraph"]
            if type(p) is not int or not 0 <= p < len(doc.paragraphs):
                raise ValueError("Invalid paragraph index")
            text = change.get("text", "")
            if not isinstance(text, str) or len(text) > 100000:
                raise ValueError("Invalid paragraph text")
            para = doc.paragraphs[p]
            if "style" in change and change["style"]:
                para.style = str(change["style"])
            para.text = ""
            run = para.add_run(text)
            _apply_run_style(run, change)
            _apply_paragraph_format(para, change)

        elif op == "insert_paragraph":
            text = change.get("text", "")
            if not isinstance(text, str) or len(text) > 100000:
                raise ValueError("Invalid paragraph text")
            level = change.get("level")
            style = change.get("style")
            if level is not None:
                if type(level) is not int or not 1 <= level <= 4:
                    raise ValueError("Heading level must be 1..4")
                style = f"Heading {level}"
            position = change.get("position", "append")
            idx = change.get("index")
            if idx is None or position == "append":
                para = doc.add_paragraph(style=style)
                run = para.add_run(text)
            else:
                if type(idx) is not int or not 0 <= idx < len(doc.paragraphs):
                    raise ValueError("Invalid target paragraph index")
                if position == "before":
                    para = doc.paragraphs[idx].insert_paragraph_before("", style=style)
                    run = para.add_run(text)
                elif position == "after":
                    para = _insert_paragraph_after(doc.paragraphs[idx], "", style=style)
                    run = para.add_run(text)
                else:
                    raise ValueError("position must be before, after, or append")
            _apply_run_style(run, change)
            _apply_paragraph_format(para, change)

        elif op == "delete_paragraph":
            p = change["paragraph"]
            if type(p) is not int or not 0 <= p < len(doc.paragraphs):
                raise ValueError("Invalid paragraph index")
            elem = doc.paragraphs[p]._element
            elem.getparent().remove(elem)

        elif op == "find_replace":
            needle = change.get("find", "")
            replacement = change.get("replace", "")
            if not isinstance(needle, str) or not needle or not isinstance(replacement, str):
                raise ValueError("find_replace requires non-empty string 'find' and string 'replace'")
            case_sensitive = bool(change.get("case_sensitive", True))
            for para in doc.paragraphs:
                _replace_in_paragraph(para, needle, replacement, case_sensitive)
            if change.get("include_tables", True):
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for para in cell.paragraphs:
                                _replace_in_paragraph(para, needle, replacement, case_sensitive)
            if change.get("include_headers_footers", True):
                for section in doc.sections:
                    for para in section.header.paragraphs:
                        _replace_in_paragraph(para, needle, replacement, case_sensitive)
                    for para in section.footer.paragraphs:
                        _replace_in_paragraph(para, needle, replacement, case_sensitive)

        elif op == "edit_table_cell":
            t_idx, r_idx, c_idx = change["table"], change["row"], change["col"]
            if type(t_idx) is not int or not 0 <= t_idx < len(doc.tables):
                raise ValueError("Invalid table index")
            table = doc.tables[t_idx]
            if type(r_idx) is not int or not 0 <= r_idx < len(table.rows):
                raise ValueError("Invalid table row index")
            row = table.rows[r_idx]
            if type(c_idx) is not int or not 0 <= c_idx < len(row.cells):
                raise ValueError("Invalid table col index")
            cell = row.cells[c_idx]
            cell.text = ""
            run = cell.paragraphs[0].add_run(str(change.get("text", "")))
            _apply_run_style(run, change)
            if "fill" in change and change["fill"]:
                _set_cell_shading(cell, str(change["fill"]))

        elif op == "add_table":
            rows_data = change.get("rows", [])
            if not isinstance(rows_data, list) or not rows_data or not isinstance(rows_data[0], list):
                raise ValueError("add_table requires non-empty 2D rows list")
            ncols = max(len(r) for r in rows_data)
            if ncols < 1 or ncols > 50 or len(rows_data) > 500:
                raise ValueError("Table dimensions out of bounds")
            table = doc.add_table(rows=len(rows_data), cols=ncols)
            if change.get("style"):
                table.style = str(change["style"])
            header_bold = bool(change.get("header_bold", True))
            header_fill = change.get("header_fill")
            for r_i, row_vals in enumerate(rows_data):
                for c_i, val in enumerate(row_vals):
                    cell = table.cell(r_i, c_i)
                    cell.text = ""
                    run = cell.paragraphs[0].add_run(str(val))
                    if r_i == 0 and header_bold:
                        run.bold = True
                    if r_i == 0 and header_fill:
                        _set_cell_shading(cell, str(header_fill))

        elif op == "add_table_row":
            t_idx = change["table"]
            cells_data = change.get("cells", [])
            if type(t_idx) is not int or not 0 <= t_idx < len(doc.tables):
                raise ValueError("Invalid table index")
            table = doc.tables[t_idx]
            row = table.add_row()
            for c_i, val in enumerate(cells_data[: len(row.cells)]):
                row.cells[c_i].text = str(val)

        elif op == "delete_table_row":
            t_idx, r_idx = change["table"], change["row"]
            if type(t_idx) is not int or not 0 <= t_idx < len(doc.tables):
                raise ValueError("Invalid table index")
            table = doc.tables[t_idx]
            if type(r_idx) is not int or not 0 <= r_idx < len(table.rows):
                raise ValueError("Invalid table row index")
            if len(table.rows) <= 1:
                raise ValueError("Cannot delete the last remaining row of a table")
            tr = table.rows[r_idx]._tr
            tr.getparent().remove(tr)

        elif op == "add_image":
            img_path = Path(str(change["path"]))
            if not img_path.is_file():
                raise ValueError(f"Image file not found: {img_path}")
            if img_path.stat().st_size > 20 * 1024 * 1024:
                raise ValueError("Image exceeds 20 MB limit")
            width = float(change.get("width_inches", 5.5))
            if not 0.2 <= width <= 12.0:
                raise ValueError("width_inches must be between 0.2 and 12.0")
            doc.add_picture(str(img_path), width=Inches(width))
            if change.get("caption"):
                cap = doc.add_paragraph(str(change["caption"]))
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

        elif op == "set_header_footer":
            s_idx = int(change.get("section", 0))
            if not 0 <= s_idx < len(doc.sections):
                raise ValueError("Invalid section index")
            section = doc.sections[s_idx]
            if "header" in change and change["header"] is not None:
                section.header.paragraphs[0].text = str(change["header"])
            if "footer" in change and change["footer"] is not None:
                section.footer.paragraphs[0].text = str(change["footer"])

        elif op == "set_metadata":
            props = doc.core_properties
            for field in ("title", "author", "subject", "keywords", "comments"):
                if field in change and change[field] is not None:
                    setattr(props, field, str(change[field]))

        elif op == "add_page_break":
            doc.add_page_break()

        else:
            raise ValueError(f"Unsupported Word edit op: {op}")

    out = BytesIO()
    doc.save(out)
    result = out.getvalue()
    _guard_ooxml(result)
    return result
