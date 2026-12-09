"""Inspect and patch selected PPTX objects without regenerating other ZIP parts."""

from io import BytesIO
import math
import re
import zipfile
from lxml import etree
from pptx import Presentation

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def inspect_pptx(data, slide_number=None):
    from .render import _guard_ooxml

    _guard_ooxml(data)
    prs = Presentation(BytesIO(data))
    slide_width = prs.slide_width or 0
    slide_height = prs.slide_height or 0
    if slide_width <= 0 or slide_height <= 0:
        raise ValueError("Presentation slide dimensions are missing or invalid")
    pages = []
    for number, slide in enumerate(prs.slides, 1):
        if slide_number and number != slide_number:
            continue
        elements = []
        for shape in slide.shapes:
            item = {
                "element_id": shape.shape_id,
                "name": shape.name,
                "x": (shape.left or 0) / slide_width * 100,
                "y": (shape.top or 0) / slide_height * 100,
                "w": (shape.width or 0) / slide_width * 100,
                "h": (shape.height or 0) / slide_height * 100,
                "text": shape.text if shape.has_text_frame else "",
                "text_editable": shape.has_text_frame,
            }
            if shape.has_text_frame:
                run = next(
                    (r for p in shape.text_frame.paragraphs for r in p.runs), None
                )
                if run:
                    item["font_size"] = run.font.size.pt if run.font.size else None
            if shape.has_table:
                item["table"] = [
                    [cell.text for cell in row.cells] for row in shape.table.rows
                ]
            elements.append(item)
        notes_text = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_text = slide.notes_slide.notes_text_frame.text or ""
        except Exception:
            notes_text = ""
        pages.append({"page": number, "notes": notes_text, "elements": elements})
    if slide_number and not pages:
        raise ValueError("invalid_slide_number")
    return {
        "total_pages": len(prs.slides),
        "slides": pages,
        "geometry_unit": "percent",
        "font_size_unit": "pt",
    }


def _pct_to_emu(pct: float, total: int) -> int:
    val = float(pct)
    if not math.isfinite(val) or not 0 <= val <= 100:
        raise ValueError("Geometry percent must be between 0 and 100")
    return int(round(val / 100.0 * total))


def _ppt_rgb(value: str):
    from pptx.dml.color import RGBColor

    cleaned = str(value).strip().lstrip("#")
    if not re.fullmatch(r"[0-9a-fA-F]{6}", cleaned):
        raise ValueError("color must be #RRGGBB")
    return RGBColor.from_string(cleaned.upper())


def _apply_pptx_structural_ops(data: bytes, ops: list[dict]) -> bytes:
    from pathlib import Path
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Pt
    from .render import _guard_ooxml

    align_map = {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
        "justify": PP_ALIGN.JUSTIFY,
    }
    prs = Presentation(BytesIO(data))
    sw = prs.slide_width or 9144000
    sh = prs.slide_height or 5143500

    for item in ops:
        op = item.get("op")
        if op == "add_slide":
            layout_idx = int(item.get("layout", min(6, len(prs.slide_layouts) - 1)))
            if not 0 <= layout_idx < len(prs.slide_layouts):
                raise ValueError("Invalid slide layout index")
            slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
            if item.get("background_color"):
                fill = slide.background.fill
                fill.solid()
                fill.fore_color.rgb = _ppt_rgb(item["background_color"])
            if item.get("title"):
                if slide.shapes.title:
                    slide.shapes.title.text = str(item["title"])
                else:
                    tb = slide.shapes.add_textbox(
                        _pct_to_emu(6, sw), _pct_to_emu(6, sh), _pct_to_emu(88, sw), _pct_to_emu(12, sh)
                    )
                    p = tb.text_frame.paragraphs[0]
                    r = p.add_run()
                    r.text = str(item["title"])
                    r.font.size = Pt(28)
                    r.font.bold = True
            if item.get("subtitle"):
                tb = slide.shapes.add_textbox(
                    _pct_to_emu(6, sw), _pct_to_emu(19, sh), _pct_to_emu(88, sw), _pct_to_emu(8, sh)
                )
                p = tb.text_frame.paragraphs[0]
                r = p.add_run()
                r.text = str(item["subtitle"])
                r.font.size = Pt(16)
            if item.get("notes"):
                slide.notes_slide.notes_text_frame.text = str(item["notes"])

        elif op == "delete_slide":
            num = item.get("slide_number")
            if type(num) is not int or not 1 <= num <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            if len(prs.slides) <= 1:
                raise ValueError("Cannot delete the last remaining slide")
            sld_id_lst = prs.slides._sldIdLst
            sld_id = list(sld_id_lst)[num - 1]
            r_id = sld_id.rId
            prs.part.drop_rel(r_id)
            sld_id_lst.remove(sld_id)

        elif op == "reorder_slides":
            order = item.get("order")
            total = len(prs.slides)
            if not isinstance(order, list) or sorted(order) != list(range(1, total + 1)):
                raise ValueError(f"order must be a permutation of 1..{total}")
            sld_id_lst = prs.slides._sldIdLst
            existing = list(sld_id_lst)
            for node in existing:
                sld_id_lst.remove(node)
            for num in order:
                sld_id_lst.append(existing[num - 1])

        elif op == "add_textbox":
            num = item.get("slide_number")
            if type(num) is not int or not 1 <= num <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            slide = prs.slides[num - 1]
            tb = slide.shapes.add_textbox(
                _pct_to_emu(item.get("x", 8), sw),
                _pct_to_emu(item.get("y", 20), sh),
                _pct_to_emu(item.get("w", 84), sw),
                _pct_to_emu(item.get("h", 20), sh),
            )
            tf = tb.text_frame
            tf.word_wrap = True
            lines = str(item.get("text", "")).split("\n")
            for idx, line in enumerate(lines):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                if item.get("align") and str(item["align"]).lower() in align_map:
                    p.alignment = align_map[str(item["align"]).lower()]
                r = p.add_run()
                r.text = line
                if item.get("font_size"):
                    r.font.size = Pt(float(item["font_size"]))
                if item.get("font_name"):
                    r.font.name = str(item["font_name"])
                if "bold" in item:
                    r.font.bold = bool(item["bold"])
                if "italic" in item:
                    r.font.italic = bool(item["italic"])
                if item.get("color"):
                    r.font.color.rgb = _ppt_rgb(item["color"])
            if item.get("fill_color"):
                tb.fill.solid()
                tb.fill.fore_color.rgb = _ppt_rgb(item["fill_color"])

        elif op == "add_table":
            num = item.get("slide_number")
            if type(num) is not int or not 1 <= num <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            rows_data = item.get("rows", [])
            if not isinstance(rows_data, list) or not rows_data or not isinstance(rows_data[0], list):
                raise ValueError("add_table requires non-empty 2D rows list")
            ncols = max(len(r) for r in rows_data)
            slide = prs.slides[num - 1]
            gf = slide.shapes.add_table(
                len(rows_data),
                ncols,
                _pct_to_emu(item.get("x", 8), sw),
                _pct_to_emu(item.get("y", 22), sh),
                _pct_to_emu(item.get("w", 84), sw),
                _pct_to_emu(item.get("h", 50), sh),
            )
            tbl = gf.table
            for r_i, row_vals in enumerate(rows_data):
                for c_i, val in enumerate(row_vals):
                    cell = tbl.cell(r_i, c_i)
                    cell.text = str(val)
                    if r_i == 0 and item.get("header_fill"):
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = _ppt_rgb(item["header_fill"])
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            if item.get("font_size"):
                                r.font.size = Pt(float(item["font_size"]))
                            if r_i == 0:
                                r.font.bold = True

        elif op == "edit_table_cell":
            num = item.get("slide_number")
            el_id = item.get("element_id")
            if type(num) is not int or not 1 <= num <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            slide = prs.slides[num - 1]
            target = next((s for s in slide.shapes if s.shape_id == el_id and s.has_table), None)
            if target is None:
                raise ValueError("Table element not found on slide")
            r_i, c_i = int(item["row"]), int(item["col"])
            cell = target.table.cell(r_i, c_i)
            cell.text = str(item.get("text", ""))
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    if "bold" in item:
                        r.font.bold = bool(item["bold"])
                    if item.get("color"):
                        r.font.color.rgb = _ppt_rgb(item["color"])

        elif op == "add_image":
            num = item.get("slide_number")
            if type(num) is not int or not 1 <= num <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            img_path = Path(str(item["path"]))
            if not img_path.is_file():
                raise ValueError(f"Image file not found: {img_path}")
            slide = prs.slides[num - 1]
            slide.shapes.add_picture(
                str(img_path),
                _pct_to_emu(item.get("x", 10), sw),
                _pct_to_emu(item.get("y", 20), sh),
                width=_pct_to_emu(item.get("w", 40), sw),
                height=_pct_to_emu(item["h"], sh) if "h" in item else None,
            )

        elif op == "delete_element":
            num = item.get("slide_number")
            el_id = item.get("element_id")
            if type(num) is not int or not 1 <= num <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            slide = prs.slides[num - 1]
            target = next((s for s in slide.shapes if s.shape_id == el_id), None)
            if target is None:
                raise ValueError("element_id not found on slide")
            elem = target._element
            elem.getparent().remove(elem)

        elif op == "set_notes":
            num = item.get("slide_number")
            if type(num) is not int or not 1 <= num <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            slide = prs.slides[num - 1]
            slide.notes_slide.notes_text_frame.text = str(item.get("notes", ""))

        elif op == "find_replace":
            needle = str(item.get("find", ""))
            replacement = str(item.get("replace", ""))
            if not needle:
                raise ValueError("find_replace requires non-empty 'find'")
            include_notes = bool(item.get("include_notes", True))
            for slide in prs.slides:
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        for p in shape.text_frame.paragraphs:
                            for r in p.runs:
                                if needle in r.text:
                                    r.text = r.text.replace(needle, replacement)
                    if shape.has_table:
                        for row in shape.table.rows:
                            for cell in row.cells:
                                for p in cell.text_frame.paragraphs:
                                    for r in p.runs:
                                        if needle in r.text:
                                            r.text = r.text.replace(needle, replacement)
                if include_notes and slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                    nt = slide.notes_slide.notes_text_frame.text
                    if needle in nt:
                        slide.notes_slide.notes_text_frame.text = nt.replace(needle, replacement)
        else:
            raise ValueError(f"Unsupported PowerPoint edit op: {op}")

    out = BytesIO()
    prs.save(out)
    result = out.getvalue()
    _guard_ooxml(result)
    return result


def patch_pptx(data, patches):
    from .render import _guard_ooxml

    _guard_ooxml(data)
    if not isinstance(patches, list) or not 1 <= len(patches) <= 200:
        raise ValueError("patches must contain 1 to 200 changes")
    # Route structural slide/element ops cleanly while preserving the byte-exact XML fast path for pure element patches.
    has_structural = any(
        isinstance(p, dict) and p.get("op") not in (None, "patch_element")
        for p in patches
    )
    if has_structural:
        current = data
        i = 0
        while i < len(patches):
            item = patches[i]
            if not isinstance(item, dict):
                raise ValueError("Each patch must be an object")
            if item.get("op") in (None, "patch_element"):
                batch = []
                while i < len(patches) and isinstance(patches[i], dict) and patches[i].get("op") in (None, "patch_element"):
                    batch.append(patches[i])
                    i += 1
                current = patch_pptx(current, batch)
            else:
                batch = []
                while i < len(patches) and isinstance(patches[i], dict) and patches[i].get("op") not in (None, "patch_element"):
                    batch.append(patches[i])
                    i += 1
                current = _apply_pptx_structural_ops(current, batch)
        return current
    if len(patches) > 50:
        raise ValueError("patches must contain 1 to 50 element changes")
    prs = Presentation(BytesIO(data))
    changed = {}
    with zipfile.ZipFile(BytesIO(data)) as source:
        if any(n.startswith("_xmlsignatures/") for n in source.namelist()):
            raise ValueError("Signed presentations cannot be patched")
        for patch in patches:
            if not isinstance(patch, dict):
                raise ValueError("Each patch must be an object")
            number, element_id = patch.get("slide_number"), patch.get("element_id")
            if not isinstance(number, int) or not 1 <= number <= len(prs.slides):
                raise ValueError("invalid_slide_number")
            # Resolve through package relationships; slide order need not match filenames.
            name = str(prs.slides[number - 1].part.partname).lstrip("/")
            if name not in changed:
                changed[name] = etree.fromstring(
                    source.read(name),
                    etree.XMLParser(resolve_entities=False, no_network=True),
                )
            root = changed[name]
            shapes = root.xpath(
                "./p:cSld/p:spTree/*[p:nvSpPr/p:cNvPr/@id=$id or p:nvPicPr/p:cNvPr/@id=$id or p:nvGraphicFramePr/p:cNvPr/@id=$id]",
                namespaces=NS,
                id=str(element_id),
            )
            if len(shapes) != 1:
                raise ValueError(
                    "element_id must identify an existing top-level element; read again"
                )
            shape = shapes[0]
            changes = patch.get("changes")
            allowed = {
                "x",
                "y",
                "w",
                "h",
                "text",
                "font_size",
                "font_name",
                "color",
                "bold",
                "italic",
            }
            if not isinstance(changes, dict) or not changes or set(changes) - allowed:
                raise ValueError("unsupported or empty element changes")
            if set(changes) & {"x", "y", "w", "h"}:
                transforms = shape.xpath("./p:spPr/a:xfrm | ./p:xfrm", namespaces=NS)
                if not transforms:
                    raise ValueError(
                        "element has inherited geometry; use an explicit object"
                    )
                transform = transforms[0]
                off, ext = transform.find("a:off", NS), transform.find("a:ext", NS)
                if off is None or ext is None:
                    raise ValueError("element geometry unavailable")
                slide_width = prs.slide_width or 0
                slide_height = prs.slide_height or 0
                if slide_width <= 0 or slide_height <= 0:
                    raise ValueError("Presentation slide dimensions are missing or invalid")
                raw_x, raw_y = off.get("x"), off.get("y")
                raw_cx, raw_cy = ext.get("cx"), ext.get("cy")
                if None in (raw_x, raw_y, raw_cx, raw_cy):
                    raise ValueError("element geometry unavailable")
                values = {
                    "x": int(raw_x) / slide_width * 100,
                    "y": int(raw_y) / slide_height * 100,
                    "w": int(raw_cx) / slide_width * 100,
                    "h": int(raw_cy) / slide_height * 100,
                }
                for key in values:
                    if key in changes:
                        value = float(changes[key])
                        if not math.isfinite(value) or not 0 <= value <= 100:
                            raise ValueError(
                                "geometry must be finite percentages between 0 and 100"
                            )
                        values[key] = value
                if (
                    values["w"] <= 0
                    or values["h"] <= 0
                    or values["x"] + values["w"] > 100.001
                    or values["y"] + values["h"] > 100.001
                ):
                    raise ValueError("element must remain inside slide")
                for key, node, attr, size in [
                    ("x", off, "x", prs.slide_width),
                    ("y", off, "y", prs.slide_height),
                    ("w", ext, "cx", prs.slide_width),
                    ("h", ext, "cy", prs.slide_height),
                ]:
                    node.set(attr, str(round(values[key] / 100 * size)))
            if set(changes) - {"x", "y", "w", "h"}:
                body = shape.find("p:txBody", NS)
                if body is None:
                    raise ValueError("element does not contain editable text")
                if "text" in changes:
                    text = changes["text"]
                    if not isinstance(text, str) or len(text) > 20000:
                        raise ValueError("text must contain at most 20000 characters")
                    texts = body.findall(".//a:t", NS)
                    if not texts:
                        raise ValueError(
                            "empty element has no text run; select another element"
                        )
                    texts[0].text = text
                    for node in texts[1:]:
                        node.text = ""
                for run in body.findall(".//a:r", NS):
                    props = run.find("a:rPr", NS)
                    if props is None:
                        props = etree.Element("{%s}rPr" % NS["a"])
                        run.insert(0, props)
                    if "font_size" in changes:
                        value = float(changes["font_size"])
                        if not math.isfinite(value) or not 6 <= value <= 144:
                            raise ValueError("font_size must be between 6 and 144 pt")
                        props.set("sz", str(round(value * 100)))
                    for key, attr in [("bold", "b"), ("italic", "i")]:
                        if key in changes:
                            if not isinstance(changes[key], bool):
                                raise ValueError(key + " must be boolean")
                            props.set(attr, "1" if changes[key] else "0")
                    if "color" in changes:
                        if not re.fullmatch(r"#[0-9a-fA-F]{6}", str(changes["color"])):
                            raise ValueError("color must be #RRGGBB")
                        for child in list(props):
                            if etree.QName(child).localname in {
                                "solidFill",
                                "noFill",
                                "gradFill",
                                "pattFill",
                                "blipFill",
                                "grpFill",
                            }:
                                props.remove(child)
                        fill = etree.Element("{%s}solidFill" % NS["a"])
                        props.insert(0, fill)
                        etree.SubElement(
                            fill, "{%s}srgbClr" % NS["a"], val=changes["color"][1:]
                        )
                    if "font_name" in changes:
                        font = changes["font_name"]
                        if (
                            not isinstance(font, str)
                            or not font.strip()
                            or len(font) > 128
                            or any(ord(c) < 32 for c in font)
                        ):
                            raise ValueError("invalid font_name")
                        for tag in ["latin", "ea", "cs"]:
                            child = props.find("a:" + tag, NS)
                            if child is None:
                                child = etree.SubElement(
                                    props, "{%s}%s" % (NS["a"], tag)
                                )
                            child.set("typeface", font)
        output = BytesIO()
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                value = (
                    etree.tostring(
                        changed[item.filename],
                        encoding="UTF-8",
                        xml_declaration=True,
                        standalone=True,
                    )
                    if item.filename in changed
                    else source.read(item)
                )
                info = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                info.compress_type = zipfile.ZIP_DEFLATED
                target.writestr(info, value)
    result = output.getvalue()
    _guard_ooxml(result)
    return result
