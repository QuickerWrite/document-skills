"""Bounded PDF inspection, page manipulation, and visual QA contact-sheet helpers."""

from io import BytesIO
import math
from PIL import Image, ImageDraw
import pypdfium2 as pdfium
from .render import MAX_BYTES, MAX_PAGES, _bounded_bytes, _page_png, _pdf_document

MAX_MERGE_FILES = 32
MAX_CONTACT_PAGES = 24


def parse_page_ranges(spec: str | None, total_pages: int) -> list[int]:
    """Parse a 1-based page specification like '1-3, 5, 8-10' into page numbers."""
    if total_pages < 1:
        raise ValueError("PDF has no pages")
    if not spec or not spec.strip():
        return list(range(1, total_pages + 1))
    pages: list[int] = []
    for raw_part in spec.split(","):
        part = raw_part.strip()
        if not part:
            continue
        if "-" in part:
            pieces = part.split("-", 1)
            if len(pieces) != 2 or not pieces[0].strip().isdigit() or not pieces[1].strip().isdigit():
                raise ValueError(f"Invalid page range: {part}")
            start, end = int(pieces[0].strip()), int(pieces[1].strip())
            if start < 1 or end < start or end > total_pages:
                raise ValueError(f"Page range out of bounds (1..{total_pages}): {part}")
            pages.extend(range(start, end + 1))
        else:
            if not part.isdigit():
                raise ValueError(f"Invalid page number: {part}")
            num = int(part)
            if num < 1 or num > total_pages:
                raise ValueError(f"Page number out of bounds (1..{total_pages}): {num}")
            pages.append(num)
    if not pages:
        raise ValueError("Page selection resolved to zero pages")
    if len(pages) > MAX_PAGES:
        raise ValueError(f"Selected pages exceed limit ({MAX_PAGES})")
    return pages


def inspect_pdf(
    data: bytes,
    page_spec: str | None = None,
    max_chars: int = 20000,
) -> dict:
    """Return metadata, outline/TOC, page sizes, rotation, and bounded extracted text."""
    document = _pdf_document(data)
    try:
        total = len(document)
        selected = parse_page_ranges(page_spec, total)
        raw_meta = document.get_metadata_dict(skip_empty=True)
        metadata = {str(k): str(v) for k, v in raw_meta.items()}
        toc_items = []
        try:
            for item in document.get_toc():
                toc_items.append(
                    {
                        "level": item.level,
                        "title": item.title,
                        "page": (item.page_index + 1) if item.page_index is not None else None,
                    }
                )
        except Exception:
            toc_items = []

        pages_info = []
        remaining = max(0, int(max_chars))
        truncated = False
        text_pages = 0
        for num in selected:
            page = document[num - 1]
            try:
                width_pt, height_pt = page.get_size()
                rotation = page.get_rotation()
                textpage = page.get_textpage()
                try:
                    raw_text = textpage.get_text_bounded().strip()
                finally:
                    textpage.close()
                has_text = bool(raw_text)
                if has_text:
                    text_pages += 1
                if len(raw_text) > remaining:
                    snippet = raw_text[:remaining]
                    remaining = 0
                    truncated = True
                else:
                    snippet = raw_text
                    remaining -= len(raw_text)
                pages_info.append(
                    {
                        "page": num,
                        "width_pt": round(float(width_pt), 2),
                        "height_pt": round(float(height_pt), 2),
                        "rotation": int(rotation),
                        "has_text": has_text,
                        "text": snippet,
                    }
                )
            finally:
                page.close()
        return {
            "page_count": total,
            "inspected_pages": len(pages_info),
            "likely_scanned": len(pages_info) > 0 and text_pages == 0,
            "text_truncated": truncated,
            "metadata": metadata,
            "toc": toc_items[:100],
            "pages": pages_info,
        }
    finally:
        document.close()


def _save_pdf(document: pdfium.PdfDocument) -> bytes:
    output = BytesIO()
    document.save(output)
    result = _bounded_bytes(output.getvalue())
    if not result.startswith(b"%PDF-"):
        raise ValueError("Generated output is not a valid PDF")
    return result


def merge_pdfs(pdf_blobs: list[bytes]) -> bytes:
    """Merge 2..32 PDFs in order into a single bounded PDF."""
    if not 2 <= len(pdf_blobs) <= MAX_MERGE_FILES:
        raise ValueError(f"Expected 2 to {MAX_MERGE_FILES} PDF files to merge")
    target = pdfium.PdfDocument.new()
    total_pages = 0
    try:
        for blob in pdf_blobs:
            source = _pdf_document(blob)
            try:
                total_pages += len(source)
                if total_pages > MAX_PAGES:
                    raise ValueError(f"Merged PDF exceeds {MAX_PAGES} page limit")
                target.import_pages(source)
            finally:
                source.close()
        return _save_pdf(target)
    finally:
        target.close()


def split_pdf(data: bytes, page_spec: str) -> bytes:
    """Extract selected 1-based pages/ranges into a new PDF."""
    source = _pdf_document(data)
    target = pdfium.PdfDocument.new()
    try:
        pages = parse_page_ranges(page_spec, len(source))
        target.import_pages(source, pages=[num - 1 for num in pages])
        return _save_pdf(target)
    finally:
        target.close()
        source.close()


def rotate_pdf(data: bytes, degrees: int, page_spec: str | None = None) -> bytes:
    """Rotate selected (or all) pages clockwise by a multiple of 90 degrees."""
    if degrees % 90 != 0:
        raise ValueError("Rotation degrees must be a multiple of 90 (e.g. 90, 180, 270)")
    source = _pdf_document(data)
    try:
        pages = parse_page_ranges(page_spec, len(source))
        for num in pages:
            page = source[num - 1]
            try:
                current = int(page.get_rotation())
                page.set_rotation((current + degrees) % 360)
            finally:
                page.close()
        return _save_pdf(source)
    finally:
        source.close()


def delete_pdf_pages(data: bytes, page_spec: str) -> bytes:
    """Remove selected 1-based pages/ranges and return the remaining PDF."""
    source = _pdf_document(data)
    target = pdfium.PdfDocument.new()
    try:
        total = len(source)
        to_delete = set(parse_page_ranges(page_spec, total))
        keep = [i for i in range(1, total + 1) if i not in to_delete]
        if not keep:
            raise ValueError("Cannot delete all pages of a PDF")
        target.import_pages(source, pages=[num - 1 for num in keep])
        return _save_pdf(target)
    finally:
        target.close()
        source.close()


def reorder_pdf_pages(data: bytes, order: list[int]) -> bytes:
    """Reorder PDF pages according to a 1-based page list (e.g. [3, 1, 2])."""
    source = _pdf_document(data)
    target = pdfium.PdfDocument.new()
    try:
        total = len(source)
        if not isinstance(order, list) or not order or len(order) > MAX_PAGES:
            raise ValueError("order must be a non-empty list of 1-based page numbers")
        for num in order:
            if type(num) is not int or not 1 <= num <= total:
                raise ValueError(f"Page number out of bounds (1..{total}): {num}")
        target.import_pages(source, pages=[num - 1 for num in order])
        return _save_pdf(target)
    finally:
        target.close()
        source.close()


def search_pdf(data: bytes, query: str, case_sensitive: bool = False, max_matches: int = 100) -> dict:
    """Search extracted PDF text across all pages and return page numbers + snippets."""
    if not isinstance(query, str) or not query.strip():
        raise ValueError("Search query must be a non-empty string")
    document = _pdf_document(data)
    try:
        needle = query if case_sensitive else query.lower()
        matches = []
        for idx in range(len(document)):
            page = document[idx]
            try:
                tp = page.get_textpage()
                try:
                    text = tp.get_text_bounded()
                finally:
                    tp.close()
            finally:
                page.close()
            hay = text if case_sensitive else text.lower()
            pos = 0
            while len(matches) < max_matches:
                found = hay.find(needle, pos)
                if found == -1:
                    break
                start = max(0, found - 40)
                end = min(len(text), found + len(query) + 40)
                matches.append(
                    {
                        "page": idx + 1,
                        "snippet": text[start:end].replace("\r", " ").replace("\n", " ").strip(),
                    }
                )
                pos = found + len(query)
        return {"query": query, "match_count": len(matches), "matches": matches}
    finally:
        document.close()


def contact_sheet_png(
    data: bytes,
    page_spec: str | None = None,
    cols: int = 2,
    thumb_width: int = 600,
) -> bytes:
    """Render up to 24 PDF pages into a labeled grid PNG for rapid visual QA."""
    if not 1 <= cols <= 6:
        raise ValueError("Contact sheet columns must be between 1 and 6")
    if not 160 <= thumb_width <= 1600:
        raise ValueError("Thumbnail width must be between 160 and 1600")
    document = _pdf_document(data)
    try:
        pages = parse_page_ranges(page_spec, len(document))
        if len(pages) > MAX_CONTACT_PAGES:
            pages = pages[:MAX_CONTACT_PAGES]
        thumbs: list[tuple[int, Image.Image]] = []
        for num in pages:
            png_bytes, _, _ = _page_png(document, num, width=thumb_width)
            with Image.open(BytesIO(png_bytes)) as img:
                thumbs.append((num, img.convert("RGB")))
    finally:
        document.close()

    pad = 20
    label_h = 28
    cell_w = max(im.width for _, im in thumbs)
    cell_h = max(im.height for _, im in thumbs) + label_h
    rows = math.ceil(len(thumbs) / cols)
    sheet_w = cols * cell_w + (cols + 1) * pad
    sheet_h = rows * cell_h + (rows + 1) * pad

    canvas = Image.new("RGB", (sheet_w, sheet_h), (242, 240, 235))
    draw = ImageDraw.Draw(canvas)
    for idx, (page_num, im) in enumerate(thumbs):
        r, c = divmod(idx, cols)
        x = pad + c * (cell_w + pad)
        y = pad + r * (cell_h + pad)
        draw.rectangle(
            [x - 1, y - 1, x + cell_w + 1, y + cell_h + 1],
            outline=(205, 200, 192),
            fill=(255, 255, 255),
        )
        draw.text((x + 8, y + 6), f"Page {page_num}", fill=(60, 56, 52))
        canvas.paste(im, (x, y + label_h))

    out = BytesIO()
    canvas.save(out, format="PNG")
    result = _bounded_bytes(out.getvalue())
    if len(result) > MAX_BYTES:
        raise ValueError("Contact sheet exceeds size limit")
    return result
