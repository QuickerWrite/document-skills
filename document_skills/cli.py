"""Portable command line interface; payloads are JSON files, never shell programs."""

import argparse
import json
import shutil
import sys
from pathlib import Path
from .io import read, write
from .render import _guard_ooxml, _libreoffice_pdf, _pdf_document, _page_png
from .spreadsheet import (
    audit_xlsx,
    create_xlsx,
    inspect_xlsx,
    edit_xlsx,
    csv_to_xlsx,
    xlsx_to_csv,
)
from .pdf import (
    contact_sheet_png,
    delete_pdf_pages,
    inspect_pdf,
    merge_pdfs,
    reorder_pdf_pages,
    rotate_pdf,
    search_pdf,
    split_pdf,
)
from .word import inspect_docx, edit_docx
from .pptx_patch import inspect_pptx, patch_pptx
from .render_word import render_word
from .render_ppt import render_ppt


def main(argv=None):
    parser = argparse.ArgumentParser(prog="document-skills")
    parser.add_argument("--version", action="version", version="0.2.2")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("doctor", help="Report optional conversion dependency")
    for cmd in (
        "create",
        "inspect",
        "edit",
        "validate",
        "audit",
        "render",
        "preview",
        "contact-sheet",
        "recalculate",
        "csv-import",
        "csv-export",
        "pdf-split",
        "pdf-rotate",
        "pdf-delete",
        "pdf-reorder",
        "pdf-search",
    ):
        p = sub.add_parser(cmd)
        p.add_argument("input", type=Path)
        if cmd in (
            "create",
            "edit",
            "render",
            "preview",
            "contact-sheet",
            "recalculate",
            "csv-import",
            "csv-export",
            "pdf-split",
            "pdf-rotate",
            "pdf-delete",
            "pdf-reorder",
        ):
            p.add_argument("output", type=Path)
            p.add_argument("--overwrite", action="store_true")
        if cmd == "edit":
            p.add_argument("--changes", type=Path, required=True)
        if cmd in ("inspect", "csv-export"):
            p.add_argument("--sheet")
            p.add_argument("--range", default="A1:T50")
        if cmd == "inspect":
            p.add_argument("--pages", help="1-based page range for PDF, e.g. '1-3,5'")
        if cmd == "preview":
            p.add_argument("--page", type=int, default=1)
            p.add_argument("--width", type=int, default=1000)
        if cmd == "contact-sheet":
            p.add_argument("--pages", help="1-based page range, e.g. '1-8'")
            p.add_argument("--cols", type=int, default=2)
            p.add_argument("--width", type=int, default=600)
        if cmd in ("pdf-split", "pdf-delete"):
            p.add_argument("--pages", required=True, help="1-based page range, e.g. '1-3,5'")
        if cmd == "pdf-rotate":
            p.add_argument("--degrees", type=int, required=True, help="Multiple of 90 (90, 180, 270)")
            p.add_argument("--pages", help="Optional 1-based page range")
        if cmd == "pdf-reorder":
            p.add_argument("--order", required=True, help="Comma-separated 1-based page order, e.g. '3,1,2'")
        if cmd == "pdf-search":
            p.add_argument("--query", required=True, help="Text to search")
            p.add_argument("--case-sensitive", action="store_true")

    p_merge = sub.add_parser("pdf-merge", help="Merge multiple PDFs in order")
    p_merge.add_argument("output", type=Path)
    p_merge.add_argument("inputs", type=Path, nargs="+")
    p_merge.add_argument("--overwrite", action="store_true")

    args = parser.parse_args(argv)
    try:
        if args.command == "doctor":
            import os

            binary = (
                os.environ.get("LIBREOFFICE_BIN")
                or shutil.which("libreoffice")
                or shutil.which("soffice")
            )
            print(
                json.dumps(
                    {
                        "libreoffice": binary,
                        "python": sys.version.split()[0],
                        "native_creation": True,
                        "pdf_tools": True,
                    }
                )
            )
            return 0
        if args.command == "pdf-merge":
            blobs = [read(path) for path in args.inputs]
            result = merge_pdfs(blobs)
            write(args.output, result, args.overwrite)
            return 0
        data = read(args.input)
        ext = args.input.suffix.lower()
        if args.command == "create":
            spec = json.loads(data)
            kind = args.output.suffix.lower()
            if kind == ".xlsx":
                result = create_xlsx(spec)
            elif kind == ".docx":
                result = render_word(
                    spec.get("title", ""),
                    spec["content"],
                    spec.get("styles", {}),
                    spec.get("options", {}),
                )
            elif kind == ".pptx":
                result = render_ppt(
                    spec.get("title", ""),
                    spec["content"],
                    spec.get("styles", {}),
                    spec.get("options", {}),
                )
            else:
                raise ValueError("Output must be .docx, .pptx or .xlsx")
            _guard_ooxml(result)
        elif args.command == "inspect":
            if ext == ".xlsx":
                result = inspect_xlsx(data, args.sheet, args.range)
            elif ext == ".docx":
                result = inspect_docx(data)
            elif ext == ".pptx":
                result = inspect_pptx(data)
            elif ext == ".pdf":
                result = inspect_pdf(data, args.pages)
            else:
                raise ValueError("Inspection supports docx, pptx, xlsx and pdf")
            print(json.dumps(result, ensure_ascii=False, default=str))
            return 0
        elif args.command == "validate":
            if ext == ".pdf":
                info = inspect_pdf(data, "1")
                print(
                    json.dumps(
                        {
                            "valid": True,
                            "page_count": info["page_count"],
                            "likely_scanned": info["likely_scanned"],
                            "scope": "PDF structure and parser readability; not visual QA",
                        }
                    )
                )
                return 0
            _guard_ooxml(data)
            if ext == ".xlsx":
                inspect_xlsx(data)
                audit = audit_xlsx(data)
                print(
                    json.dumps(
                        {
                            "valid": True,
                            "formula_errors": audit["error_count"],
                            "missing_formula_caches": audit["missing_cache_count"],
                            "scope": "package safety, parser readability and formula error scan; not full OOXML conformance or visual QA",
                        }
                    )
                )
                return 0
            elif ext == ".docx":
                inspect_docx(data)
            elif ext == ".pptx":
                inspect_pptx(data)
            else:
                raise ValueError("Validation supports docx, pptx, xlsx and pdf")
            print(
                json.dumps(
                    {
                        "valid": True,
                        "scope": "package safety and parser readability; not full OOXML conformance or visual QA",
                    }
                )
            )
            return 0
        elif args.command == "audit":
            if ext != ".xlsx":
                raise ValueError("Formula audit requires .xlsx")
            result = audit_xlsx(data)
            print(json.dumps(result, ensure_ascii=False, default=str))
            return 0 if result["clean"] else 2
        elif args.command == "edit":
            changes = json.loads(read(args.changes))
            editors = {".xlsx": edit_xlsx, ".docx": edit_docx, ".pptx": patch_pptx}
            if ext not in editors:
                raise ValueError("Unsupported edit format")
            result = editors[ext](data, changes)
        elif args.command == "render":
            result = _libreoffice_pdf(data, ext)
        elif args.command == "recalculate":
            from .render import recalculate_xlsx

            if ext != ".xlsx":
                raise ValueError("Recalculation requires .xlsx")
            result = recalculate_xlsx(data)
        elif args.command == "preview":
            pdf = data if ext == ".pdf" else _libreoffice_pdf(data, ext)
            document = _pdf_document(pdf)
            try:
                result = _page_png(document, args.page, args.width)[0]
            finally:
                document.close()
        elif args.command == "contact-sheet":
            pdf = data if ext == ".pdf" else _libreoffice_pdf(data, ext)
            result = contact_sheet_png(pdf, args.pages, args.cols, args.width)
        elif args.command == "pdf-split":
            if ext != ".pdf":
                raise ValueError("pdf-split requires .pdf")
            result = split_pdf(data, args.pages)
        elif args.command == "pdf-rotate":
            if ext != ".pdf":
                raise ValueError("pdf-rotate requires .pdf")
            result = rotate_pdf(data, args.degrees, args.pages)
        elif args.command == "pdf-delete":
            if ext != ".pdf":
                raise ValueError("pdf-delete requires .pdf")
            result = delete_pdf_pages(data, args.pages)
        elif args.command == "pdf-reorder":
            if ext != ".pdf":
                raise ValueError("pdf-reorder requires .pdf")
            order = [int(tok.strip()) for tok in args.order.split(",") if tok.strip()]
            result = reorder_pdf_pages(data, order)
        elif args.command == "pdf-search":
            if ext != ".pdf":
                raise ValueError("pdf-search requires .pdf")
            found = search_pdf(data, args.query, args.case_sensitive)
            print(json.dumps(found, ensure_ascii=False))
            return 0
        elif args.command == "csv-import":
            result = csv_to_xlsx(data.decode("utf-8-sig"))
        elif args.command == "csv-export":
            if not args.sheet:
                raise ValueError("--sheet is required")
            result = xlsx_to_csv(data, args.sheet, args.range).encode("utf-8-sig")
        write(args.output, result, args.overwrite)
        return 0
    except Exception as exc:
        print(f"{type(exc).__name__}: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
