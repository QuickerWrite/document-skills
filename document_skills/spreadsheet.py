"""Bounded XLSX workflows. Strings are literal; formulas are always explicit."""

from io import BytesIO, StringIO
import csv
import math
import re
from copy import copy
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, ScatterChart, Reference
from openpyxl.styles import Border, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import range_boundaries
from .render import _guard_ooxml, _check_formula, _bounded_bytes

MAX_CELLS = 200_000


def bounds(reference):
    values = range_boundaries(reference)
    a, b, c, d = values
    if None in values or not (1 <= a <= c <= 16384 and 1 <= b <= d <= 1048576):
        raise ValueError("Expected a bounded A1 range")
    if (c - a + 1) * (d - b + 1) > MAX_CELLS:
        raise ValueError("Range exceeds 200000 cells")
    return values


def set_cell(cell, value):
    if isinstance(value, dict):
        if set(value) != {"formula"}:
            raise ValueError("Formula objects require exactly one formula field")
        _check_formula(value["formula"])
        cell.value = value["formula"]
    else:
        if isinstance(value, float) and not math.isfinite(value):
            raise ValueError("Nonfinite numbers cannot be stored")
        if isinstance(value, str) and len(value) > 32767:
            raise ValueError("Cell text exceeds Excel limit")
        cell.value = value
        if isinstance(value, str):
            cell.data_type = "s"


def save(workbook):
    output = BytesIO()
    workbook.save(output)
    result = _bounded_bytes(output.getvalue())
    _guard_ooxml(result)
    return result


def create_xlsx(spec):
    """Create sheets with rows, styles, filters, freeze panes and native charts."""
    sheets = spec.get("sheets", [])
    if not 1 <= len(sheets) <= 100:
        raise ValueError("Expected 1 to 100 sheets")
    workbook = Workbook()
    workbook.remove(workbook.active)
    count = 0
    for sheet in sheets:
        name = sheet["name"]
        if name in workbook.sheetnames or not name or len(name) > 31:
            raise ValueError("Sheet names must be unique and at most 31 characters")
        ws = workbook.create_sheet(name)
        rows = sheet.get("rows", [])
        for r, row in enumerate(rows, 1):
            count += len(row)
            if count > MAX_CELLS or r > 1048576 or len(row) > 16384:
                raise ValueError("Workbook exceeds cell limit")
            for c, value in enumerate(row, 1):
                set_cell(ws.cell(r, c), value)
        ws.freeze_panes = sheet.get("freeze_panes")
        if sheet.get("auto_filter"):
            ws.auto_filter.ref = ws.dimensions
        for col, width in sheet.get("widths", {}).items():
            if not isinstance(width, (float, int)) or not 1 <= width <= 255:
                raise ValueError("Column width must be 1 to 255")
            bounds(col + "1")
            ws.column_dimensions[col].width = width
        styles = sheet.get("styles", [])
        if len(styles) > 1000:
            raise ValueError("Expected at most 1000 styles per sheet")
        styled_cells = 0
        for item in styles:
            styled_cells = apply_style(ws, item, styled_cells)
        for item in sheet.get("charts", []):
            chart_type = item.get("type", "bar")
            if chart_type not in {"bar", "line"}:
                raise ValueError("Charts support bar or line")
            chart = BarChart() if chart_type == "bar" else LineChart()
            a, b, c, d = bounds(item["data"])
            chart.add_data(
                Reference(ws, min_col=a, min_row=b, max_col=c, max_row=d),
                titles_from_data=True,
            )
            if item.get("categories"):
                a, b, c, d = bounds(item["categories"])
                chart.set_categories(
                    Reference(ws, min_col=a, min_row=b, max_col=c, max_row=d)
                )
            chart.title = item.get("title", "")
            bounds(item.get("anchor", "E2"))
            ws.add_chart(chart, item.get("anchor", "E2"))
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    return save(workbook)


def _hex_color(value: str) -> str:
    if not isinstance(value, str) or not re.fullmatch(r"#?[0-9a-fA-F]{6}([0-9a-fA-F]{2})?", value.strip()):
        raise ValueError("Expected hex color value")
    return value.strip().lstrip("#").upper()


def apply_style(ws, item, styled_cells=0):
    allowed = {
        "range",
        "bold",
        "italic",
        "font_size",
        "font_name",
        "font_color",
        "fill",
        "number_format",
        "wrap_text",
        "align",
        "valign",
        "border",
    }
    if set(item) - allowed:
        raise ValueError("Unsupported style property")
    a, b, c, d = bounds(item["range"])
    styled_cells += (c - a + 1) * (d - b + 1)
    if styled_cells > MAX_CELLS:
        raise ValueError("Styled cells exceed 200000 cell limit")
    font_color = _hex_color(item["font_color"]) if "font_color" in item else None
    fill_color = _hex_color(item["fill"]) if "fill" in item else None
    border_obj = None
    if "border" in item and item["border"]:
        bstyle = str(item["border"]) if isinstance(item["border"], str) else "thin"
        if bstyle not in {"thin", "medium", "thick", "dashed", "dotted", "double"}:
            raise ValueError(f"Unsupported border style: {bstyle}")
        side = Side(style=bstyle, color="CBD5E1")
        border_obj = Border(left=side, right=side, top=side, bottom=side)
    for row in ws.iter_rows(min_row=b, max_row=d, min_col=a, max_col=c):
        for cell in row:
            if any(k in item for k in ("bold", "italic", "font_size", "font_name")) or font_color is not None:
                font = copy(cell.font)
                if "bold" in item:
                    font.bold = bool(item["bold"])
                if "italic" in item:
                    font.italic = bool(item["italic"])
                if "font_size" in item and item["font_size"] is not None:
                    font.size = float(item["font_size"])
                if "font_name" in item and item["font_name"]:
                    font.name = str(item["font_name"])
                if font_color is not None:
                    font.color = font_color
                cell.font = font
            if fill_color is not None:
                cell.fill = PatternFill("solid", fgColor=fill_color)
            if "number_format" in item:
                cell.number_format = item["number_format"]
            if any(k in item for k in ("wrap_text", "align", "valign")):
                alignment = copy(cell.alignment)
                if "wrap_text" in item:
                    alignment.wrap_text = bool(item["wrap_text"])
                if "align" in item and item["align"]:
                    alignment.horizontal = str(item["align"])
                if "valign" in item and item["valign"]:
                    alignment.vertical = str(item["valign"])
                cell.alignment = alignment
            if border_obj is not None:
                cell.border = border_obj
    return styled_cells


def inspect_xlsx(data, sheet=None, cell_range="A1:T50"):
    """Return formulas and cached values separately; caches may be stale."""
    _guard_ooxml(data)
    a, b, c, d = bounds(cell_range)
    wb = load_workbook(BytesIO(data), read_only=True, data_only=False)
    cached = load_workbook(BytesIO(data), read_only=True, data_only=True)
    try:
        result = {
            "sheets": [],
            "cache_notice": "Cached values may be absent or stale; inspection does not calculate formulas.",
        }
        for name in [sheet] if sheet else wb.sheetnames:
            rows = wb[name].iter_rows(min_row=b, max_row=d, min_col=a, max_col=c)
            values = cached[name].iter_rows(min_row=b, max_row=d, min_col=a, max_col=c)
            cells = []
            for row, cache in zip(rows, values):
                for cell, value in zip(row, cache):
                    if cell.value is None:
                        continue
                    cells.append(
                        {
                            "cell": cell.coordinate,
                            "value": cell.value,
                            "type": cell.data_type,
                            "cached": value.value if cell.data_type == "f" else None,
                            "error": value.data_type == "e" or cell.data_type == "e",
                        }
                    )
            result["sheets"].append(
                {
                    "name": name,
                    "rows": wb[name].max_row,
                    "columns": wb[name].max_column,
                    "cells": cells,
                }
            )
        return result
    finally:
        wb.close()
        cached.close()


def _add_chart_to_sheet(ws, item: dict) -> None:
    chart_type = item.get("type", "bar")
    chart_map = {
        "bar": BarChart,
        "line": LineChart,
        "pie": PieChart,
        "scatter": ScatterChart,
    }
    if chart_type not in chart_map:
        raise ValueError("Charts support bar, line, pie, or scatter")
    chart = chart_map[chart_type]()
    a, b, c, d = bounds(item["data"])
    data_ref = Reference(ws, min_col=a, min_row=b, max_col=c, max_row=d)
    if chart_type == "scatter":
        if not item.get("categories"):
            raise ValueError("Scatter chart requires 'categories' (X values range)")
        xa, xb, xc, xd = bounds(item["categories"])
        x_ref = Reference(ws, min_col=xa, min_row=xb, max_col=xc, max_row=xd)
        from openpyxl.chart import Series

        series = Series(data_ref, x_ref, title_from_data=True)
        chart.series.append(series)
    else:
        chart.add_data(data_ref, titles_from_data=True)
        if item.get("categories"):
            ca, cb, cc, cd = bounds(item["categories"])
            chart.set_categories(Reference(ws, min_col=ca, min_row=cb, max_col=cc, max_row=cd))
    chart.title = item.get("title", "")
    bounds(item.get("anchor", "E2"))
    ws.add_chart(chart, item.get("anchor", "E2"))


def edit_xlsx(data, changes):
    """Apply comprehensive workbook edits (cells, ranges, styles, sheets, rows/cols, merge, widths, charts, find/replace)."""
    _guard_ooxml(data)
    if not isinstance(changes, list) or not 1 <= len(changes) <= 1000:
        raise ValueError("Expected 1 to 1000 changes")
    wb = load_workbook(BytesIO(data))
    try:
        styled_cells = 0
        for change in changes:
            if not isinstance(change, dict):
                raise ValueError("Each change must be an object")
            op = change.get("op")
            if op is None:
                ws = wb[change["sheet"]]
                if "cell" in change:
                    a, b, c, d = bounds(change["cell"])
                    if (a, b) != (c, d):
                        raise ValueError("Expected one cell")
                    set_cell(ws.cell(b, a), change["value"])
                elif "style" in change:
                    styled_cells = apply_style(ws, change["style"], styled_cells)
                else:
                    raise ValueError("Expected cell/value, style, or op")
                continue

            if op == "set_cell":
                ws = wb[change["sheet"]]
                a, b, c, d = bounds(change["cell"])
                if (a, b) != (c, d):
                    raise ValueError("Expected one cell")
                set_cell(ws.cell(b, a), change["value"])
            elif op == "set_range":
                ws = wb[change["sheet"]]
                a, b, c, d = bounds(change["start_cell"])
                if (a, b) != (c, d):
                    raise ValueError("start_cell must be a single cell")
                rows_data = change.get("rows", [])
                if not isinstance(rows_data, list):
                    raise ValueError("set_range requires a 2D rows list")
                for r_off, row_vals in enumerate(rows_data):
                    for c_off, val in enumerate(row_vals):
                        set_cell(ws.cell(b + r_off, a + c_off), val)
            elif op == "style":
                ws = wb[change["sheet"]]
                styled_cells = apply_style(ws, change["style"], styled_cells)
            elif op == "add_sheet":
                name = str(change["name"])
                if not name or len(name) > 31 or name in wb.sheetnames:
                    raise ValueError("Sheet name must be unique and 1..31 chars")
                ws = wb.create_sheet(title=name, index=change.get("index"))
                for r_i, row_vals in enumerate(change.get("rows", []), 1):
                    for c_i, val in enumerate(row_vals, 1):
                        set_cell(ws.cell(r_i, c_i), val)
            elif op == "rename_sheet":
                ws = wb[change["sheet"]]
                new_name = str(change["new_name"])
                if not new_name or len(new_name) > 31 or new_name in wb.sheetnames:
                    raise ValueError("Invalid or duplicate new sheet name")
                ws.title = new_name
            elif op == "delete_sheet":
                if len(wb.sheetnames) <= 1:
                    raise ValueError("Cannot delete the last remaining sheet")
                del wb[change["sheet"]]
            elif op == "copy_sheet":
                ws = wb[change["sheet"]]
                new_name = str(change["new_name"])
                if not new_name or len(new_name) > 31 or new_name in wb.sheetnames:
                    raise ValueError("Invalid or duplicate copy sheet name")
                copied = wb.copy_worksheet(ws)
                copied.title = new_name
            elif op == "insert_rows":
                ws = wb[change["sheet"]]
                ws.insert_rows(int(change["row"]), amount=int(change.get("amount", 1)))
            elif op == "delete_rows":
                ws = wb[change["sheet"]]
                ws.delete_rows(int(change["row"]), amount=int(change.get("amount", 1)))
            elif op == "insert_cols":
                ws = wb[change["sheet"]]
                col_idx = change["col"] if isinstance(change["col"], int) else column_index_from_string(str(change["col"]))
                ws.insert_cols(col_idx, amount=int(change.get("amount", 1)))
            elif op == "delete_cols":
                ws = wb[change["sheet"]]
                col_idx = change["col"] if isinstance(change["col"], int) else column_index_from_string(str(change["col"]))
                ws.delete_cols(col_idx, amount=int(change.get("amount", 1)))
            elif op == "merge_cells":
                ws = wb[change["sheet"]]
                bounds(change["range"])
                ws.merge_cells(change["range"])
            elif op == "unmerge_cells":
                ws = wb[change["sheet"]]
                bounds(change["range"])
                ws.unmerge_cells(change["range"])
            elif op == "set_column_widths":
                ws = wb[change["sheet"]]
                for col, width in change.get("widths", {}).items():
                    if not isinstance(width, (int, float)) or not 1 <= width <= 255:
                        raise ValueError("Column width must be 1..255")
                    bounds(f"{col}1")
                    ws.column_dimensions[col].width = width
            elif op == "auto_fit_columns":
                ws = wb[change["sheet"]]
                min_w = float(change.get("min_width", 8))
                max_w = float(change.get("max_width", 50))
                for col_idx in range(1, (ws.max_column or 0) + 1):
                    letter = get_column_letter(col_idx)
                    longest = 0
                    for row_idx in range(1, min(ws.max_row or 0, 1000) + 1):
                        val = ws.cell(row_idx, col_idx).value
                        if val is not None:
                            text = str(val)
                            # CJK chars take ~2x display width
                            width_est = sum(2 if ord(ch) > 127 else 1 for ch in text)
                            longest = max(longest, width_est)
                    if longest > 0:
                        ws.column_dimensions[letter].width = max(min_w, min(max_w, longest + 3))
            elif op == "set_row_heights":
                ws = wb[change["sheet"]]
                for row_str, height in change.get("heights", {}).items():
                    row_num = int(row_str)
                    if not 1 <= row_num <= 1048576 or not 1 <= float(height) <= 409:
                        raise ValueError("Row height out of bounds")
                    ws.row_dimensions[row_num].height = float(height)
            elif op == "freeze_panes":
                ws = wb[change["sheet"]]
                cell_ref = change.get("cell")
                if cell_ref:
                    bounds(cell_ref)
                ws.freeze_panes = cell_ref
            elif op == "set_auto_filter":
                ws = wb[change["sheet"]]
                rng = change.get("range")
                ws.auto_filter.ref = rng if rng else (ws.dimensions if change.get("enabled", True) else None)
            elif op == "add_chart":
                ws = wb[change["sheet"]]
                _add_chart_to_sheet(ws, change["chart"])
            elif op == "find_replace":
                needle = str(change.get("find", ""))
                replacement = str(change.get("replace", ""))
                if not needle:
                    raise ValueError("find_replace requires non-empty 'find'")
                targets = [wb[change["sheet"]]] if change.get("sheet") else [wb[n] for n in wb.sheetnames]
                for ws in targets:
                    for row in ws.iter_rows():
                        for cell in row:
                            if isinstance(cell.value, str) and not cell.value.startswith("=") and needle in cell.value:
                                cell.value = cell.value.replace(needle, replacement)
            else:
                raise ValueError(f"Unsupported Excel edit op: {op}")
        return save(wb)
    finally:
        wb.close()


def csv_to_xlsx(text, sheet="Data"):
    if len(text.encode("utf-8")) > 20 * 1024 * 1024:
        raise ValueError("CSV exceeds 20 MiB")
    # CSV is data, never executable formulas; retain identifiers and leading zeros.
    return create_xlsx(
        {"sheets": [{"name": sheet, "rows": list(csv.reader(StringIO(text)))}]}
    )


def xlsx_to_csv(data, sheet, cell_range="A1:T50"):
    _guard_ooxml(data)
    a, b, c, d = bounds(cell_range)
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    output = StringIO(newline="")
    try:
        writer = csv.writer(output)
        for row in wb[sheet].iter_rows(
            min_row=b, max_row=d, min_col=a, max_col=c, values_only=True
        ):
            # Prefix dangerous textual values for spreadsheet consumers.
            writer.writerow(
                [
                    (
                        "'" + v
                        if isinstance(v, str)
                        and v.lstrip().startswith(("=", "+", "-", "@"))
                        else v
                    )
                    for v in row
                ]
            )
        return output.getvalue()
    finally:
        wb.close()


EXCEL_ERROR_TOKENS = {
    "#REF!",
    "#DIV/0!",
    "#VALUE!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
}


def audit_xlsx(data, max_findings=200):
    """Audit all sheets for formula error tokens and missing cached formula values."""
    _guard_ooxml(data)
    wb = load_workbook(BytesIO(data), read_only=True, data_only=False)
    cached = load_workbook(BytesIO(data), read_only=True, data_only=True)
    try:
        formula_count = 0
        missing_cache_count = 0
        errors = []
        missing_caches = []
        for name in wb.sheetnames:
            ws_f = wb[name]
            ws_v = cached[name]
            for row_f, row_v in zip(ws_f.iter_rows(), ws_v.iter_rows()):
                for cell_f, cell_v in zip(row_f, row_v):
                    raw_val = cell_f.value
                    cached_val = cell_v.value
                    is_formula = cell_f.data_type == "f" or (
                        isinstance(raw_val, str) and raw_val.startswith("=")
                    )
                    if is_formula:
                        formula_count += 1
                        if cached_val is None:
                            missing_cache_count += 1
                            if len(missing_caches) < max_findings:
                                missing_caches.append(
                                    {
                                        "sheet": name,
                                        "cell": cell_f.coordinate,
                                        "formula": raw_val,
                                    }
                                )
                    err_token = None
                    if cell_v.data_type == "e" or (
                        isinstance(cached_val, str) and cached_val in EXCEL_ERROR_TOKENS
                    ):
                        err_token = str(cached_val)
                    elif cell_f.data_type == "e" or (
                        isinstance(raw_val, str) and raw_val in EXCEL_ERROR_TOKENS
                    ):
                        err_token = str(raw_val)
                    if err_token is not None and len(errors) < max_findings:
                        errors.append(
                            {
                                "sheet": name,
                                "cell": cell_f.coordinate,
                                "error": err_token,
                                "formula": raw_val if is_formula else None,
                            }
                        )
        return {
            "clean": len(errors) == 0,
            "sheet_count": len(wb.sheetnames),
            "formula_count": formula_count,
            "error_count": len(errors),
            "missing_cache_count": missing_cache_count,
            "errors": errors,
            "missing_caches": missing_caches,
        }
    finally:
        wb.close()
        cached.close()
