"""
xlsx_reader.py — XLSX → JSON Snapshot for AI editing.

Uses xlwings to read Excel files, which requires Microsoft Excel to be
installed. This allows reading computed formula values (not just formula
strings), which is essential for AI to understand actual data.

Captures per-cell:
  - address, value (computed), formula string, data_type
  - format: font, fill_color, bold, number_format
  - merged cell ranges per sheet
"""

from __future__ import annotations

import colorsys
import json
import os
import xml.etree.ElementTree as ET
from typing import Any, Optional

from .streaming import estimate_xlsx_metrics


_DEFAULT_THEME_PALETTE: dict[int, str] = {
    0: "FFFFFF",  # lt1
    1: "000000",  # dk1
    2: "E7E6E6",  # lt2
    3: "44546A",  # dk2
    4: "4472C4",  # accent1
    5: "ED7D31",  # accent2
    6: "A5A5A5",  # accent3
    7: "FFC000",  # accent4
    8: "5B9BD5",  # accent5
    9: "70AD47",  # accent6
    10: "0563C1", # hlink
    11: "954F72", # folHlink
}


def _extract_workbook_theme_palette(wb: Any) -> dict[int, str]:
    """Parse Office theme1.xml `<a:clrScheme>` from openpyxl workbook if present."""
    palette = dict(_DEFAULT_THEME_PALETTE)
    raw_theme = getattr(wb, "loaded_theme", None)
    if not raw_theme:
        return palette
    try:
        root = ET.fromstring(raw_theme if isinstance(raw_theme, (bytes, str)) else bytes(raw_theme))
        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        slot_to_idx = {
            f"{{{a_ns}}}lt1": 0,
            f"{{{a_ns}}}dk1": 1,
            f"{{{a_ns}}}lt2": 2,
            f"{{{a_ns}}}dk2": 3,
            f"{{{a_ns}}}accent1": 4,
            f"{{{a_ns}}}accent2": 5,
            f"{{{a_ns}}}accent3": 6,
            f"{{{a_ns}}}accent4": 7,
            f"{{{a_ns}}}accent5": 8,
            f"{{{a_ns}}}accent6": 9,
            f"{{{a_ns}}}hlink": 10,
            f"{{{a_ns}}}folHlink": 11,
        }
        clr_scheme = root.find(f".//{{{a_ns}}}clrScheme")
        if clr_scheme is None:
            return palette
        for child in clr_scheme:
            idx = slot_to_idx.get(child.tag)
            if idx is None:
                continue
            srgb = child.find(f"{{{a_ns}}}srgbClr")
            if srgb is not None and srgb.attrib.get("val"):
                palette[idx] = srgb.attrib["val"][-6:].upper()
            else:
                sysc = child.find(f"{{{a_ns}}}sysClr")
                if sysc is not None and sysc.attrib.get("lastClr"):
                    palette[idx] = sysc.attrib["lastClr"][-6:].upper()
    except Exception:
        pass
    return palette


def _apply_theme_tint(hex6: str, tint: float) -> str:
    if not tint:
        return hex6.upper()
    r = int(hex6[0:2], 16) / 255.0
    g = int(hex6[2:4], 16) / 255.0
    b = int(hex6[4:6], 16) / 255.0
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    if tint < 0:
        l = max(0.0, l * (1.0 + tint))
    else:
        l = min(1.0, l * (1.0 - tint) + tint)
    r2, g2, b2 = colorsys.hls_to_rgb(h, l, s)
    return f"{int(round(r2 * 255)):02X}{int(round(g2 * 255)):02X}{int(round(b2 * 255)):02X}"


def _extract_openpyxl_color_hex(color_obj: Any, theme_palette: dict[int, str]) -> str | None:
    """Resolve explicit RGB, Office theme+tint, or indexed OpenPyXL color without turning themes into #000000."""
    if color_obj is None:
        return None
    ctype = getattr(color_obj, "type", None)
    if ctype == "theme":
        theme_idx = getattr(color_obj, "theme", None)
        if isinstance(theme_idx, int) and theme_idx in theme_palette:
            base_hex = theme_palette[theme_idx]
            tint = float(getattr(color_obj, "tint", 0.0) or 0.0)
            return f"#{_apply_theme_tint(base_hex, tint)}"
        return None
    if ctype == "indexed":
        try:
            from openpyxl.styles.colors import COLOR_INDEX

            idx = getattr(color_obj, "indexed", None)
            if isinstance(idx, int) and 0 <= idx < len(COLOR_INDEX):
                val = str(COLOR_INDEX[idx])
                return f"#{val[-6:]}"
        except Exception:
            pass
        return None
    rgb_val = getattr(color_obj, "rgb", None)
    if ctype == "rgb" and isinstance(rgb_val, str) and len(rgb_val) >= 6:
        return f"#{rgb_val[-6:]}"
    return None


def _get_color_hex(xw_color) -> str | None:
    """Convert xlwings color tuple (R, G, B) or None to hex string."""
    if xw_color is None:
        return None
    try:
        r, g, b = int(xw_color[0]), int(xw_color[1]), int(xw_color[2])
        return f"#{r:02X}{g:02X}{b:02X}"
    except Exception:
        return None


def _col_index_to_letter(col_index: int) -> str:
    """Convert 1-based column index to Excel letter (1=A, 27=AA, ...)."""
    result = ""
    while col_index > 0:
        col_index, remainder = divmod(col_index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _serialise_sheet(sheet, include_range: str | None = None) -> dict[str, Any]:
    """
    Serialise a single xlwings Sheet to a dict.

    Args:
        sheet:         xlwings Sheet object.
        include_range: Optional Excel range string to limit output (e.g. 'A1:H20').
    """
    used = sheet.used_range
    if used is None:
        return {
            "sheet_name": sheet.name,
            "used_range": None,
            "cells": [],
            "merged_cells": [],
        }

    if include_range:
        rng = sheet.range(include_range)
    else:
        rng = used

    used_address = used.address.replace("$", "")

    cells_data = []
    for cell in rng:
        addr = cell.address.replace("$", "")
        value = cell.value
        formula_str = None

        # Read formula separately
        try:
            f = cell.formula
            if f and str(f).startswith("="):
                formula_str = f
        except Exception:
            pass

        # Data type
        if value is None:
            dtype = "empty"
        elif isinstance(value, bool):
            dtype = "boolean"
        elif isinstance(value, (int, float)):
            dtype = "number"
        elif isinstance(value, str):
            dtype = "string"
        else:
            # datetime or other
            dtype = type(value).__name__

        # Format attributes
        fmt: dict[str, Any] = {}
        try:
            font = cell.font
            fmt["font_name"]     = font.name
            fmt["font_size"]     = font.size
            fmt["bold"]          = font.bold
            fmt["italic"]        = font.italic
            fmt["underline"]     = font.underline
            fmt["font_color"]    = _get_color_hex(font.color)
        except Exception:
            pass
        try:
            fmt["fill_color"]    = _get_color_hex(cell.color)
        except Exception:
            pass
        try:
            fmt["number_format"] = cell.number_format
        except Exception:
            pass

        # Merged state
        merged = False
        try:
            merged = cell.merge_area.address != cell.address
        except Exception:
            pass

        cells_data.append({
            "address":   addr,
            "value":     value if not hasattr(value, "isoformat") else value.isoformat(),
            "formula":   formula_str,
            "data_type": dtype,
            "format":    fmt,
            "merged":    merged,
        })

    # Merged cell ranges
    merged_cells: list[str] = []
    try:
        for area in sheet.used_range.merge_areas:
            merged_cells.append(area.address.replace("$", ""))
    except Exception:
        pass

    return {
        "sheet_name":   sheet.name,
        "used_range":   used_address,
        "cells":        cells_data,
        "merged_cells": merged_cells,
    }


def _build_pagination_meta(
    total_rows: int,
    total_cols: int,
    row_offset: int,
    row_limit: Optional[int],
    returned_rows: int,
    max_cols: Optional[int] = None,
) -> dict[str, Any]:
    """Build normalized pagination metadata for spreadsheet preview slices."""
    has_more = (row_offset + returned_rows) < total_rows if row_limit is not None else False
    return {
        "total_rows": total_rows,
        "total_cols": total_cols,
        "row_offset": row_offset,
        "row_limit": row_limit,
        "max_cols": max_cols,
        "returned_rows": returned_rows,
        "has_more": has_more,
    }


def _read_xlsx_openpyxl(
    xlsx_path: str,
    sheet_name: str | None = None,
    cell_range: str | None = None,
    row_offset: int = 0,
    row_limit: int | None = None,
    max_cols: int | None = None,
) -> dict[str, Any]:
    """
    Zero-dependency OpenPyXL reader supporting fast paged slices and lazy formula value lookup.
    Does not require Microsoft Excel to be installed.
    """
    import openpyxl
    from openpyxl.cell.cell import MergedCell
    from openpyxl.utils import get_column_letter

    wb_form = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_val = None
    ast_eval = None
    theme_palette = _extract_workbook_theme_palette(wb_form)
    try:
        target_sheets = [sheet_name] if sheet_name else wb_form.sheetnames
        sheets_data = []

        for sname in target_sheets:
            if sname not in wb_form.sheetnames:
                raise ValueError(f"Sheet '{sname}' not found. Available: {wb_form.sheetnames}")
            ws_form = wb_form[sname]
            total_rows = ws_form.max_row or 0
            total_cols = ws_form.max_column or 0

            merged_cells = [str(r.coord).replace("$", "") for r in ws_form.merged_cells.ranges]
            merged_coords_set = set()
            for m_range in ws_form.merged_cells.ranges:
                min_col, min_row, max_col, max_row = m_range.bounds
                for r in range(min_row, max_row + 1):
                    for c in range(min_col, max_col + 1):
                        if (r, c) != (min_row, min_col):
                            merged_coords_set.add((r, c))

            effective_cols = min(total_cols, max_cols) if (max_cols and total_cols) else total_cols
            returned_rows = 0

            if cell_range:
                cells_matrix = ws_form[cell_range]
                if isinstance(cells_matrix, tuple):
                    if len(cells_matrix) > 0 and not isinstance(cells_matrix[0], (tuple, list)):
                        cell_list = list(cells_matrix)
                    else:
                        cell_list = [c for row in cells_matrix for c in row]
                else:
                    cell_list = [cells_matrix]
                used_address = cell_range.replace("$", "")
                returned_rows = len({c.row for c in cell_list})
            else:
                start_row = max(1, int(row_offset) + 1)
                if row_limit is not None:
                    end_row = min(max(total_rows, 1), start_row + max(1, int(row_limit)) - 1)
                else:
                    end_row = max(total_rows, 1)

                if total_rows == 0 or start_row > max(total_rows, 1):
                    cell_list = []
                    returned_rows = 0
                else:
                    max_c_bound = max(1, effective_cols)
                    cell_list = [
                        c
                        for row in ws_form.iter_rows(
                            min_row=start_row,
                            max_row=end_row,
                            min_col=1,
                            max_col=max_c_bound,
                        )
                        for c in row
                    ]
                    returned_rows = max(0, end_row - start_row + 1)

                max_c_letter = get_column_letter(effective_cols) if effective_cols else "A"
                used_address = f"A1:{max_c_letter}{total_rows or 1}"

            has_formulas = any(
                isinstance(c.value, str) and c.value.startswith("=") for c in cell_list
            )
            ws_val = None
            if has_formulas:
                if wb_val is None:
                    try:
                        wb_val = openpyxl.load_workbook(xlsx_path, data_only=True)
                    except Exception:
                        wb_val = None
                if wb_val and sname in wb_val.sheetnames:
                    ws_val = wb_val[sname]

            cells_data = []
            for c in cell_list:
                addr = c.coordinate
                val = None
                if ws_val is not None and isinstance(c.value, str) and c.value.startswith("="):
                    try:
                        val = ws_val.cell(row=c.row, column=c.column).value
                    except Exception:
                        pass
                if val is None and isinstance(c.value, str) and c.value.startswith("="):
                    if ast_eval is None:
                        try:
                            from .formula_evaluator import ASTFormulaEvaluator
                            from .formula_lexer import _scalar_value

                            ast_eval = ASTFormulaEvaluator(wb_form)
                        except Exception:
                            ast_eval = False
                    if ast_eval:
                        try:
                            ev = ast_eval.get_cell_value(sname, addr)
                            if isinstance(ev, list):
                                ev = _scalar_value(ev)
                            val = ev
                        except Exception:
                            pass
                if val is None and not (isinstance(c.value, str) and c.value.startswith("=")):
                    val = c.value

                formula_str = None
                raw_v = c.value
                if isinstance(raw_v, str) and raw_v.startswith("="):
                    formula_str = raw_v

                if val is None:
                    dtype = "empty"
                elif isinstance(val, bool):
                    dtype = "boolean"
                elif isinstance(val, (int, float)):
                    dtype = "number"
                elif isinstance(val, str):
                    dtype = "string"
                else:
                    dtype = type(val).__name__

                fmt: dict[str, Any] = {}
                if c.font:
                    fmt["font_name"] = c.font.name
                    fmt["font_size"] = c.font.size
                    fmt["bold"] = bool(c.font.bold)
                    fmt["italic"] = bool(c.font.italic)
                    fmt["underline"] = bool(c.font.underline)
                    fc_hex = _extract_openpyxl_color_hex(c.font.color, theme_palette)
                    if fc_hex:
                        fmt["font_color"] = fc_hex
                if c.fill and getattr(c.fill, "fill_type", None) == "solid":
                    fc = getattr(c.fill, "fgColor", None) or getattr(c.fill, "start_color", None)
                    bg_hex = _extract_openpyxl_color_hex(fc, theme_palette)
                    if bg_hex:
                        fmt["fill_color"] = bg_hex
                if c.number_format:
                    fmt["number_format"] = c.number_format

                is_merged = (c.row, c.column) in merged_coords_set or isinstance(c, MergedCell)

                cells_data.append({
                    "address": addr,
                    "value": val if not hasattr(val, "isoformat") else val.isoformat(),
                    "formula": formula_str,
                    "data_type": dtype,
                    "format": fmt,
                    "merged": is_merged,
                })

            sheets_data.append({
                "sheet_name": sname,
                "used_range": used_address,
                "cells": cells_data,
                "merged_cells": merged_cells,
                "stats": {
                    "max_row": total_rows,
                    "max_column": total_cols,
                },
                "pagination": _build_pagination_meta(
                    total_rows=total_rows,
                    total_cols=total_cols,
                    row_offset=max(0, int(row_offset)),
                    row_limit=row_limit,
                    returned_rows=returned_rows,
                    max_cols=max_cols,
                ),
            })

        return {
            "source_file": os.path.abspath(xlsx_path),
            "snapshot_version": "1.0",
            "engine_used": "openpyxl",
            "pagination": sheets_data[0]["pagination"] if sheets_data else None,
            "sheets": sheets_data,
        }
    finally:
        try:
            wb_form.close()
        except Exception:
            pass
        if wb_val is not None:
            try:
                wb_val.close()
            except Exception:
                pass


def _read_xlsx_streaming(
    xlsx_path: str,
    sheet_name: str | None = None,
    row_offset: int = 0,
    row_limit: int | None = None,
    max_cols: int | None = None,
) -> dict[str, Any]:
    """
    Low-memory streaming reader (read_only=True) supporting server-side row pagination
    for large workbooks exceeding ERR_XLSX_014 thresholds (>= 10 MB or >= 30,000 rows).
    """
    import openpyxl
    from openpyxl.utils import get_column_letter

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        target_sheets = [sheet_name] if sheet_name else wb.sheetnames
        sheets_data = []
        safe_offset = max(0, int(row_offset))
        end_idx_exclusive = (safe_offset + int(row_limit)) if row_limit is not None else None

        for sname in target_sheets:
            if sname not in wb.sheetnames:
                raise ValueError(f"Sheet '{sname}' not found. Available: {wb.sheetnames}")
            ws = wb[sname]
            cells_data = []
            max_r = ws.max_row or 0
            max_c = ws.max_column or 0
            returned_rows = 0

            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                zero_idx = r_idx - 1
                if max_r < r_idx:
                    max_r = r_idx
                if len(row) > max_c:
                    max_c = len(row)

                if zero_idx < safe_offset:
                    continue
                if end_idx_exclusive is not None and zero_idx >= end_idx_exclusive:
                    # Break early when ws.max_row is already known reliably
                    if ws.max_row and ws.max_row >= r_idx:
                        break
                    continue

                returned_rows += 1
                row_slice = row[:max_cols] if max_cols is not None else row
                for c_idx, val in enumerate(row_slice, start=1):
                    if val is None:
                        continue
                    addr = f"{get_column_letter(c_idx)}{r_idx}"
                    if isinstance(val, bool):
                        dtype = "boolean"
                    elif isinstance(val, (int, float)):
                        dtype = "number"
                    elif isinstance(val, str):
                        dtype = "string"
                    else:
                        dtype = type(val).__name__

                    cells_data.append({
                        "address": addr,
                        "value": val if not hasattr(val, "isoformat") else val.isoformat(),
                        "formula": None,
                        "data_type": dtype,
                        "format": {},
                        "merged": False,
                    })

            effective_cols = min(max_c, max_cols) if (max_cols and max_c) else max_c
            max_c_letter = get_column_letter(effective_cols or 1)
            used_address = f"A1:{max_c_letter}{max_r or 1}"
            sheets_data.append({
                "sheet_name": sname,
                "used_range": used_address,
                "cells": cells_data,
                "merged_cells": [],
                "stats": {
                    "max_row": max_r,
                    "max_column": max_c,
                },
                "pagination": _build_pagination_meta(
                    total_rows=max_r,
                    total_cols=max_c,
                    row_offset=safe_offset,
                    row_limit=row_limit,
                    returned_rows=returned_rows,
                    max_cols=max_cols,
                ),
            })

        return {
            "source_file": os.path.abspath(xlsx_path),
            "snapshot_version": "1.0",
            "engine_used": "openpyxl",
            "streaming_mode": True,
            "pagination": sheets_data[0]["pagination"] if sheets_data else None,
            "sheets": sheets_data,
        }
    finally:
        try:
            wb.close()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def read_xlsx(
    xlsx_path: str,
    sheet_name: str | None = None,
    cell_range: str | None = None,
    engine: str = "auto",
    streaming: bool | None = None,
    row_offset: int = 0,
    row_limit: int | None = None,
    max_cols: int | None = None,
    password: str | None = None,
) -> dict[str, Any]:
    """
    Read an XLSX/XLSM/XLS/XLSB file and return a structured JSON-serialisable snapshot.

    Args:
        xlsx_path:  Absolute path to the spreadsheet file.
        sheet_name: Optional sheet name to export (exports all sheets if None).
        cell_range: Optional cell range to limit export (e.g. 'A1:H20').
        engine:     'auto' (default: fast headless openpyxl/streaming without spawning Excel COM),
                    'openpyxl' (pure headless, zero MS Excel dependency),
                    'xlwings' (explicit Microsoft Excel Desktop COM).
        streaming:  Optional override for low-RAM streaming read_only mode. When None,
                    auto-activates on large workbooks (>=10 MB or >=30,000 rows).
        row_offset: 0-based starting row index for paged preview.
        row_limit:  Optional maximum rows to return per sheet.
        max_cols:   Optional maximum columns to return per sheet.
        password:   Optional open password for encrypted Excel files.

    Returns:
        dict with keys: source_file, snapshot_version, sheets
    """
    if not os.path.isfile(xlsx_path):
        raise FileNotFoundError(f"File not found: {xlsx_path}")

    import tempfile

    selected_engine = (engine or "auto").lower()
    lower_path = xlsx_path.lower()
    is_legacy_xls = lower_path.endswith(".xls")
    is_xlsb = lower_path.endswith(".xlsb")

    temp_converted: str | None = None
    effective_path = xlsx_path

    try:
        if password:
            from .advanced_formats import unlock_encrypted_xlsx

            fd, temp_converted = tempfile.mkstemp(prefix=".ag_unlock_", suffix=".xlsx")
            os.close(fd)
            unlock_encrypted_xlsx(xlsx_path, password=password, output_path=temp_converted)
            effective_path = temp_converted
            is_legacy_xls = False
            is_xlsb = False
        elif is_xlsb:
            from .advanced_formats import convert_xlsb_to_xlsx

            fd, temp_converted = tempfile.mkstemp(prefix=".ag_xlsb_", suffix=".xlsx")
            os.close(fd)
            convert_xlsb_to_xlsx(xlsx_path, output_xlsx_path=temp_converted)
            effective_path = temp_converted
        elif is_legacy_xls:
            return _read_legacy_xls_via_converter(
                xlsx_path,
                sheet_name=sheet_name,
                cell_range=cell_range,
                row_offset=row_offset,
                row_limit=row_limit,
                max_cols=max_cols,
            )

        def _should_use_streaming() -> bool:
            if cell_range is not None:
                return False
            if streaming is not None:
                return bool(streaming)
            try:
                return bool(estimate_xlsx_metrics(effective_path).get("is_large_file"))
            except Exception:
                return False

        if selected_engine in ("auto", "openpyxl"):
            if _should_use_streaming():
                snap = _read_xlsx_streaming(
                    effective_path,
                    sheet_name=sheet_name,
                    row_offset=row_offset,
                    row_limit=row_limit,
                    max_cols=max_cols,
                )
            else:
                snap = _read_xlsx_openpyxl(
                    effective_path,
                    sheet_name=sheet_name,
                    cell_range=cell_range,
                    row_offset=row_offset,
                    row_limit=row_limit,
                    max_cols=max_cols,
                )
            snap["source_file"] = os.path.abspath(xlsx_path)
            return snap

        # Explicit xlwings engine requested
        import xlwings as xw

        app = xw.App(visible=False, add_book=False)
        try:
            wb = app.books.open(os.path.abspath(effective_path))
            try:
                if sheet_name:
                    try:
                        sheet = wb.sheets[sheet_name]
                    except Exception:
                        raise ValueError(
                            f"Sheet '{sheet_name}' not found. "
                            f"Available: {[s.name for s in wb.sheets]}"
                        )
                    sheets_data = [_serialise_sheet(sheet, include_range=cell_range)]
                else:
                    sheets_data = [_serialise_sheet(s) for s in wb.sheets]

                return {
                    "source_file": os.path.abspath(xlsx_path),
                    "snapshot_version": "1.0",
                    "engine_used": "xlwings",
                    "sheets": sheets_data,
                }
            finally:
                wb.close()
        finally:
            app.quit()
    finally:
        if temp_converted and os.path.isfile(temp_converted):
            try:
                os.remove(temp_converted)
            except OSError:
                pass


def _read_legacy_xls_via_converter(
    xls_path: str,
    sheet_name: str | None = None,
    cell_range: str | None = None,
    row_offset: int = 0,
    row_limit: int | None = None,
    max_cols: int | None = None,
) -> dict[str, Any]:
    """Upgrade legacy .xls into temporary .xlsx cleanly and parse via OpenPyXL."""
    import tempfile
    from core.converter.pdf_renderer import convert_xls_to_xlsx

    fd, temp_xlsx = tempfile.mkstemp(prefix=".ag_xls_read_", suffix=".xlsx")
    os.close(fd)
    try:
        convert_xls_to_xlsx(xls_path, temp_xlsx)
        snap = _read_xlsx_openpyxl(
            temp_xlsx,
            sheet_name=sheet_name,
            cell_range=cell_range,
            row_offset=row_offset,
            row_limit=row_limit,
            max_cols=max_cols,
        )
        snap["source_file"] = os.path.abspath(xls_path)
        return snap
    finally:
        if os.path.isfile(temp_xlsx):
            try:
                os.remove(temp_xlsx)
            except OSError:
                pass


def read_xlsx_to_json(
    xlsx_path: str,
    output_path: str | None = None,
    sheet_name: str | None = None,
    cell_range: str | None = None,
    engine: str = "auto",
) -> str:
    """
    Read XLSX and write JSON snapshot to output_path (or return as string).

    Args:
        xlsx_path:   Path to source .xlsx file.
        output_path: Optional path to write JSON output.
        sheet_name:  Optional specific sheet to export.
        cell_range:  Optional cell range (requires sheet_name).
        engine:      'auto', 'openpyxl', or 'xlwings'.

    Returns:
        output_path if written to file, else the JSON string.
    """
    snapshot = read_xlsx(xlsx_path, sheet_name=sheet_name, cell_range=cell_range, engine=engine)
    json_str = json.dumps(snapshot, ensure_ascii=False, indent=2, default=str)

    if output_path:
        out_dir = os.path.dirname(os.path.abspath(output_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(json_str)
        return output_path

    return json_str

