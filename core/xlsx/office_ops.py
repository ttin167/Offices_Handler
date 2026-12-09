# -*- coding: utf-8 -*-
"""
core.xlsx.office_ops — Deep Pure Office Excel Operations for Accounting, HR & Admin (v5.1.0).

Provides 6 everyday high-impact spreadsheet tools using pure OpenPyXL:
1. unmerge_and_fill_down: Unmerge all merged ranges and propagate top-left value + styles downward/across.
2. unpivot_worksheet: Melt wide cross-tab tables (e.g. Jan..Dec columns) into tidy vertical tables.
3. reconcile_workbooks_by_key: Key-based accounting/ledger reconciliation (Matched, Only Left, Only Right, Amount Mismatch).
4. enrich_vietnamese_columns: Append Vietnamese amount-in-words column (VNĐ) or diacritic-stripped / ASCII slug column.
5. merge_or_split_sheets: Merge multiple sheets inside one workbook into a master sheet, or split each sheet into a .zip of .xlsx files.
6. cleanup_and_finalize_workbook: Remove ghost blank rows/columns, convert formulas to values (using AST evaluator), strip comments, and protect/unprotect sheets.

Strictly complies with OpenXML invariants ERR_XLSX_001..015.
"""

from __future__ import annotations

import os
import re
import shutil
import tempfile
import unicodedata
import zipfile
from copy import copy
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from core.utils.vn_text import strip_vietnamese_diacritics
from .formula_evaluator import ASTFormulaEvaluator, safe_populate_cached_values
from .power_tools import (
    _auto_fit_worksheet_columns,
    _clone_cell_style,
    _delete_rows_grouped,
    _detect_header_row,
    _ensure_existing_file,
    _get_header_map,
    _is_large_xlsx,
    _normalize_key_for_join,
    _resolve_column_index,
    _resolve_output_path,
    _safe_filename_slug,
    _select_worksheet,
)
from .writer import (
    apply_worksheet_print_setup,
    parse_accounting_and_localized_number,
    sanitize_xml_string,
)

# Shared Enterprise visual palette
_HEADER_FILL = PatternFill("solid", fgColor="1E3A5F")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_ZEBRA_FILL = PatternFill("solid", fgColor="F8FAFC")
_THIN_SIDE = Side(style="thin", color="CBD5E1")
_MED_NAVY_SIDE = Side(style="medium", color="1E3A5F")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_HEADER_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_MED_NAVY_SIDE, bottom=_MED_NAVY_SIDE)

_MATCHED_FILL = PatternFill("solid", fgColor="D1FAE5")
_MISMATCH_FILL = PatternFill("solid", fgColor="FEF3C7")
_ONLY_LEFT_FILL = PatternFill("solid", fgColor="DBEAFE")
_ONLY_RIGHT_FILL = PatternFill("solid", fgColor="FEE2E2")


# ---------------------------------------------------------------------------
# Internal Helpers
# ---------------------------------------------------------------------------


def _style_header_row(ws: Worksheet, row_idx: int, col_count: int) -> None:
    ws.row_dimensions[row_idx].height = 24
    for c in range(1, col_count + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = copy(_HEADER_FILL)
        cell.font = copy(_HEADER_FONT)
        cell.border = copy(_HEADER_BORDER)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _to_float_or_none(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    parsed, _ = parse_accounting_and_localized_number(s)
    if parsed is not None:
        return float(parsed)
    cleaned = s.replace(",", "").replace(" ", "")
    try:
        return float(cleaned)
    except ValueError:
        return None


def _parse_column_list(spec: Union[str, Sequence[str], None]) -> List[str]:
    if spec is None:
        return []
    if isinstance(spec, str):
        return [part.strip() for part in spec.split(",") if part.strip()]
    return [str(item).strip() for item in spec if str(item).strip()]


def _resolve_streaming_col_idx(
    spec: str,
    lookup: Dict[str, int],
    max_col: int,
    sheet_title: str,
) -> int:
    """Resolve 1-based column index from header/letter/digit specifier, rejecting 0 and out-of-range (xlsx-1-13)."""
    s = str(spec or "").strip()
    if not s:
        raise ValueError("Column specifier cannot be empty.")
    if s.lower() in lookup:
        return lookup[s.lower()]
    if s.isdigit():
        idx = int(s)
        if idx < 1 or idx > max_col:
            raise ValueError(
                f"Column index '{spec}' out of valid range 1..{max_col} in sheet '{sheet_title}'."
            )
        return idx
    if re.fullmatch(r"[A-Za-z]{1,3}", s):
        idx = column_index_from_string(s.upper())
        if idx < 1 or idx > max(max_col, 1):
            raise ValueError(
                f"Column '{spec}' out of valid range 1..{max_col} in sheet '{sheet_title}'."
            )
        return idx
    raise ValueError(f"Column '{spec}' not found in sheet '{sheet_title}'.")


_DELETE_FORMULA_REF_RE = re.compile(
    r'"(?:[^"]|"")*"'
    r"|((?:(?:'[^']+'|[A-Za-z0-9_.]+)!)?)(\$?[A-Za-z]{1,3})(\$?[0-9]+)"
    r"(?:\s*:\s*(\$?[A-Za-z]{1,3})(\$?[0-9]+))?"
)


def _remap_range_endpoints(lo: int, hi: int, del_set: set[int]) -> Optional[Tuple[int, int]]:
    while lo <= hi and lo in del_set:
        lo += 1
    while hi >= lo and hi in del_set:
        hi -= 1
    if lo > hi:
        return None
    new_lo = lo - sum(1 for d in del_set if d < lo)
    new_hi = hi - sum(1 for d in del_set if d < hi)
    return new_lo, new_hi


def _remap_range_str_for_deletions(range_ref: str, del_rows: set[int], del_cols: set[int]) -> Optional[str]:
    parts = [p.strip() for p in range_ref.split(":", 1)]
    if len(parts) != 2:
        return range_ref
    m1 = re.match(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$", parts[0])
    m2 = re.match(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$", parts[1])
    if not m1 or not m2:
        return range_ref
    c1 = column_index_from_string(m1.group(2).upper())
    r1 = int(m1.group(4))
    c2 = column_index_from_string(m2.group(2).upper())
    r2 = int(m2.group(4))
    new_cs = _remap_range_endpoints(min(c1, c2), max(c1, c2), del_cols)
    new_rs = _remap_range_endpoints(min(r1, r2), max(r1, r2), del_rows)
    if new_cs is None or new_rs is None:
        return None
    return (
        f"{m1.group(1)}{get_column_letter(new_cs[0])}{m1.group(3)}{new_rs[0]}:"
        f"{m2.group(1)}{get_column_letter(new_cs[1])}{m2.group(3)}{new_rs[1]}"
    )


def _remap_formula_for_deletions(
    formula: str,
    sheet_title: str,
    del_rows: set[int],
    del_cols: set[int],
) -> str:
    """Shift formula cell/range references after deleting blank rows/columns (ERR_XLSX_002)."""
    if not formula or not formula.startswith("=") or (not del_rows and not del_cols):
        return formula

    target_sheet_low = sheet_title.strip().lower()

    def _repl(m: re.Match) -> str:
        if m.group(2) is None:
            return m.group(0)  # Double-quoted string literal
        sheet_prefix = m.group(1) or ""
        if sheet_prefix:
            raw_sh = sheet_prefix[:-1].strip()
            if raw_sh.startswith("'") and raw_sh.endswith("'"):
                raw_sh = raw_sh[1:-1].replace("''", "'")
            if raw_sh.lower() != target_sheet_low:
                return m.group(0)

        c1_s, r1_s = m.group(2), m.group(3)
        c2_s, r2_s = m.group(4), m.group(5)
        c1_dollar = "$" if "$" in c1_s else ""
        r1_dollar = "$" if "$" in r1_s else ""
        c1 = column_index_from_string(c1_s.replace("$", "").upper())
        r1 = int(r1_s.replace("$", ""))

        if c2_s and r2_s:
            c2_dollar = "$" if "$" in c2_s else ""
            r2_dollar = "$" if "$" in r2_s else ""
            c2 = column_index_from_string(c2_s.replace("$", "").upper())
            r2 = int(r2_s.replace("$", ""))
            new_cs = _remap_range_endpoints(min(c1, c2), max(c1, c2), del_cols)
            new_rs = _remap_range_endpoints(min(r1, r2), max(r1, r2), del_rows)
            if new_cs is None or new_rs is None:
                return "#REF!"
            return (
                f"{sheet_prefix}{c1_dollar}{get_column_letter(new_cs[0])}{r1_dollar}{new_rs[0]}:"
                f"{c2_dollar}{get_column_letter(new_cs[1])}{r2_dollar}{new_rs[1]}"
            )

        if r1 in del_rows or c1 in del_cols:
            return "#REF!"
        new_r1 = r1 - sum(1 for d in del_rows if d < r1)
        new_c1 = c1 - sum(1 for d in del_cols if d < c1)
        return f"{sheet_prefix}{c1_dollar}{get_column_letter(new_c1)}{r1_dollar}{new_r1}"

    return _DELETE_FORMULA_REF_RE.sub(_repl, formula)


def _eval_ws_cell_with_fallback(
    ws: Worksheet,
    ws_val: Optional[Worksheet],
    r: int,
    c: int,
    evaluator: Optional[ASTFormulaEvaluator],
) -> Any:
    """Resolve cell value prioritizing cached data_only value then ASTFormulaEvaluator (ERR_XLSX_015)."""
    cell = ws.cell(r, c)
    raw = cell.value
    if not (isinstance(raw, str) and raw.startswith("=")):
        return raw
    if ws_val is not None:
        v = ws_val.cell(r, c).value
        if v is not None:
            return v
    if evaluator is not None:
        ev_val = evaluator.get_cell_value(ws.title, cell.coordinate)
        if isinstance(ev_val, list):
            ev_val = ev_val[0][0] if ev_val and isinstance(ev_val[0], list) and ev_val[0] else (ev_val[0] if ev_val else None)
        return ev_val
    return raw


def _copy_preserving_number_format(src_nf: Optional[str], val: Any, dst_cell: Any) -> None:
    """Preserve number_format (dates, currency, '@') and enforce '@' on leading-zero strings (ERR_XLSX_007)."""
    if isinstance(val, str) and val.startswith("0") and len(val) > 1 and val.isdigit():
        dst_cell.number_format = "@"
    elif src_nf and src_nf != "General":
        dst_cell.number_format = src_nf


def _cell_is_empty(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, str) and val.strip() == "":
        return True
    return False


# ---------------------------------------------------------------------------
# 1. Unmerge & Fill Down
# ---------------------------------------------------------------------------


def unmerge_and_fill_down(
    input_path: str,
    output_path: Optional[str] = None,
    sheet_name: Optional[str] = None,
    all_sheets: bool = False,
) -> Dict[str, Any]:
    """
    Unmerge every merged cell range in the target sheet(s) and propagate
    the top-left value and visual formatting into every unmerged cell.
    Essential for accounting/ERP exports before filtering or running pivots.
    """
    src = _ensure_existing_file(input_path)
    dst = _resolve_output_path(src, output_path, "unmerged")

    wb = openpyxl.load_workbook(str(src))
    sheets = list(wb.worksheets) if all_sheets else [_select_worksheet(wb, sheet_name)]

    total_ranges = 0
    total_cells_filled = 0
    processed_sheets: List[str] = []

    for ws in sheets:
        merged_ranges = list(ws.merged_cells.ranges)
        if not merged_ranges:
            processed_sheets.append(ws.title)
            continue

        # Capture range bounds + top-left cell snapshots before mutating merges
        snapshots: List[Tuple[int, int, int, int, Any, Any]] = []
        for rng in merged_ranges:
            tl = ws.cell(rng.min_row, rng.min_col)
            snapshots.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col, tl.value, tl))

        for rng in merged_ranges:
            ws.unmerge_cells(str(rng))

        for min_r, min_c, max_r, max_c, val, tl_cell in snapshots:
            total_ranges += 1
            for r in range(min_r, max_r + 1):
                for c in range(min_c, max_c + 1):
                    if r == min_r and c == min_c:
                        continue
                    target = ws.cell(r, c)
                    target.value = val
                    _clone_cell_style(tl_cell, target)
                    total_cells_filled += 1

        ws.views.sheetView[0].showGridLines = True
        processed_sheets.append(ws.title)

    wb.save(str(dst))
    safe_populate_cached_values(str(dst))

    return {
        "ok": True,
        "output_path": str(dst),
        "sheets_processed": processed_sheets,
        "merged_ranges_unmerged": total_ranges,
        "cells_filled": total_cells_filled,
    }


# ---------------------------------------------------------------------------
# 2. Unpivot Worksheet (Wide Cross-Tab -> Tidy Vertical Table)
# ---------------------------------------------------------------------------


def unpivot_worksheet(
    input_path: str,
    id_columns: Union[str, Sequence[str]],
    value_columns: Union[str, Sequence[str], None] = None,
    attribute_name: str = "ThuocTinh",
    value_name: str = "GiaTri",
    drop_empty: bool = True,
    output_path: Optional[str] = None,
    sheet_name: Optional[str] = None,
    target_sheet_name: str = "Unpivoted_Data",
) -> Dict[str, Any]:
    """
    Transform a wide matrix sheet (e.g. Employee x Jan..Dec) into a normalized
    vertical table `(id_columns..., attribute_name, value_name)` suitable for Pivot/SUMIFS.
    """
    src = _ensure_existing_file(input_path)
    dst = _resolve_output_path(src, output_path, "unpivoted")

    id_col_specs = _parse_column_list(id_columns)
    if not id_col_specs:
        raise ValueError("Cần chỉ định ít nhất 1 cột giữ nguyên (id_columns).")

    wb = openpyxl.load_workbook(str(src))
    wb_val: Optional[Any] = None
    try:
        ws = _select_worksheet(wb, sheet_name)
        header_row = _detect_header_row(ws)
        headers, _ = _get_header_map(ws, header_row)
        max_col = ws.max_column or len(headers)
        max_row = ws.max_row or header_row

        id_indices = [_resolve_column_index(spec, ws, header_row) for spec in id_col_specs]
        id_set = set(id_indices)

        val_specs = _parse_column_list(value_columns)
        if val_specs:
            val_indices = [_resolve_column_index(spec, ws, header_row) for spec in val_specs]
        else:
            val_indices = [c for c in range(1, max_col + 1) if c not in id_set]

        if not val_indices:
            raise ValueError("Không tìm thấy cột giá trị (value_columns) nào để xoay dọc (Unpivot).")

        # ERR_XLSX_015: lazily load cached values / AST evaluator only when formula cells exist
        check_cols = [*id_indices, *val_indices]
        has_formulas = any(
            isinstance(ws.cell(r, c).value, str) and str(ws.cell(r, c).value).startswith("=")
            for r in range(header_row + 1, max_row + 1)
            for c in check_cols
        )
        evaluator: Optional[ASTFormulaEvaluator] = None
        ws_val: Optional[Worksheet] = None
        if has_formulas:
            wb_val = openpyxl.load_workbook(str(src), data_only=True)
            ws_val = wb_val[ws.title]
            evaluator = ASTFormulaEvaluator(wb)

        if target_sheet_name in wb.sheetnames:
            del wb[target_sheet_name]
        out_ws = wb.create_sheet(title=target_sheet_name)

        id_headers = [headers[i - 1] for i in id_indices]
        out_headers = [*id_headers, attribute_name.strip() or "ThuocTinh", value_name.strip() or "GiaTri"]
        out_ws.append(out_headers)
        _style_header_row(out_ws, 1, len(out_headers))

        rows_written = 0
        for r in range(header_row + 1, max_row + 1):
            id_cells = [ws.cell(r, c) for c in id_indices]
            id_vals = [_eval_ws_cell_with_fallback(ws, ws_val, r, c, evaluator) for c in id_indices]
            if all(_cell_is_empty(v) for v in id_vals):
                continue

            for vc in val_indices:
                v_cell = ws.cell(r, vc)
                v = _eval_ws_cell_with_fallback(ws, ws_val, r, vc, evaluator)
                if drop_empty and _cell_is_empty(v):
                    continue
                attr_label = headers[vc - 1]
                row_out = [*id_vals, attr_label, v]
                out_ws.append([sanitize_xml_string(item) if isinstance(item, str) else item for item in row_out])
                rows_written += 1
                curr_r = rows_written + 1

                # Preserve source number_format on ID columns & unpivoted value column (ERR_XLSX_007)
                row_nfs: List[Optional[str]] = [
                    *[c.number_format for c in id_cells],
                    None,
                    v_cell.number_format,
                ]
                for ci in range(1, len(out_headers) + 1):
                    cell = out_ws.cell(curr_r, ci)
                    cell.font = Font(name="Calibri", size=11)
                    cell.border = copy(_CELL_BORDER)
                    if rows_written % 2 == 0:
                        cell.fill = copy(_ZEBRA_FILL)
                    _copy_preserving_number_format(row_nfs[ci - 1], cell.value, cell)

        out_ws.freeze_panes = "A2"
        out_ws.auto_filter.ref = f"A1:{get_column_letter(len(out_headers))}{max(1, rows_written + 1)}"
        out_ws.views.sheetView[0].showGridLines = True
        _auto_fit_worksheet_columns(out_ws)
        apply_worksheet_print_setup(out_ws, print_title_header_row=1)

        wb.save(str(dst))
    finally:
        if wb_val is not None:
            wb_val.close()
        wb.close()

    safe_populate_cached_values(str(dst))

    return {
        "ok": True,
        "output_path": str(dst),
        "source_sheet": ws.title,
        "target_sheet": target_sheet_name,
        "id_columns": id_headers,
        "value_columns_count": len(val_indices),
        "rows_generated": rows_written,
    }


# ---------------------------------------------------------------------------
# 3. Key-Based Reconciliation (Bank / Ledger / HR Matching)
# ---------------------------------------------------------------------------


def _load_table_records(
    path: Path,
    sheet_name: Optional[str],
    key_col_spec: str,
    amount_col_spec: Optional[str],
) -> Tuple[List[str], List[Dict[str, Any]], int, Optional[int]]:
    """Stream-read key/amount records using read_only=True for minimal RAM footprint."""
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    try:
        ws = _select_worksheet(wb, sheet_name)
        row_iter = ws.iter_rows(values_only=True)

        scanned_rows: List[Tuple[int, List[Any]]] = []
        header_row = 1
        header_vals: List[Any] = []
        for r_idx, row in enumerate(row_iter, start=1):
            vals = list(row)
            scanned_rows.append((r_idx, vals))
            if any(not _cell_is_empty(v) for v in vals):
                header_row = r_idx
                header_vals = vals
                break
            if r_idx >= 15:
                break

        if not header_vals and scanned_rows:
            header_row, header_vals = scanned_rows[0]

        max_col = max(1, len(header_vals))
        headers: List[str] = []
        lookup: Dict[str, int] = {}
        for c in range(1, max_col + 1):
            raw = header_vals[c - 1] if c - 1 < len(header_vals) else None
            name = str(raw).strip() if raw is not None and str(raw).strip() else get_column_letter(c)
            headers.append(name)
            lookup.setdefault(name.lower(), c)
            lookup.setdefault(get_column_letter(c).lower(), c)

        key_idx = _resolve_streaming_col_idx(key_col_spec, lookup, max_col, ws.title)
        amt_idx = _resolve_streaming_col_idx(amount_col_spec, lookup, max_col, ws.title) if amount_col_spec else None

        records: List[Dict[str, Any]] = []
        needs_formula_eval = False
        ws_title = ws.title
        for r_idx, raw_row in enumerate(row_iter, start=header_row + 1):
            row_vals = list(raw_row)
            if len(row_vals) < max_col:
                row_vals.extend([None] * (max_col - len(row_vals)))
            if all(_cell_is_empty(v) for v in row_vals):
                continue
            raw_key = row_vals[key_idx - 1] if key_idx - 1 < len(row_vals) else None
            raw_amt = row_vals[amt_idx - 1] if (amt_idx and amt_idx - 1 < len(row_vals)) else None
            if raw_key is None or (amt_idx and raw_amt is None):
                needs_formula_eval = True
            norm_key = _normalize_key_for_join(raw_key)
            if not norm_key:
                continue
            amt_val = _to_float_or_none(raw_amt) if amt_idx else None
            records.append(
                {
                    "row": r_idx,
                    "raw_key": raw_key,
                    "norm_key": norm_key,
                    "amount": amt_val,
                    "values": row_vals[:max_col],
                }
            )
    finally:
        wb.close()

    # ERR_XLSX_015 fallback: evaluate uncached formula key/amount cells when workbook is not huge
    if needs_formula_eval and not _is_large_xlsx(path):
        wb_f = openpyxl.load_workbook(str(path), read_only=False, data_only=False)
        try:
            ws_f = wb_f[ws_title]
            f_max_r = ws_f.max_row or header_row
            has_formula_cells = any(
                isinstance(ws_f.cell(r, c).value, str) and str(ws_f.cell(r, c).value).startswith("=")
                for r in range(header_row + 1, f_max_r + 1)
                for c in ([key_idx, amt_idx] if amt_idx else [key_idx])
            )
            if has_formula_cells:
                ev = ASTFormulaEvaluator(wb_f)
                wb_v2 = openpyxl.load_workbook(str(path), read_only=False, data_only=True)
                try:
                    ws_v2 = wb_v2[ws_title]
                    rebuilt: List[Dict[str, Any]] = []
                    for r in range(header_row + 1, f_max_r + 1):
                        row_vals = [
                            _eval_ws_cell_with_fallback(ws_f, ws_v2, r, c, ev)
                            for c in range(1, max_col + 1)
                        ]
                        if all(_cell_is_empty(v) for v in row_vals):
                            continue
                        raw_key = row_vals[key_idx - 1]
                        norm_key = _normalize_key_for_join(raw_key)
                        if not norm_key:
                            continue
                        amt_val = _to_float_or_none(row_vals[amt_idx - 1]) if amt_idx else None
                        rebuilt.append(
                            {
                                "row": r,
                                "raw_key": raw_key,
                                "norm_key": norm_key,
                                "amount": amt_val,
                                "values": row_vals,
                            }
                        )
                    records = rebuilt
                finally:
                    wb_v2.close()
        finally:
            wb_f.close()

    return headers, records, key_idx, amt_idx


def _write_reconcile_sheet(
    wb: openpyxl.Workbook,
    title: str,
    headers: List[str],
    rows: List[List[Any]],
    accent_fill: Optional[PatternFill] = None,
    key_col_indices: Sequence[int] = (1,),
) -> Worksheet:
    ws = wb.create_sheet(title=title)
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    key_col_set = set(key_col_indices)
    for idx, r_data in enumerate(rows, start=2):
        cleaned_row = []
        for ci_1, v in enumerate(r_data, start=1):
            if ci_1 in key_col_set and v is not None:
                cleaned_row.append(sanitize_xml_string(str(v)))
            else:
                cleaned_row.append(sanitize_xml_string(v) if isinstance(v, str) else v)
        ws.append(cleaned_row)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(idx, c)
            cell.font = Font(name="Calibri", size=11)
            cell.border = copy(_CELL_BORDER)
            if c in key_col_set or (isinstance(cell.value, str) and cell.value.startswith("0") and len(cell.value) > 1 and cell.value.isdigit()):
                cell.number_format = "@"
            if accent_fill is not None and c == 1:
                cell.fill = copy(accent_fill)
            elif idx % 2 == 1:
                cell.fill = copy(_ZEBRA_FILL)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(max(1, len(headers)))}{max(1, len(rows) + 1)}"
    ws.views.sheetView[0].showGridLines = True
    _auto_fit_worksheet_columns(ws)
    apply_worksheet_print_setup(ws, print_title_header_row=1)
    return ws


def reconcile_workbooks_by_key(
    left_path: str,
    right_path: str,
    left_key: str,
    right_key: Optional[str] = None,
    left_amount_col: Optional[str] = None,
    right_amount_col: Optional[str] = None,
    left_sheet: Optional[str] = None,
    right_sheet: Optional[str] = None,
    tolerance: float = 0.01,
    output_path: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Reconcile two Excel tables/workbooks by business Key (Invoice ID, Employee Code,
    Tax ID, Transaction Ref) with optional amount variance check.

    Produces a structured report workbook with 5 worksheets:
    - `_Reconcile_Summary` (KPI formulas & total variance)
    - `Matched`
    - `Amount_Mismatch`
    - `Only_In_Left`
    - `Only_In_Right`
    """
    left_file = _ensure_existing_file(left_path, label="Left workbook")
    right_file = _ensure_existing_file(right_path, label="Right workbook")
    dst = _resolve_output_path(left_file, output_path, "reconciled")

    eff_right_key = (right_key or "").strip() or left_key
    eff_right_amt = (right_amount_col or "").strip() or (left_amount_col.strip() if left_amount_col else None)

    l_headers, l_records, l_key_idx, l_amt_idx = _load_table_records(left_file, left_sheet, left_key, left_amount_col)
    r_headers, r_records, r_key_idx, r_amt_idx = _load_table_records(right_file, right_sheet, eff_right_key, eff_right_amt)

    # Index records by (norm_key, occurrence_idx) so duplicate keys match deterministically
    left_buckets: Dict[str, List[Dict[str, Any]]] = {}
    for rec in l_records:
        left_buckets.setdefault(rec["norm_key"], []).append(rec)

    right_buckets: Dict[str, List[Dict[str, Any]]] = {}
    for rec in r_records:
        right_buckets.setdefault(rec["norm_key"], []).append(rec)

    matched_rows: List[List[Any]] = []
    mismatch_rows: List[List[Any]] = []
    only_left_rows: List[List[Any]] = []
    only_right_rows: List[List[Any]] = []
    total_abs_variance = 0.0

    all_keys = list(dict.fromkeys([*left_buckets.keys(), *right_buckets.keys()]))
    check_amount = bool(l_amt_idx and r_amt_idx)

    for norm_k in all_keys:
        l_list = left_buckets.get(norm_k, [])
        r_list = right_buckets.get(norm_k, [])
        pair_count = min(len(l_list), len(r_list))

        for i in range(pair_count):
            lr = l_list[i]
            rr = r_list[i]
            if check_amount:
                la = lr["amount"]
                ra = rr["amount"]
                if la is None or ra is None:
                    mismatch_rows.append(
                        [
                            lr["raw_key"],
                            lr["row"],
                            rr["row"],
                            la if la is not None else "MISSING",
                            ra if ra is not None else "MISSING",
                            "MISSING_AMOUNT",
                        ]
                    )
                else:
                    diff = round(la - ra, 4)
                    if abs(diff) <= tolerance:
                        matched_rows.append([lr["raw_key"], lr["row"], rr["row"], la, ra, diff])
                    else:
                        total_abs_variance += abs(diff)
                        mismatch_rows.append([lr["raw_key"], lr["row"], rr["row"], la, ra, diff])
            else:
                matched_rows.append([lr["raw_key"], lr["row"], rr["row"]])

        for extra_l in l_list[pair_count:]:
            only_left_rows.append([extra_l["raw_key"], extra_l["row"], *extra_l["values"]])
        for extra_r in r_list[pair_count:]:
            only_right_rows.append([extra_r["raw_key"], extra_r["row"], *extra_r["values"]])

    out_wb = openpyxl.Workbook()
    try:
        ws_sum = out_wb.active
        assert ws_sum is not None
        ws_sum.title = "_Reconcile_Summary"

        ws_sum.append(["Hạng mục đối soát", "Số lượng dòng", "Ghi chú"])
        _style_header_row(ws_sum, 1, 3)

        summary_entries = [
            ("Khớp hoàn toàn (Matched)", "=COUNTA(Matched!A:A)-1", "Trùng khóa và khớp số tiền (trong dung sai)"),
            ("Khớp khóa nhưng lệch tiền (Amount_Mismatch)", "=COUNTA(Amount_Mismatch!A:A)-1", f"Dung sai kiểm tra: ±{tolerance}"),
            (f"Chỉ có ở Bảng Trái ({left_file.name})", "=COUNTA(Only_In_Left!A:A)-1", "Thiếu ở bảng đối chiếu phải"),
            (f"Chỉ có ở Bảng Phải ({right_file.name})", "=COUNTA(Only_In_Right!A:A)-1", "Phát sinh ngoài bảng trái"),
            ("Tổng giá trị chênh lệch tuyệt đối", round(total_abs_variance, 2), "Tổng |Left - Right| của các dòng lệch"),
        ]
        fills = [_MATCHED_FILL, _MISMATCH_FILL, _ONLY_LEFT_FILL, _ONLY_RIGHT_FILL, _ZEBRA_FILL]
        for idx, (label, formula_or_val, note) in enumerate(summary_entries, start=2):
            ws_sum.append([label, formula_or_val, note])
            for c in range(1, 4):
                cell = ws_sum.cell(idx, c)
                cell.font = Font(name="Calibri", size=11, bold=(c == 1))
                cell.border = copy(_CELL_BORDER)
                if c == 1:
                    cell.fill = copy(fills[idx - 2])

        ws_sum.freeze_panes = "A2"
        ws_sum.views.sheetView[0].showGridLines = True
        _auto_fit_worksheet_columns(ws_sum)
        apply_worksheet_print_setup(ws_sum, print_title_header_row=1)

        pair_headers = (
            ["Khóa đối soát", "Dòng (Trái)", "Dòng (Phải)", "Số tiền Trái", "Số tiền Phải", "Chênh lệch (Trái - Phải)"]
            if check_amount
            else ["Khóa đối soát", "Dòng (Trái)", "Dòng (Phải)"]
        )
        _write_reconcile_sheet(out_wb, "Matched", pair_headers, matched_rows, accent_fill=_MATCHED_FILL, key_col_indices=(1,))
        _write_reconcile_sheet(out_wb, "Amount_Mismatch", pair_headers, mismatch_rows, accent_fill=_MISMATCH_FILL, key_col_indices=(1,))
        _write_reconcile_sheet(out_wb, "Only_In_Left", ["Khóa", "Dòng nguồn", *l_headers], only_left_rows, accent_fill=_ONLY_LEFT_FILL, key_col_indices=(1, 2 + l_key_idx))
        _write_reconcile_sheet(out_wb, "Only_In_Right", ["Khóa", "Dòng nguồn", *r_headers], only_right_rows, accent_fill=_ONLY_RIGHT_FILL, key_col_indices=(1, 2 + r_key_idx))

        out_wb.save(str(dst))
    finally:
        out_wb.close()
    safe_populate_cached_values(str(dst))

    return {
        "ok": True,
        "output_path": str(dst),
        "left_total": len(l_records),
        "right_total": len(r_records),
        "matched_count": len(matched_rows),
        "mismatch_count": len(mismatch_rows),
        "only_in_left_count": len(only_left_rows),
        "only_in_right_count": len(only_right_rows),
        "total_abs_variance": round(total_abs_variance, 2),
    }


# ---------------------------------------------------------------------------
# 4. Vietnamese Column Enrichment (Amount -> VNĐ Words / Strip Diacritics)
# ---------------------------------------------------------------------------


def _enrich_vietnamese_streaming(
    src: Path,
    dst: Path,
    norm_mode: str,
    source_column: str,
    target_column: Optional[str],
    currency: str,
    sheet_name: Optional[str],
) -> Dict[str, Any]:
    """Low-RAM streaming enrichment path for >=10MB / >=30,000-row workbooks (ERR_XLSX_014)."""
    from openpyxl.utils import column_index_from_string
    from core.docx.design_system import number_to_vietnamese_words

    wb_in = openpyxl.load_workbook(str(src), read_only=True, data_only=True)
    wb_out = openpyxl.Workbook(write_only=True)
    tmp_fd, tmp_save_path = tempfile.mkstemp(prefix=".vn_enrich_", suffix=".xlsx", dir=str(dst.parent))
    os.close(tmp_fd)
    need_replace = True
    try:
        ws_in = _select_worksheet(wb_in, sheet_name)
        ws_out = wb_out.create_sheet(title=ws_in.title[:31])
        row_iter = ws_in.iter_rows(values_only=True)

        prefix_rows: List[Tuple[int, List[Any]]] = []
        header_row = 1
        header_vals: List[Any] = []
        for r_idx, row in enumerate(row_iter, start=1):
            vals = list(row)
            prefix_rows.append((r_idx, vals))
            if any(not _cell_is_empty(v) for v in vals):
                header_row = r_idx
                header_vals = vals
                break
            if r_idx >= 15:
                break

        if not header_vals and prefix_rows:
            header_row, header_vals = prefix_rows[0]

        max_col = max(1, len(header_vals))
        headers = [
            str(header_vals[i]).strip()
            if i < len(header_vals) and header_vals[i] is not None and str(header_vals[i]).strip()
            else get_column_letter(i + 1)
            for i in range(max_col)
        ]
        lookup = {h.lower(): i + 1 for i, h in enumerate(headers)}
        for i in range(max_col):
            lookup.setdefault(get_column_letter(i + 1).lower(), i + 1)

        src_col_idx = _resolve_streaming_col_idx(source_column, lookup, max_col, ws_in.title)

        src_header = headers[src_col_idx - 1] if src_col_idx - 1 < len(headers) else source_column
        default_names = {
            "amount_to_vn_words": f"{src_header}_BangChu",
            "strip_vietnamese_diacritics": f"{src_header}_KhongDau",
            "ascii_slug": f"{src_header}_Slug",
        }
        out_header = (target_column or "").strip() or default_names[norm_mode]

        for r_idx, vals in prefix_rows:
            padded = vals + [None] * max(0, max_col - len(vals))
            if r_idx == header_row:
                ws_out.append([*padded, out_header])
            else:
                ws_out.append(padded)

        converted_count = 0
        for row in row_iter:
            vals = list(row)
            padded = vals + [None] * max(0, max_col - len(vals))
            val = padded[src_col_idx - 1] if src_col_idx - 1 < len(padded) else None
            out_val: Any = None
            if not _cell_is_empty(val):
                if norm_mode == "amount_to_vn_words":
                    num = _to_float_or_none(val)
                    if num is not None:
                        out_val = sanitize_xml_string(
                            number_to_vietnamese_words(num, currency_unit=currency, capitalize=True)
                        )
                        converted_count += 1
                else:
                    out_val = sanitize_xml_string(
                        strip_vietnamese_diacritics(str(val), ascii_slug=(norm_mode == "ascii_slug"))
                    )
                    converted_count += 1
            ws_out.append([*padded, out_val])

        wb_out.save(tmp_save_path)
        result_dict = {
            "ok": True,
            "output_path": str(dst),
            "sheet": ws_in.title,
            "mode": norm_mode,
            "source_column": src_header,
            "target_column": out_header,
            "rows_converted": converted_count,
            "streaming_mode": True,
        }
    finally:
        wb_in.close()
        wb_out.close()

    try:
        if need_replace and os.path.isfile(tmp_save_path):
            os.replace(tmp_save_path, str(dst))
    except Exception:
        if os.path.exists(tmp_save_path):
            try:
                os.remove(tmp_save_path)
            except OSError:
                pass
        raise
    return result_dict


def enrich_vietnamese_columns(
    input_path: str,
    mode: str,
    source_column: str,
    target_column: Optional[str] = None,
    currency: str = "đồng",
    output_path: Optional[str] = None,
    sheet_name: Optional[str] = None,
    streaming: Optional[bool] = None,
) -> Dict[str, Any]:
    """
    Append an enriched Vietnamese office column right next to the dataset:
    - `amount_to_vn_words`: Convert numeric amount cells into official Vietnamese words
      (e.g. `1500000` -> `"Một triệu năm trăm nghìn đồng"`).
    - `strip_vietnamese_diacritics`: Remove Vietnamese accents (`"Nguyễn Văn A"` -> `"Nguyen Van A"`).
    - `ascii_slug`: Convert Vietnamese text into lowercase ASCII identifier (`"nguyen_van_a"`).
    """
    src = _ensure_existing_file(input_path)
    norm_mode = (mode or "amount_to_vn_words").strip().lower()
    if norm_mode not in ("amount_to_vn_words", "strip_vietnamese_diacritics", "ascii_slug"):
        raise ValueError(
            "mode phải là một trong: 'amount_to_vn_words', 'strip_vietnamese_diacritics', 'ascii_slug'."
        )

    dst = _resolve_output_path(src, output_path, f"vn_{norm_mode}")
    if _is_large_xlsx(src, streaming=streaming):
        return _enrich_vietnamese_streaming(
            src=src,
            dst=dst,
            norm_mode=norm_mode,
            source_column=source_column,
            target_column=target_column,
            currency=currency,
            sheet_name=sheet_name,
        )

    wb = openpyxl.load_workbook(str(src))
    ws = _select_worksheet(wb, sheet_name)
    header_row = _detect_header_row(ws)
    src_col_idx = _resolve_column_index(source_column, ws, header_row)
    src_header = str(ws.cell(header_row, src_col_idx).value or source_column).strip()

    default_names = {
        "amount_to_vn_words": f"{src_header}_BangChu",
        "strip_vietnamese_diacritics": f"{src_header}_KhongDau",
        "ascii_slug": f"{src_header}_Slug",
    }
    out_header = (target_column or "").strip() or default_names[norm_mode]
    out_col_idx = (ws.max_column or src_col_idx) + 1

    hdr_cell = ws.cell(header_row, out_col_idx, value=out_header)
    _clone_cell_style(ws.cell(header_row, src_col_idx), hdr_cell)

    from core.docx.design_system import number_to_vietnamese_words

    converted_count = 0
    has_formulas = False
    max_r = ws.max_row or header_row
    max_c = ws.max_column or out_col_idx
    for r in range(header_row + 1, max_r + 1):
        if not has_formulas:
            for c_chk in range(1, max_c + 1):
                cv = ws.cell(r, c_chk).value
                if isinstance(cv, str) and cv.startswith("="):
                    has_formulas = True
                    break
        val = ws.cell(r, src_col_idx).value
        if _cell_is_empty(val):
            continue

        out_val: Any = ""
        if norm_mode == "amount_to_vn_words":
            num = _to_float_or_none(val)
            if num is None:
                continue
            words = number_to_vietnamese_words(num, currency_unit=currency, capitalize=True)
            out_val = words
        else:
            out_val = strip_vietnamese_diacritics(str(val), ascii_slug=(norm_mode == "ascii_slug"))

        target_cell = ws.cell(r, out_col_idx, value=sanitize_xml_string(str(out_val)))
        _clone_cell_style(ws.cell(r, src_col_idx), target_cell)
        target_cell.number_format = "@"
        target_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        converted_count += 1

    _auto_fit_worksheet_columns(ws)
    wb.save(str(dst))
    wb.close()
    if has_formulas:
        safe_populate_cached_values(str(dst))

    return {
        "ok": True,
        "output_path": str(dst),
        "sheet": ws.title,
        "mode": norm_mode,
        "source_column": src_header,
        "target_column": out_header,
        "rows_converted": converted_count,
    }


# ---------------------------------------------------------------------------
# 5. Merge All Sheets / Split Each Sheet Into Individual Workbooks (.zip)
# ---------------------------------------------------------------------------


def merge_or_split_sheets(
    input_path: str,
    mode: str = "merge_all_sheets",
    sheet_names: Union[str, Sequence[str], None] = None,
    output_path: Optional[str] = None,
    target_sheet_name: str = "Consolidated_All",
) -> Dict[str, Any]:
    """
    Intra-workbook sheet organizer:
    - `merge_all_sheets`: Stack rows from all (or selected) sheets into one master sheet
      with a `Source_Sheet` provenance column, auto-aligning column headers by name.
    - `split_each_sheet`: Export each selected worksheet into its own `.xlsx` workbook
      and bundle everything into a `.zip` archive.
    """
    src = _ensure_existing_file(input_path)
    norm_mode = (mode or "merge_all_sheets").strip().lower()
    if norm_mode not in ("merge_all_sheets", "split_each_sheet"):
        raise ValueError("mode phải là 'merge_all_sheets' hoặc 'split_each_sheet'.")

    wb = openpyxl.load_workbook(str(src), data_only=False)
    try:
        selected_names = _parse_column_list(sheet_names)
        if selected_names:
            target_sheets = [_select_worksheet(wb, nm) for nm in selected_names]
        else:
            target_sheets = list(wb.worksheets)

        if not target_sheets:
            raise ValueError("Workbook không có sheet nào để xử lý.")

        if norm_mode == "merge_all_sheets":
            dst = _resolve_output_path(src, output_path, "sheets_merged")
            wb_val = openpyxl.load_workbook(str(src), data_only=True)
            evaluator: Optional[ASTFormulaEvaluator] = None
            out_wb = openpyxl.Workbook()
            try:
                has_any_formula = any(
                    isinstance(ws.cell(r, c).value, str) and str(ws.cell(r, c).value).startswith("=")
                    for ws in target_sheets
                    if ws.title != target_sheet_name
                    for r in range(1, (ws.max_row or 0) + 1)
                    for c in range(1, (ws.max_column or 0) + 1)
                )
                if has_any_formula:
                    evaluator = ASTFormulaEvaluator(wb)

                unified_headers: List[str] = []
                seen_lower: set[str] = set()
                sheet_payloads: List[Tuple[str, List[str], List[List[Tuple[Any, Optional[str]]]]]] = []

                for ws in target_sheets:
                    if ws.title == target_sheet_name:
                        continue
                    ws_val = wb_val[ws.title]
                    h_row = _detect_header_row(ws)
                    hdrs, _ = _get_header_map(ws, h_row)
                    for h in hdrs:
                        if h.lower() not in seen_lower:
                            seen_lower.add(h.lower())
                            unified_headers.append(h)

                    rows_data: List[List[Tuple[Any, Optional[str]]]] = []
                    for r in range(h_row + 1, (ws.max_row or h_row) + 1):
                        row_pairs = [
                            (
                                _eval_ws_cell_with_fallback(ws, ws_val, r, c, evaluator),
                                ws.cell(r, c).number_format,
                            )
                            for c in range(1, len(hdrs) + 1)
                        ]
                        if all(_cell_is_empty(v) for v, _ in row_pairs):
                            continue
                        rows_data.append(row_pairs)
                    sheet_payloads.append((ws.title, hdrs, rows_data))

                out_ws = out_wb.active
                assert out_ws is not None
                out_ws.title = target_sheet_name

                final_headers = ["Source_Sheet", *unified_headers]
                out_ws.append(final_headers)
                _style_header_row(out_ws, 1, len(final_headers))

                total_rows = 0
                for s_title, hdrs, rows_data in sheet_payloads:
                    hdr_pos = {h.lower(): idx for idx, h in enumerate(hdrs)}
                    for r_pairs in rows_data:
                        aligned_vals: List[Any] = [s_title]
                        aligned_nfs: List[Optional[str]] = [None]
                        for uh in unified_headers:
                            pos = hdr_pos.get(uh.lower())
                            if pos is not None and pos < len(r_pairs):
                                val, nf = r_pairs[pos]
                            else:
                                val, nf = None, None
                            aligned_vals.append(sanitize_xml_string(val) if isinstance(val, str) else val)
                            aligned_nfs.append(nf)
                        out_ws.append(aligned_vals)
                        total_rows += 1
                        cur_r = total_rows + 1
                        for ci in range(1, len(final_headers) + 1):
                            cell = out_ws.cell(cur_r, ci)
                            cell.font = Font(name="Calibri", size=11)
                            cell.border = copy(_CELL_BORDER)
                            if total_rows % 2 == 0:
                                cell.fill = copy(_ZEBRA_FILL)
                            _copy_preserving_number_format(aligned_nfs[ci - 1], cell.value, cell)

                out_ws.freeze_panes = "A2"
                out_ws.auto_filter.ref = f"A1:{get_column_letter(len(final_headers))}{max(1, total_rows + 1)}"
                out_ws.views.sheetView[0].showGridLines = True
                _auto_fit_worksheet_columns(out_ws)
                apply_worksheet_print_setup(out_ws, print_title_header_row=1)
                out_wb.save(str(dst))
            finally:
                wb_val.close()
                out_wb.close()

            safe_populate_cached_values(str(dst))
            return {
                "ok": True,
                "mode": norm_mode,
                "output_path": str(dst),
                "sheets_merged": len(sheet_payloads),
                "total_rows": total_rows,
                "target_sheet": target_sheet_name,
            }

        # split_each_sheet -> ZIP archive of single-sheet .xlsx files (single-load O(1) parse)
        if output_path:
            dst_zip = Path(output_path)
        else:
            dst_zip = src.with_name(f"{src.stem}_sheets_split.zip")
        dst_zip.parent.mkdir(parents=True, exist_ok=True)

        staging_dir = tempfile.mkdtemp(prefix="ag_split_sheets_")
        created_files: List[str] = []
        try:
            for idx, ws in enumerate(target_sheets, start=1):
                child_wb = openpyxl.Workbook()
                child_ws = child_wb.active
                assert child_ws is not None
                child_ws.title = ws.title[:31] or f"Sheet{idx}"

                max_r = ws.max_row or 0
                max_c = ws.max_column or 0
                for c_idx in range(1, max_c + 1):
                    col_l = get_column_letter(c_idx)
                    if col_l in ws.column_dimensions and ws.column_dimensions[col_l].width:
                        child_ws.column_dimensions[col_l].width = ws.column_dimensions[col_l].width

                for r_idx in range(1, max_r + 1):
                    if r_idx in ws.row_dimensions and ws.row_dimensions[r_idx].height:
                        child_ws.row_dimensions[r_idx].height = ws.row_dimensions[r_idx].height
                    for c_idx in range(1, max_c + 1):
                        src_c = ws.cell(r_idx, c_idx)
                        dst_c = child_ws.cell(r_idx, c_idx, value=src_c.value)
                        _clone_cell_style(src_c, dst_c)
                        if src_c.data_type == "s":
                            dst_c.data_type = "s"

                for rng in ws.merged_cells.ranges:
                    try:
                        child_ws.merge_cells(str(rng))
                    except Exception:
                        pass
                if ws.freeze_panes:
                    child_ws.freeze_panes = ws.freeze_panes
                child_ws.views.sheetView[0].showGridLines = True
                apply_worksheet_print_setup(child_ws)

                safe_slug = _safe_filename_slug(ws.title, fallback=f"Sheet_{idx}")
                file_name = f"{idx:02d}_{safe_slug}.xlsx"
                file_path = os.path.join(staging_dir, file_name)
                child_wb.save(file_path)
                child_wb.close()
                created_files.append(file_name)

            with zipfile.ZipFile(str(dst_zip), "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for fname in created_files:
                    zf.write(os.path.join(staging_dir, fname), arcname=fname)
        finally:
            shutil.rmtree(staging_dir, ignore_errors=True)
    finally:
        wb.close()

    return {
        "ok": True,
        "mode": norm_mode,
        "output_path": str(dst_zip),
        "sheets_exported": len(created_files),
        "files_count": len(created_files),
        "files": created_files,
    }


# ---------------------------------------------------------------------------
# 6. Workbook Cleanup & Finalization (Ghost Rows/Cols, Paste Values, Protect)
# ---------------------------------------------------------------------------


def cleanup_and_finalize_workbook(
    input_path: str,
    remove_blank_rows: bool = True,
    remove_blank_cols: bool = True,
    paste_values: bool = False,
    strip_comments: bool = False,
    protect_password: Optional[str] = None,
    unprotect: bool = False,
    output_path: Optional[str] = None,
    sheet_name: Optional[str] = None,
    all_sheets: bool = False,
) -> Dict[str, Any]:
    """
    Clean up and finalize an Excel workbook before printing or external delivery:
    - Remove empty/ghost rows and columns (safely preserving merged cell ranges).
    - Optionally convert formulas into static values (Paste Values) via single-pass
      in-memory `ASTFormulaEvaluator` without redundant file reloads.
    - Optionally strip cell comments/notes.
    - Optionally enable or disable worksheet protection.
    """
    src = _ensure_existing_file(input_path)
    dst = _resolve_output_path(src, output_path, "finalized")

    wb = openpyxl.load_workbook(str(src))
    try:
        sheets = list(wb.worksheets) if all_sheets else [_select_worksheet(wb, sheet_name)]

        evaluated_sheets: Dict[str, Dict[str, Any]] = {}
        if paste_values:
            evaluated_sheets = ASTFormulaEvaluator(wb).evaluate_all()

        blank_rows_removed = 0
        blank_cols_removed = 0
        formulas_flattened = 0
        comments_removed = 0
        has_any_formula = False
        sheets_protected: List[str] = []
        sheets_unprotected: List[str] = []

        for ws in sheets:
            max_r = ws.max_row or 0
            max_c = ws.max_column or 0

            if paste_values:
                sheet_vals = evaluated_sheets.get(ws.title, {})
                for r in range(1, max_r + 1):
                    for c in range(1, max_c + 1):
                        cell = ws.cell(r, c)
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            val = sheet_vals.get(cell.coordinate)
                            if val is not None:
                                if isinstance(val, list):
                                    val = val[0][0] if val and isinstance(val[0], list) and val[0] else (val[0] if val else None)
                                cell.value = val
                                formulas_flattened += 1
                            else:
                                has_any_formula = True
            else:
                for r in range(1, max_r + 1):
                    if has_any_formula:
                        break
                    for c in range(1, max_c + 1):
                        v = ws.cell(r, c).value
                        if isinstance(v, str) and v.startswith("="):
                            has_any_formula = True
                            break

            if strip_comments:
                for r in range(1, max_r + 1):
                    for c in range(1, max_c + 1):
                        cell = ws.cell(r, c)
                        if cell.comment is not None:
                            cell.comment = None
                            comments_removed += 1

            # Determine completely empty rows & cols outside merged ranges so formulas/tables stay aligned (ERR_XLSX_002)
            empty_rows: List[int] = []
            if remove_blank_rows and max_r > 0:
                safe_floor_row = max((rng.max_row for rng in ws.merged_cells.ranges), default=0)
                if max_r > safe_floor_row:
                    for r in range(safe_floor_row + 1, max_r + 1):
                        if all(_cell_is_empty(ws.cell(r, c).value) for c in range(1, max_c + 1)):
                            empty_rows.append(r)

            empty_cols: List[int] = []
            if remove_blank_cols and max_c > 0:
                safe_floor_col = max((rng.max_col for rng in ws.merged_cells.ranges), default=0)
                if max_c > safe_floor_col:
                    empty_row_set = set(empty_rows)
                    for c in range(safe_floor_col + 1, max_c + 1):
                        if all(
                            _cell_is_empty(ws.cell(r, c).value)
                            for r in range(1, max_r + 1)
                            if r not in empty_row_set
                        ):
                            empty_cols.append(c)

            if empty_rows or empty_cols:
                del_row_set = set(empty_rows)
                del_col_set = set(empty_cols)

                if not paste_values:
                    for r in range(1, max_r + 1):
                        if r in del_row_set:
                            continue
                        for c in range(1, max_c + 1):
                            if c in del_col_set:
                                continue
                            cell = ws.cell(r, c)
                            if isinstance(cell.value, str) and cell.value.startswith("="):
                                cell.value = _remap_formula_for_deletions(
                                    cell.value, ws.title, del_row_set, del_col_set
                                )

                if ws.auto_filter and ws.auto_filter.ref:
                    remapped_af = _remap_range_str_for_deletions(
                        str(ws.auto_filter.ref), del_row_set, del_col_set
                    )
                    if remapped_af:
                        ws.auto_filter.ref = remapped_af

                if getattr(ws, "tables", None):
                    for tbl in ws.tables.values():
                        if getattr(tbl, "ref", None):
                            remapped_tbl = _remap_range_str_for_deletions(
                                str(tbl.ref), del_row_set, del_col_set
                            )
                            if remapped_tbl:
                                tbl.ref = remapped_tbl

                if empty_rows:
                    blank_rows_removed += _delete_rows_grouped(ws, empty_rows)
                if empty_cols:
                    for c in sorted(empty_cols, reverse=True):
                        ws.delete_cols(c, 1)
                        blank_cols_removed += 1

            if unprotect:
                ws.protection.sheet = False
                ws.protection.password = None
                sheets_unprotected.append(ws.title)
            elif protect_password is not None and str(protect_password).strip() != "":
                ws.protection.sheet = True
                ws.protection.set_password(str(protect_password))
                sheets_protected.append(ws.title)

        wb.save(str(dst))
    finally:
        wb.close()

    if not paste_values and has_any_formula:
        safe_populate_cached_values(str(dst))

    return {
        "ok": True,
        "output_path": str(dst),
        "sheets_processed": [s.title for s in sheets],
        "blank_rows_removed": blank_rows_removed,
        "blank_cols_removed": blank_cols_removed,
        "formulas_flattened": formulas_flattened,
        "comments_removed": comments_removed,
        "sheets_protected": sheets_protected,
        "sheets_unprotected": sheets_unprotected,
    }
