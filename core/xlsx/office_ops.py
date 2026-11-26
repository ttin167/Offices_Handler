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
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .formula_evaluator import ASTFormulaEvaluator, safe_populate_cached_values
from .power_tools import (
    _auto_fit_worksheet_columns,
    _clone_cell_style,
    _delete_rows_grouped,
    _detect_header_row,
    _ensure_existing_file,
    _get_header_map,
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


def strip_vietnamese_diacritics(text: str, ascii_slug: bool = False) -> str:
    """Convert Vietnamese accented text into clean non-accented ASCII or slug."""
    if not text:
        return ""
    replaced = text.replace("đ", "d").replace("Đ", "D")
    nfd = unicodedata.normalize("NFD", replaced)
    stripped = "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")
    stripped = unicodedata.normalize("NFC", stripped)
    if not ascii_slug:
        return stripped
    slug = re.sub(r"[^A-Za-z0-9]+", "_", stripped.strip().lower()).strip("_")
    return slug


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

    if target_sheet_name in wb.sheetnames:
        del wb[target_sheet_name]
    out_ws = wb.create_sheet(title=target_sheet_name)

    id_headers = [headers[i - 1] for i in id_indices]
    out_headers = [*id_headers, attribute_name.strip() or "ThuocTinh", value_name.strip() or "GiaTri"]
    out_ws.append(out_headers)
    _style_header_row(out_ws, 1, len(out_headers))

    rows_written = 0
    for r in range(header_row + 1, max_row + 1):
        id_vals = [ws.cell(r, c).value for c in id_indices]
        if all(_cell_is_empty(v) for v in id_vals):
            continue

        for vc in val_indices:
            v = ws.cell(r, vc).value
            if drop_empty and _cell_is_empty(v):
                continue
            attr_label = headers[vc - 1]
            row_out = [*id_vals, attr_label, v]
            out_ws.append([sanitize_xml_string(item) if isinstance(item, str) else item for item in row_out])
            rows_written += 1
            curr_r = rows_written + 1
            for ci in range(1, len(out_headers) + 1):
                cell = out_ws.cell(curr_r, ci)
                cell.font = Font(name="Calibri", size=11)
                cell.border = copy(_CELL_BORDER)
                if rows_written % 2 == 0:
                    cell.fill = copy(_ZEBRA_FILL)

    out_ws.freeze_panes = "A2"
    out_ws.auto_filter.ref = f"A1:{get_column_letter(len(out_headers))}{max(1, rows_written + 1)}"
    out_ws.views.sheetView[0].showGridLines = True
    _auto_fit_worksheet_columns(out_ws)
    apply_worksheet_print_setup(out_ws, print_title_header_row=1)

    wb.save(str(dst))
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
    wb = openpyxl.load_workbook(str(path), data_only=True)
    ws = _select_worksheet(wb, sheet_name)
    header_row = _detect_header_row(ws)
    headers, _ = _get_header_map(ws, header_row)
    key_idx = _resolve_column_index(key_col_spec, ws, header_row)
    amt_idx = _resolve_column_index(amount_col_spec, ws, header_row) if amount_col_spec else None

    records: List[Dict[str, Any]] = []
    max_row = ws.max_row or header_row
    max_col = len(headers)

    for r in range(header_row + 1, max_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if all(_cell_is_empty(v) for v in row_vals):
            continue
        raw_key = row_vals[key_idx - 1]
        norm_key = _normalize_key_for_join(raw_key)
        if not norm_key:
            continue
        amt_val = _to_float_or_none(row_vals[amt_idx - 1]) if amt_idx else None
        records.append(
            {
                "row": r,
                "raw_key": raw_key,
                "norm_key": norm_key,
                "amount": amt_val,
                "values": row_vals,
            }
        )
    wb.close()
    return headers, records, key_idx, amt_idx


def _write_reconcile_sheet(
    wb: openpyxl.Workbook,
    title: str,
    headers: List[str],
    rows: List[List[Any]],
    accent_fill: Optional[PatternFill] = None,
) -> Worksheet:
    ws = wb.create_sheet(title=title)
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    for idx, r_data in enumerate(rows, start=2):
        ws.append([sanitize_xml_string(v) if isinstance(v, str) else v for v in r_data])
        for c in range(1, len(headers) + 1):
            cell = ws.cell(idx, c)
            cell.font = Font(name="Calibri", size=11)
            cell.border = copy(_CELL_BORDER)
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

    l_headers, l_records, _, l_amt_idx = _load_table_records(left_file, left_sheet, left_key, left_amount_col)
    r_headers, r_records, _, r_amt_idx = _load_table_records(right_file, right_sheet, eff_right_key, eff_right_amt)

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
                la = lr["amount"] if lr["amount"] is not None else 0.0
                ra = rr["amount"] if rr["amount"] is not None else 0.0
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
    _write_reconcile_sheet(out_wb, "Matched", pair_headers, matched_rows, accent_fill=_MATCHED_FILL)
    _write_reconcile_sheet(out_wb, "Amount_Mismatch", pair_headers, mismatch_rows, accent_fill=_MISMATCH_FILL)
    _write_reconcile_sheet(out_wb, "Only_In_Left", ["Khóa", "Dòng nguồn", *l_headers], only_left_rows, accent_fill=_ONLY_LEFT_FILL)
    _write_reconcile_sheet(out_wb, "Only_In_Right", ["Khóa", "Dòng nguồn", *r_headers], only_right_rows, accent_fill=_ONLY_RIGHT_FILL)

    out_wb.save(str(dst))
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


def enrich_vietnamese_columns(
    input_path: str,
    mode: str,
    source_column: str,
    target_column: Optional[str] = None,
    currency: str = "đồng",
    output_path: Optional[str] = None,
    sheet_name: Optional[str] = None,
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
    for r in range(header_row + 1, (ws.max_row or header_row) + 1):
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
    selected_names = _parse_column_list(sheet_names)
    if selected_names:
        target_sheets = [_select_worksheet(wb, nm) for nm in selected_names]
    else:
        target_sheets = list(wb.worksheets)

    if not target_sheets:
        raise ValueError("Workbook không có sheet nào để xử lý.")

    if norm_mode == "merge_all_sheets":
        dst = _resolve_output_path(src, output_path, "sheets_merged")
        unified_headers: List[str] = []
        seen_lower: set[str] = set()
        sheet_payloads: List[Tuple[str, List[str], List[List[Any]]]] = []

        for ws in target_sheets:
            if ws.title == target_sheet_name:
                continue
            h_row = _detect_header_row(ws)
            hdrs, _ = _get_header_map(ws, h_row)
            for h in hdrs:
                if h.lower() not in seen_lower:
                    seen_lower.add(h.lower())
                    unified_headers.append(h)

            rows_data: List[List[Any]] = []
            for r in range(h_row + 1, (ws.max_row or h_row) + 1):
                vals = [ws.cell(r, c).value for c in range(1, len(hdrs) + 1)]
                if all(_cell_is_empty(v) for v in vals):
                    continue
                rows_data.append(vals)
            sheet_payloads.append((ws.title, hdrs, rows_data))

        out_wb = openpyxl.Workbook()
        out_ws = out_wb.active
        assert out_ws is not None
        out_ws.title = target_sheet_name

        final_headers = ["Source_Sheet", *unified_headers]
        out_ws.append(final_headers)
        _style_header_row(out_ws, 1, len(final_headers))

        total_rows = 0
        for s_title, hdrs, rows_data in sheet_payloads:
            hdr_pos = {h.lower(): idx for idx, h in enumerate(hdrs)}
            for r_vals in rows_data:
                aligned = [s_title]
                for uh in unified_headers:
                    pos = hdr_pos.get(uh.lower())
                    val = r_vals[pos] if pos is not None and pos < len(r_vals) else None
                    aligned.append(sanitize_xml_string(val) if isinstance(val, str) else val)
                out_ws.append(aligned)
                total_rows += 1
                cur_r = total_rows + 1
                for ci in range(1, len(final_headers) + 1):
                    cell = out_ws.cell(cur_r, ci)
                    cell.font = Font(name="Calibri", size=11)
                    cell.border = copy(_CELL_BORDER)
                    if total_rows % 2 == 0:
                        cell.fill = copy(_ZEBRA_FILL)

        out_ws.freeze_panes = "A2"
        out_ws.auto_filter.ref = f"A1:{get_column_letter(len(final_headers))}{max(1, total_rows + 1)}"
        out_ws.views.sheetView[0].showGridLines = True
        _auto_fit_worksheet_columns(out_ws)
        apply_worksheet_print_setup(out_ws, print_title_header_row=1)
        out_wb.save(str(dst))
        safe_populate_cached_values(str(dst))

        return {
            "ok": True,
            "mode": norm_mode,
            "output_path": str(dst),
            "sheets_merged": len(sheet_payloads),
            "total_rows": total_rows,
            "target_sheet": target_sheet_name,
        }

    # split_each_sheet -> ZIP archive of single-sheet .xlsx files
    if output_path:
        dst_zip = Path(output_path)
    else:
        dst_zip = src.with_name(f"{src.stem}_sheets_split.zip")
    dst_zip.parent.mkdir(parents=True, exist_ok=True)

    staging_dir = tempfile.mkdtemp(prefix="ag_split_sheets_")
    created_files: List[str] = []
    try:
        for idx, ws in enumerate(target_sheets, start=1):
            single_wb = openpyxl.load_workbook(str(src))
            for other_name in list(single_wb.sheetnames):
                if other_name != ws.title:
                    del single_wb[other_name]
            safe_slug = _safe_filename_slug(ws.title, fallback=f"Sheet_{idx}")
            file_name = f"{idx:02d}_{safe_slug}.xlsx"
            file_path = os.path.join(staging_dir, file_name)
            single_wb.save(file_path)
            created_files.append(file_name)

        with zipfile.ZipFile(str(dst_zip), "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for fname in created_files:
                zf.write(os.path.join(staging_dir, fname), arcname=fname)
    finally:
        shutil.rmtree(staging_dir, ignore_errors=True)

    return {
        "ok": True,
        "mode": norm_mode,
        "output_path": str(dst_zip),
        "sheets_exported": len(created_files),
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
    - Remove empty/ghost rows and columns.
    - Optionally convert formulas into static values (Paste Values), computing
      missing cached values offline via `ASTFormulaEvaluator` first.
    - Optionally strip cell comments/notes.
    - Optionally enable or disable worksheet protection.
    """
    src = _ensure_existing_file(input_path)
    dst = _resolve_output_path(src, output_path, "finalized")

    cached_lookup: Dict[str, Dict[Tuple[int, int], Any]] = {}
    if paste_values:
        # Ensure all formula cells have up-to-date cached values via AST evaluator
        tmp_dir = tempfile.mkdtemp(prefix="ag_paste_vals_")
        try:
            tmp_eval = os.path.join(tmp_dir, src.name)
            shutil.copy2(str(src), tmp_eval)
            ASTFormulaEvaluator.populate_cached_values(tmp_eval, output_path=tmp_eval)
            wb_vals = openpyxl.load_workbook(tmp_eval, data_only=True)
            for s_name in wb_vals.sheetnames:
                ws_v = wb_vals[s_name]
                sheet_map: Dict[Tuple[int, int], Any] = {}
                for r in range(1, (ws_v.max_row or 0) + 1):
                    for c in range(1, (ws_v.max_column or 0) + 1):
                        sheet_map[(r, c)] = ws_v.cell(r, c).value
                cached_lookup[s_name] = sheet_map
            wb_vals.close()
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    wb = openpyxl.load_workbook(str(src))
    sheets = list(wb.worksheets) if all_sheets else [_select_worksheet(wb, sheet_name)]

    blank_rows_removed = 0
    blank_cols_removed = 0
    formulas_flattened = 0
    comments_removed = 0
    sheets_protected: List[str] = []
    sheets_unprotected: List[str] = []

    for ws in sheets:
        max_r = ws.max_row or 0
        max_c = ws.max_column or 0

        if paste_values and ws.title in cached_lookup:
            val_map = cached_lookup[ws.title]
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    cell = ws.cell(r, c)
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        cached_val = val_map.get((r, c))
                        if cached_val is not None:
                            cell.value = cached_val
                            formulas_flattened += 1

        if strip_comments:
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    cell = ws.cell(r, c)
                    if cell.comment is not None:
                        cell.comment = None
                        comments_removed += 1

        # Remove completely empty rows (avoid breaking merged ranges)
        if remove_blank_rows and max_r > 0 and not ws.merged_cells.ranges:
            empty_rows: List[int] = []
            for r in range(1, max_r + 1):
                if all(_cell_is_empty(ws.cell(r, c).value) for c in range(1, max_c + 1)):
                    empty_rows.append(r)
            if empty_rows:
                blank_rows_removed += _delete_rows_grouped(ws, empty_rows)

        # Remove completely empty columns (right-to-left)
        if remove_blank_cols and (ws.max_column or 0) > 0 and not ws.merged_cells.ranges:
            cur_max_r = ws.max_row or 0
            cur_max_c = ws.max_column or 0
            for c in range(cur_max_c, 0, -1):
                if all(_cell_is_empty(ws.cell(r, c).value) for r in range(1, cur_max_r + 1)):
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
    if not paste_values:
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
