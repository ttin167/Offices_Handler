"""
core.xlsx.tracker_v2 — Tracking v2 Schema Builder, Charts, and Master/Issue CRUD.

Implements the Hybrid 3-tier Tracking v2 architecture (zero `Task_ID`, zero `Loại việc`):
- `Tổng hợp`: Executive KPI Cards (deduplicated from Master_Tasks & Issue_Bug_Log),
  Module breakdown table + native stacked bar chart, and 5-status daily rollup.
- `Master_Tasks`: Lean single-source-of-truth backlog (`STT`, `Phân hệ`, `Mã tính năng`,
  `Tên đầu việc`, `Deadline`, live `Trạng thái cuối`, `Ghi chú / Blocker`) matched by
  composite `(Mã tính năng + Tên đầu việc)`.
- `Issue_Bug_Log`: Dedicated QA Bug & Open-Question tracker linked via `Mã tính năng`.
- Daily sheets (`dd-mm`): Symmetric 6+6 layout — Left `CÔNG VIỆC TRONG NGÀY` (`A:F`:
  `STT`, `Phân hệ`, `Mã tính năng`, `Tên đầu việc`, `Trạng thái`, `Ghi chú tiến độ ngày`)
  + Right `DỰ KIẾN NGÀY HÔM SAU` (`H:M`: `STT`, `Phân hệ`, `Mã tính năng`,
  `Nội dung dự kiến`, `Ghi chú / Mục tiêu`, `Đối chiếu ngày sau`).
"""

from __future__ import annotations

import calendar
import datetime
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from .formula_evaluator import ASTFormulaEvaluator, safe_populate_cached_values
from .writer import apply_worksheet_print_setup, sanitize_xml_string

# ---------------------------------------------------------------------------
# V2 Domain Taxonomies
# ---------------------------------------------------------------------------

TRACKER_MODULES_V2: Tuple[str, ...] = (
    "HRM",
    "ESS",
    "OFB",
    "SYS",
    "PRM",
    "TMS",
    "SIM",
    "OM",
    "ONB",
    "ADMIN",
)

TASK_STATUSES_V2: Tuple[str, ...] = (
    "Chưa bắt đầu",
    "Đang thực hiện",
    "Chờ Review / Chờ Dev",
    "Tạm hoãn / Issue",
    "Hoàn thành",
)

ISSUE_TYPES_V2: Tuple[str, ...] = (
    "Bug QA",
    "Điểm cần chốt / Open Question",
    "Thiếu danh mục / Hạ tầng",
)

ISSUE_SEVERITIES_V2: Tuple[str, ...] = ("Critical", "High", "Medium", "Low")

ISSUE_STATUSES_V2: Tuple[str, ...] = (
    "Mở",
    "Đang xử lý / Chờ Dev",
    "Chờ Retest",
    "Đã đóng",
)

PROJECT_MODULES_V2: Tuple[str, ...] = (
    "HRM",
    "OM",
    "PRM",
    "TMS",
    "ONB",
    "OFB",
    "ESS",
    "SIM",
    "SYS",
    "ADMIN",
)

MASTER_MAX_ROW = 200
ISSUE_MAX_ROW = 500
DAILY_DATA_START = 3
DAILY_MAX_ROW = 22
DAILY_SUMMARY_START = 22

# ---------------------------------------------------------------------------
# Visual Tokens (Enterprise Navy / Slate + Semantic Status Colors)
# ---------------------------------------------------------------------------

_C_NAVY = "1B365D"
_C_SECTION = "2C5E8A"
_C_SUBHDR = "D9E1F2"
_C_ZEBRA = "F9FAFC"
_C_BORDER = "D1D5DB"

_F_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
_F_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_F_HDR_DARK = Font(name="Calibri", size=10, bold=True, color="1B365D")
_F_KPI_LBL = Font(name="Calibri", size=9, bold=True, color="1B365D")
_F_KPI_VAL = Font(name="Calibri", size=15, bold=True, color="1B365D")
_F_DATA = Font(name="Calibri", size=10, bold=False, color="000000")
_F_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
_F_CODE = Font(name="Consolas", size=10, bold=True, color="0B5394")

_FILL_NAVY = PatternFill(start_color=_C_NAVY, end_color=_C_NAVY, fill_type="solid")
_FILL_SEC = PatternFill(start_color=_C_SECTION, end_color=_C_SECTION, fill_type="solid")
_FILL_SUBHDR = PatternFill(start_color=_C_SUBHDR, end_color=_C_SUBHDR, fill_type="solid")
_FILL_KPI_VAL = PatternFill(start_color="EBF1F5", end_color="EBF1F5", fill_type="solid")
_FILL_ZEBRA = PatternFill(start_color=_C_ZEBRA, end_color=_C_ZEBRA, fill_type="solid")
_FILL_WHITE = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

_THIN = Side(border_style="thin", color=_C_BORDER)
_MED_NAVY = Side(border_style="medium", color=_C_NAVY)
_DOUBLE_NAVY = Side(border_style="double", color=_C_NAVY)

_B_THIN = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_B_HDR = Border(left=_THIN, right=_THIN, top=_MED_NAVY, bottom=_MED_NAVY)
_B_TOTAL = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_DOUBLE_NAVY)

_A_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_A_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
_A_TOP_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)

_STATUS_CF_PALETTE: Tuple[Tuple[str, str, str], ...] = (
    ("Hoàn thành", "E2EFDA", "1E4620"),
    ("Chờ Review / Chờ Dev", "DDEBF7", "1E3A8A"),
    ("Đang thực hiện", "FFF2CC", "7F6000"),
    ("Tạm hoãn / Issue", "FCE4D6", "9C2B00"),
    ("Chưa bắt đầu", "F2F2F2", "4B5563"),
)

_ISSUE_SEV_CF: Tuple[Tuple[str, str, str], ...] = (
    ("Critical", "FCA5A5", "7F1D1D"),
    ("High", "FED7AA", "9A3412"),
    ("Medium", "FEF08A", "854D0E"),
    ("Low", "F1F5F9", "334155"),
)

_ISSUE_STATUS_CF: Tuple[Tuple[str, str, str], ...] = (
    ("Mở", "FCE4D6", "9C2B00"),
    ("Đang xử lý / Chờ Dev", "FFF2CC", "7F6000"),
    ("Chờ Retest", "DDEBF7", "1E3A8A"),
    ("Đã đóng", "E2EFDA", "1E4620"),
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def is_v2_task_workbook(wb: openpyxl.Workbook) -> bool:
    """Return True when workbook follows Tracking v2 schema (`Master_Tasks` + `Tổng hợp`)."""
    return "Master_Tasks" in wb.sheetnames and "Tổng hợp" in wb.sheetnames


def is_v2_daily_sheet(ws: Worksheet) -> bool:
    """Return True when a daily sheet uses the symmetric 6+6 Tracking v2 layout."""
    b2 = str(ws.cell(2, 2).value or "").strip()
    c2 = str(ws.cell(2, 3).value or "").strip()
    d2 = str(ws.cell(2, 4).value or "").strip()
    m2 = str(ws.cell(2, 13).value or "").strip()
    return b2 == "Phân hệ" and c2 == "Mã tính năng" and d2 == "Tên đầu việc" and m2 == "Đối chiếu ngày sau"


def _sanitize_user_text(raw: Any) -> str:
    """Clean untrusted user text and prevent accidental Excel formula interpretation."""
    cleaned = sanitize_xml_string(str(raw or "").strip())
    if cleaned.startswith("="):
        return f"'{cleaned}"
    return cleaned


def _split_module_and_feature(raw_item: Dict[str, Any]) -> Tuple[str, str]:
    """Resolve separate `(module, feature_code)` from either explicit keys or legacy `module_code`."""
    mod = _sanitize_user_text(raw_item.get("module", ""))
    feat = _sanitize_user_text(raw_item.get("feature_code", ""))
    if mod or feat:
        return mod, feat
    legacy = _sanitize_user_text(raw_item.get("module_code", ""))
    if not legacy:
        return "", ""
    if "." in legacy:
        prefix = legacy.split(".", 1)[0].strip().upper()
        return prefix, legacy
    if legacy.upper() in TRACKER_MODULES_V2:
        return legacy.upper(), ""
    return "", legacy


def working_days_in_month(year: int, month: int) -> List[datetime.date]:
    """Return Monday-Friday dates for `(year, month)` in chronological order."""
    _, days_in_month = calendar.monthrange(year, month)
    out: List[datetime.date] = []
    for day in range(1, days_in_month + 1):
        d = datetime.date(year, month, day)
        if d.weekday() < 5:
            out.append(d)
    return out


def vn_weekday_label(d: datetime.date) -> str:
    """Format a date as Vietnamese weekday + `DD/MM/YYYY`, e.g. `Thứ 3, 01/12/2026`."""
    names = ("Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "Chủ nhật")
    return f"{names[d.weekday()]}, {d.strftime('%d/%m/%Y')}"


def _parse_date_value(raw: Any) -> Any:
    """Convert `DD/MM/YYYY` or `YYYY-MM-DD` strings to `datetime.date` when valid."""
    if raw is None or raw == "":
        return None
    if isinstance(raw, datetime.datetime):
        return raw.date()
    if isinstance(raw, datetime.date):
        return raw
    txt = str(raw).strip()
    if not txt:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.datetime.strptime(txt, fmt).date()
        except ValueError:
            continue
    return txt


def _format_date_str(val: Any) -> str:
    if isinstance(val, (datetime.date, datetime.datetime)):
        return val.strftime("%d/%m/%Y")
    return str(val or "").strip()


def _estimate_lines(text: Any, col_chars: int) -> int:
    if text is None:
        return 1
    s = str(text)
    if not s or s.startswith("="):
        return 1
    eff = max(10, int(col_chars * 0.72))
    total = 0
    for line in s.splitlines() or [""]:
        total += max(1, (len(line) + eff - 1) // eff)
    return max(1, total)


def _style_cell(
    cell: Any,
    value: Any = None,
    *,
    font: Font = _F_DATA,
    alignment: Alignment = _A_LEFT,
    fill: PatternFill = _FILL_WHITE,
    border: Border = _B_THIN,
    number_format: Optional[str] = None,
    set_value: bool = True,
) -> None:
    if set_value:
        cell.value = sanitize_xml_string(value) if isinstance(value, str) else value
    cell.font = font
    cell.alignment = alignment
    cell.fill = fill
    cell.border = border
    if number_format:
        cell.number_format = number_format


def _add_list_validation(
    ws: Worksheet,
    cell_range: str,
    formula_or_items: Sequence[str] | str,
    *,
    show_error: bool = True,
) -> None:
    if isinstance(formula_or_items, str):
        formula1 = formula_or_items
    else:
        formula1 = '"' + ",".join(formula_or_items) + '"'
    dv = DataValidation(
        type="list",
        formula1=formula1,
        allow_blank=True,
        showInputMessage=False,
        showErrorMessage=show_error,
        errorTitle="Giá trị không hợp lệ" if show_error else None,
        error="Vui lòng chọn đúng giá trị trong danh sách." if show_error else None,
    )
    ws.add_data_validation(dv)
    dv.add(cell_range)


def _apply_exact_cf_palette(
    ws: Worksheet,
    cell_range: str,
    palette: Sequence[Tuple[str, str, str]],
) -> None:
    for label, fill_hex, font_hex in palette:
        rule = CellIsRule(
            operator="equal",
            formula=[f'"{label}"'],
            fill=PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid"),
            font=Font(name="Calibri", size=10, bold=True, color=font_hex),
            stopIfTrue=True,
        )
        ws.conditional_formatting.add(cell_range, rule)


def _daily_composite_key_formula(row_idx: int) -> str:
    """Build hidden column `N` key `Mã tính năng|Tên đầu việc` capped at 240 chars for Excel COUNTIFS/MATCH."""
    return (
        f'=IF(AND(TRIM(C{row_idx})="",TRIM(D{row_idx})=""),"",'
        f'LEFT(TRIM(C{row_idx})&"|"&TRIM(D{row_idx}),240))'
    )


def _build_latest_status_formula(
    row_idx: int,
    day_sheet_names: Sequence[str],
) -> str:
    """Build nested `IF(COUNTIFS(...)>0, INDEX/MATCH, ...)` matching `(Mã tính năng + Tên đầu việc)`."""
    key_expr = f'LEFT(TRIM(C{row_idx})&"|"&TRIM(D{row_idx}),240)'
    expr = '"Chưa bắt đầu"'
    for s in day_sheet_names:
        expr = (
            f"IF(COUNTIFS('{s}'!$N$3:$N${DAILY_MAX_ROW},{key_expr},'{s}'!$E$3:$E${DAILY_MAX_ROW},\"<>\")>0,"
            f"INDEX('{s}'!$E$3:$E${DAILY_MAX_ROW},MATCH({key_expr},'{s}'!$N$3:$N${DAILY_MAX_ROW},0)),{expr})"
        )
    return f'=IF(TRIM(D{row_idx})="","",{expr})'


def _build_daily_concat_formula(sheet_name: str, status_filter: Optional[str] = None) -> str:
    """Build clean multiline `IFERROR(MID(...))` rollup over daily rows 3..22 (`B:F`)."""
    parts: List[str] = []
    for r in range(DAILY_DATA_START, DAILY_MAX_ROW + 1):
        base_cond = f"TRIM('{sheet_name}'!D{r})<>\"\""
        if status_filter is None:
            cond = base_cond
        else:
            cond = f'AND({base_cond},\'{sheet_name}\'!E{r}="{status_filter}")'
        item_expr = (
            f'CHAR(10)&"• "&'
            f'IF(TRIM(\'{sheet_name}\'!B{r})<>"","["&TRIM(\'{sheet_name}\'!B{r})&"] ","")&'
            f'IF(TRIM(\'{sheet_name}\'!C{r})<>"","["&TRIM(\'{sheet_name}\'!C{r})&"] ","")&'
            f"TRIM('{sheet_name}'!D{r})&"
            f'IF(TRIM(\'{sheet_name}\'!F{r})<>""," - "&LEFT(TRIM(\'{sheet_name}\'!F{r}),180),"")'
        )
        parts.append(f'IF({cond},{item_expr},"")')
    joined = "&".join(parts)
    return f'=IFERROR(MID({joined},2,32767),"")'


def _build_carryover_formula(row_idx: int, next_sheet: Optional[str]) -> str:
    """Verify next-day plan (`J`=Mã tính năng, `K`=Nội dung dự kiến) against next day (`C`, `D`)."""
    if not next_sheet:
        return f'=IF(AND(TRIM(J{row_idx})="",TRIM(K{row_idx})=""),"","Chuyển sang tháng sau")'
    return (
        f'=IF(AND(TRIM(J{row_idx})="",TRIM(K{row_idx})=""),"",'
        f'IF(COUNTIF(\'{next_sheet}\'!$D$3:$D${DAILY_MAX_ROW},"?*")=0,"Chưa có log ngày sau",'
        f'IF(IF(TRIM(J{row_idx})<>"",'
        f'COUNTIF(\'{next_sheet}\'!$C$3:$C${DAILY_MAX_ROW},LEFT(TRIM(J{row_idx}),200)),'
        f'COUNTIF(\'{next_sheet}\'!$D$3:$D${DAILY_MAX_ROW},"*"&LEFT(TRIM(K{row_idx}),25)&"*"))>0,'
        f'"Đã triển khai","Trượt kế hoạch")))'
    )


def _list_day_sheets_chronological(wb: openpyxl.Workbook) -> List[str]:
    """Return `dd-mm` sheets in workbook order (filtering out dashboard/master/issue sheets)."""
    pat = re.compile(r"^\d{2}-\d{2}$")
    return [s for s in wb.sheetnames if pat.match(s)]


# ---------------------------------------------------------------------------
# Sheet Writers
# ---------------------------------------------------------------------------


def _populate_master_sheet(
    ws: Worksheet,
    year: int,
    month: int,
    day_sheets: Sequence[str],
    tasks: Optional[Sequence[Dict[str, Any]]] = None,
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells("A1:G1")
    _style_cell(
        ws["A1"],
        f"DANH SÁCH ĐẦU VIỆC CHUẨN (MASTER TASKS) — THÁNG {month:02d}/{year}",
        font=_F_TITLE,
        alignment=_A_CENTER,
        fill=_FILL_NAVY,
        border=_B_THIN,
    )
    ws.row_dimensions[1].height = 34

    headers: List[Tuple[str, float]] = [
        ("STT", 6),
        ("Phân hệ", 12),
        ("Mã tính năng", 24),
        ("Tên đầu việc", 52),
        ("Deadline", 14),
        ("Trạng thái cuối", 24),
        ("Ghi chú / Blocker", 44),
    ]
    ws.row_dimensions[2].height = 28
    for idx, (label, width) in enumerate(headers, start=1):
        col_l = get_column_letter(idx)
        _style_cell(
            ws[f"{col_l}2"],
            label,
            font=_F_HDR_DARK,
            alignment=_A_CENTER,
            fill=_FILL_SUBHDR,
            border=_B_HDR,
        )
        ws.column_dimensions[col_l].width = width

    task_map: Dict[int, Dict[str, Any]] = {}
    if tasks:
        for idx, item in enumerate(tasks, start=3):
            if idx <= MASTER_MAX_ROW:
                task_map[idx] = item

    for r in range(3, MASTER_MAX_ROW + 1):
        item = task_map.get(r)
        fill = _FILL_ZEBRA if r % 2 == 0 else _FILL_WHITE
        stt_val = (r - 2) if item else None
        mod = str(item.get("module", "")).strip() if item else ""
        feat = str(item.get("feature_code", "")).strip() if item else ""
        name = str(item.get("name", "")).strip() if item else ""
        deadline_val = _parse_date_value(item.get("deadline")) if item else None
        notes = str(item.get("notes", "")).strip() if item else ""

        _style_cell(ws[f"A{r}"], stt_val, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"B{r}"], mod or None, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{r}"], feat or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{r}"], name or None, font=_F_BOLD, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"E{r}"], deadline_val, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        _style_cell(
            ws[f"F{r}"],
            _build_latest_status_formula(r, day_sheets),
            font=_F_BOLD,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )
        _style_cell(ws[f"G{r}"], notes or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        if item:
            lines = max(_estimate_lines(name, 52), _estimate_lines(notes, 44))
            ws.row_dimensions[r].height = max(26.0, lines * 16.5 + 8.0)

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:G{MASTER_MAX_ROW}"
    _add_list_validation(ws, f"B3:B{MASTER_MAX_ROW}", TRACKER_MODULES_V2, show_error=False)
    _add_list_validation(ws, f"F3:F{MASTER_MAX_ROW}", TASK_STATUSES_V2)
    _apply_exact_cf_palette(ws, f"F3:F{MASTER_MAX_ROW}", _STATUS_CF_PALETTE)
    overdue_rule = FormulaRule(
        formula=['AND($D3<>"",$E3<>"",$E3<TODAY(),$F3<>"Hoàn thành")'],
        fill=PatternFill(start_color="FCA5A5", end_color="FCA5A5", fill_type="solid"),
        font=Font(name="Calibri", size=10, bold=True, color="7F1D1D"),
        stopIfTrue=True,
    )
    ws.conditional_formatting.add(f"E3:E{MASTER_MAX_ROW}", overdue_rule)
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=2)


def _populate_issue_sheet(
    ws: Worksheet,
    issues: Optional[Sequence[Dict[str, Any]]] = None,
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells("A1:H1")
    _style_cell(
        ws["A1"],
        "NHẬT KÝ LỖI QA, BLOCKER & ĐIỂM CẦN CHỐT (ISSUE & OPEN QUESTIONS)",
        font=_F_TITLE,
        alignment=_A_CENTER,
        fill=_FILL_NAVY,
        border=_B_THIN,
    )
    ws.row_dimensions[1].height = 34

    headers: List[Tuple[str, float]] = [
        ("Issue_ID", 12),
        ("Mã tính năng", 20),
        ("Loại", 24),
        ("Mức độ", 12),
        ("Mô tả lỗi / Điểm cần chốt", 52),
        ("Ngày phát hiện", 15),
        ("Trạng thái", 22),
        ("Ghi chú / Hướng xử lý", 38),
    ]
    ws.row_dimensions[2].height = 28
    for idx, (label, width) in enumerate(headers, start=1):
        col_l = get_column_letter(idx)
        _style_cell(
            ws[f"{col_l}2"],
            label,
            font=_F_HDR_DARK,
            alignment=_A_CENTER,
            fill=_FILL_SUBHDR,
            border=_B_HDR,
        )
        ws.column_dimensions[col_l].width = width

    issue_map: Dict[int, Dict[str, Any]] = {}
    if issues:
        for idx, item in enumerate(issues, start=3):
            if idx <= ISSUE_MAX_ROW:
                issue_map[idx] = item

    for r in range(3, ISSUE_MAX_ROW + 1):
        item = issue_map.get(r)
        fill = _FILL_ZEBRA if r % 2 == 0 else _FILL_WHITE
        iss_id = str(item.get("issue_id", "")).strip() if item else ""
        feat = str(item.get("feature_code", "")).strip() if item else ""
        i_type = str(item.get("issue_type", "")).strip() if item else ""
        sev = str(item.get("severity", "")).strip() if item else ""
        desc = str(item.get("description", "")).strip() if item else ""
        found_dt = _parse_date_value(item.get("found_date")) if item else None
        st = str(item.get("status", "")).strip() if item else ""
        notes = str(item.get("notes", "")).strip() if item else ""

        _style_cell(ws[f"A{r}"], iss_id or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"B{r}"], feat or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{r}"], i_type or None, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{r}"], sev or None, font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"E{r}"], desc or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"F{r}"], found_dt, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        _style_cell(ws[f"G{r}"], st or None, font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"H{r}"], notes or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        if item:
            lines = max(_estimate_lines(desc, 52), _estimate_lines(notes, 38))
            ws.row_dimensions[r].height = max(26.0, lines * 16.5 + 8.0)

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:H{ISSUE_MAX_ROW}"
    _add_list_validation(ws, f"B3:B{ISSUE_MAX_ROW}", f"=Master_Tasks!$C$3:$C${MASTER_MAX_ROW}", show_error=False)
    _add_list_validation(ws, f"C3:C{ISSUE_MAX_ROW}", ISSUE_TYPES_V2)
    _add_list_validation(ws, f"D3:D{ISSUE_MAX_ROW}", ISSUE_SEVERITIES_V2)
    _add_list_validation(ws, f"G3:G{ISSUE_MAX_ROW}", ISSUE_STATUSES_V2)
    _apply_exact_cf_palette(ws, f"D3:D{ISSUE_MAX_ROW}", _ISSUE_SEV_CF)
    _apply_exact_cf_palette(ws, f"G3:G{ISSUE_MAX_ROW}", _ISSUE_STATUS_CF)
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=2)


def _populate_daily_sheet(
    ws: Worksheet,
    day_date: datetime.date,
    next_sheet: Optional[str],
    day_payload: Optional[Dict[str, List[Dict[str, Any]]]] = None,
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells("A1:F1")
    _style_cell(
        ws["A1"],
        f"CÔNG VIỆC TRONG NGÀY ({vn_weekday_label(day_date)})",
        font=_F_TITLE,
        alignment=_A_CENTER,
        fill=_FILL_NAVY,
        border=_B_THIN,
    )
    ws.merge_cells("H1:M1")
    _style_cell(
        ws["H1"],
        "DỰ KIẾN NGÀY HÔM SAU (ĐỐI CHIẾU CARRY-OVER)",
        font=_F_TITLE,
        alignment=_A_CENTER,
        fill=_FILL_SEC,
        border=_B_THIN,
    )
    ws.row_dimensions[1].height = 30

    col_specs: List[Tuple[str, str, float]] = [
        ("A", "STT", 6),
        ("B", "Phân hệ", 12),
        ("C", "Mã tính năng", 20),
        ("D", "Tên đầu việc", 42),
        ("E", "Trạng thái", 22),
        ("F", "Ghi chú tiến độ ngày", 64),
        ("G", "", 3),
        ("H", "STT", 6),
        ("I", "Phân hệ", 12),
        ("J", "Mã tính năng", 20),
        ("K", "Nội dung dự kiến", 42),
        ("L", "Ghi chú / Mục tiêu", 32),
        ("M", "Đối chiếu ngày sau", 22),
    ]
    ws.row_dimensions[2].height = 26
    for col_l, title, width in col_specs:
        ws.column_dimensions[col_l].width = width
        if col_l == "G":
            continue
        _style_cell(
            ws[f"{col_l}2"],
            title,
            font=_F_HDR_DARK,
            alignment=_A_CENTER,
            fill=_FILL_SUBHDR,
            border=_B_HDR,
        )

    ws["N2"] = "_LookupKey"
    ws.column_dimensions["N"].hidden = True
    ws.column_dimensions["N"].width = 2

    today_items = (day_payload or {}).get("today", [])
    next_items = (day_payload or {}).get("next_day", [])

    for idx in range(DAILY_DATA_START, DAILY_MAX_ROW + 1):
        seq = idx - 2
        fill = _FILL_ZEBRA if idx % 2 == 0 else _FILL_WHITE
        t_item = today_items[seq - 1] if seq - 1 < len(today_items) else None
        n_item = next_items[seq - 1] if seq - 1 < len(next_items) else None

        t_mod = _sanitize_user_text(t_item.get("module", "")) if t_item else ""
        t_feat = _sanitize_user_text(t_item.get("feature_code", "")) if t_item else ""
        t_name = _sanitize_user_text(t_item.get("name", "")) if t_item else ""
        t_status = _sanitize_user_text(t_item.get("status", "")) if t_item else ""
        t_notes = _sanitize_user_text(t_item.get("notes", "")) if t_item else ""

        _style_cell(ws[f"A{idx}"], seq, font=_F_DATA, alignment=_A_CENTER, fill=fill)
        _style_cell(ws[f"B{idx}"], t_mod or None, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{idx}"], t_feat or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{idx}"], t_name or None, font=_F_BOLD, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"E{idx}"], t_status or None, font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"F{idx}"], t_notes or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        n_mod, n_feat = _split_module_and_feature(n_item) if n_item else ("", "")
        n_name = _sanitize_user_text(n_item.get("name", "")) if n_item else ""
        n_goal = _sanitize_user_text(n_item.get("goal", "")) if n_item else ""
        if n_item and not n_name:
            n_name = n_goal
            n_goal = ""

        _style_cell(ws[f"H{idx}"], seq, font=_F_DATA, alignment=_A_CENTER, fill=fill)
        _style_cell(ws[f"I{idx}"], n_mod or None, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"J{idx}"], n_feat or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"K{idx}"], n_name or None, font=_F_BOLD, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"L{idx}"], n_goal or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(
            ws[f"M{idx}"],
            _build_carryover_formula(idx, next_sheet),
            font=_F_BOLD,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )
        ws[f"N{idx}"] = _daily_composite_key_formula(idx)

    ws.freeze_panes = "A3"
    _add_list_validation(ws, f"B3:B{DAILY_MAX_ROW}", TRACKER_MODULES_V2, show_error=False)
    _add_list_validation(ws, f"I3:I{DAILY_MAX_ROW}", TRACKER_MODULES_V2, show_error=False)
    _add_list_validation(ws, f"E3:E{DAILY_MAX_ROW}", TASK_STATUSES_V2)
    _apply_exact_cf_palette(ws, f"E3:E{DAILY_MAX_ROW}", _STATUS_CF_PALETTE)
    _apply_exact_cf_palette(
        ws,
        f"M3:M{DAILY_MAX_ROW}",
        (
            ("Đã triển khai", "E2EFDA", "1E4620"),
            ("Trượt kế hoạch", "FCE4D6", "9C2B00"),
            ("Chưa có log ngày sau", "F2F2F2", "4B5563"),
            ("Chuyển sang tháng sau", "DDEBF7", "1E3A8A"),
        ),
    )
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=2)
    ws.print_area = f"A1:M{DAILY_MAX_ROW}"


def _populate_summary_dashboard(
    ws: Worksheet,
    year: int,
    month: int,
    working_days: Sequence[datetime.date],
) -> None:
    ws.views.sheetView[0].showGridLines = True
    first_str = working_days[0].strftime("%d/%m/%Y")
    last_str = working_days[-1].strftime("%d/%m/%Y")

    ws.merge_cells("A1:I1")
    _style_cell(
        ws["A1"],
        f"TỔNG HỢP & THEO DÕI TIẾN ĐỘ CÔNG VIỆC THÁNG {month:02d}/{year} ({first_str} – {last_str})",
        font=_F_TITLE,
        alignment=_A_CENTER,
        fill=_FILL_NAVY,
        border=_B_THIN,
    )
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 8

    widths: Dict[str, float] = {
        "A": 22,
        "B": 38,
        "C": 32,
        "D": 28,
        "E": 32,
        "F": 28,
        "G": 17,
        "H": 17,
        "I": 17,
    }
    for col_l, w in widths.items():
        ws.column_dimensions[col_l].width = w

    # Block 1: 9 KPI Cards (Rows 3-4)
    kpi_specs: List[Tuple[str, str, str, Optional[str], str]] = [
        ("A", "TỔNG ĐẦU VIỆC", f"=COUNTA(Master_Tasks!D3:D{MASTER_MAX_ROW})", "0", "EBF1F5"),
        ("B", "CHƯA BẮT ĐẦU", f'=COUNTIF(Master_Tasks!F3:F{MASTER_MAX_ROW},"Chưa bắt đầu")', "0", "F2F2F2"),
        ("C", "ĐANG THỰC HIỆN", f'=COUNTIF(Master_Tasks!F3:F{MASTER_MAX_ROW},"Đang thực hiện")', "0", "FFF2CC"),
        ("D", "CHỜ REVIEW / DEV", f'=COUNTIF(Master_Tasks!F3:F{MASTER_MAX_ROW},"Chờ Review / Chờ Dev")', "0", "DDEBF7"),
        ("E", "TẠM HOÃN / ISSUE", f'=COUNTIF(Master_Tasks!F3:F{MASTER_MAX_ROW},"Tạm hoãn / Issue")', "0", "FCE4D6"),
        ("F", "HOÀN THÀNH", f'=COUNTIF(Master_Tasks!F3:F{MASTER_MAX_ROW},"Hoàn thành")', "0", "E2EFDA"),
        ("G", "TỶ LỆ HOÀN THÀNH", "=IF(A4=0,0,F4/A4)", "0.0%", "E2EFDA"),
        (
            "H",
            "QUÁ HẠN DEADLINE",
            f'=COUNTIFS(Master_Tasks!D3:D{MASTER_MAX_ROW},"<>",Master_Tasks!E3:E{MASTER_MAX_ROW},"<"&TODAY(),Master_Tasks!E3:E{MASTER_MAX_ROW},"<>",Master_Tasks!F3:F{MASTER_MAX_ROW},"<>Hoàn thành")',
            "0",
            "FCA5A5",
        ),
        (
            "I",
            "BUG / VẤN ĐỀ MỞ",
            f'=COUNTIFS(Issue_Bug_Log!A3:A{ISSUE_MAX_ROW},"<>",Issue_Bug_Log!G3:G{ISSUE_MAX_ROW},"<>Đã đóng",Issue_Bug_Log!G3:G{ISSUE_MAX_ROW},"<>")',
            "0",
            "FED7AA",
        ),
    ]
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 30
    for col_l, title, formula, num_fmt, val_bg in kpi_specs:
        _style_cell(ws[f"{col_l}3"], title, font=_F_KPI_LBL, alignment=_A_CENTER, fill=_FILL_SUBHDR)
        _style_cell(
            ws[f"{col_l}4"],
            formula,
            font=_F_KPI_VAL,
            alignment=_A_CENTER,
            fill=PatternFill(start_color=val_bg, end_color=val_bg, fill_type="solid"),
            number_format=num_fmt,
        )
    ws.row_dimensions[5].height = 10

    # Block 2: Breakdown by Module (Rows 6-18, Cols A:E) + Native Chart (F6:I18)
    ws.merge_cells("A6:E6")
    _style_cell(
        ws["A6"],
        "THỐNG KÊ ĐẦU VIỆC THEO PHÂN HỆ (NGUỒN: MASTER_TASKS)",
        font=_F_SEC,
        alignment=_A_CENTER,
        fill=_FILL_SEC,
    )
    ws.row_dimensions[6].height = 24
    stat_headers = ("Phân hệ", "Tổng đầu việc", "Hoàn thành", "Chờ Review / Dev", "Đang làm / Tạm hoãn")
    ws.row_dimensions[7].height = 24
    for idx, label in enumerate(stat_headers, start=1):
        _style_cell(ws[f"{get_column_letter(idx)}7"], label, font=_F_HDR_DARK, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_HDR)

    for offset, mod in enumerate(TRACKER_MODULES_V2):
        r = 8 + offset
        fill = _FILL_ZEBRA if offset % 2 == 1 else _FILL_WHITE
        ws.row_dimensions[r].height = 20
        _style_cell(ws[f"A{r}"], mod, font=_F_BOLD, alignment=_A_CENTER, fill=fill)
        _style_cell(ws[f"B{r}"], f"=COUNTIF(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r})", alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"C{r}"], f'=COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$F$3:$F${MASTER_MAX_ROW},"Hoàn thành")', alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"D{r}"], f'=COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$F$3:$F${MASTER_MAX_ROW},"Chờ Review / Chờ Dev")', alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(
            ws[f"E{r}"],
            f'=COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$F$3:$F${MASTER_MAX_ROW},"Đang thực hiện")'
            f'+COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$F$3:$F${MASTER_MAX_ROW},"Tạm hoãn / Issue")'
            f'+COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$F$3:$F${MASTER_MAX_ROW},"Chưa bắt đầu")',
            alignment=_A_CENTER,
            fill=fill,
            number_format="0",
        )

    ws.row_dimensions[18].height = 22
    _style_cell(ws["A18"], "TỔNG CỘNG", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL)
    for col_l in ("B", "C", "D", "E"):
        _style_cell(ws[f"{col_l}18"], f"=SUM({col_l}8:{col_l}17)", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL, number_format="0")

    ws.row_dimensions[19].height = 10

    chart_mod = BarChart()
    chart_mod.type = "col"
    chart_mod.grouping = "stacked"
    chart_mod.overlap = 100
    chart_mod.style = 10
    chart_mod.title = "Tiến độ đầu việc theo Phân hệ"
    chart_mod.width = 16.5
    chart_mod.height = 6.8
    chart_mod.add_data(Reference(ws, min_col=3, min_row=7, max_col=5, max_row=17), titles_from_data=True)
    chart_mod.set_categories(Reference(ws, min_col=1, min_row=8, max_row=17))
    ws.add_chart(chart_mod, "F6")

    # Block 3: Daily Summary Table (Rows 20+)
    ws.merge_cells("A20:I20")
    _style_cell(ws["A20"], "NHẬT KÝ TỔNG HỢP THEO NGÀY (BÁO CÁO PM / LEAD)", font=_F_SEC, alignment=_A_CENTER, fill=_FILL_SEC)
    ws.row_dimensions[20].height = 26

    daily_hdrs = (
        "Ngày",
        "Tổng hợp trong ngày",
        "Hoàn thành",
        "Chờ Review / Dev",
        "Đang thực hiện",
        "Tạm hoãn / Issue",
        "Trượt kế hoạch",
        "Số việc log",
        "Xong trong ngày",
    )
    ws.row_dimensions[21].height = 26
    for idx, label in enumerate(daily_hdrs, start=1):
        _style_cell(ws[f"{get_column_letter(idx)}21"], label, font=_F_HDR_DARK, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_HDR)

    for offset, d in enumerate(working_days):
        r = DAILY_SUMMARY_START + offset
        s_name = d.strftime("%d-%m")
        fill = _FILL_ZEBRA if offset % 2 == 1 else _FILL_WHITE
        _style_cell(ws[f"A{r}"], vn_weekday_label(d), font=_F_BOLD, alignment=_A_CENTER, fill=fill)
        _style_cell(ws[f"B{r}"], _build_daily_concat_formula(s_name, None), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"C{r}"], _build_daily_concat_formula(s_name, "Hoàn thành"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"D{r}"], _build_daily_concat_formula(s_name, "Chờ Review / Chờ Dev"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"E{r}"], _build_daily_concat_formula(s_name, "Đang thực hiện"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"F{r}"], _build_daily_concat_formula(s_name, "Tạm hoãn / Issue"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"G{r}"], f'=COUNTIF(\'{s_name}\'!$M$3:$M${DAILY_MAX_ROW},"Trượt kế hoạch")', font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"H{r}"], f"=COUNTIF('{s_name}'!$D$3:$D${DAILY_MAX_ROW},\"?*\")", alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"I{r}"], f'=COUNTIF(\'{s_name}\'!$E$3:$E${DAILY_MAX_ROW},"Hoàn thành")', font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="0")

    ws.freeze_panes = "A5"
    last_daily_row = (DAILY_SUMMARY_START - 1) + len(working_days)
    ws.auto_filter.ref = f"A21:I{last_daily_row}"
    _apply_exact_cf_palette(ws, f"G{DAILY_SUMMARY_START}:G{last_daily_row}", (("0", "FFFFFF", "6B7280"),))
    ws.conditional_formatting.add(
        f"G{DAILY_SUMMARY_START}:G{last_daily_row}",
        CellIsRule(
            operator="greaterThan",
            formula=["0"],
            fill=PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
            font=Font(name="Calibri", size=10, bold=True, color="9C2B00"),
            stopIfTrue=True,
        ),
    )
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=21)


def _apply_dynamic_heights_via_ast(wb: openpyxl.Workbook) -> None:
    """Measure formula-evaluated multiline strings in-memory so wrapped rows never clip (E13)."""
    day_sheets = _list_day_sheets_chronological(wb)
    non_empty_days = set()
    for s_name in day_sheets:
        ws_d = wb[s_name]
        day_has_items = False
        for r in range(DAILY_DATA_START, DAILY_MAX_ROW + 1):
            has_data = bool(
                ws_d.cell(r, 3).value
                or ws_d.cell(r, 4).value
                or ws_d.cell(r, 10).value
                or ws_d.cell(r, 11).value
            )
            if not has_data:
                ws_d.row_dimensions[r].height = 22.0
                continue
            if ws_d.cell(r, 4).value:
                day_has_items = True
            name_left = ws_d.cell(r, 4).value
            note_left = ws_d.cell(r, 6).value
            name_right = ws_d.cell(r, 11).value
            goal_right = ws_d.cell(r, 12).value
            lines = max(
                _estimate_lines(name_left, 42),
                _estimate_lines(note_left, 64),
                _estimate_lines(name_right, 42),
                _estimate_lines(goal_right, 32),
            )
            ws_d.row_dimensions[r].height = max(24.0, min(409.0, lines * 15.5 + 12.0))
        if day_has_items:
            non_empty_days.add(s_name)

    if "Tổng hợp" in wb.sheetnames:
        ws_sum = wb["Tổng hợp"]
        ev: Optional[ASTFormulaEvaluator] = ASTFormulaEvaluator(wb) if non_empty_days else None
        col_widths = {"B": 38, "C": 32, "D": 28, "E": 32, "F": 28}
        for idx, s_name in enumerate(day_sheets):
            r = DAILY_SUMMARY_START + idx
            if s_name not in non_empty_days or ev is None:
                ws_sum.row_dimensions[r].height = 24.0
                continue
            max_lines = 1
            for col_l, w in col_widths.items():
                val = ev.get_cell_value("Tổng hợp", f"{col_l}{r}")
                max_lines = max(max_lines, _estimate_lines(val, w))
            ws_sum.row_dimensions[r].height = max(24.0, min(409.0, max_lines * 15.0 + 6.0))


# ---------------------------------------------------------------------------
# Public Workbook Builders & Migration / CRUD Helpers
# ---------------------------------------------------------------------------


def build_monthly_task_workbook(
    output_path: Path | str,
    year: int,
    month: int,
    tasks: Optional[Sequence[Dict[str, Any]]] = None,
    issues: Optional[Sequence[Dict[str, Any]]] = None,
    daily_logs: Optional[Dict[str, Dict[str, List[Dict[str, Any]]]]] = None,
) -> Path:
    """Create a complete Tracking v2 monthly workbook with live formulas, charts, and cached values."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    working_days = working_days_in_month(year, month)
    if not working_days:
        raise ValueError(f"No working days found for {month:02d}/{year}")

    day_sheet_names = [d.strftime("%d-%m") for d in working_days]

    wb = openpyxl.Workbook()
    try:
        ws_sum = wb.active
        ws_sum.title = "Tổng hợp"
        ws_master = wb.create_sheet("Master_Tasks")
        ws_issue = wb.create_sheet("Issue_Bug_Log")

        _populate_summary_dashboard(ws_sum, year, month, working_days)
        _populate_master_sheet(ws_master, year, month, day_sheet_names, tasks=tasks)
        _populate_issue_sheet(ws_issue, issues=issues)

        for idx, d in enumerate(working_days):
            s_name = d.strftime("%d-%m")
            next_name = day_sheet_names[idx + 1] if idx + 1 < len(day_sheet_names) else None
            ws_day = wb.create_sheet(s_name)
            payload = (daily_logs or {}).get(s_name)
            _populate_daily_sheet(ws_day, d, next_name, day_payload=payload)

        _apply_dynamic_heights_via_ast(wb)
        wb.save(str(out))
    finally:
        wb.close()

    safe_populate_cached_values(str(out))
    return out


def build_project_tracking_v2_workbook(
    output_path: Path | str,
    entries: Optional[Sequence[Dict[str, Any]]] = None,
) -> Path:
    """Create `project_tracking` v2 workbook (`FSD_Mockup_Log` 11 cols + `Module_Overview` + chart)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    try:
        ws_log = wb.active
        ws_log.title = "FSD_Mockup_Log"
        ws_log.views.sheetView[0].showGridLines = True

        ws_log.merge_cells("A1:K1")
        _style_cell(
            ws_log["A1"],
            "NHẬT KÝ THEO DÕI FSD, MOCKUP & THAY ĐỔI NGHIỆP VỤ DỰ ÁN",
            font=_F_TITLE,
            alignment=_A_CENTER,
            fill=_FILL_NAVY,
        )
        ws_log.row_dimensions[1].height = 34

        headers: List[Tuple[str, float]] = [
            ("STT", 6),
            ("Ngày cập nhật", 14),
            ("Module", 12),
            ("Mã tính năng / Màn hình", 20),
            ("Tên tính năng / Màn hình", 30),
            ("Phân loại", 14),
            ("Nghiệp vụ & Business Rules", 50),
            ("Thay đổi Giao diện / Mockup", 46),
            ("Trạng thái FSD", 18),
            ("Ghi chú / Lý do thay đổi", 32),
            ("Task_ID liên kết", 14),
        ]
        ws_log.row_dimensions[2].height = 28
        for idx, (label, width) in enumerate(headers, start=1):
            col_l = get_column_letter(idx)
            _style_cell(ws_log[f"{col_l}2"], label, font=_F_HDR_DARK, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_HDR)
            ws_log.column_dimensions[col_l].width = width

        for r_idx, item in enumerate(entries or [], start=3):
            fill = _FILL_ZEBRA if r_idx % 2 == 0 else _FILL_WHITE
            dt_val = _parse_date_value(item.get("date"))
            vals = (
                ("A", r_idx - 2, _F_DATA, _A_CENTER, "0"),
                ("B", dt_val, _F_DATA, _A_CENTER, "DD/MM/YYYY"),
                ("C", item.get("module", ""), _F_BOLD, _A_CENTER, "@"),
                ("D", item.get("code", ""), _F_CODE, _A_CENTER, "@"),
                ("E", item.get("name", ""), _F_BOLD, _A_LEFT, "@"),
                ("F", item.get("type", ""), _F_DATA, _A_CENTER, "@"),
                ("G", item.get("rules", ""), _F_DATA, _A_TOP_LEFT, "@"),
                ("H", item.get("ui", ""), _F_DATA, _A_TOP_LEFT, "@"),
                ("I", item.get("status", ""), _F_BOLD, _A_CENTER, "@"),
                ("J", item.get("notes", ""), _F_DATA, _A_TOP_LEFT, "@"),
                ("K", item.get("task_id", ""), _F_CODE, _A_CENTER, "@"),
            )
            for col_l, v, fnt, aln, nf in vals:
                _style_cell(ws_log[f"{col_l}{r_idx}"], v or None, font=fnt, alignment=aln, fill=fill, number_format=nf)
            max_lines = max(
                _estimate_lines(item.get("name"), 30),
                _estimate_lines(item.get("rules"), 50),
                _estimate_lines(item.get("ui"), 46),
                _estimate_lines(item.get("notes"), 32),
            )
            ws_log.row_dimensions[r_idx].height = max(26.0, min(380.0, max_lines * 15.0 + 6.0))

        ws_log.freeze_panes = "A3"
        ws_log.auto_filter.ref = "A2:K1000"
        _add_list_validation(ws_log, "C3:C1000", PROJECT_MODULES_V2)
        _add_list_validation(ws_log, "F3:F1000", ("Tạo mới", "Bổ sung", "Chỉnh sửa", "Hủy bỏ"))
        _add_list_validation(ws_log, "I3:I1000", ("Đang soạn thảo", "Chờ Review", "Đã duyệt", "Đã chốt"))
        _apply_exact_cf_palette(
            ws_log,
            "I3:I1000",
            (
                ("Đã chốt", "E2EFDA", "1E4620"),
                ("Đã duyệt", "E2EFDA", "1E4620"),
                ("Chờ Review", "DDEBF7", "1E3A8A"),
                ("Đang soạn thảo", "FFF2CC", "7F6000"),
            ),
        )
        apply_worksheet_print_setup(ws_log, orientation="landscape", print_title_header_row=2)

        # Module_Overview sheet
        ws_ov = wb.create_sheet("Module_Overview")
        ws_ov.views.sheetView[0].showGridLines = True
        ws_ov.merge_cells("A1:H1")
        _style_cell(ws_ov["A1"], "TỔNG QUAN TIẾN ĐỘ FSD & MOCKUP THEO PHÂN HỆ DỰ ÁN", font=_F_TITLE, alignment=_A_CENTER, fill=_FILL_NAVY)
        ws_ov.row_dimensions[1].height = 34
        ws_ov.row_dimensions[2].height = 8

        ov_widths = {"A": 8, "B": 20, "C": 18, "D": 14, "E": 14, "F": 14, "G": 16, "H": 18}
        for col_l, w in ov_widths.items():
            ws_ov.column_dimensions[col_l].width = w

        kpi_pairs = (
            ("A", "B", "TỔNG TÍNH NĂNG / MÀN HÌNH", "=COUNTA(FSD_Mockup_Log!D3:D1000)"),
            ("C", "D", "TÍNH NĂNG TẠO MỚI", '=COUNTIF(FSD_Mockup_Log!F3:F1000,"Tạo mới")'),
            ("E", "F", "BỔ SUNG & CHỈNH SỬA", '=COUNTIF(FSD_Mockup_Log!F3:F1000,"Bổ sung")+COUNTIF(FSD_Mockup_Log!F3:F1000,"Chỉnh sửa")'),
            ("G", "H", "ĐÃ DUYỆT & CHỐT", '=COUNTIF(FSD_Mockup_Log!I3:I1000,"Đã duyệt")+COUNTIF(FSD_Mockup_Log!I3:I1000,"Đã chốt")'),
        )
        ws_ov.row_dimensions[3].height = 24
        ws_ov.row_dimensions[4].height = 28
        for c1, c2, lbl, fml in kpi_pairs:
            ws_ov.merge_cells(f"{c1}3:{c2}3")
            ws_ov.merge_cells(f"{c1}4:{c2}4")
            _style_cell(ws_ov[f"{c1}3"], lbl, font=_F_KPI_LBL, alignment=_A_CENTER, fill=_FILL_SUBHDR)
            _style_cell(ws_ov[f"{c2}3"], None, font=_F_KPI_LBL, alignment=_A_CENTER, fill=_FILL_SUBHDR, set_value=False)
            _style_cell(ws_ov[f"{c1}4"], fml, font=_F_KPI_VAL, alignment=_A_CENTER, fill=_FILL_KPI_VAL, number_format="0")
            _style_cell(ws_ov[f"{c2}4"], None, font=_F_KPI_VAL, alignment=_A_CENTER, fill=_FILL_KPI_VAL, set_value=False)

        ws_ov.row_dimensions[5].height = 10
        ws_ov.merge_cells("A6:H6")
        _style_cell(ws_ov["A6"], "THỐNG KÊ CHI TIẾT THEO PHÂN HỆ (MODULE BREAKDOWN)", font=_F_SEC, alignment=_A_CENTER, fill=_FILL_SEC)
        ws_ov.row_dimensions[6].height = 24

        ov_hdrs = ("STT", "Phân hệ / Module", "Tổng số tính năng", "Tạo mới", "Bổ sung", "Chỉnh sửa", "Đã duyệt/Chốt", "Tỷ lệ hoàn thành")
        ws_ov.row_dimensions[7].height = 26
        for idx, lbl in enumerate(ov_hdrs, start=1):
            _style_cell(ws_ov[f"{get_column_letter(idx)}7"], lbl, font=_F_HDR_DARK, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_HDR)

        start_r = 8
        for offset, mod in enumerate(PROJECT_MODULES_V2):
            r = start_r + offset
            fill = _FILL_ZEBRA if offset % 2 == 1 else _FILL_WHITE
            ws_ov.row_dimensions[r].height = 22
            _style_cell(ws_ov[f"A{r}"], offset + 1, alignment=_A_CENTER, fill=fill)
            _style_cell(ws_ov[f"B{r}"], mod, font=_F_BOLD, alignment=_A_CENTER, fill=fill)
            _style_cell(ws_ov[f"C{r}"], f"=COUNTIF(FSD_Mockup_Log!$C$3:$C$1000,B{r})", alignment=_A_CENTER, fill=fill, number_format="0")
            _style_cell(ws_ov[f"D{r}"], f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$1000,B{r},FSD_Mockup_Log!$F$3:$F$1000,"Tạo mới")', alignment=_A_CENTER, fill=fill, number_format="0")
            _style_cell(ws_ov[f"E{r}"], f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$1000,B{r},FSD_Mockup_Log!$F$3:$F$1000,"Bổ sung")', alignment=_A_CENTER, fill=fill, number_format="0")
            _style_cell(ws_ov[f"F{r}"], f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$1000,B{r},FSD_Mockup_Log!$F$3:$F$1000,"Chỉnh sửa")', alignment=_A_CENTER, fill=fill, number_format="0")
            _style_cell(
                ws_ov[f"G{r}"],
                f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$1000,B{r},FSD_Mockup_Log!$I$3:$I$1000,"Đã duyệt")'
                f'+COUNTIFS(FSD_Mockup_Log!$C$3:$C$1000,B{r},FSD_Mockup_Log!$I$3:$I$1000,"Đã chốt")',
                alignment=_A_CENTER,
                fill=fill,
                number_format="0",
            )
            _style_cell(ws_ov[f"H{r}"], f"=IF(C{r}=0,0,G{r}/C{r})", font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="0.0%")

        tot_r = start_r + len(PROJECT_MODULES_V2)
        ws_ov.row_dimensions[tot_r].height = 24
        _style_cell(ws_ov[f"A{tot_r}"], "", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL)
        _style_cell(ws_ov[f"B{tot_r}"], "TỔNG CỘNG DỰ ÁN", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL)
        for col_l in ("C", "D", "E", "F", "G"):
            _style_cell(ws_ov[f"{col_l}{tot_r}"], f"=SUM({col_l}{start_r}:{col_l}{tot_r - 1})", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL, number_format="0")
        _style_cell(ws_ov[f"H{tot_r}"], f"=IF(C{tot_r}=0,0,G{tot_r}/C{tot_r})", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL, number_format="0.0%")

        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Tổng số tính năng & Đã duyệt/Chốt theo Phân hệ"
        chart.width = 18.0
        chart.height = 8.5
        chart.add_data(Reference(ws_ov, min_col=3, min_row=7, max_col=3, max_row=tot_r - 1), titles_from_data=True)
        chart.add_data(Reference(ws_ov, min_col=7, min_row=7, max_col=7, max_row=tot_r - 1), titles_from_data=True)
        chart.set_categories(Reference(ws_ov, min_col=2, min_row=start_r, max_row=tot_r - 1))
        ws_ov.add_chart(chart, f"A{tot_r + 2}")
        ws_ov.freeze_panes = "A8"

        apply_worksheet_print_setup(ws_ov, orientation="landscape", print_title_header_row=7)
        wb.save(str(out))
    finally:
        wb.close()

    safe_populate_cached_values(str(out))
    return out


# ---------------------------------------------------------------------------
# V2 Master_Tasks & Issue_Bug_Log CRUD
# ---------------------------------------------------------------------------


def _next_prefixed_id(ws: Worksheet, prefix: str, col: int = 1, start_row: int = 3, max_row: int = 200) -> str:
    max_num = 0
    for r in range(start_row, min(max_row, ws.max_row or start_row) + 1):
        val = str(ws.cell(r, col).value or "").strip()
        m = re.match(rf"^{re.escape(prefix)}-(\d+)$", val, re.IGNORECASE)
        if m:
            max_num = max(max_num, int(m.group(1)))
    return f"{prefix}-{max_num + 1:02d}" if prefix != "ISS" else f"ISS-{max_num + 1:03d}"


def _find_first_blank_row(ws: Worksheet, key_col: int = 4, start_row: int = 3, limit_row: int = 200) -> int:
    for r in range(start_row, limit_row + 1):
        v = ws.cell(r, key_col).value
        if v is None or str(v).strip() == "":
            return r
    raise ValueError(f"Sheet '{ws.title}' đã đạt giới hạn {limit_row} dòng.")


def add_master_task(
    task_file: Path | str,
    *,
    module: str,
    feature_code: str,
    name: str,
    deadline: Optional[str] = None,
    notes: str = "",
    work_type: Optional[str] = None,
    task_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Append a unique `(Mã tính năng, Tên đầu việc)` task to `Master_Tasks`."""
    del work_type, task_id  # Explicitly dropped from Tracking v2 schema
    path = Path(task_file)
    if not path.exists():
        raise FileNotFoundError(f"Task tracking workbook not found: {path}")

    mod_clean = _sanitize_user_text(module) or "HRM"
    feat_clean = _sanitize_user_text(feature_code)
    name_clean = _sanitize_user_text(name)
    notes_clean = _sanitize_user_text(notes)
    if not name_clean:
        raise ValueError("Tên đầu việc (`name`) không được để trống.")

    wb = openpyxl.load_workbook(str(path))
    try:
        if not is_v2_task_workbook(wb):
            raise ValueError(f"Workbook '{path.name}' chưa ở chuẩn Tracking v2 (thiếu Master_Tasks).")
        ws = wb["Master_Tasks"]
        day_sheets = _list_day_sheets_chronological(wb)

        for r in range(3, MASTER_MAX_ROW + 1):
            ex_feat = str(ws.cell(r, 3).value or "").strip().lower()
            ex_name = str(ws.cell(r, 4).value or "").strip().lower()
            if ex_name and ex_feat == feat_clean.lower() and ex_name == name_clean.lower():
                raise ValueError(f"Đầu việc '{feat_clean} - {name_clean}' đã tồn tại ở dòng {r}.")

        target_row = _find_first_blank_row(ws, key_col=4, start_row=3, limit_row=MASTER_MAX_ROW)
        stt = target_row - 2
        fill = _FILL_ZEBRA if target_row % 2 == 0 else _FILL_WHITE

        _style_cell(ws[f"A{target_row}"], stt, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"B{target_row}"], mod_clean, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{target_row}"], feat_clean or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{target_row}"], name_clean, font=_F_BOLD, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"E{target_row}"], _parse_date_value(deadline), font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        if not str(ws[f"F{target_row}"].value or "").startswith("="):
            _style_cell(
                ws[f"F{target_row}"],
                _build_latest_status_formula(target_row, day_sheets),
                font=_F_BOLD,
                alignment=_A_CENTER,
                fill=fill,
                number_format="@",
            )
        _style_cell(ws[f"G{target_row}"], notes_clean or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        lines = max(_estimate_lines(name_clean, 52), _estimate_lines(notes_clean, 44))
        ws.row_dimensions[target_row].height = max(26.0, lines * 16.5 + 8.0)

        _apply_dynamic_heights_via_ast(wb)
        wb.save(str(path))
    finally:
        wb.close()

    safe_populate_cached_values(str(path))
    return {
        "ok": True,
        "row": target_row,
        "stt": stt,
        "module": mod_clean,
        "feature_code": feat_clean,
        "name": name_clean,
        "path": str(path),
    }


def list_master_tasks(
    task_file: Path | str,
    *,
    module_filter: Optional[str] = None,
    status_filter: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """Read tasks from `Master_Tasks`, resolving formula status via `ASTFormulaEvaluator` if uncached."""
    path = Path(task_file)
    if not path.exists():
        return []

    wb_val = openpyxl.load_workbook(str(path), data_only=True)
    wb_fml = openpyxl.load_workbook(str(path), data_only=False)
    try:
        if not is_v2_task_workbook(wb_fml):
            return []
        ws_val = wb_val["Master_Tasks"]
        ws_fml = wb_fml["Master_Tasks"]
        ev: Optional[ASTFormulaEvaluator] = None
        out: List[Dict[str, Any]] = []

        for r in range(3, (ws_fml.max_row or 2) + 1):
            name = str(ws_fml.cell(r, 4).value or "").strip()
            if not name:
                continue
            stt_val = ws_fml.cell(r, 1).value
            mod = str(ws_fml.cell(r, 2).value or "").strip()
            feat = str(ws_fml.cell(r, 3).value or "").strip()
            dl_raw = ws_fml.cell(r, 5).value
            dl_str = _format_date_str(dl_raw)

            st_val = ws_val.cell(r, 6).value
            if st_val is None or (isinstance(st_val, str) and st_val.startswith("=")):
                if ev is None:
                    ev = ASTFormulaEvaluator(wb_fml)
                st_val = ev.get_cell_value("Master_Tasks", f"F{r}")
            status_str = str(st_val or "Chưa bắt đầu").strip()
            notes = str(ws_fml.cell(r, 7).value or "").strip()

            if module_filter and module_filter.strip().lower() not in mod.lower():
                continue
            if status_filter and status_filter.strip().lower() != status_str.lower():
                continue

            out.append(
                {
                    "row": r,
                    "stt": stt_val if stt_val is not None else (r - 2),
                    "module": mod,
                    "feature_code": feat,
                    "name": name,
                    "deadline": dl_str,
                    "status": status_str,
                    "notes": notes,
                }
            )
        return out
    finally:
        wb_val.close()
        wb_fml.close()


def add_issue_entry(
    task_file: Path | str,
    *,
    feature_code: str = "",
    issue_type: str = "Bug QA",
    severity: str = "Medium",
    description: str,
    found_date: Optional[str] = None,
    status: str = "Mở",
    notes: str = "",
    issue_id: Optional[str] = None,
    task_id: str = "",
) -> Dict[str, Any]:
    """Append a QA bug or open question into `Issue_Bug_Log` linked by `Mã tính năng`."""
    path = Path(task_file)
    if not path.exists():
        raise FileNotFoundError(f"Task tracking workbook not found: {path}")

    feat_clean = _sanitize_user_text(feature_code) or _sanitize_user_text(task_id)
    desc_clean = _sanitize_user_text(description)
    if not desc_clean:
        raise ValueError("Mô tả lỗi / điểm cần chốt (`description`) không được để trống.")

    wb = openpyxl.load_workbook(str(path))
    try:
        if "Issue_Bug_Log" not in wb.sheetnames:
            raise ValueError(f"Workbook '{path.name}' chưa có sheet Issue_Bug_Log.")
        ws = wb["Issue_Bug_Log"]
        actual_id = (issue_id or "").strip() or _next_prefixed_id(ws, "ISS", col=1, max_row=ISSUE_MAX_ROW)
        target_row = _find_first_blank_row(ws, key_col=1, start_row=3, limit_row=ISSUE_MAX_ROW)
        fill = _FILL_ZEBRA if target_row % 2 == 0 else _FILL_WHITE

        dt_val = _parse_date_value(found_date) or datetime.date.today()
        notes_clean = _sanitize_user_text(notes)

        _style_cell(ws[f"A{target_row}"], actual_id, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"B{target_row}"], feat_clean or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{target_row}"], issue_type.strip() or ISSUE_TYPES_V2[0], font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{target_row}"], severity.strip() or "Medium", font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"E{target_row}"], desc_clean, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"F{target_row}"], dt_val, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        _style_cell(ws[f"G{target_row}"], status.strip() or "Mở", font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"H{target_row}"], notes_clean or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        lines = max(_estimate_lines(desc_clean, 52), _estimate_lines(notes_clean, 38))
        ws.row_dimensions[target_row].height = max(26.0, lines * 16.5 + 8.0)
        wb.save(str(path))
    finally:
        wb.close()

    safe_populate_cached_values(str(path))
    return {
        "ok": True,
        "row": target_row,
        "issue_id": actual_id,
        "feature_code": feat_clean,
        "status": status.strip() or "Mở",
        "path": str(path),
    }


def update_issue_entry(
    task_file: Path | str,
    *,
    issue_id: str,
    status: Optional[str] = None,
    severity: Optional[str] = None,
    notes: Optional[str] = None,
) -> Dict[str, Any]:
    """Update status, severity, or notes for an existing `Issue_ID` in `Issue_Bug_Log`."""
    path = Path(task_file)
    if not path.exists():
        raise FileNotFoundError(f"Task tracking workbook not found: {path}")

    wb = openpyxl.load_workbook(str(path))
    try:
        if "Issue_Bug_Log" not in wb.sheetnames:
            raise ValueError(f"Workbook '{path.name}' chưa có sheet Issue_Bug_Log.")
        ws = wb["Issue_Bug_Log"]
        needle = issue_id.strip().lower()
        target_row = None
        for r in range(3, (ws.max_row or 2) + 1):
            if str(ws.cell(r, 1).value or "").strip().lower() == needle:
                target_row = r
                break
        if target_row is None:
            raise ValueError(f"Không tìm thấy Issue_ID '{issue_id}'.")

        if severity is not None and severity.strip():
            ws.cell(target_row, 4).value = sanitize_xml_string(severity.strip())
        if status is not None and status.strip():
            ws.cell(target_row, 7).value = sanitize_xml_string(status.strip())
        if notes is not None:
            ws.cell(target_row, 8).value = _sanitize_user_text(notes) or None

        wb.save(str(path))
    finally:
        wb.close()

    safe_populate_cached_values(str(path))
    return {
        "ok": True,
        "row": target_row,
        "issue_id": issue_id.strip(),
        "status": status,
        "path": str(path),
    }


def list_issue_entries(
    task_file: Path | str,
    *,
    feature_code_filter: Optional[str] = None,
    severity_filter: Optional[str] = None,
    status_filter: Optional[str] = None,
    task_id_filter: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """List records from `Issue_Bug_Log` with optional filters."""
    path = Path(task_file)
    if not path.exists():
        return []

    feat_needle = (feature_code_filter or task_id_filter or "").strip().lower()
    wb_fml = openpyxl.load_workbook(str(path), data_only=False)
    try:
        if "Issue_Bug_Log" not in wb_fml.sheetnames:
            return []
        ws_fml = wb_fml["Issue_Bug_Log"]
        out: List[Dict[str, Any]] = []

        for r in range(3, (ws_fml.max_row or 2) + 1):
            iss_id = str(ws_fml.cell(r, 1).value or "").strip()
            if not iss_id:
                continue
            feat = str(ws_fml.cell(r, 2).value or "").strip()
            i_type = str(ws_fml.cell(r, 3).value or "").strip()
            sev = str(ws_fml.cell(r, 4).value or "").strip()
            desc = str(ws_fml.cell(r, 5).value or "").strip()
            dt_str = _format_date_str(ws_fml.cell(r, 6).value)
            st = str(ws_fml.cell(r, 7).value or "").strip()
            notes = str(ws_fml.cell(r, 8).value or "").strip()

            if feat_needle and feat_needle not in feat.lower():
                continue
            if severity_filter and severity_filter.strip().lower() != sev.lower():
                continue
            if status_filter and status_filter.strip().lower() != st.lower():
                continue

            out.append(
                {
                    "row": r,
                    "issue_id": iss_id,
                    "feature_code": feat,
                    "issue_type": i_type,
                    "severity": sev,
                    "description": desc,
                    "found_date": dt_str,
                    "status": st,
                    "notes": notes,
                }
            )
        return out
    finally:
        wb_fml.close()


def log_v2_daily_task(
    task_file: Path | str,
    *,
    sheet_name: str,
    name: str = "",
    status: str = "Đang thực hiện",
    notes: str = "",
    module: str = "",
    feature_code: str = "",
    task_id: str = "",
    work_type: str = "",
) -> int:
    """Upsert a daily progress row into a Tracking v2 daily sheet (`A:F`, matched by `Mã tính năng + Tên đầu việc`)."""
    del task_id, work_type  # Explicitly dropped from Tracking v2 schema
    clean_name = _sanitize_user_text(name)
    if not clean_name:
        raise ValueError("Cần cung cấp `name` (Tên đầu việc).")

    clean_mod = _sanitize_user_text(module)
    clean_feat = _sanitize_user_text(feature_code)
    clean_status = _sanitize_user_text(status) or "Đang thực hiện"
    clean_notes = _sanitize_user_text(notes)

    path = Path(task_file)
    wb = openpyxl.load_workbook(str(path))
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Daily sheet '{sheet_name}' not found in {path.name}.")
        ws = wb[sheet_name]
        if not is_v2_daily_sheet(ws):
            raise ValueError(f"Sheet '{sheet_name}' không phải chuẩn v2.")

        target_row: Optional[int] = None
        first_blank: Optional[int] = None
        for r in range(DAILY_DATA_START, DAILY_MAX_ROW + 1):
            cur_feat = str(ws.cell(r, 3).value or "").strip()
            cur_name = str(ws.cell(r, 4).value or "").strip()
            if cur_name and cur_name.lower() == clean_name.lower() and (
                not clean_feat or cur_feat.lower() == clean_feat.lower()
            ):
                target_row = r
                break
            if not cur_name and first_blank is None:
                first_blank = r

        if target_row is None:
            if first_blank is None:
                raise ValueError(f"Sheet '{sheet_name}' đã đầy {DAILY_MAX_ROW - 2} dòng công việc.")
            target_row = first_blank

        if clean_mod:
            ws.cell(target_row, 2).value = clean_mod
        if clean_feat:
            ws.cell(target_row, 3).value = clean_feat
        ws.cell(target_row, 4).value = clean_name
        ws.cell(target_row, 5).value = clean_status
        if clean_notes:
            ws.cell(target_row, 6).value = clean_notes
        ws.cell(target_row, 14).value = _daily_composite_key_formula(target_row)

        _apply_dynamic_heights_via_ast(wb)
        wb.save(str(path))
    finally:
        wb.close()

    safe_populate_cached_values(str(path))
    return target_row
