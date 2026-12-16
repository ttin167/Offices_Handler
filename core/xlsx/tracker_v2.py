"""
core.xlsx.tracker_v2 — Tracking v2 Schema Builder, Charts, and Master/Issue CRUD.

Implements the Hybrid 3-tier Tracking v2 architecture:
- `Tổng hợp`: Executive KPI Cards (deduplicated from Master_Tasks & Issue_Bug_Log),
  Module & Work-Type breakdown tables + 2 native Excel charts, and 5-status daily rollup.
- `Master_Tasks`: Lean single-source-of-truth backlog (`Task_ID`, `Phân hệ`, `Mã tính năng`,
  `Loại việc`, `Tên đầu việc`, `Deadline`, live `Trạng thái cuối`, `Ghi chú / Blocker`).
- `Issue_Bug_Log`: Dedicated QA Bug & Open-Question tracker linked via `Task_ID`.
- Daily sheets (`dd-mm`): Auto-populating left log (`A:H`) via `INDEX/MATCH` + right
  `DỰ KIẾN NGÀY HÔM SAU` (`J:O`) with automated carry-over check against the next day.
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

WORK_TYPES_V2: Tuple[str, ...] = (
    "Nghiên cứu / FSD",
    "Mockup / Artifact",
    "Review / Chốt BR",
    "Test / QA",
    "Bugfix / Follow-up",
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
    """Return True when a daily sheet uses the 8-column `Task_ID`-linked v2 layout."""
    b2 = str(ws.cell(2, 2).value or "").strip()
    return b2 == "Task_ID" or b2.startswith("Task_ID")


def _sanitize_user_text(raw: Any) -> str:
    """Clean untrusted user text and prevent accidental Excel formula interpretation."""
    cleaned = sanitize_xml_string(str(raw or "").strip())
    if cleaned.startswith("="):
        return f"'{cleaned}"
    return cleaned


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


def _build_latest_status_formula(
    row_idx: int,
    day_sheet_names: Sequence[str],
    task_col: str = "A",
) -> str:
    """Build nested `IF(COUNTIFS(...)>0, INDEX/MATCH, ...)` scanning earliest->latest."""
    expr = '"Chưa bắt đầu"'
    for s in day_sheet_names:
        expr = (
            f"IF(COUNTIFS('{s}'!$B$3:$B${DAILY_MAX_ROW},{task_col}{row_idx},'{s}'!$G$3:$G${DAILY_MAX_ROW},\"<>\")>0,"
            f"INDEX('{s}'!$G$3:$G${DAILY_MAX_ROW},MATCH({task_col}{row_idx},'{s}'!$B$3:$B${DAILY_MAX_ROW},0)),{expr})"
        )
    return f'=IF(TRIM({task_col}{row_idx})="","",{expr})'


def _build_daily_concat_formula(sheet_name: str, status_filter: Optional[str] = None) -> str:
    """Build clean multiline `IFERROR(MID(...))` rollup over rows 3..22 without internal Task_ID."""
    parts: List[str] = []
    for r in range(DAILY_DATA_START, DAILY_MAX_ROW + 1):
        base_cond = f"TRIM('{sheet_name}'!E{r})<>\"\""
        if status_filter is None:
            cond = base_cond
        else:
            cond = f'AND({base_cond},\'{sheet_name}\'!G{r}="{status_filter}")'
        item_expr = (
            f'CHAR(10)&"• "&'
            f'IF(TRIM(\'{sheet_name}\'!C{r})<>"","["&TRIM(\'{sheet_name}\'!C{r})&"] ","")&'
            f'IF(TRIM(\'{sheet_name}\'!D{r})<>"","["&TRIM(\'{sheet_name}\'!D{r})&"] ","")&'
            f"TRIM('{sheet_name}'!E{r})&"
            f'IF(TRIM(\'{sheet_name}\'!H{r})<>""," - "&LEFT(TRIM(\'{sheet_name}\'!H{r}),180),"")'
        )
        parts.append(f'IF({cond},{item_expr},"")')
    joined = "&".join(parts)
    return f'=IFERROR(MID({joined},2,32767),"")'


def _build_carryover_formula(row_idx: int, next_sheet: Optional[str]) -> str:
    """Verify next-day plan by Task_ID (if set) or free-text content against next working day."""
    if not next_sheet:
        return f'=IF(AND(TRIM(K{row_idx})="",TRIM(M{row_idx})=""),"","Chuyển sang tháng sau")'
    return (
        f'=IF(AND(TRIM(K{row_idx})="",TRIM(M{row_idx})=""),"",'
        f'IF(COUNTIF(\'{next_sheet}\'!$E$3:$E${DAILY_MAX_ROW},"?*")=0,"Chưa có log ngày sau",'
        f'IF(IF(TRIM(K{row_idx})<>"",COUNTIF(\'{next_sheet}\'!$B$3:$B${DAILY_MAX_ROW},K{row_idx}),'
        f'COUNTIF(\'{next_sheet}\'!$E$3:$E${DAILY_MAX_ROW},"*"&LEFT(TRIM(M{row_idx}),25)&"*"))>0,'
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
    ws.merge_cells("A1:H1")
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
        ("Task_ID", 12),
        ("Phân hệ", 12),
        ("Mã tính năng", 22),
        ("Loại việc", 22),
        ("Tên đầu việc", 48),
        ("Deadline", 14),
        ("Trạng thái cuối", 23),
        ("Ghi chú / Blocker", 42),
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
        t_id = str(item.get("task_id", "")).strip() if item else ""
        mod = str(item.get("module", "")).strip() if item else ""
        feat = str(item.get("feature_code", "")).strip() if item else ""
        wtype = str(item.get("work_type", "")).strip() if item else ""
        name = str(item.get("name", "")).strip() if item else ""
        deadline_val = _parse_date_value(item.get("deadline")) if item else None
        notes = str(item.get("notes", "")).strip() if item else ""

        _style_cell(ws[f"A{r}"], t_id or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"B{r}"], mod or None, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{r}"], feat or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{r}"], wtype or None, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"E{r}"], name or None, font=_F_BOLD, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"F{r}"], deadline_val, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        _style_cell(
            ws[f"G{r}"],
            _build_latest_status_formula(r, day_sheets, "A"),
            font=_F_BOLD,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )
        _style_cell(ws[f"H{r}"], notes or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        if item:
            lines = max(_estimate_lines(name, 48), _estimate_lines(notes, 42))
            ws.row_dimensions[r].height = max(26.0, lines * 16.5 + 8.0)

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:H{MASTER_MAX_ROW}"
    _add_list_validation(ws, f"B3:B{MASTER_MAX_ROW}", TRACKER_MODULES_V2)
    _add_list_validation(ws, f"D3:D{MASTER_MAX_ROW}", WORK_TYPES_V2)
    _add_list_validation(ws, f"G3:G{MASTER_MAX_ROW}", TASK_STATUSES_V2)
    _apply_exact_cf_palette(ws, f"G3:G{MASTER_MAX_ROW}", _STATUS_CF_PALETTE)
    overdue_rule = FormulaRule(
        formula=['AND($A3<>"",$F3<>"",$F3<TODAY(),$G3<>"Hoàn thành")'],
        fill=PatternFill(start_color="FCA5A5", end_color="FCA5A5", fill_type="solid"),
        font=Font(name="Calibri", size=10, bold=True, color="7F1D1D"),
        stopIfTrue=True,
    )
    ws.conditional_formatting.add(f"F3:F{MASTER_MAX_ROW}", overdue_rule)
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=2)


def _populate_issue_sheet(
    ws: Worksheet,
    issues: Optional[Sequence[Dict[str, Any]]] = None,
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells("A1:I1")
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
        ("Task_ID", 12),
        ("Mã tính năng", 18),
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
        t_id = str(item.get("task_id", "")).strip() if item else ""
        feat = str(item.get("feature_code", "")).strip() if item else ""
        if not feat and item and t_id:
            feat = f'=IF(TRIM(B{r})="","",IFERROR(INDEX(Master_Tasks!$C$3:$C${MASTER_MAX_ROW},MATCH(B{r},Master_Tasks!$A$3:$A${MASTER_MAX_ROW},0)),""))'
        i_type = str(item.get("issue_type", "")).strip() if item else ""
        sev = str(item.get("severity", "")).strip() if item else ""
        desc = str(item.get("description", "")).strip() if item else ""
        found_dt = _parse_date_value(item.get("found_date")) if item else None
        st = str(item.get("status", "")).strip() if item else ""
        notes = str(item.get("notes", "")).strip() if item else ""

        _style_cell(ws[f"A{r}"], iss_id or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"B{r}"], t_id or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(
            ws[f"C{r}"],
            feat if feat else f'=IF(TRIM(B{r})="","",IFERROR(INDEX(Master_Tasks!$C$3:$C${MASTER_MAX_ROW},MATCH(B{r},Master_Tasks!$A$3:$A${MASTER_MAX_ROW},0)),""))',
            font=_F_CODE,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )
        _style_cell(ws[f"D{r}"], i_type or None, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"E{r}"], sev or None, font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"F{r}"], desc or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"G{r}"], found_dt, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        _style_cell(ws[f"H{r}"], st or None, font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"I{r}"], notes or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        if item:
            lines = max(_estimate_lines(desc, 52), _estimate_lines(notes, 38))
            ws.row_dimensions[r].height = max(26.0, lines * 16.5 + 8.0)

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:I{ISSUE_MAX_ROW}"
    _add_list_validation(ws, f"B3:B{ISSUE_MAX_ROW}", f"=Master_Tasks!$A$3:$A${MASTER_MAX_ROW}")
    _add_list_validation(ws, f"D3:D{ISSUE_MAX_ROW}", ISSUE_TYPES_V2)
    _add_list_validation(ws, f"E3:E{ISSUE_MAX_ROW}", ISSUE_SEVERITIES_V2)
    _add_list_validation(ws, f"H3:H{ISSUE_MAX_ROW}", ISSUE_STATUSES_V2)
    _apply_exact_cf_palette(ws, f"E3:E{ISSUE_MAX_ROW}", _ISSUE_SEV_CF)
    _apply_exact_cf_palette(ws, f"H3:H{ISSUE_MAX_ROW}", _ISSUE_STATUS_CF)
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=2)


def _populate_daily_sheet(
    ws: Worksheet,
    day_date: datetime.date,
    next_sheet: Optional[str],
    day_payload: Optional[Dict[str, List[Dict[str, Any]]]] = None,
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells("A1:H1")
    _style_cell(
        ws["A1"],
        f"CÔNG VIỆC TRONG NGÀY ({vn_weekday_label(day_date)})",
        font=_F_TITLE,
        alignment=_A_CENTER,
        fill=_FILL_NAVY,
        border=_B_THIN,
    )
    ws.merge_cells("J1:O1")
    _style_cell(
        ws["J1"],
        "DỰ KIẾN NGÀY HÔM SAU (ĐỐI CHIẾU CARRY-OVER)",
        font=_F_TITLE,
        alignment=_A_CENTER,
        fill=_FILL_SEC,
        border=_B_THIN,
    )
    ws.row_dimensions[1].height = 30

    col_specs: List[Tuple[str, str, float]] = [
        ("A", "STT", 6),
        ("B", "Task_ID (Tùy chọn)", 13),
        ("C", "Phân hệ", 10),
        ("D", "Mã tính năng", 18),
        ("E", "Tên đầu việc", 40),
        ("F", "Loại việc", 18),
        ("G", "Trạng thái", 22),
        ("H", "Ghi chú tiến độ ngày", 42),
        ("I", "", 3),
        ("J", "STT", 6),
        ("K", "Task_ID (Tùy chọn)", 13),
        ("L", "Phân hệ / Mã", 18),
        ("M", "Nội dung dự kiến (Tự nhập)", 40),
        ("N", "Ghi chú / Mục tiêu", 30),
        ("O", "Đối chiếu ngày sau", 22),
    ]
    ws.row_dimensions[2].height = 26
    for col_l, title, width in col_specs:
        ws.column_dimensions[col_l].width = width
        if col_l == "I":
            continue
        _style_cell(
            ws[f"{col_l}2"],
            title,
            font=_F_HDR_DARK,
            alignment=_A_CENTER,
            fill=_FILL_SUBHDR,
            border=_B_HDR,
        )

    today_items = (day_payload or {}).get("today", [])
    next_items = (day_payload or {}).get("next_day", [])

    for idx in range(DAILY_DATA_START, DAILY_MAX_ROW + 1):
        seq = idx - 2
        fill = _FILL_ZEBRA if idx % 2 == 0 else _FILL_WHITE
        t_item = today_items[seq - 1] if seq - 1 < len(today_items) else None
        n_item = next_items[seq - 1] if seq - 1 < len(next_items) else None

        t_id = _sanitize_user_text(t_item.get("task_id", "")) if t_item else ""
        t_mod = _sanitize_user_text(t_item.get("module", "")) if t_item else ""
        t_feat = _sanitize_user_text(t_item.get("feature_code", "")) if t_item else ""
        t_name = _sanitize_user_text(t_item.get("name", "")) if t_item else ""
        t_wtype = _sanitize_user_text(t_item.get("work_type", "")) if t_item else ""
        t_status = _sanitize_user_text(t_item.get("status", "")) if t_item else ""
        t_notes = _sanitize_user_text(t_item.get("notes", "")) if t_item else ""
        is_adhoc_left = bool(not t_id and t_name)

        _style_cell(ws[f"A{idx}"], seq, font=_F_DATA, alignment=_A_CENTER, fill=fill)
        _style_cell(ws[f"B{idx}"], t_id or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(
            ws[f"C{idx}"],
            (t_mod or None) if is_adhoc_left else f'=IF(TRIM(B{idx})="","",IFERROR(INDEX(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},MATCH(B{idx},Master_Tasks!$A$3:$A${MASTER_MAX_ROW},0)),""))',
            font=_F_DATA,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )
        _style_cell(
            ws[f"D{idx}"],
            (t_feat or None) if is_adhoc_left else f'=IF(TRIM(B{idx})="","",IFERROR(INDEX(Master_Tasks!$C$3:$C${MASTER_MAX_ROW},MATCH(B{idx},Master_Tasks!$A$3:$A${MASTER_MAX_ROW},0)),""))',
            font=_F_CODE,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )
        _style_cell(
            ws[f"E{idx}"],
            t_name if is_adhoc_left else f'=IF(TRIM(B{idx})="","",IFERROR(INDEX(Master_Tasks!$E$3:$E${MASTER_MAX_ROW},MATCH(B{idx},Master_Tasks!$A$3:$A${MASTER_MAX_ROW},0)),""))',
            font=_F_BOLD,
            alignment=_A_LEFT,
            fill=fill,
            number_format="@",
        )
        _style_cell(
            ws[f"F{idx}"],
            (t_wtype or None) if is_adhoc_left else f'=IF(TRIM(B{idx})="","",IFERROR(INDEX(Master_Tasks!$D$3:$D${MASTER_MAX_ROW},MATCH(B{idx},Master_Tasks!$A$3:$A${MASTER_MAX_ROW},0)),""))',
            font=_F_DATA,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )
        _style_cell(ws[f"G{idx}"], t_status or None, font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"H{idx}"], t_notes or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        n_id = _sanitize_user_text(n_item.get("task_id", "")) if n_item else ""
        n_code = _sanitize_user_text(n_item.get("module_code", "")) if n_item else ""
        n_name = _sanitize_user_text(n_item.get("name", "")) if n_item else ""
        n_goal = _sanitize_user_text(n_item.get("goal", "")) if n_item else ""
        # Free-text input cells on right table: never blocked by Master_Tasks formulas
        if n_item and not n_name:
            n_name = n_goal
            n_goal = ""

        _style_cell(ws[f"J{idx}"], seq, font=_F_DATA, alignment=_A_CENTER, fill=fill)
        _style_cell(ws[f"K{idx}"], n_id or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"L{idx}"], n_code or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"M{idx}"], n_name or None, font=_F_BOLD, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"N{idx}"], n_goal or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(
            ws[f"O{idx}"],
            _build_carryover_formula(idx, next_sheet),
            font=_F_BOLD,
            alignment=_A_CENTER,
            fill=fill,
            number_format="@",
        )

    ws.freeze_panes = "C3"
    _add_list_validation(ws, f"B3:B{DAILY_MAX_ROW}", f"=Master_Tasks!$A$3:$A${MASTER_MAX_ROW}", show_error=False)
    _add_list_validation(ws, f"K3:K{DAILY_MAX_ROW}", f"=Master_Tasks!$A$3:$A${MASTER_MAX_ROW}", show_error=False)
    _add_list_validation(ws, f"G3:G{DAILY_MAX_ROW}", TASK_STATUSES_V2)
    _apply_exact_cf_palette(ws, f"G3:G{DAILY_MAX_ROW}", _STATUS_CF_PALETTE)
    _apply_exact_cf_palette(
        ws,
        f"O3:O{DAILY_MAX_ROW}",
        (
            ("Đã triển khai", "E2EFDA", "1E4620"),
            ("Trượt kế hoạch", "FCE4D6", "9C2B00"),
            ("Chưa có log ngày sau", "F2F2F2", "4B5563"),
            ("Chuyển sang tháng sau", "DDEBF7", "1E3A8A"),
        ),
    )
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=2)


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

    # Column widths covering KPI (A:I), Stats (A:E) + Charts (F:I), Daily table (A:I)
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
        ("A", "TỔNG ĐẦU VIỆC", f"=COUNTA(Master_Tasks!A3:A{MASTER_MAX_ROW})", "0", "EBF1F5"),
        ("B", "CHƯA BẮT ĐẦU", f'=COUNTIF(Master_Tasks!G3:G{MASTER_MAX_ROW},"Chưa bắt đầu")', "0", "F2F2F2"),
        ("C", "ĐANG THỰC HIỆN", f'=COUNTIF(Master_Tasks!G3:G{MASTER_MAX_ROW},"Đang thực hiện")', "0", "FFF2CC"),
        ("D", "CHỜ REVIEW / DEV", f'=COUNTIF(Master_Tasks!G3:G{MASTER_MAX_ROW},"Chờ Review / Chờ Dev")', "0", "DDEBF7"),
        ("E", "TẠM HOÃN / ISSUE", f'=COUNTIF(Master_Tasks!G3:G{MASTER_MAX_ROW},"Tạm hoãn / Issue")', "0", "FCE4D6"),
        ("F", "HOÀN THÀNH", f'=COUNTIF(Master_Tasks!G3:G{MASTER_MAX_ROW},"Hoàn thành")', "0", "E2EFDA"),
        ("G", "TỶ LỆ HOÀN THÀNH", "=IF(A4=0,0,F4/A4)", "0.0%", "E2EFDA"),
        (
            "H",
            "QUÁ HẠN DEADLINE",
            f'=COUNTIFS(Master_Tasks!A3:A{MASTER_MAX_ROW},"<>",Master_Tasks!F3:F{MASTER_MAX_ROW},"<"&TODAY(),Master_Tasks!F3:F{MASTER_MAX_ROW},"<>",Master_Tasks!G3:G{MASTER_MAX_ROW},"<>Hoàn thành")',
            "0",
            "FCA5A5",
        ),
        (
            "I",
            "BUG / VẤN ĐỀ MỞ",
            f'=COUNTIFS(Issue_Bug_Log!A3:A{ISSUE_MAX_ROW},"<>",Issue_Bug_Log!H3:H{ISSUE_MAX_ROW},"<>Đã đóng",Issue_Bug_Log!H3:H{ISSUE_MAX_ROW},"<>")',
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

    # Block 2A: Breakdown by Module (Rows 6-18, Cols A:E)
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
        _style_cell(ws[f"C{r}"], f'=COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Hoàn thành")', alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"D{r}"], f'=COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Chờ Review / Chờ Dev")', alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(
            ws[f"E{r}"],
            f'=COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Đang thực hiện")'
            f'+COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Tạm hoãn / Issue")'
            f'+COUNTIFS(Master_Tasks!$B$3:$B${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Chưa bắt đầu")',
            alignment=_A_CENTER,
            fill=fill,
            number_format="0",
        )

    ws.row_dimensions[18].height = 22
    _style_cell(ws["A18"], "TỔNG CỘNG", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL)
    for col_l in ("B", "C", "D", "E"):
        _style_cell(ws[f"{col_l}18"], f"=SUM({col_l}8:{col_l}17)", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL, number_format="0")

    # Block 2B: Breakdown by Work Type (Rows 19-26, Cols A:E)
    ws.merge_cells("A19:E19")
    _style_cell(ws["A19"], "THỐNG KÊ ĐẦU VIỆC THEO LOẠI VIỆC", font=_F_SEC, alignment=_A_CENTER, fill=_FILL_SEC)
    ws.row_dimensions[19].height = 24
    ws.row_dimensions[20].height = 24
    for idx, label in enumerate(("Loại việc", "Tổng đầu việc", "Hoàn thành", "Chờ Review / Dev", "Đang làm / Tạm hoãn"), start=1):
        _style_cell(ws[f"{get_column_letter(idx)}20"], label, font=_F_HDR_DARK, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_HDR)

    for offset, wtype in enumerate(WORK_TYPES_V2):
        r = 21 + offset
        fill = _FILL_ZEBRA if offset % 2 == 1 else _FILL_WHITE
        ws.row_dimensions[r].height = 20
        _style_cell(ws[f"A{r}"], wtype, font=_F_BOLD, alignment=_A_LEFT, fill=fill)
        _style_cell(ws[f"B{r}"], f"=COUNTIF(Master_Tasks!$D$3:$D${MASTER_MAX_ROW},A{r})", alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"C{r}"], f'=COUNTIFS(Master_Tasks!$D$3:$D${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Hoàn thành")', alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"D{r}"], f'=COUNTIFS(Master_Tasks!$D$3:$D${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Chờ Review / Chờ Dev")', alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(
            ws[f"E{r}"],
            f'=COUNTIFS(Master_Tasks!$D$3:$D${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Đang thực hiện")'
            f'+COUNTIFS(Master_Tasks!$D$3:$D${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Tạm hoãn / Issue")'
            f'+COUNTIFS(Master_Tasks!$D$3:$D${MASTER_MAX_ROW},A{r},Master_Tasks!$G$3:$G${MASTER_MAX_ROW},"Chưa bắt đầu")',
            alignment=_A_CENTER,
            fill=fill,
            number_format="0",
        )

    ws.row_dimensions[26].height = 22
    _style_cell(ws["A26"], "TỔNG CỘNG", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL)
    for col_l in ("B", "C", "D", "E"):
        _style_cell(ws[f"{col_l}26"], f"=SUM({col_l}21:{col_l}25)", font=_F_BOLD, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_TOTAL, number_format="0")

    ws.row_dimensions[27].height = 10

    # Two Native Charts anchored cleanly in F6:I26 (no overlap with A6:E26 or Row 28+)
    chart_mod = BarChart()
    chart_mod.type = "col"
    chart_mod.grouping = "stacked"
    chart_mod.overlap = 100
    chart_mod.style = 10
    chart_mod.title = "Tiến độ đầu việc theo Phân hệ"
    chart_mod.width = 16.5
    chart_mod.height = 6.2
    chart_mod.add_data(Reference(ws, min_col=3, min_row=7, max_col=5, max_row=17), titles_from_data=True)
    chart_mod.set_categories(Reference(ws, min_col=1, min_row=8, max_row=17))
    ws.add_chart(chart_mod, "F6")

    chart_wt = BarChart()
    chart_wt.type = "bar"
    chart_wt.grouping = "stacked"
    chart_wt.overlap = 100
    chart_wt.style = 10
    chart_wt.title = "Phân bổ theo Loại việc"
    chart_wt.width = 16.5
    chart_wt.height = 5.2
    chart_wt.add_data(Reference(ws, min_col=3, min_row=20, max_col=5, max_row=25), titles_from_data=True)
    chart_wt.set_categories(Reference(ws, min_col=1, min_row=21, max_row=25))
    ws.add_chart(chart_wt, "F19")

    # Block 3: Daily Summary Table (Rows 28+)
    ws.merge_cells("A28:I28")
    _style_cell(ws["A28"], "NHẬT KÝ TỔNG HỢP THEO NGÀY (BÁO CÁO PM / LEAD)", font=_F_SEC, alignment=_A_CENTER, fill=_FILL_SEC)
    ws.row_dimensions[28].height = 26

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
    ws.row_dimensions[29].height = 26
    for idx, label in enumerate(daily_hdrs, start=1):
        _style_cell(ws[f"{get_column_letter(idx)}29"], label, font=_F_HDR_DARK, alignment=_A_CENTER, fill=_FILL_SUBHDR, border=_B_HDR)

    for offset, d in enumerate(working_days):
        r = 30 + offset
        s_name = d.strftime("%d-%m")
        fill = _FILL_ZEBRA if offset % 2 == 1 else _FILL_WHITE
        _style_cell(ws[f"A{r}"], vn_weekday_label(d), font=_F_BOLD, alignment=_A_CENTER, fill=fill)
        _style_cell(ws[f"B{r}"], _build_daily_concat_formula(s_name, None), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"C{r}"], _build_daily_concat_formula(s_name, "Hoàn thành"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"D{r}"], _build_daily_concat_formula(s_name, "Chờ Review / Chờ Dev"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"E{r}"], _build_daily_concat_formula(s_name, "Đang thực hiện"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"F{r}"], _build_daily_concat_formula(s_name, "Tạm hoãn / Issue"), alignment=_A_TOP_LEFT, fill=fill)
        _style_cell(ws[f"G{r}"], f'=COUNTIF(\'{s_name}\'!$O$3:$O${DAILY_MAX_ROW},"Trượt kế hoạch")', font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"H{r}"], f"=COUNTIF('{s_name}'!$E$3:$E${DAILY_MAX_ROW},\"?*\")", alignment=_A_CENTER, fill=fill, number_format="0")
        _style_cell(ws[f"I{r}"], f'=COUNTIF(\'{s_name}\'!$G$3:$G${DAILY_MAX_ROW},"Hoàn thành")', font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="0")

    ws.freeze_panes = "A5"
    last_daily_row = 29 + len(working_days)
    ws.auto_filter.ref = f"A29:I{last_daily_row}"
    _apply_exact_cf_palette(ws, f"G30:G{last_daily_row}", (("0", "FFFFFF", "6B7280"),))
    ws.conditional_formatting.add(
        f"G30:G{last_daily_row}",
        CellIsRule(
            operator="greaterThan",
            formula=["0"],
            fill=PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
            font=Font(name="Calibri", size=10, bold=True, color="9C2B00"),
            stopIfTrue=True,
        ),
    )
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=29)


def _apply_dynamic_heights_via_ast(wb: openpyxl.Workbook) -> None:
    """Measure formula-evaluated multiline strings in-memory so wrapped rows never clip (E13)."""
    ev = ASTFormulaEvaluator(wb)
    if "Tổng hợp" in wb.sheetnames:
        ws_sum = wb["Tổng hợp"]
        col_widths = {"B": 38, "C": 32, "D": 28, "E": 32, "F": 28}
        for r in range(30, (ws_sum.max_row or 29) + 1):
            max_lines = 1
            for col_l, w in col_widths.items():
                val = ev.get_cell_value("Tổng hợp", f"{col_l}{r}")
                max_lines = max(max_lines, _estimate_lines(val, w))
            ws_sum.row_dimensions[r].height = max(24.0, min(400.0, max_lines * 15.0 + 6.0))

    for s_name in _list_day_sheets_chronological(wb):
        ws_d = wb[s_name]
        for r in range(DAILY_DATA_START, DAILY_MAX_ROW + 1):
            has_data = bool(
                ws_d.cell(r, 2).value
                or (ws_d.cell(r, 5).value and not str(ws_d.cell(r, 5).value).startswith("="))
                or ws_d.cell(r, 11).value
                or ws_d.cell(r, 13).value
            )
            if not has_data:
                ws_d.row_dimensions[r].height = 22.0
                continue
            name_left = ev.get_cell_value(s_name, f"E{r}")
            note_left = ws_d.cell(r, 8).value
            name_right = ws_d.cell(r, 13).value
            goal_right = ws_d.cell(r, 14).value
            lines = max(
                _estimate_lines(name_left, 40),
                _estimate_lines(note_left, 42),
                _estimate_lines(name_right, 40),
                _estimate_lines(goal_right, 30),
            )
            ws_d.row_dimensions[r].height = max(24.0, min(260.0, lines * 15.0 + 6.0))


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
            max_lines = 1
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

        # Summary KPI pairs matching original project_tracking_12_2026.xlsx structure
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


def _find_first_blank_row(ws: Worksheet, key_col: int = 1, start_row: int = 3, limit_row: int = 200) -> int:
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
    work_type: str,
    name: str,
    deadline: Optional[str] = None,
    notes: str = "",
    task_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Append a task to `Master_Tasks` in a Tracking v2 workbook."""
    path = Path(task_file)
    if not path.exists():
        raise FileNotFoundError(f"Task tracking workbook not found: {path}")

    wb = openpyxl.load_workbook(str(path))
    try:
        if not is_v2_task_workbook(wb):
            raise ValueError(f"Workbook '{path.name}' chưa ở chuẩn Tracking v2 (thiếu Master_Tasks).")
        ws = wb["Master_Tasks"]
        day_sheets = _list_day_sheets_chronological(wb)
        mod_clean = module.strip() or "HRM"
        actual_id = (task_id or "").strip() or _next_prefixed_id(ws, mod_clean.upper(), max_row=MASTER_MAX_ROW)

        # Reject duplicate Task_ID
        for r in range(3, MASTER_MAX_ROW + 1):
            existing = str(ws.cell(r, 1).value or "").strip()
            if existing and existing.lower() == actual_id.lower():
                raise ValueError(f"Task_ID '{actual_id}' đã tồn tại ở dòng {r}.")

        target_row = _find_first_blank_row(ws, key_col=1, start_row=3, limit_row=MASTER_MAX_ROW)
        fill = _FILL_ZEBRA if target_row % 2 == 0 else _FILL_WHITE

        _style_cell(ws[f"A{target_row}"], actual_id, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"B{target_row}"], mod_clean, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{target_row}"], feature_code.strip(), font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{target_row}"], work_type.strip() or WORK_TYPES_V2[0], font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"E{target_row}"], name.strip(), font=_F_BOLD, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"F{target_row}"], _parse_date_value(deadline), font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        if not str(ws[f"G{target_row}"].value or "").startswith("="):
            _style_cell(
                ws[f"G{target_row}"],
                _build_latest_status_formula(target_row, day_sheets, "A"),
                font=_F_BOLD,
                alignment=_A_CENTER,
                fill=fill,
                number_format="@",
            )
        _style_cell(ws[f"H{target_row}"], notes.strip() or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        lines = max(_estimate_lines(name, 48), _estimate_lines(notes, 42))
        ws.row_dimensions[target_row].height = max(26.0, lines * 16.5 + 8.0)

        _apply_dynamic_heights_via_ast(wb)
        wb.save(str(path))
    finally:
        wb.close()

    safe_populate_cached_values(str(path))
    return {
        "ok": True,
        "row": target_row,
        "task_id": actual_id,
        "module": mod_clean,
        "feature_code": feature_code.strip(),
        "name": name.strip(),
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
            t_id = str(ws_fml.cell(r, 1).value or "").strip()
            if not t_id:
                continue
            mod = str(ws_fml.cell(r, 2).value or "").strip()
            feat = str(ws_fml.cell(r, 3).value or "").strip()
            wtype = str(ws_fml.cell(r, 4).value or "").strip()
            name = str(ws_fml.cell(r, 5).value or "").strip()
            dl_raw = ws_fml.cell(r, 6).value
            dl_str = _format_date_str(dl_raw)

            st_val = ws_val.cell(r, 7).value
            if st_val is None or (isinstance(st_val, str) and st_val.startswith("=")):
                if ev is None:
                    ev = ASTFormulaEvaluator(wb_fml)
                st_val = ev.get_cell_value("Master_Tasks", f"G{r}")
            status_str = str(st_val or "Chưa bắt đầu").strip()
            notes = str(ws_fml.cell(r, 8).value or "").strip()

            if module_filter and module_filter.strip().lower() not in mod.lower():
                continue
            if status_filter and status_filter.strip().lower() != status_str.lower():
                continue

            out.append(
                {
                    "row": r,
                    "task_id": t_id,
                    "module": mod,
                    "feature_code": feat,
                    "work_type": wtype,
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
    task_id: str,
    feature_code: str = "",
    issue_type: str = "Bug QA",
    severity: str = "Medium",
    description: str,
    found_date: Optional[str] = None,
    status: str = "Mở",
    notes: str = "",
    issue_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Append a QA bug or open question into `Issue_Bug_Log`."""
    path = Path(task_file)
    if not path.exists():
        raise FileNotFoundError(f"Task tracking workbook not found: {path}")

    wb = openpyxl.load_workbook(str(path))
    try:
        if "Issue_Bug_Log" not in wb.sheetnames:
            raise ValueError(f"Workbook '{path.name}' chưa có sheet Issue_Bug_Log.")
        ws = wb["Issue_Bug_Log"]
        actual_id = (issue_id or "").strip() or _next_prefixed_id(ws, "ISS", max_row=ISSUE_MAX_ROW)
        target_row = _find_first_blank_row(ws, key_col=1, start_row=3, limit_row=ISSUE_MAX_ROW)
        fill = _FILL_ZEBRA if target_row % 2 == 0 else _FILL_WHITE

        dt_val = _parse_date_value(found_date) or datetime.date.today()
        feat_val: Any = feature_code.strip()
        if not feat_val:
            feat_val = f'=IF(TRIM(B{target_row})="","",IFERROR(INDEX(Master_Tasks!$C$3:$C${MASTER_MAX_ROW},MATCH(B{target_row},Master_Tasks!$A$3:$A${MASTER_MAX_ROW},0)),""))'

        _style_cell(ws[f"A{target_row}"], actual_id, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"B{target_row}"], task_id.strip() or None, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"C{target_row}"], feat_val, font=_F_CODE, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"D{target_row}"], issue_type.strip() or ISSUE_TYPES_V2[0], font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"E{target_row}"], severity.strip() or "Medium", font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"F{target_row}"], description.strip(), font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")
        _style_cell(ws[f"G{target_row}"], dt_val, font=_F_DATA, alignment=_A_CENTER, fill=fill, number_format="DD/MM/YYYY")
        _style_cell(ws[f"H{target_row}"], status.strip() or "Mở", font=_F_BOLD, alignment=_A_CENTER, fill=fill, number_format="@")
        _style_cell(ws[f"I{target_row}"], notes.strip() or None, font=_F_DATA, alignment=_A_LEFT, fill=fill, number_format="@")

        lines = max(_estimate_lines(description, 52), _estimate_lines(notes, 38))
        ws.row_dimensions[target_row].height = max(26.0, lines * 16.5 + 8.0)
        wb.save(str(path))
    finally:
        wb.close()

    safe_populate_cached_values(str(path))
    return {
        "ok": True,
        "row": target_row,
        "issue_id": actual_id,
        "task_id": task_id.strip(),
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
            ws.cell(target_row, 5).value = sanitize_xml_string(severity.strip())
        if status is not None and status.strip():
            ws.cell(target_row, 8).value = sanitize_xml_string(status.strip())
        if notes is not None:
            ws.cell(target_row, 9).value = sanitize_xml_string(notes.strip()) or None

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
    task_id_filter: Optional[str] = None,
    severity_filter: Optional[str] = None,
    status_filter: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """List records from `Issue_Bug_Log` with optional filters."""
    path = Path(task_file)
    if not path.exists():
        return []

    wb_val = openpyxl.load_workbook(str(path), data_only=True)
    wb_fml = openpyxl.load_workbook(str(path), data_only=False)
    try:
        if "Issue_Bug_Log" not in wb_fml.sheetnames:
            return []
        ws_val = wb_val["Issue_Bug_Log"]
        ws_fml = wb_fml["Issue_Bug_Log"]
        ev: Optional[ASTFormulaEvaluator] = None
        out: List[Dict[str, Any]] = []

        for r in range(3, (ws_fml.max_row or 2) + 1):
            iss_id = str(ws_fml.cell(r, 1).value or "").strip()
            if not iss_id:
                continue
            t_id = str(ws_fml.cell(r, 2).value or "").strip()
            feat_val = ws_val.cell(r, 3).value
            if feat_val is None and str(ws_fml.cell(r, 3).value or "").startswith("="):
                if ev is None:
                    ev = ASTFormulaEvaluator(wb_fml)
                feat_val = ev.get_cell_value("Issue_Bug_Log", f"C{r}")
            feat = str(feat_val or "").strip()
            i_type = str(ws_fml.cell(r, 4).value or "").strip()
            sev = str(ws_fml.cell(r, 5).value or "").strip()
            desc = str(ws_fml.cell(r, 6).value or "").strip()
            dt_str = _format_date_str(ws_fml.cell(r, 7).value)
            st = str(ws_fml.cell(r, 8).value or "").strip()
            notes = str(ws_fml.cell(r, 9).value or "").strip()

            if task_id_filter and task_id_filter.strip().lower() != t_id.lower():
                continue
            if severity_filter and severity_filter.strip().lower() != sev.lower():
                continue
            if status_filter and status_filter.strip().lower() != st.lower():
                continue

            out.append(
                {
                    "row": r,
                    "issue_id": iss_id,
                    "task_id": t_id,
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
        wb_val.close()
        wb_fml.close()


def log_v2_daily_task(
    task_file: Path | str,
    *,
    sheet_name: str,
    task_id: str = "",
    status: str = "Đang thực hiện",
    notes: str = "",
    module: str = "",
    feature_code: str = "",
    name: str = "",
    work_type: str = "",
) -> int:
    """Upsert a linked (`Task_ID`) or ad-hoc free-text entry into a Tracking v2 daily sheet."""
    clean_id = _sanitize_user_text(task_id)
    clean_name = _sanitize_user_text(name)
    if not clean_id and not clean_name:
        raise ValueError("Cần cung cấp `task_id` hoặc `name` (tên đầu việc tự nhập).")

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
            cur_id = str(ws.cell(r, 2).value or "").strip()
            raw_name_val = str(ws.cell(r, 5).value or "").strip()
            cur_manual_name = "" if raw_name_val.startswith("=") else raw_name_val
            if clean_id and cur_id.lower() == clean_id.lower():
                target_row = r
                break
            if (not clean_id) and (not cur_id) and cur_manual_name.lower() == clean_name.lower():
                target_row = r
                break
            if not cur_id and not cur_manual_name and first_blank is None:
                first_blank = r

        if target_row is None:
            if first_blank is None:
                raise ValueError(f"Sheet '{sheet_name}' đã đầy {DAILY_MAX_ROW - 2} dòng công việc.")
            target_row = first_blank

        if clean_id:
            ws.cell(target_row, 2).value = clean_id
        else:
            ws.cell(target_row, 2).value = None
            ws.cell(target_row, 5).value = clean_name
            for col_idx, raw_val in ((3, module), (4, feature_code), (6, work_type)):
                cleaned = _sanitize_user_text(raw_val)
                cur_val = str(ws.cell(target_row, col_idx).value or "")
                if cleaned:
                    ws.cell(target_row, col_idx).value = cleaned
                elif cur_val.startswith("="):
                    ws.cell(target_row, col_idx).value = None

        ws.cell(target_row, 7).value = _sanitize_user_text(status) or "Đang thực hiện"
        clean_notes = _sanitize_user_text(notes)
        if clean_notes:
            ws.cell(target_row, 8).value = clean_notes

        _apply_dynamic_heights_via_ast(wb)
        wb.save(str(path))
    finally:
        wb.close()

    safe_populate_cached_values(str(path))
    return target_row
