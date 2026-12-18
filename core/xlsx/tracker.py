"""
core.xlsx.tracker — Office Work & Daily Task Tracking Engine.

Refactored from tools/project_tracker.py into Layer 3 (core/xlsx/) so both the
Spreadsheet Studio Web UI, REST API, MCP Server, and CLI share one implementation
while remaining 100% schema-compatible with existing project_tracking.xlsx and
task_tracking.xlsx workbooks.
"""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .formula_evaluator import safe_populate_cached_values
from .tracker_v2 import (
    _apply_dynamic_heights_via_ast,
    _build_latest_status_formula,
    _daily_composite_key_formula,
    _find_first_blank_row,
    _list_day_sheets_chronological,
    add_issue_entry,
    add_master_task,
    build_monthly_task_workbook,
    build_project_tracking_v2_workbook,
    is_v2_daily_sheet,
    is_v2_task_workbook,
    list_issue_entries,
    list_master_tasks,
    log_v2_daily_task,
    update_issue_entry,
)
from .writer import apply_worksheet_print_setup, sanitize_xml_string

BASE_DIR = Path(__file__).resolve().parent.parent.parent
TRACKING_DIR = BASE_DIR / "examples" / "tracking"
DEFAULT_PROJECT_FILE = TRACKING_DIR / "project_tracking.xlsx"
DEFAULT_TASK_FILE = TRACKING_DIR / "task_tracking.xlsx"


def _resolve_tracker_workbook_path(candidate: Path | str | None, default_path: Path) -> Path:
    """Resolve bare default filenames cleanly to `examples/tracking/` while honoring explicit paths."""
    if candidate is None or str(candidate).strip() == "":
        return default_path
    p = Path(candidate)
    if not p.is_absolute() and p.name == str(candidate).strip() and p.name in ("project_tracking.xlsx", "task_tracking.xlsx"):
        if p.exists():
            return p
        return default_path
    return p

# Palette & Typography Tokens (Enterprise Navy/Slate matching original tracker workbooks)
_COLOR_NAVY = "1B365D"
_COLOR_SUBHEADER = "D9E1F2"
_COLOR_ZEBRA = "F9FAFC"
_COLOR_BORDER = "D1D5DB"

_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
_FONT_HDR = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_FONT_HDR_DARK = Font(name="Calibri", size=11, bold=True, color="1B365D")
_FONT_DATA = Font(name="Calibri", size=11, bold=False, color="000000")
_FONT_DATA_BOLD = Font(name="Calibri", size=11, bold=True, color="000000")
_FONT_CODE = Font(name="Consolas", size=10, bold=True, color="0B5394")

_FILL_NAVY = PatternFill(start_color=_COLOR_NAVY, end_color=_COLOR_NAVY, fill_type="solid")
_FILL_SUBHEADER = PatternFill(
    start_color=_COLOR_SUBHEADER, end_color=_COLOR_SUBHEADER, fill_type="solid"
)
_FILL_ZEBRA = PatternFill(start_color=_COLOR_ZEBRA, end_color=_COLOR_ZEBRA, fill_type="solid")
_FILL_WHITE = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

_THIN = Side(border_style="thin", color=_COLOR_BORDER)
_MED_NAVY = Side(border_style="medium", color=_COLOR_NAVY)
_DOUBLE_NAVY = Side(border_style="double", color=_COLOR_NAVY)

_BORDER_THIN = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_BORDER_HEADER = Border(left=_THIN, right=_THIN, top=_MED_NAVY, bottom=_MED_NAVY)
_BORDER_TOTAL = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_DOUBLE_NAVY)

_ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
_ALIGN_WRAP_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_ALIGN_WRAP_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

_LOG_HEADERS: List[Tuple[str, float]] = [
    ("STT", 6),
    ("Ngày cập nhật", 15),
    ("Module", 22),
    ("Mã tính năng / Màn hình", 18),
    ("Tên tính năng / Màn hình", 28),
    ("Phân loại", 14),
    ("Nghiệp vụ & Business Rules", 48),
    ("Thay đổi Giao diện / Mockup", 44),
    ("Trạng thái FSD", 18),
    ("Ghi chú / Lý do thay đổi", 32),
]


def _resolve_target_sheet(wb: openpyxl.Workbook) -> Worksheet:
    """Return 'FSD_Mockup_Log' if present, else fallback to first worksheet."""
    if "FSD_Mockup_Log" in wb.sheetnames:
        return wb["FSD_Mockup_Log"]
    if wb.active is None:
        raise ValueError("Tracking workbook has no worksheets.")
    return wb.active


def _write_log_row(ws: Worksheet, row_idx: int, row_data: Tuple[Any, ...]) -> None:
    """Write a 10-column tracking row obeying ERR_XLSX_007 (@) and E13 (dynamic height)."""
    stt, dt_val, mod, code, name, c_type, rules, ui, status, notes = row_data
    specs = (
        ("A", stt, _FONT_DATA, _ALIGN_WRAP_CENTER, "@"),
        ("B", dt_val, _FONT_DATA, _ALIGN_WRAP_CENTER, "DD/MM/YYYY"),
        ("C", mod, _FONT_DATA, _ALIGN_WRAP_CENTER, "@"),
        ("D", code, _FONT_CODE, _ALIGN_WRAP_CENTER, "@"),
        ("E", name, _FONT_DATA_BOLD, _ALIGN_WRAP_LEFT, "@"),
        ("F", c_type, _FONT_DATA, _ALIGN_WRAP_CENTER, "@"),
        ("G", rules, _FONT_DATA, _ALIGN_WRAP_LEFT, "@"),
        ("H", ui, _FONT_DATA, _ALIGN_WRAP_LEFT, "@"),
        ("I", status, _FONT_DATA, _ALIGN_WRAP_CENTER, "@"),
        ("J", notes, _FONT_DATA, _ALIGN_WRAP_LEFT, "@"),
    )
    fill = _FILL_ZEBRA if row_idx % 2 == 0 else _FILL_WHITE
    max_lines = 1

    for col_letter, val, font_obj, align_obj, num_fmt in specs:
        cell = ws[f"{col_letter}{row_idx}"]
        cell.value = sanitize_xml_string(val) if isinstance(val, str) else val
        cell.font = font_obj
        cell.alignment = align_obj
        cell.fill = fill
        cell.border = _BORDER_THIN
        cell.number_format = num_fmt
        if isinstance(val, str):
            max_lines = max(max_lines, val.count("\n") + 1, len(val) // 44 + 1)

    ws.row_dimensions[row_idx].height = max(26.0, max_lines * 16.5)


def _build_overview_sheet(ws: Worksheet) -> None:
    """Populate Module_Overview with live COUNTIFS & SUM formulas (E3, E14)."""
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells("A1:H1")
    ws["A1"] = "TỔNG QUAN TIẾN ĐỘ CÔNG VIỆC & HỒ SƠ THEO BỘ PHẬN"
    ws["A1"].font = _FONT_TITLE
    ws["A1"].fill = _FILL_NAVY
    ws["A1"].alignment = _ALIGN_CENTER
    ws.row_dimensions[1].height = 36

    headers = [
        ("STT", 6),
        ("Module / Bộ phận", 26),
        ("Tổng đầu việc", 16),
        ("Đang soạn thảo", 16),
        ("Chờ Review", 16),
        ("Đã duyệt", 16),
        ("Đã chốt", 16),
        ("Tỉ lệ hoàn thành", 18),
    ]
    ws.row_dimensions[3].height = 28
    for idx, (label, width) in enumerate(headers, start=1):
        col_l = get_column_letter(idx)
        cell = ws[f"{col_l}3"]
        cell.value = label
        cell.font = _FONT_HDR_DARK
        cell.fill = _FILL_SUBHEADER
        cell.border = _BORDER_HEADER
        cell.alignment = _ALIGN_WRAP_CENTER
        ws.column_dimensions[col_l].width = width

    modules = [
        "Kế toán - Tài chính",
        "Hành chính - Nhân sự",
        "Vận hành & Kho",
        "Kinh doanh & CSKH",
        "Báo cáo Tổng hợp",
    ]
    start_r = 4
    for idx, mod in enumerate(modules, start=1):
        r = start_r + idx - 1
        ws[f"A{r}"] = idx
        ws[f"B{r}"] = mod
        ws[f"C{r}"] = f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$500, B{r})'
        ws[f"D{r}"] = f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$500, B{r}, FSD_Mockup_Log!$I$3:$I$500, "Đang soạn thảo")'
        ws[f"E{r}"] = f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$500, B{r}, FSD_Mockup_Log!$I$3:$I$500, "Chờ Review")'
        ws[f"F{r}"] = f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$500, B{r}, FSD_Mockup_Log!$I$3:$I$500, "Đã duyệt")'
        ws[f"G{r}"] = f'=COUNTIFS(FSD_Mockup_Log!$C$3:$C$500, B{r}, FSD_Mockup_Log!$I$3:$I$500, "Đã chốt")'
        ws[f"H{r}"] = f"=IF(C{r}=0, 0, (F{r}+G{r})/C{r})"

        for c_char in ("A", "B", "C", "D", "E", "F", "G", "H"):
            cell = ws[f"{c_char}{r}"]
            cell.font = _FONT_DATA
            cell.border = _BORDER_THIN
            cell.fill = _FILL_ZEBRA if idx % 2 == 0 else _FILL_WHITE
            cell.alignment = _ALIGN_LEFT if c_char == "B" else _ALIGN_CENTER
        ws[f"H{r}"].number_format = "0.0%"
        ws.row_dimensions[r].height = 22

    total_r = start_r + len(modules)
    ws[f"A{total_r}"] = ""
    ws[f"B{total_r}"] = "TỔNG CỘNG"
    for c_char in ("C", "D", "E", "F", "G"):
        ws[f"{c_char}{total_r}"] = f"=SUM({c_char}{start_r}:{c_char}{total_r - 1})"
    ws[f"H{total_r}"] = f"=IF(C{total_r}=0, 0, (F{total_r}+G{total_r})/C{total_r})"

    for c_char in ("A", "B", "C", "D", "E", "F", "G", "H"):
        cell = ws[f"{c_char}{total_r}"]
        cell.font = _FONT_DATA_BOLD
        cell.border = _BORDER_TOTAL
        cell.fill = _FILL_SUBHEADER
        cell.alignment = _ALIGN_LEFT if c_char == "B" else _ALIGN_CENTER
    ws[f"H{total_r}"].number_format = "0.0%"
    ws.row_dimensions[total_r].height = 26
    apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=3)


class OfficeWorkTracker:
    """
    Unified Office Work Log & Daily Task Tracker.

    Operates seamlessly on both legacy `project_tracking.xlsx` / `task_tracking.xlsx`
    files and newly initialized Office workbooks.
    """

    def __init__(
        self,
        project_file: Path | str = DEFAULT_PROJECT_FILE,
        task_file: Path | str = DEFAULT_TASK_FILE,
    ) -> None:
        self.project_file = _resolve_tracker_workbook_path(project_file, DEFAULT_PROJECT_FILE)
        self.task_file = _resolve_tracker_workbook_path(task_file, DEFAULT_TASK_FILE)

    def init_project_tracking(self, force: bool = False) -> Dict[str, Any]:
        """Initialize the master work log workbook with Office IT sample records."""
        if self.project_file.exists() and not force:
            return {
                "ok": True,
                "created": False,
                "path": str(self.project_file),
                "message": "Workbook already exists (skipped overwrite).",
            }

        wb = openpyxl.Workbook()
        try:
            ws = wb.active
            ws.title = "FSD_Mockup_Log"
            ws.views.sheetView[0].showGridLines = True

            ws.merge_cells("A1:J1")
            ws["A1"] = "NHẬT KÝ THEO DÕI CÔNG VIỆC VĂN PHÒNG & XỬ LÝ TÀI LIỆU"
            ws["A1"].font = _FONT_TITLE
            ws["A1"].fill = _FILL_NAVY
            ws["A1"].alignment = _ALIGN_CENTER
            ws.row_dimensions[1].height = 36

            ws.row_dimensions[2].height = 30
            for idx, (label, width) in enumerate(_LOG_HEADERS, start=1):
                col_l = get_column_letter(idx)
                cell = ws[f"{col_l}2"]
                cell.value = label
                cell.font = _FONT_HDR
                cell.fill = _FILL_NAVY
                cell.border = _BORDER_HEADER
                cell.alignment = _ALIGN_WRAP_CENTER
                ws.column_dimensions[col_l].width = width

            ws.freeze_panes = "A3"
            ws.auto_filter.ref = "A2:J2"

            today_str = datetime.date.today().strftime("%d/%m/%Y")
            sample_rows = [
                (
                    1,
                    today_str,
                    "Kế toán - Tài chính",
                    "FIN-PAY-01",
                    "Bảng lương Tổng hợp Tháng 11",
                    "Tạo mới",
                    "Chuẩn hóa công thức SUMIFS theo phòng ban, bảo toàn mã NV/CCCD dạng text '@'.",
                    "Xuất báo cáo tổng hợp DOCX + chèn biểu đồ cột chi phí lương.",
                    "Đã duyệt",
                    "Khởi tạo mẫu chuẩn Office Suite",
                ),
                (
                    2,
                    today_str,
                    "Hành chính - Nhân sự",
                    "ADM-DOC-02",
                    "Công văn Triển khai Quy trình Số",
                    "Bổ sung",
                    "Áp dụng thể thức Nghị định 30/2020/NĐ-CP và chèn dấu giáp lai PDF tự động.",
                    "Trộn thư hàng loạt từ danh sách nhân sự Excel sang DOCX.",
                    "Chờ Review",
                    "Đang kiểm tra in thử PDF/A",
                ),
            ]
            for r_idx, row_data in enumerate(sample_rows, start=3):
                _write_log_row(ws, r_idx, row_data)

            apply_worksheet_print_setup(ws, orientation="landscape", print_title_header_row=2)

            ws_overview = wb.create_sheet(title="Module_Overview")
            _build_overview_sheet(ws_overview)

            self.project_file.parent.mkdir(parents=True, exist_ok=True)
            wb.save(str(self.project_file))
        finally:
            wb.close()
        safe_populate_cached_values(str(self.project_file))
        return {
            "ok": True,
            "created": True,
            "path": str(self.project_file),
            "message": f"Initialized workbook with {len(sample_rows)} Office sample records.",
        }

    def init_monthly_tracking(
        self,
        year: int,
        month: int,
        *,
        force: bool = False,
        include_project_v2: bool = True,
    ) -> Dict[str, Any]:
        """Initialize Tracking v2 monthly workbook (`Tổng hợp`, `Master_Tasks`, `Issue_Bug_Log`, daily tabs)."""
        created_task = False
        created_project = False

        if not self.task_file.exists() or force:
            build_monthly_task_workbook(self.task_file, year=year, month=month)
            created_task = True

        if include_project_v2 and (not self.project_file.exists() or force):
            build_project_tracking_v2_workbook(self.project_file)
            created_project = True

        return {
            "ok": True,
            "created": created_task or created_project,
            "created_task": created_task,
            "created_project": created_project,
            "year": year,
            "month": month,
            "task_file": str(self.task_file),
            "project_file": str(self.project_file),
            "message": (
                f"Initialized Tracking v2 monthly workbooks for {month:02d}/{year}."
                if (created_task or created_project)
                else "Tracking v2 workbooks already exist (skipped overwrite)."
            ),
        }

    def add_task(
        self,
        module: str,
        feature_code: str,
        name: str,
        deadline: Optional[str] = None,
        notes: str = "",
        work_type: Optional[str] = None,
        task_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Add a unique task into `Master_Tasks` of a Tracking v2 workbook."""
        return add_master_task(
            self.task_file,
            module=module,
            feature_code=feature_code,
            name=name,
            deadline=deadline,
            notes=notes,
            work_type=work_type,
            task_id=task_id,
        )

    def list_tasks(
        self,
        module_filter: Optional[str] = None,
        status_filter: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        """List tasks from `Master_Tasks`."""
        return list_master_tasks(
            self.task_file,
            module_filter=module_filter,
            status_filter=status_filter,
        )

    def add_issue(
        self,
        feature_code: str = "",
        description: str = "",
        issue_type: str = "Bug QA",
        severity: str = "Medium",
        found_date: Optional[str] = None,
        status: str = "Mở",
        notes: str = "",
        issue_id: Optional[str] = None,
        task_id: str = "",
    ) -> Dict[str, Any]:
        """Add a QA bug or open question into `Issue_Bug_Log`."""
        return add_issue_entry(
            self.task_file,
            feature_code=feature_code,
            issue_type=issue_type,
            severity=severity,
            description=description,
            found_date=found_date,
            status=status,
            notes=notes,
            issue_id=issue_id,
            task_id=task_id,
        )

    def update_issue(
        self,
        issue_id: str,
        status: Optional[str] = None,
        severity: Optional[str] = None,
        notes: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Update an existing `Issue_ID` in `Issue_Bug_Log`."""
        return update_issue_entry(
            self.task_file,
            issue_id=issue_id,
            status=status,
            severity=severity,
            notes=notes,
        )

    def list_issues(
        self,
        feature_code_filter: Optional[str] = None,
        severity_filter: Optional[str] = None,
        status_filter: Optional[str] = None,
        task_id_filter: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        """List issues/open questions from `Issue_Bug_Log`."""
        return list_issue_entries(
            self.task_file,
            feature_code_filter=feature_code_filter,
            severity_filter=severity_filter,
            status_filter=status_filter,
            task_id_filter=task_id_filter,
        )

    def log_daily_task(
        self,
        date_str: str,
        name: str = "",
        status: str = "Đang thực hiện",
        notes: str = "",
        *,
        module: str = "",
        feature_code: str = "",
        task_id: str = "",
        work_type: str = "",
    ) -> Dict[str, Any]:
        """Upsert a progress entry into a v2 daily tab (`dd-mm`)."""
        day_month = "-".join(date_str.split("/")[:2]) if "/" in date_str else date_str[:5]
        row_idx = log_v2_daily_task(
            self.task_file,
            sheet_name=day_month,
            name=name,
            status=status,
            notes=notes,
            module=module,
            feature_code=feature_code,
            task_id=task_id,
            work_type=work_type,
        )
        return {
            "ok": True,
            "sheet": day_month,
            "row": row_idx,
            "feature_code": feature_code.strip(),
            "name": name.strip(),
            "status": status.strip(),
            "path": str(self.task_file),
        }

    def add_entry(
        self,
        module: str,
        code: str,
        name: str,
        change_type: str,
        rules: str,
        ui: str = "",
        status: str = "Đang soạn thảo",
        notes: str = "",
        date_str: Optional[str] = None,
        task_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Append a new tracked work record to `FSD_Mockup_Log` with next STT."""
        if not self.project_file.exists():
            self.init_project_tracking(force=False)

        wb = openpyxl.load_workbook(str(self.project_file))
        try:
            ws = _resolve_target_sheet(wb)

            last_stt = 0
            max_row = ws.max_row or 2
            for r in range(3, max_row + 1):
                v = ws.cell(r, 1).value
                if v is not None and str(v).strip().isdigit():
                    last_stt = max(last_stt, int(str(v).strip()))
                elif ws.cell(r, 4).value is not None or ws.cell(r, 5).value is not None:
                    last_stt += 1

            next_stt = last_stt + 1
            target_row = max(3, max_row + 1)
            actual_date = (date_str or "").strip() or datetime.date.today().strftime("%d/%m/%Y")

            row_tuple = (
                next_stt,
                actual_date,
                module.strip(),
                code.strip(),
                name.strip(),
                change_type.strip(),
                rules.strip(),
                ui.strip(),
                status.strip(),
                notes.strip(),
            )
            _write_log_row(ws, target_row, row_tuple)
            if task_id and str(ws.cell(2, 11).value or "").strip():
                c_tid = ws.cell(target_row, 11, value=sanitize_xml_string(task_id.strip()))
                c_tid.font = _FONT_CODE
                c_tid.alignment = _ALIGN_WRAP_CENTER
                c_tid.border = _BORDER_THIN
                c_tid.fill = _FILL_ZEBRA if target_row % 2 == 0 else _FILL_WHITE
                c_tid.number_format = "@"
            wb.save(str(self.project_file))
        finally:
            wb.close()
        safe_populate_cached_values(str(self.project_file))

        return {
            "ok": True,
            "stt": next_stt,
            "row": target_row,
            "code": code.strip(),
            "name": name.strip(),
            "date": actual_date,
            "path": str(self.project_file),
        }

    def _find_entry_row(
        self,
        ws: Worksheet,
        row: Optional[int] = None,
        code: Optional[str] = None,
    ) -> int:
        """Locate target entry row by explicit 1-based Excel row index or work code."""
        max_row = ws.max_row or 2
        if row is not None and row >= 3:
            if row <= max_row and any(
                ws.cell(row, col).value is not None and str(ws.cell(row, col).value).strip() != ""
                for col in (4, 5, 7)
            ):
                return row
            raise ValueError(f"Không tìm thấy dòng nhật ký hợp lệ tại hàng {row}.")

        if code and code.strip():
            needle = code.strip().lower()
            for r in range(3, max_row + 1):
                val = str(ws.cell(r, 4).value or "").strip().lower()
                if val == needle:
                    return r
            raise ValueError(f"Không tìm thấy đầu việc với mã '{code}'.")

        raise ValueError("Cần cung cấp số hàng ('row') hoặc mã đầu việc ('code').")

    def update_entry(
        self,
        row: Optional[int] = None,
        code: Optional[str] = None,
        module: Optional[str] = None,
        new_code: Optional[str] = None,
        name: Optional[str] = None,
        change_type: Optional[str] = None,
        rules: Optional[str] = None,
        ui: Optional[str] = None,
        status: Optional[str] = None,
        notes: Optional[str] = None,
        date_str: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Update an existing tracked work entry in `project_tracking.xlsx`."""
        if not self.project_file.exists():
            raise FileNotFoundError(f"Project tracking workbook not found: {self.project_file}")

        wb = openpyxl.load_workbook(str(self.project_file))
        try:
            ws = _resolve_target_sheet(wb)
            target_row = self._find_entry_row(ws, row=row, code=code)

            current_stt = ws.cell(target_row, 1).value
            cur_date = ws.cell(target_row, 2).value
            if isinstance(cur_date, (datetime.date, datetime.datetime)):
                cur_date_str = cur_date.strftime("%d/%m/%Y")
            else:
                cur_date_str = str(cur_date or "")

            updated_tuple = (
                current_stt,
                date_str.strip() if date_str is not None and date_str.strip() else cur_date_str,
                module.strip() if module is not None else str(ws.cell(target_row, 3).value or ""),
                new_code.strip() if new_code is not None and new_code.strip() else str(ws.cell(target_row, 4).value or ""),
                name.strip() if name is not None else str(ws.cell(target_row, 5).value or ""),
                change_type.strip() if change_type is not None else str(ws.cell(target_row, 6).value or ""),
                rules.strip() if rules is not None else str(ws.cell(target_row, 7).value or ""),
                ui.strip() if ui is not None else str(ws.cell(target_row, 8).value or ""),
                status.strip() if status is not None else str(ws.cell(target_row, 9).value or ""),
                notes.strip() if notes is not None else str(ws.cell(target_row, 10).value or ""),
            )
            _write_log_row(ws, target_row, updated_tuple)
            wb.save(str(self.project_file))
        finally:
            wb.close()
        safe_populate_cached_values(str(self.project_file))

        return {
            "ok": True,
            "row": target_row,
            "stt": current_stt,
            "code": updated_tuple[3],
            "name": updated_tuple[4],
            "status": updated_tuple[8],
            "path": str(self.project_file),
        }

    def delete_entry(
        self,
        row: Optional[int] = None,
        code: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Delete an existing entry from `project_tracking.xlsx` and renumber STT sequentially."""
        if not self.project_file.exists():
            raise FileNotFoundError(f"Project tracking workbook not found: {self.project_file}")

        wb = openpyxl.load_workbook(str(self.project_file))
        try:
            ws = _resolve_target_sheet(wb)
            target_row = self._find_entry_row(ws, row=row, code=code)
            deleted_code = str(ws.cell(target_row, 4).value or "")
            deleted_name = str(ws.cell(target_row, 5).value or "")

            ws.delete_rows(target_row, 1)

            # Renumber STT column sequentially from row 3 onward
            seq = 1
            for r in range(3, (ws.max_row or 2) + 1):
                if any(ws.cell(r, col).value is not None and str(ws.cell(r, col).value).strip() != "" for col in (4, 5, 7)):
                    ws.cell(r, 1, value=seq)
                    seq += 1

            wb.save(str(self.project_file))
        finally:
            wb.close()
        safe_populate_cached_values(str(self.project_file))

        return {
            "ok": True,
            "deleted_row": target_row,
            "deleted_code": deleted_code,
            "deleted_name": deleted_name,
            "remaining_entries": seq - 1,
            "path": str(self.project_file),
        }

    def list_entries(
        self,
        date_filter: Optional[str] = None,
        module_filter: Optional[str] = None,
        status_filter: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        """Read work log records with optional date/module/status filtering."""
        if not self.project_file.exists():
            return []

        wb = openpyxl.load_workbook(str(self.project_file), data_only=True)
        try:
            ws = _resolve_target_sheet(wb)
            records: List[Dict[str, Any]] = []

            for r in range(3, (ws.max_row or 2) + 1):
                stt = ws.cell(r, 1).value
                dt_val = ws.cell(r, 2).value
                mod = ws.cell(r, 3).value
                code = ws.cell(r, 4).value
                name = ws.cell(r, 5).value
                c_type = ws.cell(r, 6).value
                rules = ws.cell(r, 7).value
                ui = ws.cell(r, 8).value
                status = ws.cell(r, 9).value
                notes = ws.cell(r, 10).value

                if not any(v is not None and str(v).strip() != "" for v in (code, name, rules)):
                    continue

                if isinstance(dt_val, (datetime.date, datetime.datetime)):
                    dt_str = dt_val.strftime("%d/%m/%Y")
                else:
                    dt_str = str(dt_val or "").strip()

                if date_filter and date_filter.strip() != dt_str:
                    continue
                if module_filter and module_filter.strip().lower() not in str(mod or "").lower():
                    continue
                if status_filter and status_filter.strip().lower() != str(status or "").strip().lower():
                    continue

                task_id_val = ws.cell(r, 11).value if (ws.max_column or 10) >= 11 else None
                records.append(
                    {
                        "row": r,
                        "stt": stt,
                        "date": dt_str,
                        "module": str(mod or ""),
                        "code": str(code or ""),
                        "name": str(name or ""),
                        "type": str(c_type or ""),
                        "rules": str(rules or ""),
                        "ui": str(ui or ""),
                        "status": str(status or ""),
                        "notes": str(notes or ""),
                        "task_id": str(task_id_val or "").strip(),
                    }
                )
            return records
        finally:
            wb.close()

    def sync_daily_report(
        self,
        date_str: Optional[str] = None,
        apply_to_task_tracking: bool = False,
    ) -> Dict[str, Any]:
        """Synthesize daily task summary and optionally inject rows into task_tracking.xlsx."""
        target_date = (date_str or "").strip() or datetime.date.today().strftime("%d/%m/%Y")
        entries = self.list_entries(date_filter=target_date)

        # Build concise task items
        generated_tasks: List[Dict[str, str]] = []
        for idx, item in enumerate(entries, start=1):
            action_verb = "Xử lý"
            if item["type"] == "Tạo mới":
                action_verb = "Tạo mới & hoàn thiện"
            elif item["type"] == "Bổ sung":
                action_verb = "Bổ sung nội dung"
            elif item["type"] == "Chỉnh sửa":
                action_verb = "Cập nhật & chỉnh sửa"
            elif item["type"] == "Hủy bỏ":
                action_verb = "Rà soát đóng"

            summary_desc = f"{action_verb} [{item['code']}] {item['name']}".strip()
            task_status = "Done" if item["status"] in ("Đã duyệt", "Đã chốt") else "In Progress"
            generated_tasks.append(
                {
                    "stt": str(idx),
                    "module": item["module"] or "General",
                    "description": summary_desc,
                    "status": task_status,
                    "notes": item["notes"] or item["rules"][:120],
                }
            )

        injected = False
        injected_v2 = False
        target_sheet = None
        if apply_to_task_tracking and generated_tasks:
            if not self.task_file.exists():
                raise FileNotFoundError(f"Task tracking workbook not found: {self.task_file}")
            day_month = "-".join(target_date.split("/")[:2]) if "/" in target_date else target_date[:5]
            wb_task = openpyxl.load_workbook(str(self.task_file))
            try:
                if day_month not in wb_task.sheetnames:
                    raise ValueError(
                        f"Daily sheet '{day_month}' not found in {self.task_file.name}. "
                        f"Available: {wb_task.sheetnames}"
                    )
                target_sheet = day_month
                ws_t = wb_task[day_month]

                if is_v2_task_workbook(wb_task) and is_v2_daily_sheet(ws_t):
                    injected_v2 = True
                    ws_master = wb_task["Master_Tasks"]
                    day_sheets = _list_day_sheets_chronological(wb_task)
                    existing_keys = set()
                    for mr in range(3, 201):
                        mf_code = str(ws_master.cell(mr, 3).value or "").strip().lower()
                        m_name = str(ws_master.cell(mr, 4).value or "").strip().lower()
                        if m_name:
                            existing_keys.add((mf_code, m_name))

                    status_map = {
                        "Đã duyệt": "Hoàn thành",
                        "Đã chốt": "Hoàn thành",
                        "Chờ Review": "Chờ Review / Chờ Dev",
                        "Đang soạn thảo": "Đang thực hiện",
                    }
                    for raw_entry, task_item in zip(entries, generated_tasks):
                        feat_val = sanitize_xml_string(str(raw_entry.get("code") or "").strip())
                        mod_val = sanitize_xml_string(str(raw_entry.get("module") or "HRM").strip())
                        raw_name = sanitize_xml_string(str(raw_entry.get("name") or task_item["description"]).strip())
                        comp_key = (feat_val.lower(), raw_name.lower())
                        if comp_key not in existing_keys:
                            m_row = _find_first_blank_row(ws_master, key_col=4, start_row=3, limit_row=200)
                            ws_master.cell(m_row, 1, value=m_row - 2)
                            ws_master.cell(m_row, 2, value=mod_val)
                            ws_master.cell(m_row, 3, value=feat_val or None)
                            ws_master.cell(m_row, 4, value=raw_name)
                            if not str(ws_master.cell(m_row, 6).value or "").startswith("="):
                                ws_master.cell(m_row, 6, value=_build_latest_status_formula(m_row, day_sheets))
                            existing_keys.add(comp_key)

                        v2_status = status_map.get(raw_entry.get("status", ""), "Đang thực hiện")
                        task_item["status"] = v2_status

                        # Upsert into daily v2 sheet (`B=Phân hệ, C=Mã tính năng, D=Tên đầu việc, E=Trạng thái, F=Ghi chú`)
                        d_row: Optional[int] = None
                        first_blank: Optional[int] = None
                        for dr in range(3, 23):
                            cur_feat = str(ws_t.cell(dr, 3).value or "").strip().lower()
                            cur_name = str(ws_t.cell(dr, 4).value or "").strip().lower()
                            if cur_name and cur_name == raw_name.lower() and (not feat_val or cur_feat == feat_val.lower()):
                                d_row = dr
                                break
                            if not cur_name and first_blank is None:
                                first_blank = dr
                        if d_row is None and first_blank is not None:
                            d_row = first_blank
                        if d_row is not None:
                            ws_t.cell(d_row, 2, value=mod_val)
                            ws_t.cell(d_row, 3, value=feat_val or None)
                            ws_t.cell(d_row, 4, value=raw_name)
                            ws_t.cell(d_row, 5, value=v2_status)
                            ws_t.cell(d_row, 6, value=sanitize_xml_string(task_item["notes"]))
                            ws_t.cell(d_row, 14, value=_daily_composite_key_formula(d_row))

                    _apply_dynamic_heights_via_ast(wb_task)
                    wb_task.save(str(self.task_file))
                    injected = True
                else:
                    insert_r = 3
                    while insert_r <= (ws_t.max_row or 3) + 1:
                        c_val = ws_t.cell(insert_r, 3).value
                        if c_val is None or str(c_val).strip() == "":
                            break
                        insert_r += 1

                    for item in generated_tasks:
                        ws_t.cell(insert_r, 1, value=insert_r - 2)
                        ws_t.cell(insert_r, 2, value=item["module"])
                        ws_t.cell(insert_r, 3, value=item["description"])
                        ws_t.cell(insert_r, 4, value=item["status"])
                        ws_t.cell(insert_r, 5, value=item["notes"])
                        for col_i in range(1, 6):
                            c = ws_t.cell(insert_r, col_i)
                            c.font = _FONT_DATA
                            c.border = _BORDER_THIN
                            c.alignment = _ALIGN_WRAP_LEFT if col_i in (3, 5) else _ALIGN_WRAP_CENTER
                        ws_t.row_dimensions[insert_r].height = 24
                        insert_r += 1

                    wb_task.save(str(self.task_file))
                    injected = True
            finally:
                wb_task.close()

            if injected and injected_v2:
                safe_populate_cached_values(str(self.task_file))

        return {
            "ok": True,
            "date": target_date,
            "entries_matched": len(entries),
            "tasks": generated_tasks,
            "injected_to_task_file": injected,
            "task_file": str(self.task_file),
            "target_sheet": target_sheet,
        }

    def inspect_workbooks(self) -> Dict[str, Any]:
        """Return lightweight status metadata of both tracking workbooks for the UI."""
        entries = self.list_entries()
        status_counts: Dict[str, int] = {}
        for item in entries:
            st = item["status"] or "Khác"
            status_counts[st] = status_counts.get(st, 0) + 1

        task_sheets: List[str] = []
        v2_mode = False
        master_tasks: List[Dict[str, Any]] = []
        issues: List[Dict[str, Any]] = []
        master_status_counts: Dict[str, int] = {}
        overdue_count = 0
        open_issues_count = 0

        if self.task_file.exists():
            wb_t = openpyxl.load_workbook(str(self.task_file), read_only=True)
            try:
                task_sheets = list(wb_t.sheetnames)
                v2_mode = "Master_Tasks" in task_sheets and "Tổng hợp" in task_sheets
            finally:
                wb_t.close()

        if v2_mode:
            master_tasks = self.list_tasks()
            issues = self.list_issues()
            today_d = datetime.date.today()
            for t in master_tasks:
                st = t["status"] or "Chưa bắt đầu"
                master_status_counts[st] = master_status_counts.get(st, 0) + 1
                dl_txt = t.get("deadline", "")
                if dl_txt and st != "Hoàn thành":
                    try:
                        dl_d = datetime.datetime.strptime(dl_txt, "%d/%m/%Y").date()
                        if dl_d < today_d:
                            overdue_count += 1
                    except ValueError:
                        pass
            open_issues_count = sum(1 for iss in issues if iss.get("status") != "Đã đóng")

        return {
            "ok": True,
            "project_file": str(self.project_file),
            "project_exists": self.project_file.exists(),
            "total_entries": len(entries),
            "status_counts": status_counts,
            "recent_entries": entries[-15:][::-1],
            "task_file": str(self.task_file),
            "task_exists": self.task_file.exists(),
            "task_sheets": task_sheets,
            "is_v2": v2_mode,
            "master_tasks_count": len(master_tasks),
            "master_status_counts": master_status_counts,
            "overdue_count": overdue_count,
            "open_issues_count": open_issues_count,
            "master_tasks": master_tasks,
            "issues": issues,
        }

