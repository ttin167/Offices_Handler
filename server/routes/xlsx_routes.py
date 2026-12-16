# -*- coding: utf-8 -*-
"""
server.routes.xlsx_routes — Pure Office Excel Power Suite & Tracker REST API Endpoints.
"""

from __future__ import annotations

from typing import Any, List, Optional

from .base import (
    build_output_filepath,
    download_url_for,
    read_json_body,
    resolve_workspace_file,
    router,
    send_error,
    send_json,
)


def _split_col_list(raw: Any) -> List[str]:
    """Normalize either a comma-separated string or list of strings into a clean list."""
    if not raw:
        return []
    if isinstance(raw, str):
        return [item.strip() for item in raw.split(",") if item.strip()]
    if isinstance(raw, (list, tuple)):
        return [str(item).strip() for item in raw if str(item).strip()]
    return []


def _resolve_required_input(body: dict, keys: tuple[str, ...] = ("file_path", "filepath", "filename", "input_path")) -> Optional[str]:
    """Extract and sandbox-resolve the first matching input file field from body."""
    for key in keys:
        val = body.get(key)
        if val:
            resolved = resolve_workspace_file(str(val))
            if resolved:
                return resolved
    return None


@router.post("/api/xlsx/inspect-schema")
def handle_xlsx_inspect_schema(handler: Any) -> None:
    """Fast read-only inspection returning sheet names and detected column headers per sheet."""
    try:
        import csv
        import os
        import openpyxl

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp bảng tính hợp lệ.", status=400)
            return

        ext = os.path.splitext(src)[1].lower()
        if ext == ".csv":
            headers: List[str] = []
            row_cnt = 0
            with open(src, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
                reader = csv.reader(f)
                for idx, row in enumerate(reader):
                    if idx == 0:
                        headers = [str(c).strip() for c in row if str(c).strip()]
                    else:
                        row_cnt += 1
            send_json(
                handler,
                {
                    "success": True,
                    "filename": os.path.basename(src),
                    "sheets": ["CSV"],
                    "active_sheet": "CSV",
                    "columns_by_sheet": {"CSV": headers},
                    "row_counts": {"CSV": row_cnt},
                },
            )
            return

        # Support legacy .xls, binary .xlsb, or password-protected workbooks using isolated temp directory
        import tempfile

        target_xlsx = src
        open_pwd = str(body.get("password") or "")
        with tempfile.TemporaryDirectory(prefix="xlsx_inspect_", ignore_cleanup_errors=True) as tmp_dir:
            if ext == ".xls":
                try:
                    from core.converter.pdf_renderer import convert_xls_to_xlsx

                    tmp_xlsx = os.path.join(tmp_dir, f"inspect_{os.path.splitext(os.path.basename(src))[0]}.xlsx")
                    target_xlsx = convert_xls_to_xlsx(src, tmp_xlsx)
                except Exception as conv_exc:
                    send_error(handler, f"Không thể chuyển đổi tệp .xls để đọc cấu trúc: {conv_exc}", status=400)
                    return
            elif ext == ".xlsb":
                try:
                    from core.xlsx.advanced_formats import convert_xlsb_to_xlsx

                    tmp_xlsx = os.path.join(tmp_dir, f"inspect_{os.path.splitext(os.path.basename(src))[0]}.xlsx")
                    target_xlsx = convert_xlsb_to_xlsx(src, tmp_xlsx)
                except Exception as conv_exc:
                    send_error(handler, f"Không thể chuyển đổi tệp .xlsb để đọc cấu trúc: {conv_exc}", status=400)
                    return

            if open_pwd:
                try:
                    from core.xlsx.advanced_formats import unlock_encrypted_xlsx

                    tmp_dec = os.path.join(tmp_dir, f"inspect_dec_{os.path.splitext(os.path.basename(src))[0]}.xlsx")
                    dec_res = unlock_encrypted_xlsx(target_xlsx, open_pwd, output_path=tmp_dec)
                    target_xlsx = dec_res.get("output_path") or tmp_dec
                except Exception as unlock_exc:
                    send_error(handler, f"Không thể mở file Excel mã hóa: {unlock_exc}", status=400)
                    return

            wb = openpyxl.load_workbook(target_xlsx, read_only=True, data_only=True)
            try:
                sheets = list(wb.sheetnames)
                columns_by_sheet: dict[str, List[str]] = {}
                row_counts: dict[str, int] = {}

                for sname in sheets:
                    ws = wb[sname]
                    detected_cols: List[str] = []
                    fallback_cols: List[str] = []
                    for row in ws.iter_rows(min_row=1, max_row=15, values_only=True):
                        if not row:
                            continue
                        cleaned = [str(c).strip() for c in row if c is not None and str(c).strip() != ""]
                        if len(cleaned) >= 2:
                            seen: set[str] = set()
                            for c in cleaned:
                                if c not in seen:
                                    seen.add(c)
                                    detected_cols.append(c)
                            break
                        if len(cleaned) == 1 and not fallback_cols:
                            fallback_cols = cleaned

                    columns_by_sheet[sname] = detected_cols or fallback_cols
                    try:
                        row_counts[sname] = int(ws.max_row or 0)
                    except Exception:
                        row_counts[sname] = 0

                send_json(
                    handler,
                    {
                        "success": True,
                        "filename": os.path.basename(src),
                        "sheets": sheets,
                        "active_sheet": sheets[0] if sheets else "",
                        "columns_by_sheet": columns_by_sheet,
                        "row_counts": row_counts,
                    },
                )
            finally:
                wb.close()
    except Exception as exc:
        send_error(handler, f"Lỗi đọc cấu trúc cột Excel: {exc}", status=500)


@router.post("/api/xlsx/power-clean")
def handle_xlsx_power_clean(handler: Any) -> None:
    """Standardize spaces, VN dates, phone/CCCD '@' text formats, and remove duplicates."""
    try:
        from core.xlsx.power_tools import clean_and_standardize_workbook

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        out_name, out_path = build_output_filepath(src, "cleaned", ext=".xlsx")
        dedup_cols = _split_col_list(body.get("dedup_columns")) or None
        res = clean_and_standardize_workbook(
            input_path=src,
            output_path=out_path,
            sheet_name=body.get("sheet_name") or None,
            dedup_columns=dedup_cols,
            normalize_dates=bool(body.get("normalize_dates", True)),
            normalize_phones_and_ids=bool(body.get("normalize_phones_and_ids", True)),
            trim_whitespace=bool(body.get("trim_whitespace", True)),
            case_mode=str(body.get("case_mode", "preserve")),
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi chuẩn hóa dữ liệu Excel: {exc}", status=500)


@router.post("/api/xlsx/transform-columns")
def handle_xlsx_transform_columns(handler: Any) -> None:
    """Split Vietnamese full names, split by delimiter, or merge multiple columns."""
    try:
        from core.xlsx.power_tools import transform_workbook_columns

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        mode = str(body.get("mode", "split_vn_fullname")).strip()
        src_cols = _split_col_list(body.get("source_columns") or body.get("source_column"))
        if not src_cols:
            send_error(handler, "Thiếu danh sách cột nguồn (`source_columns`).", status=400)
            return

        target_cols = _split_col_list(body.get("target_columns")) or None
        out_name, out_path = build_output_filepath(src, f"cols_{mode}", ext=".xlsx")
        res = transform_workbook_columns(
            input_path=src,
            mode=mode,
            source_columns=src_cols,
            output_path=out_path,
            sheet_name=body.get("sheet_name") or None,
            delimiter=str(body.get("delimiter", " ")),
            joiner=str(body.get("joiner", " ")),
            target_columns=target_cols,
            new_column_name=body.get("new_column_name") or None,
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi tách/gộp cột Excel: {exc}", status=500)


@router.post("/api/xlsx/pivot-chart")
def handle_xlsx_pivot_chart(handler: Any) -> None:
    """Generate a live Pivot_Summary sheet with embedded native Bar/Line/Pie chart."""
    try:
        from core.xlsx.power_tools import build_pivot_summary_and_chart

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        group_by = str(body.get("group_by_col", "")).strip()
        if not group_by:
            send_error(handler, "Thiếu cột phân nhóm Pivot (`group_by_col`).", status=400)
            return

        val_cols = _split_col_list(body.get("value_cols")) or None
        out_name, out_path = build_output_filepath(src, "pivot_chart", ext=".xlsx")
        res = build_pivot_summary_and_chart(
            input_path=src,
            group_by_col=group_by,
            value_cols=val_cols,
            agg_func=str(body.get("agg_func", "SUM")),
            chart_type=str(body.get("chart_type", "bar")),
            output_path=out_path,
            source_sheet=body.get("source_sheet") or None,
            summary_sheet_name=str(body.get("summary_sheet_name", "Pivot_Summary")),
            pivot_mode=str(body.get("pivot_mode", "formula")),
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "output_path": out_path,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi tạo Pivot & Biểu đồ: {exc}", status=500)


@router.post("/api/xlsx/unlock")
def handle_xlsx_unlock(handler: Any) -> None:
    """Decrypt a password-protected Excel file (.xlsx/.xlsm/.xls/.xlsb) into a clean .xlsx."""
    try:
        from core.xlsx.advanced_formats import unlock_encrypted_xlsx

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        password = str(body.get("password") or "")
        if not password:
            send_error(handler, "Thiếu mật khẩu mở khóa tệp Excel (`password`).", status=400)
            return

        out_name, out_path = build_output_filepath(src, "unlocked", ext=".xlsx")
        res = unlock_encrypted_xlsx(src, password=password, output_path=out_path)
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "output_path": res.get("output_path", out_path),
                "download_url": download_url_for(out_name),
                "stats": {"engine": res.get("engine", "excel_com"), "unlocked": True},
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi mở khóa file Excel mã hóa: {exc}", status=400)


@router.post("/api/xlsx/protect-open")
def handle_xlsx_protect_open(handler: Any) -> None:
    """Encrypt an Excel file with an open-file password via isolated Windows Excel COM."""
    try:
        from core.xlsx.advanced_formats import lock_xlsx_with_password

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        password = str(body.get("password") or "")
        if not password.strip():
            send_error(handler, "Mật khẩu khóa mở file không được để trống (`password`).", status=400)
            return

        out_name, out_path = build_output_filepath(src, "locked", ext=".xlsx")
        res = lock_xlsx_with_password(src, password=password, output_path=out_path)
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "output_path": res.get("output_path", out_path),
                "download_url": download_url_for(out_name),
                "stats": {"engine": res.get("engine", "excel_com"), "encrypted": True},
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi đặt mật khẩu mở file Excel: {exc}", status=500)


@router.post("/api/xlsx/xlookup-join")
def handle_xlsx_xlookup_join(handler: Any) -> None:
    """No-code XLOOKUP join between two sheets or two workbooks."""
    try:
        from core.xlsx.power_tools import xlookup_join_workbooks

        body = read_json_body(handler)
        left_src = _resolve_required_input(body, keys=("left_path", "file_path", "filepath"))
        if not left_src:
            send_error(handler, "Thiếu hoặc không tìm thấy bảng chính (`left_path`).", status=400)
            return

        right_raw = body.get("right_path")
        right_src = resolve_workspace_file(str(right_raw)) if right_raw else left_src
        if not right_src:
            send_error(handler, "Không tìm thấy bảng tra cứu (`right_path`).", status=400)
            return

        left_key = str(body.get("left_key", "")).strip()
        right_key = str(body.get("right_key", "")).strip() or left_key
        ret_cols = _split_col_list(body.get("return_cols"))
        if not left_key or not ret_cols:
            send_error(handler, "Thiếu khóa dò tìm (`left_key`) hoặc cột cần lấy (`return_cols`).", status=400)
            return

        out_name, out_path = build_output_filepath(left_src, "joined", ext=".xlsx")
        res = xlookup_join_workbooks(
            left_path=left_src,
            right_path=right_src,
            left_key=left_key,
            right_key=right_key,
            return_cols=ret_cols,
            output_path=out_path,
            left_sheet=body.get("left_sheet") or None,
            right_sheet=body.get("right_sheet") or None,
            not_found_value=str(body.get("not_found_value", "N/A")),
            formula_mode=str(body.get("formula_mode", "auto")),
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi nối bảng XLOOKUP Join: {exc}", status=500)


@router.post("/api/xlsx/split-by-column")
def handle_xlsx_split_by_column(handler: Any) -> None:
    """Split a master Excel sheet by unique column values into separate XLSX files (ZIP)."""
    try:
        from core.xlsx.power_tools import split_workbook_by_column

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn.", status=400)
            return

        split_col = str(body.get("split_col", "")).strip()
        if not split_col:
            send_error(handler, "Thiếu tên cột phân tách (`split_col`).", status=400)
            return

        out_name, out_path = build_output_filepath(src, "split", ext=".zip")
        res = split_workbook_by_column(
            input_path=src,
            split_col=split_col,
            output_path=out_path,
            sheet_name=body.get("sheet_name") or None,
            as_zip=True,
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi tách workbook theo cột: {exc}", status=500)


@router.post("/api/xlsx/diff")
def handle_xlsx_diff(handler: Any) -> None:
    """Visual cell-by-cell Excel Diff with Amber/Emerald/Rose highlighting and _Diff_Summary."""
    try:
        from core.xlsx.power_tools import diff_workbooks_visual

        body = read_json_body(handler)
        v1 = _resolve_required_input(body, keys=("v1_path", "file1_path"))
        v2 = _resolve_required_input(body, keys=("v2_path", "file2_path"))
        if not v1 or not v2:
            send_error(handler, "Cần cung cấp đầy đủ 2 tệp Excel v1 và v2 hợp lệ.", status=400)
            return

        out_name, out_path = build_output_filepath(v2, "diff", ext=".xlsx")
        sheets = _split_col_list(body.get("sheets")) or None
        res = diff_workbooks_visual(
            v1_path=v1,
            v2_path=v2,
            output_path=out_path,
            sheets=sheets,
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi đối chiếu Excel Diff: {exc}", status=500)


@router.post("/api/xlsx/eval")
def handle_xlsx_eval(handler: Any) -> None:
    """Evaluate Excel formulas offline via ASTFormulaEvaluator and cache <v> values."""
    try:
        from core.xlsx.formula_evaluator import ASTFormulaEvaluator

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel cần tính công thức.", status=400)
            return

        out_name, out_path = build_output_filepath(src, "evaluated", ext=".xlsx")
        final_path = ASTFormulaEvaluator.populate_cached_values(src, output_path=out_path)
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "output_path": final_path,
                "download_url": download_url_for(out_name),
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi tính toán công thức offline (AST Eval): {exc}", status=500)


def _resolve_tracker_from_body(body: Optional[dict] = None) -> Any:
    """Instantiate OfficeWorkTracker with sandbox-validated optional workbook filenames."""
    from pathlib import Path
    from core.xlsx.tracker import DEFAULT_PROJECT_FILE, DEFAULT_TASK_FILE, TRACKING_DIR, OfficeWorkTracker

    payload = body or {}

    def _safe_tracker_path(raw_val: Any, default_p: Path) -> Path:
        if not raw_val or not str(raw_val).strip():
            return default_p
        txt = str(raw_val).strip()
        if txt in ("project_tracking.xlsx", "task_tracking.xlsx"):
            return TRACKING_DIR / txt
        resolved = resolve_workspace_file(txt)
        if resolved:
            return Path(resolved)
        # Allow creating a new bare .xlsx inside TRACKING_DIR only (no directory separators / traversal)
        if "/" not in txt and "\\" not in txt and ".." not in txt and txt.lower().endswith(".xlsx"):
            return TRACKING_DIR / txt
        raise ValueError(f"Đường dẫn sổ theo dõi ngoài vùng sandbox hợp lệ: {txt}")

    p_file = _safe_tracker_path(payload.get("project_file"), DEFAULT_PROJECT_FILE)
    t_file = _safe_tracker_path(payload.get("task_file"), DEFAULT_TASK_FILE)
    return OfficeWorkTracker(project_file=p_file, task_file=t_file)


@router.get("/api/xlsx/tracker/inspect")
def handle_xlsx_tracker_inspect(handler: Any) -> None:
    """Inspect work tracking & daily task workbooks status and recent entries."""
    try:
        res = _resolve_tracker_from_body().inspect_workbooks()
        send_json(handler, {"success": True, **res})
    except Exception as exc:
        send_error(handler, f"Lỗi đọc sổ theo dõi công việc: {exc}", status=500)


@router.post("/api/xlsx/tracker/init")
def handle_xlsx_tracker_init(handler: Any) -> None:
    """Initialize fresh project_tracking.xlsx workbook if absent (or force overwrite)."""
    try:
        body = read_json_body(handler)
        res = _resolve_tracker_from_body(body).init_project_tracking(force=bool(body.get("force", False)))
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi khởi tạo sổ theo dõi: {exc}", status=500)


@router.post("/api/xlsx/tracker/init-month")
def handle_xlsx_tracker_init_month(handler: Any) -> None:
    """Initialize Tracking v2 monthly workbooks (Master_Tasks, Issue_Bug_Log, Daily tabs, Dashboard)."""
    try:
        import datetime

        body = read_json_body(handler)
        today = datetime.date.today()
        year = int(body.get("year") or today.year)
        month = int(body.get("month") or today.month)
        res = _resolve_tracker_from_body(body).init_monthly_tracking(
            year=year,
            month=month,
            force=bool(body.get("force", False)),
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi khởi tạo Tracking v2 theo tháng: {exc}", status=500)


@router.post("/api/xlsx/tracker/add")
def handle_xlsx_tracker_add(handler: Any) -> None:
    """Append a work record to project_tracking.xlsx."""
    try:
        body = read_json_body(handler)
        module = str(body.get("module", "")).strip()
        code = str(body.get("code", "")).strip()
        name = str(body.get("name", "")).strip()
        rules = str(body.get("rules", "")).strip()
        if not (module and code and name and rules):
            send_error(handler, "Cần nhập đủ Bộ phận (module), Mã (code), Tên việc (name) và Nội dung (rules).", status=400)
            return

        res = _resolve_tracker_from_body(body).add_entry(
            module=module,
            code=code,
            name=name,
            change_type=str(body.get("change_type", "Tạo mới")),
            rules=rules,
            ui=str(body.get("ui", "")),
            status=str(body.get("status", "Đang soạn thảo")),
            notes=str(body.get("notes", "")),
            date_str=body.get("date_str") or None,
            task_id=str(body.get("task_id") or "").strip() or None,
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi thêm dòng nhật ký: {exc}", status=500)


@router.post("/api/xlsx/tracker/task-add")
def handle_xlsx_tracker_task_add(handler: Any) -> None:
    """Append a unique task to `Master_Tasks` in Tracking v2 workbook."""
    try:
        body = read_json_body(handler)
        module = str(body.get("module", "")).strip() or "HRM"
        feature_code = str(body.get("feature_code") or body.get("code") or "").strip()
        name = str(body.get("name", "")).strip()
        if not (feature_code and name):
            send_error(handler, "Cần nhập đủ Mã tính năng (feature_code) và Tên đầu việc (name).", status=400)
            return

        res = _resolve_tracker_from_body(body).add_task(
            module=module,
            feature_code=feature_code,
            work_type=str(body.get("work_type") or "Nghiên cứu / FSD"),
            name=name,
            deadline=body.get("deadline") or None,
            notes=str(body.get("notes", "")),
            task_id=str(body.get("task_id") or "").strip() or None,
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi thêm Master Task: {exc}", status=500)


@router.post("/api/xlsx/tracker/log-daily")
def handle_xlsx_tracker_log_daily(handler: Any) -> None:
    """Upsert a linked Task_ID or ad-hoc progress row into a v2 daily sheet."""
    try:
        body = read_json_body(handler)
        date_str = str(body.get("date_str") or "").strip()
        task_id = str(body.get("task_id") or "").strip()
        name = str(body.get("name") or "").strip()
        status = str(body.get("status") or "").strip()
        if not (date_str and (task_id or name) and status):
            send_error(handler, "Cần nhập đủ Ngày (date_str), Trạng thái và Task_ID hoặc Tên đầu việc tự nhập (name).", status=400)
            return
        res = _resolve_tracker_from_body(body).log_daily_task(
            date_str=date_str,
            task_id=task_id,
            status=status,
            notes=str(body.get("notes", "")),
            module=str(body.get("module") or ""),
            feature_code=str(body.get("feature_code") or ""),
            name=name,
            work_type=str(body.get("work_type") or ""),
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi ghi nhận tiến độ ngày: {exc}", status=500)


@router.post("/api/xlsx/tracker/issue-add")
def handle_xlsx_tracker_issue_add(handler: Any) -> None:
    """Add a QA bug or open question to `Issue_Bug_Log`."""
    try:
        body = read_json_body(handler)
        task_id = str(body.get("task_id") or "").strip()
        description = str(body.get("description") or "").strip()
        if not (task_id and description):
            send_error(handler, "Cần nhập đủ Task_ID và Mô tả lỗi / Điểm cần chốt.", status=400)
            return
        res = _resolve_tracker_from_body(body).add_issue(
            task_id=task_id,
            description=description,
            feature_code=str(body.get("feature_code") or ""),
            issue_type=str(body.get("issue_type") or "Bug QA"),
            severity=str(body.get("severity") or "Medium"),
            found_date=body.get("found_date") or None,
            status=str(body.get("status") or "Mở"),
            notes=str(body.get("notes") or ""),
            issue_id=str(body.get("issue_id") or "").strip() or None,
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi thêm Issue/Bug: {exc}", status=500)


@router.post("/api/xlsx/tracker/issue-update")
def handle_xlsx_tracker_issue_update(handler: Any) -> None:
    """Update status/severity/notes of an existing `Issue_ID`."""
    try:
        body = read_json_body(handler)
        issue_id = str(body.get("issue_id") or "").strip()
        if not issue_id:
            send_error(handler, "Cần cung cấp Issue_ID.", status=400)
            return
        res = _resolve_tracker_from_body(body).update_issue(
            issue_id=issue_id,
            status=body.get("status"),
            severity=body.get("severity"),
            notes=body.get("notes"),
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi cập nhật Issue/Bug: {exc}", status=500)


@router.post("/api/xlsx/tracker/sync-daily")
def handle_xlsx_tracker_sync_daily(handler: Any) -> None:
    """Synthesize daily task summary and optionally inject into task_tracking.xlsx."""
    try:
        body = read_json_body(handler)
        res = _resolve_tracker_from_body(body).sync_daily_report(
            date_str=body.get("date_str") or None,
            apply_to_task_tracking=bool(body.get("apply_to_task_tracking", False)),
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi đồng bộ báo cáo ngày: {exc}", status=500)


@router.post("/api/xlsx/set-cell")
def handle_xlsx_set_cell(handler: Any) -> None:
    """Atomic Excel cell/formula write preserving styles and merged cells."""
    try:
        from core.xlsx.writer import UniversalExcelEngine
        from server.schema_validator import validate_endpoint_payload

        body = read_json_body(handler)
        val_err = validate_endpoint_payload("POST", "/api/xlsx/set-cell", body)
        if val_err:
            send_error(handler, val_err, status=400)
            return
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        coord_raw = body.get("coordinate") or body.get("cell")
        if not coord_raw:
            send_error(handler, "Thiếu tọa độ ô ('coordinate' hoặc 'cell', ví dụ: B5).", status=400)
            return

        coordinate = str(coord_raw).strip().upper()
        value = body.get("value")
        formula = body.get("formula")
        if formula is None and isinstance(value, str) and value.strip().startswith("="):
            formula = value.strip()
            value = None

        sheet_name = body.get("sheet_name") or None
        out_name, out_path = build_output_filepath(src, "cell_edited", ext=".xlsx")

        engine = UniversalExcelEngine(src)
        ws = engine.get_sheet(sheet_name) if sheet_name else (engine.wb.active or engine.wb.worksheets[0])
        engine.safe_set_cell(ws, coordinate, value=value, formula=formula)
        saved_path = engine.save(out_path)
        send_json(handler, {
            "success": True,
            "sheet": getattr(ws, "title", "Sheet"),
            "coordinate": coordinate,
            "filename": out_name,
            "output_path": saved_path,
            "download_url": download_url_for(out_name),
        })
    except Exception as exc:
        send_error(handler, f"Lỗi cập nhật ô Excel: {exc}", status=500)


@router.post("/api/xlsx/insert-rows")
def handle_xlsx_insert_rows(handler: Any) -> None:
    """Atomic Excel row insertion with prototype cloning and AST formula shifting."""
    try:
        from core.xlsx.writer import UniversalExcelEngine

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        start_row = int(body.get("start_row") or 0)
        count = int(body.get("count") or 1)
        if start_row < 1 or count < 1:
            send_error(handler, "'start_row' và 'count' phải >= 1.", status=400)
            return

        proto_raw = body.get("prototype_row")
        proto_row = int(proto_raw) if proto_raw not in (None, "", 0, "0") else None
        shift_formulas = bool(body.get("shift_formulas", True))

        engine = UniversalExcelEngine(src)
        sheet_name = body.get("sheet_name") or getattr(engine.wb.active, "title", engine.wb.sheetnames[0])
        created_rows = engine.expand_table_rows(
            sheet_name=sheet_name,
            start_row=start_row,
            count=count,
            prototype_row=proto_row,
            shift_formulas=shift_formulas,
        )
        out_name, out_path = build_output_filepath(src, "rows_inserted", ext=".xlsx")
        saved_path = engine.save(out_path)
        send_json(handler, {
            "success": True,
            "sheet": sheet_name,
            "start_row": start_row,
            "count": count,
            "created_rows": created_rows,
            "filename": out_name,
            "output_path": saved_path,
            "download_url": download_url_for(out_name),
        })
    except Exception as exc:
        send_error(handler, f"Lỗi chèn dòng Excel: {exc}", status=500)


@router.post("/api/xlsx/unmerge-fill")
def handle_xlsx_unmerge_fill(handler: Any) -> None:
    """Unmerge all merged cells and propagate top-left value + styles across each range."""
    try:
        from core.xlsx.office_ops import unmerge_and_fill_down

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        out_name, out_path = build_output_filepath(src, "unmerged", ext=".xlsx")
        res = unmerge_and_fill_down(
            input_path=src,
            output_path=out_path,
            sheet_name=body.get("sheet_name") or None,
            all_sheets=bool(body.get("all_sheets", False)),
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi tách ô gộp (Unmerge & Fill Down): {exc}", status=500)


@router.post("/api/xlsx/unpivot")
def handle_xlsx_unpivot(handler: Any) -> None:
    """Unpivot wide cross-tab worksheet columns into a vertical analysis table."""
    try:
        from core.xlsx.office_ops import unpivot_worksheet

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        id_columns = body.get("id_columns") or body.get("id_cols")
        if not id_columns:
            send_error(handler, "Thiếu danh sách cột định danh giữ nguyên ('id_columns').", status=400)
            return

        out_name, out_path = build_output_filepath(src, "unpivoted", ext=".xlsx")
        res = unpivot_worksheet(
            input_path=src,
            id_columns=id_columns,
            value_columns=body.get("value_columns") or body.get("value_cols") or None,
            attribute_name=str(body.get("attribute_name", "ThuocTinh")),
            value_name=str(body.get("value_name", "GiaTri")),
            drop_empty=bool(body.get("drop_empty", True)),
            output_path=out_path,
            sheet_name=body.get("sheet_name") or None,
            target_sheet_name=str(body.get("target_sheet_name", "Unpivoted_Data")),
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi xoay bảng dọc (Unpivot): {exc}", status=500)


@router.post("/api/xlsx/reconcile")
def handle_xlsx_reconcile(handler: Any) -> None:
    """Reconcile two Excel tables/workbooks by key and optional amount variance."""
    try:
        from core.xlsx.office_ops import reconcile_workbooks_by_key

        body = read_json_body(handler)
        left_raw = body.get("left_path") or body.get("file_path") or body.get("file_a")
        right_raw = body.get("right_path") or body.get("file_b") or left_raw
        left_path = resolve_workspace_file(str(left_raw)) if left_raw else None
        right_path = resolve_workspace_file(str(right_raw)) if right_raw else None
        if not left_path or not right_path:
            send_error(handler, "Cần chọn đủ 2 tệp Excel (hoặc 1 tệp với 2 sheet khác nhau) để đối soát.", status=400)
            return

        left_key = str(body.get("left_key") or body.get("key") or "").strip()
        if not left_key:
            send_error(handler, "Thiếu tên cột khóa đối soát ('left_key').", status=400)
            return

        out_name, out_path = build_output_filepath(left_path, "reconciled", ext=".xlsx")
        res = reconcile_workbooks_by_key(
            left_path=left_path,
            right_path=right_path,
            left_key=left_key,
            right_key=body.get("right_key") or None,
            left_amount_col=body.get("left_amount_col") or None,
            right_amount_col=body.get("right_amount_col") or None,
            left_sheet=body.get("left_sheet") or None,
            right_sheet=body.get("right_sheet") or None,
            tolerance=float(body.get("tolerance", 0.01)),
            output_path=out_path,
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi đối soát 2 bảng theo khóa: {exc}", status=500)


@router.post("/api/xlsx/vn-enrich")
def handle_xlsx_vn_enrich(handler: Any) -> None:
    """Append Vietnamese amount-in-words (VNĐ) or diacritic-stripped/slug column."""
    try:
        from core.xlsx.office_ops import enrich_vietnamese_columns

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        source_col = str(body.get("source_column") or body.get("column") or "").strip()
        if not source_col:
            send_error(handler, "Thiếu cột nguồn ('source_column').", status=400)
            return

        mode = str(body.get("mode", "amount_to_vn_words")).strip()
        out_name, out_path = build_output_filepath(src, f"vn_{mode}", ext=".xlsx")
        res = enrich_vietnamese_columns(
            input_path=src,
            mode=mode,
            source_column=source_col,
            target_column=body.get("target_column") or None,
            currency=str(body.get("currency", "đồng")),
            output_path=out_path,
            sheet_name=body.get("sheet_name") or None,
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi bổ sung cột tiếng Việt Excel: {exc}", status=500)


@router.post("/api/xlsx/sheet-ops")
def handle_xlsx_sheet_ops(handler: Any) -> None:
    """Merge multiple sheets in one workbook or split each sheet to an individual XLSX in ZIP."""
    try:
        from core.xlsx.office_ops import merge_or_split_sheets

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        mode = str(body.get("mode", "merge_all_sheets")).strip().lower()
        ext = ".zip" if mode == "split_each_sheet" else ".xlsx"
        suffix = "sheets_split" if mode == "split_each_sheet" else "sheets_merged"
        out_name, out_path = build_output_filepath(src, suffix, ext=ext)

        res = merge_or_split_sheets(
            input_path=src,
            mode=mode,
            sheet_names=body.get("sheet_names") or None,
            output_path=out_path,
            target_sheet_name=str(body.get("target_sheet_name", "Consolidated_All")),
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi gộp/tách sheet Excel: {exc}", status=500)


@router.post("/api/xlsx/finalize")
def handle_xlsx_finalize(handler: Any) -> None:
    """Clean blank rows/cols, paste values, strip comments, and protect/unprotect sheets."""
    try:
        from core.xlsx.office_ops import cleanup_and_finalize_workbook

        body = read_json_body(handler)
        src = _resolve_required_input(body)
        if not src:
            send_error(handler, "Thiếu hoặc không tìm thấy tệp Excel nguồn hợp lệ.", status=400)
            return

        out_name, out_path = build_output_filepath(src, "finalized", ext=".xlsx")
        res = cleanup_and_finalize_workbook(
            input_path=src,
            remove_blank_rows=bool(body.get("remove_blank_rows", True)),
            remove_blank_cols=bool(body.get("remove_blank_cols", True)),
            paste_values=bool(body.get("paste_values", False)),
            strip_comments=bool(body.get("strip_comments", False)),
            protect_password=body.get("protect_password") or None,
            unprotect=bool(body.get("unprotect", False)),
            output_path=out_path,
            sheet_name=body.get("sheet_name") or None,
            all_sheets=bool(body.get("all_sheets", False)),
        )
        send_json(
            handler,
            {
                "success": True,
                "filename": out_name,
                "download_url": download_url_for(out_name),
                **res,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi dọn rác & chốt bảng Excel: {exc}", status=500)


@router.post("/api/xlsx/tracker/update")
def handle_xlsx_tracker_update(handler: Any) -> None:
    """Update an existing work entry in project_tracking.xlsx."""
    try:
        body = read_json_body(handler)
        row_raw = body.get("row")
        row_idx = int(row_raw) if row_raw not in (None, "", 0, "0") else None
        code = str(body.get("code") or "").strip() or None
        res = _resolve_tracker_from_body(body).update_entry(
            row=row_idx,
            code=code,
            module=body.get("module"),
            new_code=body.get("new_code"),
            name=body.get("name"),
            change_type=body.get("change_type"),
            rules=body.get("rules"),
            ui=body.get("ui"),
            status=body.get("status"),
            notes=body.get("notes"),
            date_str=body.get("date_str"),
        )
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi cập nhật đầu việc sổ theo dõi: {exc}", status=500)


@router.post("/api/xlsx/tracker/delete")
def handle_xlsx_tracker_delete(handler: Any) -> None:
    """Delete an existing work entry from project_tracking.xlsx and renumber STT."""
    try:
        body = read_json_body(handler)
        row_raw = body.get("row")
        row_idx = int(row_raw) if row_raw not in (None, "", 0, "0") else None
        code = str(body.get("code") or "").strip() or None
        res = _resolve_tracker_from_body(body).delete_entry(row=row_idx, code=code)
        send_json(handler, {"success": True, **res})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi xóa đầu việc sổ theo dõi: {exc}", status=500)

