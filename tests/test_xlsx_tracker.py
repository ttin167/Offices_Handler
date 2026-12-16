# -*- coding: utf-8 -*-
"""
tests/test_xlsx_tracker.py — Unit Tests for Pure Office Work & Daily Task Tracker.
"""

from __future__ import annotations

from pathlib import Path

import openpyxl

from core.xlsx.tracker import OfficeWorkTracker
from tools import project_tracker


def test_office_work_tracker_lifecycle_and_daily_sync(tmp_path: Path) -> None:
    proj_file = tmp_path / "project_tracking.xlsx"
    task_file = tmp_path / "task_tracking.xlsx"

    # Pre-seed task_tracking.xlsx with legacy date sheet '14-11'
    wb_t = openpyxl.Workbook()
    ws_t = wb_t.active
    ws_t.title = "14-11"
    ws_t.append(["Báo cáo Công việc Hàng ngày - 14/11"])
    ws_t.append(["STT", "Bộ phận", "Nội dung công việc", "Trạng thái", "Ghi chú"])
    wb_t.save(str(task_file))
    wb_t.close()

    tracker = OfficeWorkTracker(project_file=proj_file, task_file=task_file)

    init_res = tracker.init_project_tracking(force=True)
    assert init_res["ok"] is True
    assert proj_file.is_file()

    # Add a Pure Office tracking record dated 14/11/2026
    add_res = tracker.add_entry(
        module="Hành chính - Kế toán",
        code="ACC-2026-01",
        name="Đối chiếu bảng lương tháng 11",
        change_type="Tạo mới",
        rules="Tổng hợp SUMIFS theo phòng ban, kiểm tra định dạng CCCD text '@'.",
        ui="Xuất Excel sạch + Pivot Chart",
        status="Đã duyệt",
        notes="Sẵn sàng trình ký",
        date_str="14/11/2026",
    )
    assert add_res["ok"] is True
    assert add_res["stt"] == 3
    assert add_res["code"] == "ACC-2026-01"

    entries = tracker.list_entries(date_filter="14/11/2026")
    assert any(e["code"] == "ACC-2026-01" for e in entries)

    sync_res = tracker.sync_daily_report(
        date_str="14/11/2026",
        apply_to_task_tracking=True,
    )
    assert sync_res["ok"] is True
    assert sync_res["entries_matched"] >= 1
    assert sync_res["injected_to_task_file"] is True
    assert sync_res["target_sheet"] == "14-11"

    # Verify rows actually written into '14-11'
    wb_t_check = openpyxl.load_workbook(str(task_file))
    ws_1411 = wb_t_check["14-11"]
    descriptions = [str(ws_1411.cell(r, 3).value or "") for r in range(3, ws_1411.max_row + 1)]
    assert any("ACC-2026-01" in d for d in descriptions)
    wb_t_check.close()

    meta = tracker.inspect_workbooks()
    assert meta["ok"] is True
    assert meta["project_exists"] is True
    assert meta["task_exists"] is True
    assert "14-11" in meta["task_sheets"]
    assert meta["total_entries"] >= 3

    # Verify Module_Overview has cached formula values populated for offline data_only=True readers
    wb_proj_val = openpyxl.load_workbook(str(proj_file), data_only=True)
    ws_ov = wb_proj_val["Module_Overview"]
    assert isinstance(ws_ov["C4"].value, (int, float))
    assert ws_ov["C4"].value >= 1
    assert isinstance(ws_ov["C9"].value, (int, float))
    assert ws_ov["C9"].value >= 2
    wb_proj_val.close()


def test_project_tracker_module_delegates_to_core_tracker() -> None:
    assert hasattr(project_tracker, "OfficeWorkTracker")
    assert project_tracker.OfficeWorkTracker is OfficeWorkTracker


def test_tracker_closes_handles_on_error(tmp_path: Path) -> None:
    import os
    import pytest

    proj_file = tmp_path / "proj_err.xlsx"
    task_file = tmp_path / "task_err.xlsx"
    tracker = OfficeWorkTracker(project_file=proj_file, task_file=task_file)
    tracker.init_project_tracking(force=True)

    with pytest.raises(ValueError):
        tracker.update_entry(code="NONEXISTENT-999", status="Done")
    os.remove(proj_file)  # Proves workbook handle closed cleanly in finally (xlsx-2-13)


def test_monthly_v2_tracker_crud_formulas_and_sync(tmp_path: Path) -> None:
    proj_file = tmp_path / "project_v2.xlsx"
    task_file = tmp_path / "task_v2.xlsx"
    tracker = OfficeWorkTracker(project_file=proj_file, task_file=task_file)

    init_res = tracker.init_monthly_tracking(2026, 12, force=True)
    assert init_res["ok"] is True
    assert init_res["created_task"] is True
    assert init_res["created_project"] is True

    t1 = tracker.add_task(
        module="HRM",
        feature_code="HRM.RP.001",
        work_type="Test / QA",
        name="Test báo cáo nhân sự theo thời gian",
        deadline="04/12/2026",
        task_id="HRM-01",
    )
    t2 = tracker.add_task(
        module="ESS",
        feature_code="ESS.FR.079",
        work_type="Nghiên cứu / FSD",
        name="Thiết kế Đăng ký người phụ thuộc",
        deadline="25/12/2026",
        task_id="ESS-01",
    )
    assert t1["task_id"] == "HRM-01"
    assert t2["task_id"] == "ESS-01"

    # Log HRM-01 across multiple days: should NOT double-count on Master_Tasks or Tổng hợp!
    tracker.log_daily_task("08/12/2026", "HRM-01", "Chờ Review / Chờ Dev", "Gửi review")
    tracker.log_daily_task("09/12/2026", "HRM-01", "Hoàn thành", "Đã duyệt chốt")
    tracker.log_daily_task("09/12/2026", "ESS-01", "Đang thực hiện", "Đang viết FSD")

    tasks = tracker.list_tasks()
    by_id = {t["task_id"]: t for t in tasks}
    assert len(tasks) == 2
    assert by_id["HRM-01"]["status"] == "Hoàn thành"
    assert by_id["ESS-01"]["status"] == "Đang thực hiện"

    iss = tracker.add_issue(
        task_id="HRM-01",
        description="Lỗi lặp tiêu đề Công ty Công ty",
        feature_code="HRM.RP.001",
        issue_type="Bug QA",
        severity="Low",
        found_date="08/12/2026",
    )
    assert iss["issue_id"] == "ISS-001"

    wb_check = openpyxl.load_workbook(str(task_file), data_only=True)
    ws_sum = wb_check["Tổng hợp"]
    assert ws_sum["A4"].value == 2
    assert ws_sum["F4"].value == 1
    assert ws_sum["C4"].value == 1
    assert ws_sum["G4"].value == 0.5
    assert ws_sum["I4"].value == 1
    assert len(ws_sum._charts) == 2
    wb_check.close()

    tracker.update_issue(issue_id="ISS-001", status="Đã đóng", notes="DEV đã fix")
    assert tracker.list_issues(status_filter="Mở") == []

    # Sync from FSD_Mockup_Log into v2 daily sheet 10-12
    tracker.add_entry(
        module="ESS",
        code="ESS.FR.079",
        name="Đăng ký NPT",
        change_type="Tạo mới",
        rules="Chốt luồng WFS",
        status="Đã chốt",
        notes="Đã commit repo",
        date_str="10/12/2026",
        task_id="ESS-01",
    )
    sync_res = tracker.sync_daily_report("10/12/2026", apply_to_task_tracking=True)
    assert sync_res["injected_to_task_file"] is True
    assert sync_res["target_sheet"] == "10-12"

    by_id_after = {t["task_id"]: t for t in tracker.list_tasks()}
    assert by_id_after["ESS-01"]["status"] == "Hoàn thành"

    meta = tracker.inspect_workbooks()
    assert meta["is_v2"] is True
    assert meta["master_tasks_count"] == 2
    assert meta["open_issues_count"] == 0


def test_migrate_t12_payload_builds_zero_error_workbooks(tmp_path: Path) -> None:
    import re
    from tools.migrate_t12_tracking import migrate_t12

    out = migrate_t12(tmp_path)
    wb = openpyxl.load_workbook(out["task_v2"], data_only=True)
    try:
        ws = wb["Tổng hợp"]
        assert ws["A4"].value == 15
        assert ws["F4"].value == 7
        assert ws["I4"].value == 23
        assert ws["G31"].value == 2  # 02-12 carry-over count
        assert ws["G36"].value == 1  # 09-12 carry-over count
        assert ws["G37"].value == 1  # 10-12 carry-over count

        # Summary report cells for the boss/PM must NOT include internal Task_ID tags
        task_id_tag_re = re.compile(r"\[[A-Z]{2,5}-\d{2}\]")
        for r in range(30, 39):
            for col_l in ("B", "C", "D", "E", "F"):
                text_val = str(ws[f"{col_l}{r}"].value or "")
                assert not task_id_tag_re.search(text_val), f"Unexpected Task_ID in Tổng hợp!{col_l}{r}: {text_val}"
        assert "[ESS]" in str(ws["B30"].value or "")
        assert "[HRM.RP.001]" in str(ws["B38"].value or "")

        # Verify free-text next-day carryover checks across Dec logs
        assert wb["04-12"]["O3"].value == "Chưa có log ngày sau"
        assert wb["10-12"]["O3"].value == "Đã triển khai"
        assert wb["10-12"]["O4"].value == "Trượt kế hoạch"

        for s in wb.sheetnames:
            w = wb[s]
            for row in w.iter_rows(values_only=True):
                for val in row:
                    assert not (isinstance(val, str) and val.startswith("#")), f"Formula error in {s}: {val}"
    finally:
        wb.close()


def test_tracker_v2_cli_mcp_and_http_sandbox(tmp_path: Path) -> None:
    import argparse
    from cli.office_power_commands import cmd_xlsx_track
    from server.mcp.tools_xlsx import execute_xlsx_tracker_manage
    from server.routes.xlsx_routes import _resolve_tracker_from_body
    import pytest

    proj_file = tmp_path / "cli_proj.xlsx"
    task_file = tmp_path / "cli_task.xlsx"

    ns_init = argparse.Namespace(
        action="init-month",
        project_file=str(proj_file),
        task_file=str(task_file),
        force=True,
        year=2026,
        month=12,
        json=True,
    )
    assert cmd_xlsx_track(ns_init) == 0
    assert task_file.is_file()

    res_task = execute_xlsx_tracker_manage(
        {
            "action": "task_add",
            "project_file": str(proj_file),
            "task_file": str(task_file),
            "module": "ESS",
            "feature_code": "ESS.FR.079",
            "work_type": "Mockup / Artifact",
            "name": "Thiết kế UI mẫu 07",
            "deadline": "15/12/2026",
        }
    )
    assert res_task["task_id"] == "ESS-01"

    res_log = execute_xlsx_tracker_manage(
        {
            "action": "log_daily",
            "project_file": str(proj_file),
            "task_file": str(task_file),
            "date_str": "11/12/2026",
            "task_id": "ESS-01",
            "status": "Chờ Review / Chờ Dev",
            "notes": "Gửi review",
        }
    )
    assert res_log["ok"] is True

    res_iss = execute_xlsx_tracker_manage(
        {
            "action": "issue_add",
            "project_file": str(proj_file),
            "task_file": str(task_file),
            "task_id": "ESS-01",
            "issue_type": "Điểm cần chốt / Open Question",
            "severity": "High",
            "description": "Chốt layout màn lập đơn",
        }
    )
    assert res_iss["issue_id"] == "ISS-001"

    # HTTP route tracker path helper must reject directory traversal outside sandbox
    with pytest.raises(ValueError):
        _resolve_tracker_from_body({"task_file": "../../Windows/System32/evil.xlsx"})


def test_v2_adhoc_daily_task_free_text_next_day_and_no_task_id_report(tmp_path: Path) -> None:
    import argparse
    from cli.office_power_commands import cmd_xlsx_track
    from core.xlsx.formula_evaluator import safe_populate_cached_values
    from server.mcp.tools_xlsx import execute_xlsx_tracker_manage

    proj_file = tmp_path / "adhoc_proj.xlsx"
    task_file = tmp_path / "adhoc_task.xlsx"
    tracker = OfficeWorkTracker(proj_file, task_file)
    tracker.init_monthly_tracking(2026, 12, force=True)

    # 1. Log an ad-hoc daily task directly without Master_Tasks registration
    res1 = tracker.log_daily_task(
        date_str="01/12/2026",
        module="ESS",
        feature_code="ESS.AD",
        name="Họp đột xuất chốt quy trình",
        work_type="Review / Chốt BR",
        status="Hoàn thành",
        notes="Đã chốt với PM",
    )
    assert res1["ok"] is True
    assert res1["row"] == 3

    # 2. Log ad-hoc via MCP & CLI without task_id
    res2 = execute_xlsx_tracker_manage(
        {
            "action": "log_daily",
            "project_file": str(proj_file),
            "task_file": str(task_file),
            "date_str": "01/12/2026",
            "module": "HRM",
            "name": "Việc tự nhập khớp ngày sau (chi tiết)",
            "status": "Đang thực hiện",
        }
    )
    assert res2["ok"] is True
    assert res2["row"] == 4

    ns_cli = argparse.Namespace(
        action="log-daily",
        project_file=str(proj_file),
        task_file=str(task_file),
        date="02/12/2026",
        task_id=None,
        module="HRM",
        feature_code=None,
        code=None,
        name="Việc tự nhập khớp ngày sau",
        work_type="Nghiên cứu / FSD",
        status="Hoàn thành",
        notes="Triển khai sáng 02/12",
        json=True,
    )
    assert cmd_xlsx_track(ns_cli) == 0

    # 3. Populate free-text DỰ KIẾN NGÀY HÔM SAU directly in 01-12 (no Task_ID in col K)
    wb_edit = openpyxl.load_workbook(str(task_file))
    try:
        ws01 = wb_edit["01-12"]
        ws01["L3"] = "HRM"
        ws01["M3"] = "Việc tự nhập khớp ngày sau"
        ws01["L4"] = "SYS"
        ws01["M4"] = "Việc tự nhập không làm ngày sau"
        # Verify dropdowns on B3:B22 and K3:K22 allow free text (showErrorMessage=False)
        soft_dvs = [dv for dv in ws01.data_validations.dataValidation if "B3:B22" in str(dv.sqref) or "K3:K22" in str(dv.sqref)]
        assert len(soft_dvs) == 2
        assert all(not dv.showErrorMessage for dv in soft_dvs)
        wb_edit.save(str(task_file))
    finally:
        wb_edit.close()
    safe_populate_cached_values(str(task_file))

    wb_chk = openpyxl.load_workbook(str(task_file), data_only=True)
    try:
        ws_sum = wb_chk["Tổng hợp"]
        assert ws_sum["A4"].value == 0  # Zero Master_Tasks required
        assert ws_sum["H30"].value == 2  # Two ad-hoc logs counted on 01-12
        assert ws_sum["I30"].value == 1
        assert ws_sum["G30"].value == 1  # One missed free-text plan on 01-12
        summary_b30 = str(ws_sum["B30"].value or "")
        assert "[ESS] [ESS.AD] Họp đột xuất chốt quy trình - Đã chốt với PM" in summary_b30
        assert "[ESS-" not in summary_b30 and "[HRM-" not in summary_b30
        assert wb_chk["01-12"]["O3"].value == "Đã triển khai"
        assert wb_chk["01-12"]["O4"].value == "Trượt kế hoạch"
    finally:
        wb_chk.close()




