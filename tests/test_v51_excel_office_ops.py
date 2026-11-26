# -*- coding: utf-8 -*-
"""Automated tests for v5.1.0 Excel Accounting/HR Office Ops & Work Tracker CRUD."""

from __future__ import annotations

import os
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment

from core.xlsx.office_ops import (
    cleanup_and_finalize_workbook,
    enrich_vietnamese_columns,
    merge_or_split_sheets,
    reconcile_workbooks_by_key,
    strip_vietnamese_diacritics,
    unmerge_and_fill_down,
    unpivot_worksheet,
)
from core.xlsx.tracker import OfficeWorkTracker


def test_unmerge_and_fill_down(tmp_path: Path) -> None:
    src = tmp_path / "erp_merged.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["PhongBan", "NhanVien", "Luong"])
    ws.append(["Kế toán", "Nguyễn A", 15000000])
    ws.append([None, "Trần B", 16000000])
    ws.append(["Nhân sự", "Lê C", 14000000])
    ws.append([None, "Phạm D", 13000000])
    ws.merge_cells("A2:A3")
    ws.merge_cells("A4:A5")
    wb.save(str(src))

    out = tmp_path / "unmerged.xlsx"
    res = unmerge_and_fill_down(str(src), output_path=str(out))
    assert res["ok"] is True
    assert res["merged_ranges_unmerged"] == 2
    assert res["cells_filled"] == 2

    wb_out = openpyxl.load_workbook(str(out))
    ws_out = wb_out.active
    assert ws_out is not None
    assert len(ws_out.merged_cells.ranges) == 0
    assert ws_out["A3"].value == "Kế toán"
    assert ws_out["A5"].value == "Nhân sự"


def test_unpivot_worksheet(tmp_path: Path) -> None:
    src = tmp_path / "wide_sales.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["MaNV", "HoTen", "T1", "T2", "T3"])
    ws.append(["NV01", "An", 100, None, 300])
    ws.append(["NV02", "Bình", 200, 250, 0])
    wb.save(str(src))

    out = tmp_path / "unpivoted.xlsx"
    res = unpivot_worksheet(
        str(src),
        id_columns="MaNV, HoTen",
        attribute_name="Thang",
        value_name="DoanhSo",
        drop_empty=True,
        output_path=str(out),
    )
    assert res["ok"] is True
    assert res["rows_generated"] == 5

    wb_out = openpyxl.load_workbook(str(out))
    ws_u = wb_out["Unpivoted_Data"]
    assert ws_u.cell(1, 3).value == "Thang"
    assert ws_u.cell(1, 4).value == "DoanhSo"
    assert ws_u.max_row == 6


def test_reconcile_workbooks_by_key(tmp_path: Path) -> None:
    left = tmp_path / "ledger.xlsx"
    right = tmp_path / "bank.xlsx"

    wb_l = openpyxl.Workbook()
    ws_l = wb_l.active
    assert ws_l is not None
    ws_l.append(["SoHD", "KhachHang", "SoTien"])
    ws_l.append(["HD001", "Công ty A", 1000000])
    ws_l.append(["HD002", "Công ty B", 2500000])
    ws_l.append(["HD003", "Công ty C", 500000])
    wb_l.save(str(left))

    wb_r = openpyxl.Workbook()
    ws_r = wb_r.active
    assert ws_r is not None
    ws_r.append(["MaChungTu", "SoTienNganHang"])
    ws_r.append(["HD001", 1000000])
    ws_r.append(["HD002", 2400000])  # Mismatch by 100k
    ws_r.append(["HD004", 750000])   # Only in right
    wb_r.save(str(right))

    out = tmp_path / "reconcile.xlsx"
    res = reconcile_workbooks_by_key(
        str(left),
        str(right),
        left_key="SoHD",
        right_key="MaChungTu",
        left_amount_col="SoTien",
        right_amount_col="SoTienNganHang",
        output_path=str(out),
    )
    assert res["ok"] is True
    assert res["matched_count"] == 1
    assert res["mismatch_count"] == 1
    assert res["only_in_left_count"] == 1
    assert res["only_in_right_count"] == 1
    assert res["total_abs_variance"] == 100000.0

    wb_res = openpyxl.load_workbook(str(out))
    assert "_Reconcile_Summary" in wb_res.sheetnames
    assert "Amount_Mismatch" in wb_res.sheetnames


def test_enrich_vietnamese_columns_and_diacritics(tmp_path: Path) -> None:
    assert strip_vietnamese_diacritics("Nguyễn Đắc Đức") == "Nguyen Dac Duc"
    assert strip_vietnamese_diacritics("Nguyễn Đắc Đức", ascii_slug=True) == "nguyen_dac_duc"

    src = tmp_path / "payroll.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["HoVaTen", "SoTien"])
    ws.append(["Đặng Thị Hạnh", 1500000])
    wb.save(str(src))

    out_words = tmp_path / "payroll_words.xlsx"
    r1 = enrich_vietnamese_columns(str(src), mode="amount_to_vn_words", source_column="SoTien", output_path=str(out_words))
    assert r1["rows_converted"] == 1
    wb1 = openpyxl.load_workbook(str(out_words))
    ws1 = wb1.active
    assert ws1 is not None
    assert "một triệu năm trăm nghìn đồng" in str(ws1.cell(2, 3).value).lower()

    out_slug = tmp_path / "payroll_slug.xlsx"
    r2 = enrich_vietnamese_columns(str(src), mode="ascii_slug", source_column="HoVaTen", output_path=str(out_slug))
    assert r2["rows_converted"] == 1
    wb2 = openpyxl.load_workbook(str(out_slug))
    ws2 = wb2.active
    assert ws2 is not None
    assert ws2.cell(2, 3).value == "dang_thi_hanh"


def test_merge_and_split_sheets(tmp_path: Path) -> None:
    src = tmp_path / "monthly.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    assert ws1 is not None
    ws1.title = "Thang_01"
    ws1.append(["Ma", "GiaTri"])
    ws1.append(["A1", 10])

    ws2 = wb.create_sheet("Thang_02")
    ws2.append(["Ma", "GiaTri", "GhiChu"])
    ws2.append(["B1", 20, "OK"])
    wb.save(str(src))

    merged_out = tmp_path / "merged.xlsx"
    r_m = merge_or_split_sheets(str(src), mode="merge_all_sheets", output_path=str(merged_out))
    assert r_m["sheets_merged"] == 2
    assert r_m["total_rows"] == 2
    wb_m = openpyxl.load_workbook(str(merged_out))
    assert wb_m["Consolidated_All"].cell(2, 1).value == "Thang_01"

    split_zip = tmp_path / "split.zip"
    r_s = merge_or_split_sheets(str(src), mode="split_each_sheet", output_path=str(split_zip))
    assert r_s["sheets_exported"] == 2
    with zipfile.ZipFile(str(split_zip), "r") as zf:
        assert len(zf.namelist()) == 2


def test_cleanup_and_finalize_workbook(tmp_path: Path) -> None:
    src = tmp_path / "dirty.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["Item", "", "Qty", "Price", "Total"])
    ws.append(["Bút", None, 2, 5000, "=C2*D2"])
    ws.append([None, None, None, None, None])
    ws.append(["Sổ", None, 3, 10000, "=C4*D4"])
    ws["A2"].comment = Comment("Internal review note", "Reviewer")
    wb.save(str(src))

    out = tmp_path / "finalized.xlsx"
    res = cleanup_and_finalize_workbook(
        str(src),
        remove_blank_rows=True,
        remove_blank_cols=True,
        paste_values=True,
        strip_comments=True,
        protect_password="secret",
        output_path=str(out),
    )
    assert res["blank_rows_removed"] == 1
    assert res["blank_cols_removed"] == 1
    assert res["formulas_flattened"] == 2
    assert res["comments_removed"] == 1
    assert len(res["sheets_protected"]) == 1

    wb_f = openpyxl.load_workbook(str(out), data_only=False)
    ws_f = wb_f.active
    assert ws_f is not None
    assert ws_f["A2"].comment is None
    assert ws_f.cell(2, 4).value == 10000
    assert ws_f.protection.sheet is True


def test_office_work_tracker_update_and_delete(tmp_path: Path) -> None:
    proj = tmp_path / "project_tracking.xlsx"
    task = tmp_path / "task_tracking.xlsx"
    tracker = OfficeWorkTracker(project_file=str(proj), task_file=str(task))
    tracker.init_project_tracking(force=True)

    added = tracker.add_entry(
        module="Kế toán",
        code="KT-99",
        name="Đối soát quý 4",
        change_type="Tạo mới",
        rules="Khớp sao kê ngân hàng",
        status="Đang soạn thảo",
    )
    row_num = added["row"]

    upd = tracker.update_entry(row=row_num, status="Đã duyệt", notes="Hoàn tất kiểm tra")
    assert upd["ok"] is True
    assert upd["status"] == "Đã duyệt"

    entries = tracker.list_entries()
    matched = [e for e in entries if e["code"] == "KT-99"]
    assert len(matched) == 1
    assert matched[0]["status"] == "Đã duyệt"
    assert matched[0]["notes"] == "Hoàn tất kiểm tra"

    deleted = tracker.delete_entry(code="KT-99")
    assert deleted["ok"] is True
    assert deleted["deleted_code"] == "KT-99"
    assert all(e["code"] != "KT-99" for e in tracker.list_entries())
