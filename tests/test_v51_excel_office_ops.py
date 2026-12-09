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


def test_office_ops_formula_shift_reconcile_merge_unpivot_invariants(tmp_path: Path) -> None:
    import pytest

    # 1. xlsx-1-2: cleanup_and_finalize_workbook shifts formulas & auto_filter when paste_values=False
    dirty = tmp_path / "dirty_formulas.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Main"
    ws.append(["Item", None, "Qty", "Price", "Total", "RefNote"])
    ws.append(["A", None, 2, 500, "=C2*D2", "=Other!C4"])
    ws.append([None, None, None, None, None, None])
    ws.append(["B", None, 3, 1000, "=C4*D4", None])
    ws.append(["Sum", None, None, None, "=SUM(E2:E4)", None])
    ws.auto_filter.ref = "A1:F5"
    other = wb.create_sheet("Other")
    other["C4"] = 999
    wb.save(str(dirty))
    wb.close()

    fin_out = tmp_path / "fin_formulas.xlsx"
    fin_res = cleanup_and_finalize_workbook(
        str(dirty),
        remove_blank_rows=True,
        remove_blank_cols=True,
        paste_values=False,
        output_path=str(fin_out),
    )
    assert fin_res["blank_rows_removed"] == 1
    assert fin_res["blank_cols_removed"] == 1

    wb_fin_f = openpyxl.load_workbook(str(fin_out), data_only=False)
    ws_fin_f = wb_fin_f["Main"]
    assert ws_fin_f["D2"].value == "=B2*C2"
    assert ws_fin_f["D3"].value == "=B3*C3"
    assert ws_fin_f["D4"].value == "=SUM(D2:D3)"
    assert ws_fin_f["E2"].value == "=Other!C4"  # cross-sheet ref untouched
    assert ws_fin_f.auto_filter.ref == "A1:E4"
    wb_fin_f.close()

    wb_fin_v = openpyxl.load_workbook(str(fin_out), data_only=True)
    assert wb_fin_v["Main"]["D4"].value == 4000
    wb_fin_v.close()

    # 2. xlsx-1-4 & xlsx-1-13: reconcile_workbooks_by_key evaluates uncached formulas, never marks missing amount Matched, keeps '@'
    left_p = tmp_path / "rec_left.xlsx"
    right_p = tmp_path / "rec_right.xlsx"
    wb_l = openpyxl.Workbook()
    ws_l = wb_l.active
    assert ws_l is not None
    ws_l.append(["Ma", "Qty", "Price", "Total"])
    ws_l.append(["00123", 2, 500, "=B2*C2"])  # uncached =1000
    ws_l.append(["00456", 1, None, None])      # missing amount!
    wb_l.save(str(left_p))
    wb_l.close()

    wb_r = openpyxl.Workbook()
    ws_r = wb_r.active
    assert ws_r is not None
    ws_r.append(["Code", "Amt"])
    ws_r.append(["00123", 1000])
    ws_r.append(["00456", None])  # missing amount on both sides!
    wb_r.save(str(right_p))
    wb_r.close()

    with pytest.raises(ValueError, match="out of valid range"):
        reconcile_workbooks_by_key(str(left_p), str(right_p), left_key="0", right_key="Code")

    rec_out = tmp_path / "rec_out.xlsx"
    rec_res = reconcile_workbooks_by_key(
        str(left_p),
        str(right_p),
        left_key="Ma",
        right_key="Code",
        left_amount_col="Total",
        right_amount_col="Amt",
        output_path=str(rec_out),
    )
    assert rec_res["matched_count"] == 1
    assert rec_res["mismatch_count"] == 1  # missing amount goes to Amount_Mismatch, NOT Matched!

    wb_ro = openpyxl.load_workbook(str(rec_out), data_only=False)
    assert wb_ro["Matched"]["A2"].value == "00123"
    assert wb_ro["Matched"]["A2"].number_format == "@"
    assert wb_ro["Amount_Mismatch"]["A2"].value == "00456"
    assert wb_ro["Amount_Mismatch"]["F2"].value == "MISSING_AMOUNT"
    wb_ro.close()

    # 3. xlsx-1-5: merge_or_split_sheets evaluates formulas instead of unshifted copies and preserves number_format
    m_src = tmp_path / "m_src.xlsx"
    wb_m = openpyxl.Workbook()
    s1 = wb_m.active
    assert s1 is not None
    s1.title = "T1"
    s1.append(["Ma", "DonGia", "SoLuong", "ThanhTien"])
    s1.append(["0010", 100, 3, "=B2*C2"])
    s1["A2"].number_format = "@"
    s1["D2"].number_format = "#,##0"
    wb_m.save(str(m_src))
    wb_m.close()

    m_out = tmp_path / "m_out.xlsx"
    merge_or_split_sheets(str(m_src), mode="merge_all_sheets", output_path=str(m_out))
    wb_mo = openpyxl.load_workbook(str(m_out), data_only=False)
    c_all = wb_mo["Consolidated_All"]
    assert c_all.cell(2, 2).value == "0010"
    assert c_all.cell(2, 2).number_format == "@"
    assert c_all.cell(2, 5).value == 300
    assert c_all.cell(2, 5).number_format == "#,##0"
    wb_mo.close()

    # 4. xlsx-1-7: unpivot_worksheet resolves formula values and preserves number_format
    u_src = tmp_path / "u_src.xlsx"
    wb_u = openpyxl.Workbook()
    ws_u = wb_u.active
    assert ws_u is not None
    ws_u.append(["Ma", "Q1", "Q2"])
    ws_u.append(["007", "=10*5", 200])
    ws_u["A2"].number_format = "@"
    ws_u["B2"].number_format = "#,##0"
    wb_u.save(str(u_src))
    wb_u.close()

    u_out = tmp_path / "u_out.xlsx"
    unpivot_worksheet(str(u_src), id_columns="Ma", output_path=str(u_out))
    wb_uo = openpyxl.load_workbook(str(u_out), data_only=False)
    u_sheet = wb_uo["Unpivoted_Data"]
    assert u_sheet["A2"].value == "007"
    assert u_sheet["A2"].number_format == "@"
    assert u_sheet["C2"].value == 50
    assert u_sheet["C2"].number_format == "#,##0"
    wb_uo.close()


def test_advanced_formats_same_path_metadata_and_xml_cache_edge_cases(tmp_path: Path, monkeypatch) -> None:
    import datetime
    import sys
    from types import ModuleType, SimpleNamespace
    from unittest.mock import patch
    import pytest

    from core.xlsx import advanced_formats, formula_xml_cache

    # 1. xlsx-1-3 & xlsx-1-15: unlock_encrypted_xlsx with same input/output path via mocked msoffcrypto
    same_xlsx = tmp_path / "encrypted.xlsx"
    same_xlsx.write_bytes(b"ENCRYPTED_BYTES")

    fake_msoff = ModuleType("msoffcrypto")

    class _FakeOfficeFile:
        def __init__(self, fin):
            self.data = fin.read()

        def load_key(self, password: str):
            if password != "goodpw":
                raise ValueError("bad password")

        def decrypt(self, fout):
            assert self.data == b"ENCRYPTED_BYTES"
            fout.write(b"DECRYPTED_XLSX_BYTES")

    fake_msoff.OfficeFile = _FakeOfficeFile  # type: ignore[attr-defined]

    with monkeypatch.context() as mp:
        mp.setitem(sys.modules, "msoffcrypto", fake_msoff)
        with patch.object(advanced_formats, "_is_excel_com_available", return_value=False):
            res_u = advanced_formats.unlock_encrypted_xlsx(
                str(same_xlsx), "goodpw", output_path=str(same_xlsx)
            )
    assert res_u["ok"] is True
    assert same_xlsx.read_bytes() == b"DECRYPTED_XLSX_BYTES"

    # 2. xlsx-1-3 & xlsx-1-15: convert_xlsb_to_xlsx via mocked pyxlsb
    xlsb_file = tmp_path / "book.xlsb"
    xlsb_file.write_bytes(b"FAKE_XLSB")
    xlsb_out = tmp_path / "book_out.xlsx"

    fake_pyxlsb = ModuleType("pyxlsb")

    class _FakeSheet:
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

        def rows(self):
            return [[SimpleNamespace(v="ID"), SimpleNamespace(v=123)]]

    class _FakeXlsbWb:
        sheets = ["Data"]

        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

        def get_sheet(self, name):
            return _FakeSheet()

    fake_pyxlsb.open_workbook = lambda p: _FakeXlsbWb()  # type: ignore[attr-defined]

    with monkeypatch.context() as mp:
        mp.setitem(sys.modules, "pyxlsb", fake_pyxlsb)
        with patch.object(advanced_formats, "_is_excel_com_available", return_value=False):
            with patch("core.converter.pdf_renderer.UniversalPdfRenderer", side_effect=RuntimeError("no lo")):
                conv_path = advanced_formats.convert_xlsb_to_xlsx(str(xlsb_file), str(xlsb_out))
    assert conv_path == str(xlsb_out.resolve())
    wb_c = openpyxl.load_workbook(conv_path)
    assert wb_c["Data"]["A1"].value == "ID"
    assert wb_c["Data"]["B1"].value == 123
    wb_c.close()

    # 3. xlsx-1-15: lock_xlsx_with_password via mocked Excel COM same-path
    lock_file = tmp_path / "tolock.xlsx"
    wb_lk = openpyxl.Workbook()
    wb_lk.save(str(lock_file))
    wb_lk.close()

    class _FakeComWb:
        def SaveAs(self, target, FileFormat=51, Password=""):
            assert target != str(lock_file.resolve())  # staged, never overwrites mid-open!
            assert Password == "secret123"
            with open(target, "wb") as f:
                f.write(b"LOCKED_CONTENT")

        def Close(self, SaveChanges=False):
            pass

    class _FakeWorkbooks:
        def Open(self, path, **kwargs):
            assert os.path.isfile(path)
            return _FakeComWb()

    fake_excel = SimpleNamespace(Workbooks=_FakeWorkbooks(), Quit=lambda: None)
    with patch.object(advanced_formats, "_is_excel_com_available", return_value=True):
        with patch.object(advanced_formats, "_open_isolated_excel", return_value=fake_excel):
            with patch.object(advanced_formats, "_run_excel_com", side_effect=lambda fn, timeout_sec=30.0: fn()):
                res_lk = advanced_formats.lock_xlsx_with_password(
                    str(lock_file), "secret123", output_path=str(lock_file)
                )
    assert res_lk["encrypted"] is True
    assert lock_file.read_bytes() == b"LOCKED_CONTENT"

    # 4. xlsx-1-13: _inspect_pivot_metadata handles read_only max_row=None and rejects column '0'
    nodim_xlsx = tmp_path / "nodim.xlsx"
    wb_nd = openpyxl.Workbook()
    ws_nd = wb_nd.active
    assert ws_nd is not None
    ws_nd.append(["Cat", "Val"])
    for idx in range(1, 36):
        ws_nd.append([f"C{idx}", idx * 10])
    wb_nd.save(str(nodim_xlsx))
    wb_nd.close()

    # Strip <dimension ref="..."/> from sheet1.xml to simulate ERP export with max_row=None in read_only
    stripped_xlsx = tmp_path / "nodim_stripped.xlsx"
    import re as _re

    with zipfile.ZipFile(str(nodim_xlsx), "r") as zin, zipfile.ZipFile(str(stripped_xlsx), "w") as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml_txt = _re.sub(r"<dimension\b[^>]*/>", "", raw.decode("utf-8"))
                raw = xml_txt.encode("utf-8")
            zout.writestr(item, raw)

    _, _, max_r, _, _, _, _ = advanced_formats._inspect_pivot_metadata(
        str(stripped_xlsx), "Cat", ["Val"], "SUM", None
    )
    assert max_r == 36

    with pytest.raises(ValueError, match="out of valid range"):
        advanced_formats._inspect_pivot_metadata(str(stripped_xlsx), "0", ["Val"], "SUM", None)

    # 5. xlsx-1-15: formula_xml_cache edge cases (bool, date, error, escaped XML strings)
    wb_xml = openpyxl.Workbook()
    ws_x = wb_xml.active
    assert ws_x is not None
    ws_x.title = "Calc"
    ws_x["A1"] = "=TRUE()"
    ws_x["A2"] = "=DATE(2026,1,15)"
    ws_x["A3"] = "=1/0"
    ws_x["A4"] = '="A&B<1>"'
    xml_xlsx = tmp_path / "xml_cache.xlsx"
    wb_xml.save(str(xml_xlsx))
    wb_xml.close()

    formula_xml_cache.patch_workbook_xml_cached_values(
        str(xml_xlsx),
        {
            "Calc": {
                "A1": True,
                "A2": datetime.date(2026, 1, 15),
                "A3": "#DIV/0!",
                "A4": 'A&B<"1">',
            }
        },
        str(xml_xlsx),
    )
    wb_xr = openpyxl.load_workbook(str(xml_xlsx), data_only=True)
    assert wb_xr["Calc"]["A1"].value is True
    assert wb_xr["Calc"]["A2"].value is not None
    assert wb_xr["Calc"]["A3"].value == "#DIV/0!"
    assert wb_xr["Calc"]["A4"].value == 'A&B<"1">'
    wb_xr.close()
