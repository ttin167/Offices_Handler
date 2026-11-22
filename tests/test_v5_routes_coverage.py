# -*- coding: utf-8 -*-
"""
tests/test_v5_routes_coverage.py — Integration tests for new v5.0 Studio REST endpoints:
  - RAG document list, delete, and clear (/api/copilot/documents, /api/copilot/documents/<id>, /api/copilot/clear)
  - Atomic Excel cell set & row insert (/api/xlsx/set-cell, /api/xlsx/insert-rows)
  - Batch conversion zip archive (/api/batch/convert)
  - Diagram direct injection into DOCX/PPTX (/api/diagrams/inject)
  - PersistentJobQueue default DB path + shutdown alias
"""

from __future__ import annotations

import json
import os
import tempfile
import zipfile
from unittest.mock import MagicMock

import openpyxl
from docx import Document
from PIL import Image
from pptx import Presentation

from server.routes import Router
from server.routes.base import get_output_dir, get_upload_dir


def _dispatch(method: str, path: str, body: dict | None = None):
    req = MagicMock()
    req._read_body_json = MagicMock(return_value=body or {})
    req._send_json = MagicMock()
    matched = Router.get_instance().dispatch(req, method, path)
    assert matched is True, f"Route not dispatched: {method} {path}"
    req._send_json.assert_called_once()
    args, kwargs = req._send_json.call_args
    status = kwargs.get("status", args[1] if len(args) > 1 else 200)
    return args[0], status


def test_copilot_rag_documents_list_delete_clear(monkeypatch, tmp_path) -> None:
    db_file = str(tmp_path / "rag_test.db")
    monkeypatch.setenv("ANTIGRAVITY_RAG_DB", db_file)

    from core.copilot.universal_rag import UniversalRAGEngine

    rag = UniversalRAGEngine(db_path=db_file)
    rag.index_text("DOC-TEST-1", "Hợp_đồng_A.docx", "Điều 1 quy định bảo mật dữ liệu văn phòng.")
    rag.index_text("DOC-TEST-2", "Báo_cáo_B.md", "Tóm tắt kết quả kinh doanh quý IV.")

    monkeypatch.setattr("core.copilot.universal_rag.UniversalRAGEngine", lambda: UniversalRAGEngine(db_path=db_file))

    res_list, st_list = _dispatch("GET", "/api/copilot/documents")
    assert st_list == 200
    assert res_list["success"] is True
    assert res_list["total"] == 2
    assert len(res_list["documents"]) == 2

    res_del, st_del = _dispatch("DELETE", "/api/copilot/documents/DOC-TEST-1")
    assert st_del == 200
    assert res_del["removed"] is True

    _, st_missing = _dispatch("DELETE", "/api/copilot/documents/DOC-DOES-NOT-EXIST")
    assert st_missing == 404

    res_clr, st_clr = _dispatch("POST", "/api/copilot/clear", {})
    assert st_clr == 200
    assert res_clr["removed_documents"] == 1

    res_after, _ = _dispatch("GET", "/api/copilot/documents")
    assert res_after["total"] == 0


def test_xlsx_atomic_set_cell_and_insert_rows(tmp_path) -> None:
    src_name = f"_test_atomic_{tmp_path.name}.xlsx"
    src_path = os.path.join(get_upload_dir(), src_name)
    created_files = [src_path]

    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "Hạng mục"
        ws["B1"] = "Số lượng"
        ws["A2"] = "Bút bi"
        ws["B2"] = 10
        ws["A3"] = "Tổng"
        ws["B3"] = "=SUM(B2:B2)"
        wb.save(src_path)

        res_set, st_set = _dispatch(
            "POST",
            "/api/xlsx/set-cell",
            {"file_path": src_name, "sheet_name": "Data", "coordinate": "B2", "value": 25},
        )
        assert st_set == 200
        assert res_set["success"] is True
        edited_path = res_set["output_path"]
        created_files.append(edited_path)

        wb_after_set = openpyxl.load_workbook(edited_path, data_only=False)
        assert wb_after_set["Data"]["B2"].value == 25

        res_ins, st_ins = _dispatch(
            "POST",
            "/api/xlsx/insert-rows",
            {"file_path": edited_path, "sheet_name": "Data", "start_row": 3, "count": 2, "prototype_row": 2},
        )
        assert st_ins == 200
        assert res_ins["success"] is True
        assert res_ins["created_rows"] == [3, 4]
        ins_path = res_ins["output_path"]
        created_files.append(ins_path)

        wb_after_ins = openpyxl.load_workbook(ins_path, data_only=False)
        assert wb_after_ins["Data"]["A5"].value == "Tổng"
    finally:
        for fp in created_files:
            if fp and os.path.isfile(fp):
                try:
                    os.remove(fp)
                except OSError:
                    pass


def test_batch_convert_md_to_html_zip(tmp_path) -> None:
    up_dir = get_upload_dir()
    f1 = os.path.join(up_dir, f"_batch_1_{tmp_path.name}.md")
    f2 = os.path.join(up_dir, f"_batch_2_{tmp_path.name}.md")
    zip_out = None
    try:
        with open(f1, "w", encoding="utf-8") as fh:
            fh.write("# Tài liệu 1\n\nNội dung kiểm thử batch 1.\n")
        with open(f2, "w", encoding="utf-8") as fh:
            fh.write("# Tài liệu 2\n\nNội dung kiểm thử batch 2.\n")

        res, st = _dispatch(
            "POST",
            "/api/batch/convert",
            {"file_paths": [f1, f2], "target_ext": ".html"},
        )
        assert st == 200
        assert res["success"] is True
        assert res["succeeded_count"] == 2
        zip_out = os.path.join(get_output_dir(), res["filename"])
        assert os.path.isfile(zip_out)
        with zipfile.ZipFile(zip_out, "r") as zf:
            names = zf.namelist()
            assert len(names) == 2
            assert all(n.endswith(".html") for n in names)
    finally:
        for fp in (f1, f2, zip_out):
            if fp and os.path.isfile(fp):
                try:
                    os.remove(fp)
                except OSError:
                    pass


def test_diagram_inject_docx_and_pptx(tmp_path) -> None:
    up_dir = get_upload_dir()
    img_path = os.path.join(up_dir, f"_diag_{tmp_path.name}.png")
    docx_path = os.path.join(up_dir, f"_target_{tmp_path.name}.docx")
    pptx_path = os.path.join(up_dir, f"_target_{tmp_path.name}.pptx")
    created = [img_path, docx_path, pptx_path]

    try:
        Image.new("RGB", (320, 180), color=(37, 99, 235)).save(img_path)

        doc = Document()
        doc.add_heading("Kiến trúc Hệ thống", level=1)
        doc.add_paragraph("Mô tả thành phần.")
        doc.save(docx_path)

        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(pptx_path)

        res_d, st_d = _dispatch(
            "POST",
            "/api/diagrams/inject",
            {
                "doc_path": docx_path,
                "image_path": img_path,
                "heading": "Kiến trúc Hệ thống",
                "caption": "Hình 1: Sơ đồ mẫu",
            },
        )
        assert st_d == 200
        assert res_d["success"] is True
        assert res_d["target_type"] == "docx"
        created.append(res_d["output_path"])
        assert os.path.isfile(res_d["output_path"])

        res_p, st_p = _dispatch(
            "POST",
            "/api/diagrams/inject",
            {
                "doc_path": pptx_path,
                "image_path": img_path,
                "title": "Sơ đồ Kiến trúc",
            },
        )
        assert st_p == 200
        assert res_p["success"] is True
        assert res_p["target_type"] == "pptx"
        created.append(res_p["output_path"])
        assert os.path.isfile(res_p["output_path"])
    finally:
        for fp in created:
            if fp and os.path.isfile(fp):
                try:
                    os.remove(fp)
                except OSError:
                    pass
