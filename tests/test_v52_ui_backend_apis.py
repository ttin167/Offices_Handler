# -*- coding: utf-8 -*-
"""
tests/test_v52_ui_backend_apis.py — Automated tests for v5.2.0 Modern Office Studio UX APIs:
  1. POST /api/xlsx/inspect-schema (multi-sheet header discovery & CSV support)
  2. GET /api/session/storage-stats & dynamic APP_VERSION in GET /api/health
  3. Custom visual coordinates (x_pct, y_pct) in stamp_business_badge_pdf
"""

from __future__ import annotations

import io
import json
import os
from typing import Any, Dict, Tuple

import fitz
import openpyxl

from core.converter.pdf_toolkit import stamp_business_badge_pdf
from server.app import APP_VERSION
from server.routes import router


class _MockSocketFile:
    def __init__(self, body_bytes: bytes = b"") -> None:
        self._in = io.BytesIO(body_bytes)
        self.out = io.BytesIO()

    def read(self, n: int = -1) -> bytes:
        return self._in.read(n)

    def write(self, b: bytes) -> int:
        return self.out.write(b)


class _DummyHandler:
    def __init__(self, method: str, path: str, payload: Dict[str, Any] | None = None) -> None:
        raw = json.dumps(payload).encode("utf-8") if payload is not None else b""
        self.command = method
        self.path = path
        self.headers = {"Content-Length": str(len(raw)), "Content-Type": "application/json"}
        sock = _MockSocketFile(raw)
        self.rfile = sock
        self.wfile = sock.out
        self.status_code = 200

    def send_response(self, code: int) -> None:
        self.status_code = code

    def send_header(self, _k: str, _v: str) -> None:
        pass

    def end_headers(self) -> None:
        pass


def _invoke_route(method: str, path: str, payload: Dict[str, Any] | None = None) -> Tuple[int, Dict[str, Any]]:
    h = _DummyHandler(method, path, payload)
    matched = router.dispatch(h, method, path)
    assert matched, f"Route {method} {path} not registered"
    data = json.loads(h.wfile.getvalue().decode("utf-8"))
    return h.status_code, data


def test_xlsx_inspect_schema_multisheet_and_csv(tmp_path) -> None:
    # Place test workbook inside .web_uploads so sandbox resolver accepts it
    base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    uploads_dir = os.path.join(base_dir, ".web_uploads")
    os.makedirs(uploads_dir, exist_ok=True)

    xlsx_path = os.path.join(uploads_dir, f"schema_test_{os.getpid()}.xlsx")
    csv_path = os.path.join(uploads_dir, f"schema_test_{os.getpid()}.csv")

    try:
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Bang_Luong"
        ws1.append(["CÔNG TY ANTIGRAVITY"])  # 1-cell title row skipped in favor of real header row
        ws1.append(["MaNV", "HoVaTen", "PhongBan", "SoTien"])
        ws1.append(["NV001", "Nguyễn Văn A", "Kế toán", 18500000])

        ws2 = wb.create_sheet("Danh_Muc_PB")
        ws2.append(["PhongBan", "TruongPhong"])
        ws2.append(["Kế toán", "Trần Thị B"])
        wb.save(xlsx_path)
        wb.close()

        code, res = _invoke_route("POST", "/api/xlsx/inspect-schema", {"file_path": xlsx_path})
        assert code == 200
        assert res["success"] is True
        assert res["sheets"] == ["Bang_Luong", "Danh_Muc_PB"]
        assert res["active_sheet"] == "Bang_Luong"
        assert res["columns_by_sheet"]["Bang_Luong"] == ["MaNV", "HoVaTen", "PhongBan", "SoTien"]
        assert res["columns_by_sheet"]["Danh_Muc_PB"] == ["PhongBan", "TruongPhong"]

        with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
            f.write("SoHoaDon,KhachHang,TongTien\nHD01,Cong ty X,5000000\n")

        code_csv, res_csv = _invoke_route("POST", "/api/xlsx/inspect-schema", {"file_path": csv_path})
        assert code_csv == 200
        assert res_csv["sheets"] == ["CSV"]
        assert res_csv["columns_by_sheet"]["CSV"] == ["SoHoaDon", "KhachHang", "TongTien"]
        assert res_csv["row_counts"]["CSV"] == 1
    finally:
        for p in (xlsx_path, csv_path):
            if os.path.exists(p):
                os.remove(p)


def test_health_dynamic_version_and_storage_stats() -> None:
    code_h, health = _invoke_route("GET", "/api/health")
    assert code_h == 200
    assert health["status"] == "healthy"
    assert health["version"] == APP_VERSION

    code_s, stats = _invoke_route("GET", "/api/session/storage-stats")
    assert code_s == 200
    assert stats["success"] is True
    assert isinstance(stats["file_count"], int)
    assert isinstance(stats["mb_used"], (int, float))


def test_dynamic_stamp_custom_visual_coordinates(tmp_path) -> None:
    src_pdf = str(tmp_path / "doc.pdf")
    out_custom = str(tmp_path / "stamped_custom.pdf")
    out_preset = str(tmp_path / "stamped_preset.pdf")

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 100), "Bien ban nghiem thu", fontsize=14)
    doc.save(src_pdf)
    doc.close()

    res_custom = stamp_business_badge_pdf(
        src_pdf,
        out_custom,
        preset="DA_DUYET",
        x_pct=0.32,
        y_pct=0.68,
    )
    assert res_custom["success"] is True
    assert res_custom["position"] == "custom"
    assert res_custom["x_pct"] == 0.32
    assert res_custom["y_pct"] == 0.68
    assert os.path.isfile(out_custom)

    res_preset = stamp_business_badge_pdf(
        src_pdf,
        out_preset,
        preset="DA_THANH_TOAN",
        position="bottom_left",
    )
    assert res_preset["success"] is True
    assert res_preset["position"] == "bottom_left"
    assert res_preset["x_pct"] is None
    assert os.path.isfile(out_preset)
