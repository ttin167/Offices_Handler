# -*- coding: utf-8 -*-
"""Automated tests for v5.1.0 Clean Before Send, Template Library, Pipeline & 56 MCP Tools."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from docx import Document
from openpyxl.comments import Comment

from core.pipeline.engine import run_pipeline
from core.security.clean_before_send import clean_before_send
from core.templates_store import TemplateLibraryStore
from server.mcp_server import TOOL_DEFINITIONS, TOOL_DISPATCHER, handle_rpc_request
from server.routes import router


def test_clean_before_send_docx_and_xlsx(tmp_path: Path) -> None:
    # DOCX
    doc_p = tmp_path / "memo.docx"
    d = Document()
    d.core_properties.author = "Secret Author"
    d.add_paragraph("Tài liệu gửi khách hàng. CCCD: 001095012345.")
    d.save(str(doc_p))

    out_doc = tmp_path / "memo_clean.docx"
    r_d = clean_before_send(str(doc_p), output_path=str(out_doc), redact_pii=True)
    assert r_d["ok"] is True
    assert out_doc.is_file()
    assert len(r_d["actions_taken"]) >= 2

    # XLSX with formula & comment
    xl_p = tmp_path / "finance.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws["A1"] = 100
    ws["A2"] = 200
    ws["A3"] = "=SUM(A1:A2)"
    ws["A1"].comment = Comment("Private margin", "CFO")
    wb.save(str(xl_p))

    out_xl = tmp_path / "finance_clean.xlsx"
    r_x = clean_before_send(str(xl_p), output_path=str(out_xl), paste_excel_values=True)
    assert r_x["ok"] is True
    wb_c = openpyxl.load_workbook(str(out_xl), data_only=False)
    ws_c = wb_c.active
    assert ws_c is not None
    assert ws_c["A1"].comment is None
    assert ws_c["A3"].value == 300


def test_template_library_store_crud(tmp_path: Path) -> None:
    store = TemplateLibraryStore(
        db_path=str(tmp_path / "templates.db"),
        templates_dir=str(tmp_path / "tpl_files"),
    )
    sample = tmp_path / "hop_dong_mau.docx"
    d = Document()
    d.add_paragraph("Hợp đồng mẫu {{BenA}}")
    d.save(str(sample))

    saved = store.save_template(
        str(sample),
        name="Hợp đồng Lao động 2026",
        category="hop_dong",
        description="Dùng cho nhân sự mới",
        tags="hr,hdld",
    )
    assert saved["id"].startswith("TPL-")
    assert saved["doc_type"] == "docx"
    assert saved["recommended_tool"] == "word-quick-patch"

    listed = store.list_templates(category="hop_dong", search="Lao động")
    assert len(listed) == 1

    inst = store.instantiate_template(saved["id"], dest_dir=str(tmp_path / "work"))
    assert inst["ok"] is True
    assert Path(inst["file_path"]).is_file()
    assert store.get_template(saved["id"])["usage_count"] == 1

    assert store.delete_template(saved["id"]) is True
    assert store.list_templates() == []


def test_pipeline_v51_actions(tmp_path: Path) -> None:
    xl = tmp_path / "merged_pipe.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["Nhom", "GiaTri"])
    ws.append(["A", 10])
    ws.append([None, 20])
    ws.merge_cells("A2:A3")
    wb.save(str(xl))

    res = run_pipeline(
        str(xl),
        {
            "name": "Unmerge then Clean",
            "steps": [
                {"action": "xlsx_unmerge_fill", "params": {}},
                {"action": "clean_before_send", "params": {"paste_excel_values": False}},
            ],
        },
        work_dir=str(tmp_path),
    )
    assert res["success"] is True
    assert Path(res["output_file"]).is_file()


def test_v51_routes_and_56_mcp_tools_registered() -> None:
    # Verify >= 56 MCP tools registered and wired to dispatcher
    assert len(TOOL_DEFINITIONS) >= 56
    for td in TOOL_DEFINITIONS:
        assert td["name"] in TOOL_DISPATCHER, f"Missing dispatcher for MCP tool {td['name']}"

    rpc_res = handle_rpc_request({"jsonrpc": "2.0", "id": 1, "method": "tools/list", "params": {}})
    assert rpc_res is not None
    assert len(rpc_res["result"]["tools"]) >= 56

    # Verify key v5.1.0 REST routes registered
    exact_paths = {path for _, path in router._exact_routes.keys()}
    for expected in (
        "/api/xlsx/unmerge-fill",
        "/api/xlsx/unpivot",
        "/api/xlsx/reconcile",
        "/api/xlsx/vn-enrich",
        "/api/xlsx/sheet-ops",
        "/api/xlsx/finalize",
        "/api/xlsx/tracker/update",
        "/api/xlsx/tracker/delete",
        "/api/docx/clean-revisions",
        "/api/pdf/verify-sign",
        "/api/pdf/dynamic-stamp",
        "/api/pptx/inspect-tokens",
        "/api/pptx/patch",
        "/api/pptx/compress",
        "/api/security/clean-before-send",
        "/api/pipeline/run-batch",
        "/api/templates",
        "/api/templates/save",
    ):
        assert expected in exact_paths, f"Missing REST route: {expected}"
