# -*- coding: utf-8 -*-
"""
Unit & integration tests for server/ audit fixes (server-1-5..15, server-2-10..15).
"""

from __future__ import annotations

import io
import json
import os
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List
from unittest.mock import patch

import openpyxl
import pymupdf
import pytest

from server.app import OfficeApiHandler, _parse_slide_indices, export_pptx_slides
from server.jobs.runners import execute_job_action
from server.mcp.registry import handle_rpc_request
from server.mcp.tools_diagrams import execute_pptx_template_patch, execute_pptx_toolkit
from server.mcp.tools_docs import execute_doc_writing_style
from server.mcp.tools_pdf import TOOL_DEFINITIONS as PDF_TOOL_DEFS, execute_pdf_advanced_split_stamp
from server.mcp.tools_xlsx import (
    execute_xlsx_evaluate_formulas,
    execute_xlsx_security_lock,
    execute_xlsx_tracker_manage,
    execute_xlsx_xlookup_join,
)
from server.mcp.transport_http import handle_mcp_http_post
from server.routes.base import read_json_body
from server.routes.copilot_routes import handle_copilot_chat
from server.routes.file_routes import handle_file_upload
from server.routes.job_routes import handle_jobs_submit
from server.routes.qa_routes import handle_qa_audit
from server.routes.xlsx_routes import handle_xlsx_inspect_schema, handle_xlsx_set_cell


class _MockHttpHandler:
    def __init__(
        self,
        body: bytes = b"",
        headers: Dict[str, str] | None = None,
    ) -> None:
        self.headers = dict(headers or {})
        if body and "Content-Length" not in self.headers:
            self.headers["Content-Length"] = str(len(body))
        self.rfile = io.BytesIO(body)
        self.wfile = io.BytesIO()
        self.status_code: int = 200
        self.sent_headers: List[tuple[str, str]] = []
        self.json_payload: Any = None

    def send_response(self, code: int) -> None:
        self.status_code = code

    def send_header(self, key: str, value: str) -> None:
        self.sent_headers.append((key, value))

    def end_headers(self) -> None:
        return None

    def _send_json(self, data: Any, status: int = 200) -> None:
        self.status_code = status
        self.json_payload = data


def test_mcp_rpc_validation_and_sanitized_errors() -> None:
    # Non-dict JSON-RPC payloads return -32600 cleanly
    for bad in ([1, 2], None, "ping", 42):
        resp = handle_rpc_request(bad)  # type: ignore[arg-type]
        assert resp is not None
        assert resp["error"]["code"] == -32600

    # Non-dict params / arguments return -32602
    bad_params = handle_rpc_request({"jsonrpc": "2.0", "id": 1, "method": "ping", "params": ["x"]})
    assert bad_params is not None and bad_params["error"]["code"] == -32602

    bad_args = handle_rpc_request(
        {"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {"name": "env_doctor", "arguments": ["bad"]}}
    )
    assert bad_args is not None and bad_args["error"]["code"] == -32602

    # arguments=null normalizes to {}
    ok_null = handle_rpc_request(
        {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "env_doctor", "arguments": None}}
    )
    assert ok_null is not None and ok_null["result"]["isError"] is False

    # Tool exception must NOT leak full traceback in JSON-RPC response
    with patch.dict("server.mcp.registry.TOOL_DISPATCHER", {"env_doctor": lambda _a: (_ for _ in ()).throw(RuntimeError("boom secret"))}):
        err_resp = handle_rpc_request(
            {"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": "env_doctor", "arguments": {}}}
        )
    assert err_resp is not None and err_resp["result"]["isError"] is True
    err_body = json.loads(err_resp["result"]["content"][0]["text"])
    assert "traceback" not in err_body
    assert err_body["error_type"] == "RuntimeError"


def test_mcp_http_post_json_batch_and_sse() -> None:
    # Single JSON-RPC POST
    h_single = _MockHttpHandler(json.dumps({"jsonrpc": "2.0", "id": 1, "method": "ping"}).encode("utf-8"))
    handle_mcp_http_post(h_single)
    assert h_single.status_code == 200
    assert h_single.json_payload["id"] == 1

    # Batch array POST (must work despite dict-only default on normal REST endpoints)
    batch_body = json.dumps(
        [
            {"jsonrpc": "2.0", "id": 10, "method": "ping"},
            {"jsonrpc": "2.0", "id": 11, "method": "ping"},
        ]
    ).encode("utf-8")
    h_batch = _MockHttpHandler(batch_body)
    handle_mcp_http_post(h_batch)
    assert h_batch.status_code == 200
    assert isinstance(h_batch.json_payload, list)
    assert [r["id"] for r in h_batch.json_payload] == [10, 11]

    # SSE response mode
    h_sse = _MockHttpHandler(
        json.dumps({"jsonrpc": "2.0", "id": 20, "method": "ping"}).encode("utf-8"),
        headers={"Accept": "text/event-stream"},
    )
    handle_mcp_http_post(h_sse)
    assert h_sse.status_code == 200
    raw_sse = h_sse.wfile.getvalue().decode("utf-8")
    assert "event: message" in raw_sse
    assert '"id": 20' in raw_sse


def test_mcp_pdf_xlsx_pptx_docs_handlers_schema_and_unknown_actions(tmp_path: Path) -> None:
    # server-1-11: pdf_quick_tools schema exposes form_data, flatten, permissions, remove_blank, side
    pdf_schema = next(d for d in PDF_TOOL_DEFS if d["name"] == "pdf_quick_tools")["inputSchema"]["properties"]
    for key in ("form_data", "flatten", "remove_blank", "allow_print", "allow_copy", "allow_modify", "side"):
        assert key in pdf_schema

    # server-1-5 & server-1-10: xlookup optional right_path + evaluate_formulas closes workbook & evaluates once
    wb_path = tmp_path / "calc.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Main"
    ws.append(["ID", "Val", "Double"])
    ws.append(["A1", 10, "=B2*2"])
    ws2 = wb.create_sheet("Lookup")
    ws2.append(["ID", "Tag"])
    ws2.append(["A1", "VIP"])
    wb.save(wb_path)
    wb.close()

    eval_out = tmp_path / "calc_eval.xlsx"
    with patch("core.xlsx.formula_evaluator.populate_cached_values", side_effect=AssertionError("should not double-evaluate")):
        eval_res = execute_xlsx_evaluate_formulas({"file_path": str(wb_path), "output_path": str(eval_out)})
    assert eval_res["success"] is True
    assert eval_res["formulas_evaluated"] == 1
    # Verify workbook handle was closed (Windows unlink succeeds immediately)
    eval_out.unlink()

    join_out = tmp_path / "joined.xlsx"
    join_res = execute_xlsx_xlookup_join(
        {
            "left_path": str(wb_path),
            "left_key": "ID",
            "return_cols": ["Tag"],
            "left_sheet": "Main",
            "right_sheet": "Lookup",
            "output_path": str(join_out),
        }
    )
    assert join_res.get("output_path") is not None
    assert join_out.is_file()

    # server-1-13: unknown action values raise ValueError instead of mutating
    with pytest.raises(ValueError):
        execute_pdf_advanced_split_stamp({"action": "bogus", "pdf_path": "a.pdf", "output_path": "b.pdf"})
    with pytest.raises(ValueError):
        execute_pptx_template_patch({"action": "bogus", "template_path": "a.pptx"})
    with pytest.raises(ValueError):
        execute_pptx_toolkit({"action": "bogus", "input_path": "a.pptx"})
    with pytest.raises(ValueError):
        execute_xlsx_tracker_manage({"action": "bogus"})
    with pytest.raises(ValueError):
        execute_xlsx_security_lock({"action": "bogus", "input_path": str(wb_path), "password": "pw"})

    fake_docx = tmp_path / "doc.docx"
    fake_docx.write_bytes(b"PK")
    with pytest.raises(ValueError):
        execute_doc_writing_style({"action": "bogus", "file_path": str(fake_docx)})


def test_server_db_closes_connections_and_sets_busy_timeout(tmp_path: Path) -> None:
    import server.db as db_mod

    custom_db = tmp_path / "test_history.db"
    with patch.object(db_mod, "OUTPUT_DIR", str(tmp_path)), patch.object(db_mod, "DB_PATH", str(custom_db)):
        conn = db_mod.get_db_connection()
        try:
            timeout_val = conn.execute("PRAGMA busy_timeout;").fetchone()[0]
            assert timeout_val == 5000
        finally:
            conn.close()

        row_id = db_mod.record_history("convert", "a.docx", "a.pdf", str(tmp_path / "a.pdf"), 123)
        assert row_id > 0
        recent = db_mod.get_recent_history(limit=5)
        assert len(recent) == 1
        assert db_mod.delete_history_item(row_id) is True
        assert db_mod.clear_history() is True

    # Windows unlink proves no lingering open sqlite3 connections
    for suffix in ("", "-wal", "-shm"):
        p = Path(str(custom_db) + suffix)
        if p.exists():
            p.unlink()


def test_export_pptx_fallback_slide_ranges_and_cleanup(tmp_path: Path) -> None:
    assert _parse_slide_indices("1-3, 5", 6) == [1, 2, 3, 5]
    assert _parse_slide_indices("all", 3) == [1, 2, 3]

    pptx_fake = tmp_path / "deck.pptx"
    pptx_fake.write_bytes(b"fake")
    out_dir = tmp_path / "previews"

    created_temp_dirs: List[str] = []

    def _fake_soffice(cmd, **kwargs):
        outdir = cmd[cmd.index("--outdir") + 1]
        created_temp_dirs.append(outdir)
        pdf_path = os.path.join(outdir, "deck.pdf")
        doc = pymupdf.open()
        for idx in range(4):
            pg = doc.new_page()
            pg.insert_text((72, 72), f"Slide {idx + 1}")
        doc.save(pdf_path)
        doc.close()

    with patch("server.app.sys.platform", "linux"), patch("server.app.subprocess.run", side_effect=_fake_soffice):
        exported = export_pptx_slides(str(pptx_fake), str(out_dir), slides_arg="1-2, 4")

    assert [item["slide"] for item in exported] == [1, 2, 4]
    assert len(created_temp_dirs) == 1
    assert not os.path.exists(created_temp_dirs[0])


def test_job_submit_forwards_execution_mode_and_batch_convert_no_race(tmp_path: Path) -> None:
    # 1. Live OfficeApiHandler signature accepts & forwards execution_mode="process"
    captured: Dict[str, Any] = {}

    class _HandlerWithMode(_MockHttpHandler):
        def _dispatch_job_submission(self, action: str, p: Dict[str, Any], execution_mode: str = "thread") -> str:
            captured["action"] = action
            captured["execution_mode"] = execution_mode
            return "job-proc-1"

    body = json.dumps({"action": "convert", "execution_mode": "process", "payload": {}}).encode("utf-8")
    h = _HandlerWithMode(body)
    handle_jobs_submit(h)
    assert h.status_code == 200
    assert captured["execution_mode"] == "process"

    # Also verify OfficeApiHandler._dispatch_job_submission forwards execution_mode
    with patch("server.app.dispatch_job_submission", return_value="job-proc-2") as mock_disp:
        dummy_api = object.__new__(OfficeApiHandler)
        jid = OfficeApiHandler._dispatch_job_submission(dummy_api, "convert", {"x": 1}, execution_mode="process")
    assert jid == "job-proc-2"
    mock_disp.assert_called_once_with("convert", {"x": 1}, execution_mode="process")

    # 2. batch-convert with identical basenames isolates item directories (no os.replace race)
    d1 = tmp_path / "dir1"
    d2 = tmp_path / "dir2"
    d1.mkdir()
    d2.mkdir()
    f1 = d1 / "same.md"
    f2 = d2 / "same.md"
    f1.write_text("# Doc 1\nBody 1", encoding="utf-8")
    f2.write_text("# Doc 2\nBody 2", encoding="utf-8")

    out_dir = tmp_path / "out"
    out_dir.mkdir()

    def _fake_convert(source_path: str, target_path: str, target_ext: str, **kwargs):
        Path(target_path).write_text(f"converted:{source_path}", encoding="utf-8")
        return True, target_path, 0.01

    with patch("server.jobs.runners._resolve_input", side_effect=lambda p: p if os.path.isfile(p) else None), \
         patch("server.jobs.runners.get_output_dir", return_value=str(out_dir)), \
         patch("server.jobs.runners.convert_universal", side_effect=_fake_convert), \
         patch("server.jobs.runners.record_history", return_value=1):
        res = execute_job_action(
            "batch-convert",
            {"file_paths": [str(f1), str(f2)], "target_ext": ".md", "output_name": "dup_batch.zip"},
            lambda _pct, _msg: None,
            job_id="j-batch-1",
            db_path=str(tmp_path / "jobs.db"),
        )

    assert res["succeeded_count"] == 2
    assert res["failed_count"] == 0
    zip_out = out_dir / res["filename"]
    with zipfile.ZipFile(zip_out, "r") as zf:
        names = zf.namelist()
        assert len(names) == 2
        contents = {zf.read(n).decode("utf-8") for n in names}
        assert len(contents) == 2


def test_qa_audit_security_error_and_xlsx_inspect_schema_error(tmp_path: Path) -> None:
    # server-2-11: security scan exception must mark passed=False
    sample_pdf = tmp_path / "doc.pdf"
    doc = pymupdf.open()
    doc.new_page()
    doc.save(sample_pdf)
    doc.close()

    h_qa = _MockHttpHandler(json.dumps({"file_path": str(sample_pdf), "security": True}).encode("utf-8"))
    with patch("server.routes.qa_routes.resolve_body_file", return_value=(str(sample_pdf), str(sample_pdf))), \
         patch("tools.unified_qa_diagnostic.DocumentSecurityDiagnosticEngine.diagnose", side_effect=RuntimeError("scanner failed")):
        handle_qa_audit(h_qa)
    assert h_qa.status_code == 200
    assert h_qa.json_payload["passed"] is False
    assert h_qa.json_payload["critical_count"] >= 1
    assert "security_error" in h_qa.json_payload["metrics"]

    # server-2-13: .xlsb conversion error returns HTTP 400 and cleans temp dir
    fake_xlsb = tmp_path / "broken.xlsb"
    fake_xlsb.write_bytes(b"not-a-valid-xlsb")
    h_xlsb = _MockHttpHandler(json.dumps({"file_path": str(fake_xlsb)}).encode("utf-8"))
    before_dirs = set(os.listdir(tempfile.gettempdir()))
    with patch("server.routes.xlsx_routes._resolve_required_input", return_value=str(fake_xlsb)), \
         patch("core.xlsx.advanced_formats.convert_xlsb_to_xlsx", side_effect=RuntimeError("xlsb decode failed")):
        handle_xlsx_inspect_schema(h_xlsb)
    assert h_xlsb.status_code == 400
    after_dirs = set(os.listdir(tempfile.gettempdir()))
    assert not [d for d in (after_dirs - before_dirs) if d.startswith("xlsx_inspect_")]


def test_read_json_body_file_upload_and_schema_validator_routes(tmp_path: Path) -> None:
    # server-2-12: non-dict JSON raises ValueError
    with pytest.raises(ValueError):
        read_json_body(_MockHttpHandler(b"[1, 2, 3]"))
    with pytest.raises(ValueError):
        read_json_body(_MockHttpHandler(b'"just a string"'))
    with pytest.raises(ValueError):
        read_json_body(_MockHttpHandler(b"", headers={"Content-Length": "-5"}))

    # server-2-14: file upload edge cases
    with patch("server.app.UPLOAD_DIR", str(tmp_path)):
        h_neg = _MockHttpHandler(b"", headers={"Content-Length": "-10"})
        handle_file_upload(h_neg)
        assert h_neg.status_code == 400

        h_bad_b64 = _MockHttpHandler(json.dumps({"filename": "x.txt", "data": "%%%NOT_BASE64%%%"}).encode("utf-8"))
        handle_file_upload(h_bad_b64, content_type="application/json")
        assert h_bad_b64.status_code == 400

        h_bad_fname = _MockHttpHandler(json.dumps({"filename": 123, "data": "QQ=="}).encode("utf-8"))
        handle_file_upload(h_bad_fname, content_type="application/json")
        assert h_bad_fname.status_code == 400

        # Multipart with trailing semicolon charset param after boundary
        mp_body = (
            b"--BOUND999\r\n"
            b'Content-Disposition: form-data; name="file"; filename="hello.txt"\r\n'
            b"Content-Type: text/plain\r\n\r\n"
            b"hello world\r\n"
            b"--BOUND999--\r\n"
        )
        h_mp = _MockHttpHandler(
            mp_body,
            headers={"Content-Type": "multipart/form-data; boundary=BOUND999; charset=utf-8"},
        )
        handle_file_upload(h_mp, content_type="multipart/form-data; boundary=BOUND999; charset=utf-8")
        assert h_mp.status_code == 200
        assert h_mp.json_payload["success"] is True
        assert (tmp_path / "hello.txt").read_text(encoding="utf-8") == "hello world"

    # server-2-15: schema_validator invoked on /api/copilot/chat & /api/xlsx/set-cell
    h_chat = _MockHttpHandler(json.dumps({"prompt": 12345}).encode("utf-8"))
    handle_copilot_chat(h_chat)
    assert h_chat.status_code == 400

    h_cell = _MockHttpHandler(json.dumps({"cell": 999}).encode("utf-8"))
    handle_xlsx_set_cell(h_cell)
    assert h_cell.status_code == 400
