# -*- coding: utf-8 -*-
"""
tests/test_v60_batch1_architecture.py — Verification Suite for v6.0.0 Batch 1 (Phase 0 -> 3).

Covers:
1. Phase 1: `core/contracts.py` + TypeScript sync `--check`, shared `core/utils/*` & `core/docx/oxml_helpers.py`
2. Phase 2: `MiddlewareChain` Host DNS-rebinding guard, `SchemaValidator`, `PersistentJobQueue` cancellation + `ProcessPoolExecutor`, MCP v2 (`resources/list`, `resources/read`, `prompts/list`, `prompts/get`, `notifications/progress`, HTTP `/api/mcp`)
3. Phase 3: Ephemeral 256-bit token + HTML meta injection + `?api_key=` rejection, hardened `resolve_workspace_file`, DOM `SafeEmailHTMLSanitizer`, RFC 3161 TSA ASN.1 DER builder & PAdES `/DSS` LTV store
"""

from __future__ import annotations

import io
import json
import sqlite3
import subprocess
import sys
import time
from pathlib import Path

import pymupdf as fitz
import pytest

from core.converter.email_handler import _sanitize_email_html
from core.converter.pdf_toolkit import crypto_sign_pdf, verify_pdf_crypto_signature
from core.security.win_cert_signer import build_rfc3161_timestamp_request
from server.app import OfficeApiHandler, init_ephemeral_session_token
from server.job_queue import PersistentJobQueue, is_job_cancelled
from server.mcp_server import handle_rpc_request
from server.routes import Router
from server.routes.base import resolve_workspace_file
from server.schema_validator import validate_endpoint_payload


def _sample_process_job(value: int, db_path: str, job_id: str) -> dict:
    """Top-level picklable test worker checking cross-process SQLite cancellation."""
    if is_job_cancelled(db_path, job_id):
        return {"cancelled": True}
    return {"doubled": value * 2, "job_id": job_id}


def test_ts_contracts_sync_script_passes() -> None:
    proc = subprocess.run(
        [sys.executable, "tools/export_ts_contracts.py", "--check"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stdout + proc.stderr
    assert "[OK]" in proc.stdout


def test_schema_validator_checks_contract_rules() -> None:
    assert validate_endpoint_payload("POST", "/api/jobs/submit", {"action": "convert"}) is None
    err = validate_endpoint_payload("POST", "/api/jobs/submit", {"action": ""})
    assert err is not None and "empty" in err.lower()
    err_type = validate_endpoint_payload("POST", "/api/jobs/submit", {"action": 123})
    assert err_type is not None and "expected" in err_type.lower()


def test_ephemeral_token_host_guard_and_html_injection(monkeypatch) -> None:
    import server.app as app_mod

    class _MockHandler(OfficeApiHandler):
        def __init__(self, headers, path="/api/info", method="GET"):
            self.rfile = io.BytesIO(b"")
            self.wfile = io.BytesIO()
            self.path = path
            self.command = method
            self.requestline = f"{method} {path} HTTP/1.1"
            self.headers = headers
            self.client_address = ("127.0.0.1", 54321)
            self._headers_buffer = []

        def send_response(self, code, message=None):
            self.status_code = code

        def send_header(self, keyword, value):
            self._headers_buffer.append((keyword, value))

        def end_headers(self):
            pass

    orig_ephemeral = app_mod.EPHEMERAL_SESSION_TOKEN
    try:
        tok = init_ephemeral_session_token(force_new=True)
        assert len(tok) >= 32

        # 1. Host header spoofing (DNS rebinding) blocked with 403
        h_evil_host = _MockHandler({"Host": "evil.attacker:8000", "X-Session-Token": tok})
        assert h_evil_host._run_security_middleware("GET", "/api/info") is False
        assert h_evil_host.status_code == 403

        # 2. Query string ?api_key= rejected even with active ephemeral token
        h_q = _MockHandler({"Host": "127.0.0.1:8000"}, path=f"/api/info?api_key={tok}")
        assert h_q._run_security_middleware("GET", f"/api/info?api_key={tok}") is False
        assert h_q.status_code == 401

        # 3. Valid X-Session-Token + loopback Host passes
        h_ok = _MockHandler({"Host": "127.0.0.1:8000", "X-Session-Token": tok})
        assert h_ok._run_security_middleware("GET", "/api/info") is True

        # 4. Serving index.html injects <meta name="ag-session-token"> and SameSite=Strict cookie
        h_idx = _MockHandler({"Host": "127.0.0.1:8000"}, path="/index.html")
        h_idx._serve_static_file("/")
        assert h_idx.status_code == 200
        body_html = h_idx.wfile.getvalue().decode("utf-8", errors="replace")
        assert f'<meta name="ag-session-token" content="{tok}"' in body_html
        hdrs = dict(h_idx._headers_buffer)
        assert f"ag_session={tok}" in hdrs.get("Set-Cookie", "")
        assert "SameSite=Strict" in hdrs.get("Set-Cookie", "")
    finally:
        app_mod.EPHEMERAL_SESSION_TOKEN = orig_ephemeral


def test_job_queue_cancel_and_process_pool(tmp_path: Path) -> None:
    db_file = str(tmp_path / "queue_v6.db")
    q = PersistentJobQueue(db_path=db_file, max_workers=2)
    try:
        # 1. ProcessPoolExecutor top-level picklable job (no threading.Event!)
        proc_job_id = q.submit_job(
            "process_double",
            {"value": 21},
            runner_fn=_sample_process_job,
            execution_mode="process",
            process_args=(21, db_file, "proc_check"),
        )
        for _ in range(80):
            snap = q.get_job(proc_job_id)
            if snap and snap["status"] in ("completed", "failed"):
                break
            time.sleep(0.05)
        snap_done = q.get_job(proc_job_id)
        assert snap_done is not None
        assert snap_done["status"] == "completed", snap_done.get("error")
        assert snap_done["result"]["doubled"] == 42

        # 2. Cooperative cancellation via SQLite status + cancel route
        slow_id = q.submit_job("slow_task", {}, runner_fn=None)
        cancel_res = q.cancel_job(slow_id, reason="Test abort")
        assert cancel_res["success"] is True
        assert cancel_res["status"] == "cancelled"
        assert is_job_cancelled(db_file, slow_id) is True

        # Cancel POST route also registered
        assert Router.get_instance().match("POST", "/api/jobs/job_123/cancel") is not None
    finally:
        q.close()


def test_mcp_v2_resources_prompts_progress_and_http() -> None:
    # 1. Initialize exposes resources + prompts capabilities
    init_res = handle_rpc_request({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
    caps = init_res["result"]["capabilities"]
    assert "tools" in caps and "resources" in caps and "prompts" in caps

    # 2. resources/list & resources/read
    r_list = handle_rpc_request({"jsonrpc": "2.0", "id": 2, "method": "resources/list"})
    uris = [r["uri"] for r in r_list["result"]["resources"]]
    assert "antigravity://workspace/uploads" in uris
    assert "antigravity://system/doctor" in uris

    r_read = handle_rpc_request(
        {"jsonrpc": "2.0", "id": 3, "method": "resources/read", "params": {"uri": "antigravity://workspace/outputs"}}
    )
    assert len(r_read["result"]["contents"]) == 1
    assert "files" in r_read["result"]["contents"][0]["text"]

    # 3. prompts/list & prompts/get
    p_list = handle_rpc_request({"jsonrpc": "2.0", "id": 4, "method": "prompts/list"})
    p_names = [p["name"] for p in p_list["result"]["prompts"]]
    assert "nd30_official_document" in p_names
    p_get = handle_rpc_request(
        {
            "jsonrpc": "2.0",
            "id": 5,
            "method": "prompts/get",
            "params": {"name": "nd30_official_document", "arguments": {"file_path": "demo.docx"}},
        }
    )
    assert "demo.docx" in p_get["result"]["messages"][0]["content"]["text"]

    # 4. tools/call with _meta.progressToken emits notifications/progress
    emitted: list[dict] = []
    call_res = handle_rpc_request(
        {
            "jsonrpc": "2.0",
            "id": 6,
            "method": "tools/call",
            "params": {
                "name": "env_doctor",
                "arguments": {},
                "_meta": {"progressToken": "tok-42"},
            },
        },
        progress_callback=emitted.append,
    )
    assert call_res["result"]["isError"] is False
    assert any(
        n.get("method") == "notifications/progress" and n["params"]["progressToken"] == "tok-42"
        for n in emitted
    )

    # 5. HTTP MCP route registered at /api/mcp
    assert Router.get_instance().match("GET", "/api/mcp") is not None
    assert Router.get_instance().match("POST", "/api/mcp") is not None


def test_sandbox_and_dom_email_xss_hardening() -> None:
    # Sensitive config/source files blocked even relative to workspace
    assert resolve_workspace_file("pyproject.toml") is None
    assert resolve_workspace_file("server/app.py") is None
    assert resolve_workspace_file(".env") is None
    assert resolve_workspace_file("examples/tracking/project_tracking.xlsx") is not None

    # SafeEmailHTMLSanitizer strips SVG onload, onerror, and control-char obfuscated javascript:
    dirty = (
        '<div><p>Xin chào</p>'
        '<script>alert(1)</script>'
        '<svg onload="fetch(1)"><circle /></svg>'
        '<img src="https://example.com/a.png" onerror="alert(2)">'
        '<a href="java\nscript:alert(3)">Click</a>'
        '<!-- <script>bad()</script> -->'
        '</div>'
    )
    clean = _sanitize_email_html(dirty)
    lower = clean.lower()
    assert "<script" not in lower
    assert "<svg" not in lower
    assert "onerror" not in lower
    assert "onload" not in lower
    assert "javascript:" not in lower
    assert "alert(" not in lower
    assert "Xin chào" in clean


def test_pades_ltv_dss_and_rfc3161_timestamp_req(tmp_path: Path) -> None:
    import hashlib

    der_req = build_rfc3161_timestamp_request(hashlib.sha256(b"test payload").digest())
    assert der_req[0] == 0x30  # ASN.1 SEQUENCE
    assert len(der_req) > 40

    src_pdf = tmp_path / "contract.pdf"
    signed_pdf = tmp_path / "contract_ltv.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Hop dong dien tu LTV v6.0")
    doc.save(str(src_pdf))
    doc.close()

    res = crypto_sign_pdf(
        pdf_path=str(src_pdf),
        output_path=str(signed_pdf),
        signer_name="Nguyen Van A",
        enable_ltv=True,
    )
    assert res["success"] is True
    assert res["ltv_dss"] is not None

    ver = verify_pdf_crypto_signature(str(signed_pdf))
    assert ver["is_signed"] is True
    assert ver["integrity_verified"] is True
    assert ver["ltv_dss_present"] is True


def test_standalone_mcp_http_security_guards(monkeypatch) -> None:
    import server.mcp.transport_http as mcp_http

    class _MockMcpHttpHandler(mcp_http._StandaloneMcpHttpHandler):
        max_payload_bytes = 256

        def __init__(self, headers, path="/api/mcp", method="GET", body_bytes=b""):
            self.rfile = io.BytesIO(body_bytes)
            self.wfile = io.BytesIO()
            self.path = path
            self.command = method
            self.requestline = f"{method} {path} HTTP/1.1"
            self.headers = headers
            self.client_address = ("127.0.0.1", 55555)
            self._headers_buffer = []
            self.status_code = 0

        def send_response(self, code, message=None):
            self.status_code = code

        def send_header(self, keyword, value):
            self._headers_buffer.append((keyword, value))

        def end_headers(self):
            pass

    monkeypatch.setenv("ANTIGRAVITY_DISABLE_LOCAL_TOKEN", "0")
    monkeypatch.delenv("ANTIGRAVITY_MCP_TOKEN", raising=False)
    monkeypatch.delenv("API_KEY", raising=False)
    monkeypatch.delenv("OFFICE_API_KEY", raising=False)
    tok = mcp_http.init_mcp_http_token(force_new=True, bind_host="127.0.0.1")
    assert len(tok) >= 32

    # 1. Wrong path -> 404
    h_404 = _MockMcpHttpHandler({"Host": "127.0.0.1:8765", "Authorization": f"Bearer {tok}"}, path="/other")
    h_404.do_GET()
    assert h_404.status_code == 404

    # 2. Unauthenticated -> 401
    h_unauth = _MockMcpHttpHandler({"Host": "127.0.0.1:8765"}, path="/api/mcp")
    h_unauth.do_GET()
    assert h_unauth.status_code == 401

    # 3. Spoofed Host (DNS rebinding) -> 403
    h_host = _MockMcpHttpHandler({"Host": "evil.attacker:8765", "Authorization": f"Bearer {tok}"}, path="/api/mcp")
    h_host.do_GET()
    assert h_host.status_code == 403

    # 4. Cross-origin Origin -> 403
    h_orig = _MockMcpHttpHandler(
        {"Host": "127.0.0.1:8765", "Origin": "https://evil.example", "Authorization": f"Bearer {tok}"},
        path="/api/mcp",
    )
    h_orig.do_GET()
    assert h_orig.status_code == 403

    # 5. Oversized payload -> 413
    h_big = _MockMcpHttpHandler(
        {"Host": "127.0.0.1:8765", "Authorization": f"Bearer {tok}", "Content-Length": "1024"},
        path="/api/mcp",
        method="POST",
        body_bytes=b"x" * 1024,
    )
    h_big.do_POST()
    assert h_big.status_code == 413

    # 6. Malformed JSON -> 400 (-32700)
    bad_json = b"{not-json"
    h_bad = _MockMcpHttpHandler(
        {"Host": "127.0.0.1:8765", "Authorization": f"Bearer {tok}", "Content-Length": str(len(bad_json))},
        path="/api/mcp",
        method="POST",
        body_bytes=bad_json,
    )
    h_bad.do_POST()
    assert h_bad.status_code == 400
    assert json.loads(h_bad.wfile.getvalue().decode("utf-8"))["error"]["code"] == -32700

    # 7. Non-dict primitive JSON -> 400 (-32600)
    prim_json = b"123"
    h_prim = _MockMcpHttpHandler(
        {"Host": "127.0.0.1:8765", "Authorization": f"Bearer {tok}", "Content-Length": str(len(prim_json))},
        path="/api/mcp",
        method="POST",
        body_bytes=prim_json,
    )
    h_prim.do_POST()
    assert h_prim.status_code == 400
    assert json.loads(h_prim.wfile.getvalue().decode("utf-8"))["error"]["code"] == -32600

    # 8. Valid authenticated manifest + initialize -> 200
    h_ok_get = _MockMcpHttpHandler({"Host": "127.0.0.1:8765", "Authorization": f"Bearer {tok}"}, path="/api/mcp")
    h_ok_get.do_GET()
    assert h_ok_get.status_code == 200
    assert json.loads(h_ok_get.wfile.getvalue().decode("utf-8"))["transport"] == "streamable-http"

    init_body = json.dumps({"jsonrpc": "2.0", "id": 9, "method": "initialize", "params": {}}).encode("utf-8")
    h_ok_post = _MockMcpHttpHandler(
        {"Host": "127.0.0.1:8765", "X-Session-Token": tok, "Content-Length": str(len(init_body))},
        path="/api/mcp",
        method="POST",
        body_bytes=init_body,
    )
    h_ok_post.do_POST()
    assert h_ok_post.status_code == 200
    assert json.loads(h_ok_post.wfile.getvalue().decode("utf-8"))["id"] == 9
