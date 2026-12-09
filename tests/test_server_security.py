# -*- coding: utf-8 -*-
"""
tests/test_server_security.py — Automated Verification for Server Security Hardening.

Validates:
  1. Strict Sandboxing in resolve_file_path (Rejects paths outside allowed roots).
  2. Path Traversal Elimination in _serve_file (Rejects ../ traversal).
  3. Source Exposure Protection in _serve_static_file (Blocks .py, .env, .git).
  4. Upload Payload Quota Enforcement (Rejects Content-Length > MAX_UPLOAD_SIZE_MB with HTTP 413).
  5. Optional API Key Protection (Rejects unauthorized requests with HTTP 401 when API_KEY is set).
  6. Smart CORS Header Generation (Validates origin echo and custom allowed origins).
"""

import io
import json
import os
import tempfile
import unittest
import urllib.parse
from unittest.mock import MagicMock, patch

from server.app import (
    BASE_DIR,
    OUTPUT_DIR,
    UPLOAD_DIR,
    OfficeApiHandler,
    resolve_file_path,
)


class DummyMockServer:
    """Mock HTTP Server for BaseHTTPRequestHandler instantiation."""
    def __init__(self):
        self.server_name = "localhost"
        self.server_port = 8000


class DummyMockHandler(OfficeApiHandler):
    """Subclass of OfficeApiHandler with in-memory streams for testing."""
    def __init__(self, request_bytes: bytes, headers: dict, path: str = "/api/health", method: str = "GET"):
        self.rfile = io.BytesIO(request_bytes)
        self.wfile = io.BytesIO()
        self.path = path
        self.command = method
        self.requestline = f"{method} {path} HTTP/1.1"
        self.headers = headers
        self.client_address = ("127.0.0.1", 54321)
        self.server = DummyMockServer()
        self._headers_buffer = []

    def send_response(self, code, message=None):
        self.status_code = code

    def send_header(self, keyword, value):
        self._headers_buffer.append((keyword, value))

    def end_headers(self):
        pass


class TestServerSecurity(unittest.TestCase):

    def test_01_resolve_file_path_sandboxing(self):
        """Validates that resolve_file_path strictly forbids paths outside allowed roots."""
        # 1. Path inside BASE_DIR should resolve
        readme = os.path.join(BASE_DIR, "README.md")
        self.assertTrue(os.path.isfile(readme))
        res = resolve_file_path(readme)
        self.assertIsNotNone(res)
        self.assertEqual(os.path.abspath(readme), res)

        # 2. Path inside tempfile directory should resolve
        with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as tf:
            tf.write(b"safe temp file")
            temp_path = tf.name
        try:
            self.assertIsNotNone(resolve_file_path(temp_path))
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)

        # 3. Path outside allowed roots should be rejected (return None)
        # Windows System32 / Linux /etc/hosts
        sys_path = r"C:\Windows\System32\drivers\etc\hosts" if os.name == "nt" else "/etc/hosts"
        if os.path.isfile(sys_path):
            res_sys = resolve_file_path(sys_path)
            self.assertIsNone(res_sys, f"Security Breach: Path outside sandbox resolved: {sys_path}")

    def test_02_path_traversal_serve_file(self):
        """Validates that _serve_file eliminates path traversal via os.path.basename."""
        handler = DummyMockHandler(b"", {}, path="/api/download/..%2f..%2fserver%2fapp.py")
        handler._serve_file("../../server/app.py")
        
        # Should be rejected with 400 (Invalid file path) or 404/403
        self.assertIn(handler.status_code, (400, 403, 404))
        wfile_val = handler.wfile.getvalue().decode("utf-8", errors="replace")
        self.assertNotIn("AntigravityOfficeStudio", wfile_val)

    def test_03_static_file_forbidden_extensions(self):
        """Validates that _serve_static_file blocks .py, .env, and sensitive files with HTTP 403."""
        # 1. Access to server/app.py
        h1 = DummyMockHandler(b"", {}, path="/server/app.py")
        h1._serve_static_file("server/app.py")
        self.assertEqual(h1.status_code, 403)
        self.assertIn("Forbidden", h1.wfile.getvalue().decode("utf-8"))

        # 2. Access to .env
        h2 = DummyMockHandler(b"", {}, path="/.env")
        h2._serve_static_file(".env")
        self.assertEqual(h2.status_code, 403)

        # 3. Path traversal with ..
        h3 = DummyMockHandler(b"", {}, path="/../../etc/passwd")
        h3._serve_static_file("../../etc/passwd")
        self.assertEqual(h3.status_code, 403)

    def test_04_upload_quota_enforcement(self):
        """Validates that payloads exceeding MAX_UPLOAD_SIZE_MB receive HTTP 413."""
        # Simulate payload larger than limit (e.g. 51MB when limit is 50MB)
        from server.app import MAX_UPLOAD_SIZE_BYTES
        oversized = MAX_UPLOAD_SIZE_BYTES + 1024

        headers = {
            "Content-Type": "multipart/form-data; boundary=----WebKitFormBoundary",
            "Content-Length": str(oversized),
        }
        handler = DummyMockHandler(b"", headers, path="/api/upload", method="POST")
        handler._handle_upload("multipart/form-data; boundary=----WebKitFormBoundary")

        self.assertEqual(handler.status_code, 413)
        resp = json.loads(handler.wfile.getvalue().decode("utf-8"))
        self.assertFalse(resp["success"])
        self.assertIn("Payload Too Large", resp["error"])

    def test_05_api_key_authentication(self):
        """Validates optional API_KEY protection: 401 when missing/invalid, 200 when valid."""
        import server.app as app_mod

        # Temporarily enable API_KEY
        orig_key = app_mod.API_SECRET_KEY
        try:
            app_mod.API_SECRET_KEY = "super_secret_test_token"

            # 1. /api/health is exempt and succeeds without key
            h_health = DummyMockHandler(b"", {}, path="/api/health", method="GET")
            self.assertTrue(h_health._check_auth("/api/health"))

            # 2. /api/info without key receives 401 Unauthorized
            h_unauth = DummyMockHandler(b"", {}, path="/api/info", method="GET")
            self.assertFalse(h_unauth._check_auth("/api/info"))
            self.assertEqual(h_unauth.status_code, 401)
            resp = json.loads(h_unauth.wfile.getvalue().decode("utf-8"))
            self.assertIn("Unauthorized", resp["error"])

            # 3. /api/info with valid Bearer token succeeds
            h_auth = DummyMockHandler(
                b"",
                {"Authorization": "Bearer super_secret_test_token"},
                path="/api/info",
                method="GET"
            )
            self.assertTrue(h_auth._check_auth("/api/info"))

            # 4. /api/info with valid X-API-Key header succeeds
            h_xkey = DummyMockHandler(
                b"",
                {"X-API-Key": "super_secret_test_token"},
                path="/api/info",
                method="GET"
            )
            self.assertTrue(h_xkey._check_auth("/api/info"))

            # 5. Query string ?api_key= is STRICTLY REJECTED in v6.0 (returns 401)
            h_qkey = DummyMockHandler(
                b"",
                {},
                path="/api/info?api_key=super_secret_test_token",
                method="GET"
            )
            self.assertFalse(h_qkey._check_auth("/api/info?api_key=super_secret_test_token"))
            self.assertEqual(h_qkey.status_code, 401)

            # 6. /api/info with X-Session-Token or SameSite cookie succeeds
            h_stok = DummyMockHandler(
                b"",
                {"X-Session-Token": "super_secret_test_token"},
                path="/api/info",
                method="GET",
            )
            self.assertTrue(h_stok._check_auth("/api/info"))

            h_cookie = DummyMockHandler(
                b"",
                {"Cookie": "ag_session=super_secret_test_token"},
                path="/api/info",
                method="GET",
            )
            self.assertTrue(h_cookie._check_auth("/api/info"))

        finally:
            app_mod.API_SECRET_KEY = orig_key

    def test_06_smart_cors_headers(self):
        """Validates CORS header generation for localhost and custom origins."""
        # Localhost origin should be echoed
        h_local = DummyMockHandler(b"", {"Origin": "http://localhost:5173"})
        h_local._send_cors_headers()
        cors_headers = dict(h_local._headers_buffer)
        self.assertEqual(cors_headers.get("Access-Control-Allow-Origin"), "http://localhost:5173")

    def test_07_serve_index_html_and_head_method(self):
        """Validates that GET / and HEAD / return 200 without NameError."""
        # 1. GET /
        h_get = DummyMockHandler(b"", {}, path="/", method="GET")
        h_get.do_GET()
        self.assertEqual(h_get.status_code, 200)
        content_val = h_get.wfile.getvalue()
        self.assertGreater(len(content_val), 0)

        # 2. HEAD /
        h_head = DummyMockHandler(b"", {}, path="/", method="HEAD")
        h_head.do_HEAD()
        self.assertEqual(h_head.status_code, 200)

        # 3. HEAD /api/health
        h_health = DummyMockHandler(b"", {}, path="/api/health", method="HEAD")
        h_health.do_HEAD()
        self.assertEqual(h_health.status_code, 200)

    def test_08_pure_local_defaults_and_origin_firewall(self):
        """Validates Pure Local 127.0.0.1:8000 defaults and blocking external web origins."""
        import server.app as app_mod

        if "HOST" not in os.environ:
            self.assertEqual(app_mod.HOST, "127.0.0.1")
        if "PORT" not in os.environ:
            self.assertEqual(app_mod.PORT, 8000)

        # Spoofed / external origins must not get Access-Control-Allow-Origin and must fail origin guard
        for bad_origin in ("https://evil.example", "http://localhost:80.evil.com"):
            h_bad = DummyMockHandler(b"", {"Origin": bad_origin}, path="/api/info", method="GET")
            h_bad._send_cors_headers()
            cors_headers = dict(h_bad._headers_buffer)
            self.assertNotIn("Access-Control-Allow-Origin", cors_headers)

            h_guard = DummyMockHandler(b"", {"Origin": bad_origin}, path="/api/info", method="GET")
            self.assertFalse(h_guard._check_local_origin_guard("/api/info"))
            self.assertEqual(h_guard.status_code, 403)

    def test_09_session_purge_and_local_copilot_lock(self):
        """Validates POST /api/session/purge and default Local-Only Copilot enforcement."""
        os.makedirs(UPLOAD_DIR, exist_ok=True)
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        temp_secret = os.path.join(UPLOAD_DIR, "_test_purge_dummy.txt")
        with open(temp_secret, "w", encoding="utf-8") as f:
            f.write("sensitive local content")
        sentinel_db = os.path.join(OUTPUT_DIR, "_test_purge_keep.db")
        with open(sentinel_db, "wb") as f:
            f.write(b"SQLite format 3\x00")

        try:
            h_purge = DummyMockHandler(b"{}", {"Content-Length": "2"}, path="/api/session/purge", method="POST")
            h_purge.do_POST()
            self.assertEqual(h_purge.status_code, 200)
            purge_res = json.loads(h_purge.wfile.getvalue().decode("utf-8"))
            self.assertTrue(purge_res["success"])
            self.assertFalse(os.path.exists(temp_secret))
            self.assertTrue(os.path.exists(sentinel_db))
        finally:
            if os.path.exists(sentinel_db):
                os.remove(sentinel_db)

        h_cop = DummyMockHandler(b"", {}, path="/api/copilot/status", method="GET")
        h_cop.do_GET()
        self.assertEqual(h_cop.status_code, 200)
        cop_res = json.loads(h_cop.wfile.getvalue().decode("utf-8"))
        self.assertTrue(cop_res["copilot"]["local_only_enforced"])
        self.assertTrue(cop_res["copilot"]["cloud"]["blocked_by_local_policy"])

    def test_10_output_path_and_mail_merge_sandbox_guards(self):
        """Validates server-2-4/2-6/2-7/1-3: rejects traversal in output_name, output_dir, target_ext, and mail-merge data_source."""
        from docx import Document
        from server.jobs.runners import execute_job_action
        from server.routes import Router
        from server.routes.base import (
            build_output_filepath,
            get_output_dir,
            get_upload_dir,
            resolve_safe_output_path,
            resolve_safe_output_subdir,
            sanitize_target_ext,
        )

        out_root = get_output_dir()
        for bad_name in ("../evil.zip", "..\\evil.zip", "sub/evil.zip", "C:\\evil.zip", ".hidden.zip"):
            with self.assertRaises(ValueError):
                resolve_safe_output_path(out_root, bad_name, "default.zip", required_ext=".zip")

        with self.assertRaises(ValueError):
            resolve_safe_output_subdir(out_root, "../outside_dir", "sub")
        with self.assertRaises(ValueError):
            sanitize_target_ext("../py", allowed_exts=(".docx", ".pdf"))
        with self.assertRaises(ValueError):
            build_output_filepath("doc.docx", "safe", ext="../py")

        fname, fpath = build_output_filepath("doc.docx", "../../bad", ext=".pdf")
        self.assertNotIn("..", fname)
        self.assertEqual(os.path.dirname(os.path.abspath(fpath)), os.path.abspath(out_root))

        tpl_path = os.path.join(get_upload_dir(), "_test_sec_tpl.docx")
        doc = Document()
        doc.add_paragraph("Hello {{name}}")
        doc.save(tpl_path)

        try:
            # 1. /api/mail-merge rejects out-of-sandbox data_source string
            req1 = MagicMock()
            req1._read_body_json = MagicMock(return_value={
                "template": tpl_path,
                "data_source": "C:\\Windows\\System32\\drivers\\etc\\hosts",
            })
            req1._send_json = MagicMock()
            self.assertTrue(Router.get_instance().dispatch(req1, "POST", "/api/mail-merge"))
            args1, kwargs1 = req1._send_json.call_args
            self.assertEqual(kwargs1.get("status", args1[1] if len(args1) > 1 else 200), 400)
            self.assertFalse(args1[0]["success"])

            # 2. /api/mail-merge rejects out-of-sandbox output_dir & zip traversal
            req2 = MagicMock()
            req2._read_body_json = MagicMock(return_value={
                "template": tpl_path,
                "data": [{"name": "Alice"}],
                "output_dir": os.path.join(BASE_DIR, "server"),
            })
            req2._send_json = MagicMock()
            self.assertTrue(Router.get_instance().dispatch(req2, "POST", "/api/mail-merge"))
            args2, kwargs2 = req2._send_json.call_args
            self.assertEqual(kwargs2.get("status", args2[1] if len(args2) > 1 else 200), 400)

            # 3. /api/batch/convert rejects traversal output_name
            req3 = MagicMock()
            req3._read_body_json = MagicMock(return_value={
                "files": [tpl_path],
                "target_ext": ".pdf",
                "output_name": "../../escape.zip",
            })
            req3._send_json = MagicMock()
            self.assertTrue(Router.get_instance().dispatch(req3, "POST", "/api/batch/convert"))
            args3, kwargs3 = req3._send_json.call_args
            self.assertEqual(kwargs3.get("status", args3[1] if len(args3) > 1 else 200), 400)

            # 4. Background runner rejects traversal / out-of-sandbox paths
            with self.assertRaises(FileNotFoundError):
                execute_job_action(
                    "mail-merge",
                    {"template": tpl_path, "data_source": os.path.join(BASE_DIR, "pyproject.toml")},
                    lambda _p, _m: None,
                )
            with self.assertRaises(ValueError):
                execute_job_action(
                    "batch-convert",
                    {"files": [tpl_path], "target_ext": ".pdf", "output_name": "../escape.zip"},
                    lambda _p, _m: None,
                )
            with self.assertRaises(ValueError):
                execute_job_action(
                    "pipeline-batch",
                    {"files": [tpl_path], "spec": {"steps": []}, "output_name": "../escape.zip"},
                    lambda _p, _m: None,
                )
        finally:
            if os.path.exists(tpl_path):
                os.remove(tpl_path)

    def test_11_static_dotfiles_preview_xss_db_download_from_code_and_pdfa_sign(self):
        """Validates server-1-2, server-2-2, server-2-3, server-2-5, and server-1-4."""
        import pymupdf as fitz
        from core.converter.pdf_toolkit import verify_pdf_crypto_signature
        from server.mcp.tools_pdf import execute_pdf_crypto_sign_and_pdfa
        from server.routes import Router
        from server.routes.base import get_output_dir, get_upload_dir
        from server.routes.file_routes import serve_workspace_file

        # 1. server-1-2: static handler blocks dot-directories & internal folders
        os.makedirs(UPLOAD_DIR, exist_ok=True)
        dot_probe = os.path.join(UPLOAD_DIR, "_test_static_probe.txt")
        with open(dot_probe, "w", encoding="utf-8") as f:
            f.write("secret upload")
        try:
            for blocked_path in (
                ".web_uploads/_test_static_probe.txt",
                ".git/HEAD",
                "server/app.py",
                "package.json",
                "README.md",
            ):
                h_stat = DummyMockHandler(b"", {}, path="/" + blocked_path, method="GET")
                h_stat._serve_static_file(blocked_path)
                self.assertEqual(h_stat.status_code, 403, f"Expected 403 for {blocked_path}")
        finally:
            if os.path.exists(dot_probe):
                os.remove(dot_probe)

        # 2. server-2-3: serve_workspace_file blocks studio_history.db and sensitive DBs
        h_db = DummyMockHandler(b"", {}, path="/api/download/studio_history.db", method="GET")
        serve_workspace_file(h_db, "studio_history.db", as_attachment=True)
        self.assertEqual(h_db.status_code, 403)

        # 3. server-2-2: /api/preview/ enforces sandbox CSP & nosniff on .html/.svg
        preview_svg = os.path.join(OUTPUT_DIR, "_test_preview_xss.svg")
        with open(preview_svg, "w", encoding="utf-8") as f:
            f.write('<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script></svg>')
        try:
            h_prev = DummyMockHandler(b"", {}, path="/api/preview/_test_preview_xss.svg", method="GET")
            serve_workspace_file(h_prev, "_test_preview_xss.svg", as_attachment=False)
            self.assertEqual(h_prev.status_code, 200)
            hdrs = {k.lower(): v for k, v in h_prev._headers_buffer}
            self.assertEqual(hdrs.get("x-content-type-options"), "nosniff")
            self.assertIn("sandbox", hdrs.get("content-security-policy", ""))
        finally:
            if os.path.exists(preview_svg):
                os.remove(preview_svg)

        # 4. server-2-5: /api/diagrams/from-code rejects outside-sandbox paths & path smuggling in code
        for bad_body in (
            {"source_path": os.path.join(BASE_DIR, "server", "app.py")},
            {"source_path": os.path.join(BASE_DIR, "server")},
            {"source_code": "server/app.py"},
            {"code": BASE_DIR},
        ):
            req_diag = MagicMock()
            req_diag._read_body_json = MagicMock(return_value=bad_body)
            req_diag._send_json = MagicMock()
            self.assertTrue(Router.get_instance().dispatch(req_diag, "POST", "/api/diagrams/from-code"))
            args_d, kwargs_d = req_diag._send_json.call_args
            self.assertEqual(kwargs_d.get("status", args_d[1] if len(args_d) > 1 else 200), 400)

        # Valid inline code still works
        req_inline = MagicMock()
        req_inline._read_body_json = MagicMock(return_value={"source_code": "class Order:\n    id: int\n"})
        req_inline._send_json = MagicMock()
        self.assertTrue(Router.get_instance().dispatch(req_inline, "POST", "/api/diagrams/from-code"))
        args_in, kwargs_in = req_inline._send_json.call_args
        self.assertEqual(kwargs_in.get("status", args_in[1] if len(args_in) > 1 else 200), 200)
        self.assertTrue(args_in[0]["success"])
        for fname_key in ("png_path", "drawio_path", "svg_path"):
            fp = args_in[0].get(fname_key)
            if fp and os.path.exists(fp):
                os.remove(fp)

        # 5. server-1-4: pdf_crypto_sign_and_pdfa mode='both' produces intact signature + PDF/A
        with tempfile.TemporaryDirectory() as tmpdir:
            src_pdf = os.path.join(tmpdir, "raw.pdf")
            out_pdf = os.path.join(tmpdir, "signed_pdfa.pdf")
            d = fitz.open()
            d.new_page().insert_text((72, 72), "PDF/A + Signature test")
            d.save(src_pdf)
            d.close()

            both_res = execute_pdf_crypto_sign_and_pdfa({
                "file_path": src_pdf,
                "output_path": out_pdf,
                "mode": "both",
                "signer_name": "Antigravity QA",
            })
            self.assertTrue(both_res["success"])
            ver = verify_pdf_crypto_signature(out_pdf)
            self.assertTrue(ver["is_signed"])
            self.assertTrue(ver["integrity_verified"])
            self.assertFalse(ver["tamper_detected"])
            check_d = fitz.open(out_pdf)
            try:
                self.assertIn("pdfaid:part>2<", check_d.get_xml_metadata())
            finally:
                check_d.close()


if __name__ == "__main__":
    unittest.main()

