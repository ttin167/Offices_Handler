# -*- coding: utf-8 -*-
"""
server.app — Modular Zero-Dependency HTTP/SSE Studio Server (v6.0).

Clean modular orchestration layer delegating to:
- `server.middleware`: Host/DNS-rebinding guard, CORS, Origin firewall, Ephemeral Token Auth
- `server.routes`: Domain REST endpoints (`system`, `file`, `history`, `job`, `xlsx`, `docx`, `pdf`, `convert`, `visual`, `copilot`, `print`, `qa`, `template`)
- `server.jobs`: Persistent background thread/process runners
- Static Vite SPA server (`dist/`) with Ephemeral Session Token delivery & `.py`/`.env` blocking
"""

from __future__ import annotations

import http.server
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
from typing import Any, Dict, List, Optional

from core.utils.runtime import configure_utf8_stdio

configure_utf8_stdio()

APP_VERSION = "6.0.0"

from core.converter.engine import convert_universal
from core.converter.pdf_toolkit import (
    compress_pdf,
    convert_images_to_pdf,
    export_pdf_to_images_zip,
    extract_pdf_tables_to_xlsx,
    flatten_and_sanitize_pdf,
    merge_pdfs,
    normalize_and_number_pdf,
    protect_pdf,
    redact_sensitive_pdf,
    render_pdf_thumbnails,
    reorganize_pdf_pages,
    rotate_and_clean_pdf,
    sign_pdf_with_stamp,
    split_pdf,
    stamp_giap_lai_pdf,
    stamp_watermark_pdf,
)
from core.docx.mail_merge import inspect_template_tokens
from core.docx.math import add_math_to_paragraph, parse_inline_math
from core.docx.presets import (
    apply_preset_to_document,
    build_administrative_header,
    list_available_presets,
    load_preset,
)
from core.docx.writer import patch_docx_template, write_docx
from core.env_doctor import run_doctor
from core.pptx.docx_to_pptx import convert_docx_to_pptx, convert_pdf_to_pptx
from core.pptx.writer import THEMES, write_pptx_from_spec
from core.xlsx.reader import read_xlsx
from core.xlsx.validator import validate_excel_sheet
from core.xlsx.writer import UniversalExcelEngine, apply_worksheet_print_setup, mutate_template_excel
from server.db import clear_history, delete_history_item, get_db_path, get_recent_history, record_history
from server.job_queue import PersistentJobQueue
from server.middleware import (
    MiddlewareChain,
    MiddlewareContext,
    apply_cors_headers,
    check_local_origin_and_host,
    check_session_auth,
    generate_ephemeral_session_token,
    is_loopback_origin,
)
from server.routes.file_routes import (
    cleanup_old_temp_files,
    handle_file_upload,
    serve_workspace_file,
)
from server.routes.job_routes import dispatch_job_submission, stream_job_sse

global_job_manager = PersistentJobQueue.get_instance(db_path=get_db_path())

HOST = os.environ.get("HOST", "127.0.0.1")
PORT = int(os.environ.get("PORT", 8000))
LOCAL_ONLY_MODE = os.environ.get("ANTIGRAVITY_LOCAL_ONLY", "1").strip().lower() not in ("0", "false", "no")
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIST_DIR = os.path.join(BASE_DIR, "dist")
UPLOAD_DIR = os.path.join(BASE_DIR, ".web_uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, ".web_outputs")

# Security & Quota Configurations
API_SECRET_KEY = os.environ.get("API_KEY") or os.environ.get("OFFICE_API_KEY") or ""
EPHEMERAL_SESSION_TOKEN = ""
MAX_UPLOAD_SIZE_MB = int(os.environ.get("MAX_UPLOAD_SIZE_MB", 50))
MAX_UPLOAD_SIZE_BYTES = MAX_UPLOAD_SIZE_MB * 1024 * 1024
ALLOWED_ORIGINS = [o.strip() for o in os.environ.get("ALLOWED_ORIGINS", "").split(",") if o.strip()]

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


def init_ephemeral_session_token(*, force_new: bool = False) -> str:
    """
    Generate or return the runtime 256-bit Ephemeral Session Token for local server runs.
    Disabled only when `ANTIGRAVITY_DISABLE_LOCAL_TOKEN=1`.
    Honors `ANTIGRAVITY_DEV_TOKEN` (set in-memory by `dev_launcher.js`) when `force_new=False`.
    """
    global EPHEMERAL_SESSION_TOKEN
    if os.environ.get("ANTIGRAVITY_DISABLE_LOCAL_TOKEN", "0").strip() == "1":
        EPHEMERAL_SESSION_TOKEN = ""
        return ""
    dev_token = (os.environ.get("ANTIGRAVITY_DEV_TOKEN") or "").strip()
    if dev_token and not force_new:
        EPHEMERAL_SESSION_TOKEN = dev_token
        return EPHEMERAL_SESSION_TOKEN
    if force_new or not EPHEMERAL_SESSION_TOKEN:
        EPHEMERAL_SESSION_TOKEN = generate_ephemeral_session_token()
    return EPHEMERAL_SESSION_TOKEN


def get_active_auth_tokens() -> List[str]:
    """Return active accepted authentication tokens (`API_SECRET_KEY` and/or `EPHEMERAL_SESSION_TOKEN`)."""
    tokens: List[str] = []
    if API_SECRET_KEY:
        tokens.append(API_SECRET_KEY)
    if EPHEMERAL_SESSION_TOKEN:
        tokens.append(EPHEMERAL_SESSION_TOKEN)
    return tokens


def _is_loopback_origin(origin: str) -> bool:
    """Backward-compatible wrapper around `server.middleware.is_loopback_origin`."""
    return is_loopback_origin(origin)


def _parse_slide_indices(slides_arg: Any, total: int) -> list[int]:
    """Parse slide selection ('all', list, or comma/hyphen ranges like '1-3, 5') into valid 1-based indices."""
    if total <= 0:
        return []
    if str(slides_arg).strip().lower() == "all":
        return list(range(1, total + 1))

    target_indices: list[int] = []
    raw_items: list[str] = (
        [str(x) for x in slides_arg]
        if isinstance(slides_arg, list)
        else str(slides_arg).split(",")
    )
    for part in raw_items:
        token = part.strip()
        if not token:
            continue
        if "-" in token:
            try:
                p_start, p_end = token.split("-", 1)
                start_i = max(1, int(p_start.strip()))
                end_i = min(total, int(p_end.strip()))
                if start_i <= end_i:
                    target_indices.extend(range(start_i, end_i + 1))
            except ValueError:
                pass
        elif token.isdigit():
            idx = int(token)
            if 1 <= idx <= total:
                target_indices.append(idx)
    return target_indices


def export_pptx_slides(pptx_path: str, output_dir: str, slides_arg: Any = "all") -> list[dict[str, Any]]:
    """Export presentation slides to high-res PNG images via isolated Win32 COM or LibreOffice+PyMuPDF."""
    os.makedirs(output_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(pptx_path))[0]
    exported: list[dict[str, Any]] = []

    if sys.platform == "win32":
        def _do_export_com() -> list[dict[str, Any]]:
            import win32com.client  # type: ignore
            from core.converter.com_watchdog import ComProcessWatchdog

            local_exported: list[dict[str, Any]] = []
            powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
            try:
                hwnd = getattr(powerpoint, "HWND", None) or getattr(powerpoint, "Hwnd", None)
                if hwnd:
                    ComProcessWatchdog.register_pid_from_hwnd(hwnd)
            except Exception:
                pass
            deck = None
            try:
                deck = powerpoint.Presentations.Open(os.path.abspath(pptx_path), WithWindow=False)
                total = deck.Slides.Count
                target_indices = _parse_slide_indices(slides_arg, total)

                for s_idx in target_indices:
                    if 1 <= s_idx <= total:
                        fname = f"preview_{base_name}_slide_{s_idx:02d}.png"
                        out_png = os.path.join(output_dir, fname)
                        deck.Slides(s_idx).Export(out_png, "PNG", 1920, 1080)
                        local_exported.append({
                            "slide": s_idx,
                            "filename": fname,
                            "path": out_png,
                            "preview_url": f"/api/preview/{fname}",
                        })
                return local_exported
            finally:
                if deck is not None:
                    try:
                        deck.Close()
                    except Exception:
                        pass
                try:
                    powerpoint.Quit()
                except Exception:
                    pass

        try:
            from core.converter.com_watchdog import ComProcessWatchdog

            exported = ComProcessWatchdog.run_with_timeout(
                _do_export_com, timeout_sec=25.0, app_type="powerpoint"
            ) or []
        except Exception as com_err:
            print(f"[WARN] PowerPoint COM export failed or not available: {com_err}")

    if not exported:
        try:
            import pymupdf  # type: ignore

            with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as temp_pdf_dir:
                subprocess.run(
                    ["soffice", "--headless", "--convert-to", "pdf", os.path.abspath(pptx_path), "--outdir", temp_pdf_dir],
                    check=True,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    timeout=60,
                )
                temp_pdf = os.path.join(temp_pdf_dir, f"{base_name}.pdf")
                if os.path.isfile(temp_pdf):
                    doc = pymupdf.open(temp_pdf)
                    try:
                        total = len(doc)
                        target_indices = _parse_slide_indices(slides_arg, total)
                        for s_idx in target_indices:
                            pix = doc[s_idx - 1].get_pixmap(dpi=150)
                            fname = f"preview_{base_name}_slide_{s_idx:02d}.png"
                            out_png = os.path.join(output_dir, fname)
                            pix.save(out_png)
                            exported.append({
                                "slide": s_idx,
                                "filename": fname,
                                "path": out_png,
                                "preview_url": f"/api/preview/{fname}",
                            })
                    finally:
                        doc.close()
        except Exception as fb_err:
            print(f"[WARN] Headless fallback failed: {fb_err}")

    return exported


def resolve_file_path(path_str: Optional[str]) -> Optional[str]:
    """Safely resolve an input file path against allowed sandbox roots (rejecting `.py`/`.env`/outside paths)."""
    if not path_str or not isinstance(path_str, str):
        return None
    cleaned = path_str.strip()
    if not cleaned:
        return None
    if ".." in [part for part in re.split(r"[\\/]+", cleaned) if part]:
        return None

    from server.routes.base import _is_sensitive_workspace_path

    allowed_roots = [
        os.path.abspath(BASE_DIR),
        os.path.abspath(UPLOAD_DIR),
        os.path.abspath(OUTPUT_DIR),
        os.path.abspath(tempfile.gettempdir()),
    ]

    def _is_safe(candidate_abs: str) -> bool:
        if _is_sensitive_workspace_path(candidate_abs):
            return False
        norm_cand = os.path.normpath(candidate_abs)
        for r in allowed_roots:
            norm_r = os.path.normpath(r)
            try:
                if os.path.commonpath([norm_r, norm_cand]) == norm_r:
                    return True
            except (ValueError, OSError):
                continue
        return False

    if os.path.isfile(cleaned):
        abs_p = os.path.abspath(cleaned)
        if _is_safe(abs_p):
            return abs_p

    safe_base = os.path.basename(cleaned)
    for folder in (UPLOAD_DIR, OUTPUT_DIR, os.path.join(OUTPUT_DIR, "pdf_previews")):
        cand = os.path.join(folder, safe_base)
        if os.path.isfile(cand) and _is_safe(cand):
            return os.path.abspath(cand)

    in_base = os.path.join(BASE_DIR, cleaned)
    if os.path.isfile(in_base):
        abs_b = os.path.abspath(in_base)
        if _is_safe(abs_b):
            return abs_b

    return None


class OfficeApiHandler(http.server.BaseHTTPRequestHandler):
    """Modular HTTP/SSE Request Handler backed by `MiddlewareChain` and `server.routes.Router`."""

    server_version = "AntigravityOfficeStudio/6.0"

    def _send_cors_headers(self) -> None:
        apply_cors_headers(self, ALLOWED_ORIGINS, local_only_mode=LOCAL_ONLY_MODE)

    def _check_local_origin_guard(self, path: str) -> bool:
        return check_local_origin_and_host(
            self,
            path,
            ALLOWED_ORIGINS,
            local_only_mode=LOCAL_ONLY_MODE,
            bind_host=HOST,
        )

    def _check_auth(self, path: str) -> bool:
        return check_session_auth(self, path, get_active_auth_tokens())

    def _run_security_middleware(self, method: str, path: str) -> bool:
        chain = MiddlewareChain(
            [
                lambda ctx: self._check_auth(ctx.path),
                lambda ctx: self._check_local_origin_guard(ctx.path),
            ]
        )
        return chain.run(MiddlewareContext(handler=self, method=method, path=path))

    def do_OPTIONS(self) -> None:
        self.send_response(200)
        self._send_cors_headers()
        self.end_headers()

    def do_HEAD(self) -> None:
        """Handle HTTP HEAD requests from health probes."""
        path = urllib.parse.urlparse(self.path).path
        if path == "/api/health" or path in ("/", "/index.html"):
            self.send_response(200)
            self._send_cors_headers()
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
        else:
            self.do_GET()

    def _send_json(self, data: Any, status: int = 200) -> None:
        encoded = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status)
        self._send_cors_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def _read_body_json(self, *, allow_list: bool = False) -> Any:
        try:
            content_length = int(self.headers.get("Content-Length", 0))
        except (TypeError, ValueError):
            raise ValueError("Invalid Content-Length header")
        if content_length < 0:
            raise ValueError("Content-Length must be non-negative")
        if content_length == 0:
            return {}
        if content_length > MAX_UPLOAD_SIZE_BYTES:
            raise ValueError(
                f"Payload Too Large: {content_length} bytes exceeds maximum allowed {MAX_UPLOAD_SIZE_MB}MB"
            )
        raw_body = self.rfile.read(content_length).decode("utf-8", errors="replace")
        if not raw_body.strip():
            return {}
        try:
            parsed = json.loads(raw_body)
        except json.JSONDecodeError as exc:
            raise ValueError(f"Invalid JSON request body: {exc.msg}") from exc
        valid_types: Any = (dict, list) if allow_list else dict
        if not isinstance(parsed, valid_types):
            raise ValueError("Request body must be a JSON object")
        return parsed

    def _dispatch_modular_route(self, method: str, path: str) -> bool:
        from server.routes import Router

        try:
            return Router.get_instance().dispatch(self, method, path)
        except Exception:
            import traceback

            print(f"[server.app] Modular route error on {method} {path}:", file=sys.stderr)
            traceback.print_exc()
            raise

    def do_GET(self) -> None:
        try:
            path = urllib.parse.urlparse(self.path).path
            if not self._run_security_middleware("GET", path):
                return
            if self._dispatch_modular_route("GET", path):
                return
            if path.startswith("/api/"):
                self._send_json({"error": f"Endpoint not found: {path}"}, status=404)
                return
            self._serve_static_file(path)
        except Exception:
            import traceback

            traceback.print_exc()
            self._send_json({"error": "Internal server error"}, status=500)

    def do_DELETE(self) -> None:
        try:
            path = urllib.parse.urlparse(self.path).path
            if not self._run_security_middleware("DELETE", path):
                return
            if self._dispatch_modular_route("DELETE", path):
                return
            self._send_json({"error": f"Endpoint not found: {path}"}, status=404)
        except Exception:
            import traceback

            traceback.print_exc()
            self._send_json({"error": "Internal server error"}, status=500)

    def _drain_unread_request_body(self, max_bytes: int = 8 * 1024 * 1024) -> None:
        """Drain bounded request body bytes before rejecting POST so proxies/browsers don't see TCP RST (ECONNRESET)."""
        try:
            content_length = int(self.headers.get("Content-Length", 0) or 0)
        except (TypeError, ValueError):
            content_length = 0
        if content_length <= 0 or content_length > max_bytes:
            return
        remaining = content_length
        try:
            while remaining > 0:
                chunk = self.rfile.read(min(65536, remaining))
                if not chunk:
                    break
                remaining -= len(chunk)
        except Exception:
            pass

    def do_POST(self) -> None:
        path = urllib.parse.urlparse(self.path).path
        if not self._run_security_middleware("POST", path):
            self._drain_unread_request_body()
            return
        try:
            if self._dispatch_modular_route("POST", path):
                return
            self._send_json({"error": f"POST endpoint not found: {path}"}, status=404)
        except ValueError as exc:
            err_msg = str(exc)
            status_code = 413 if "Payload Too Large" in err_msg else 400
            self._send_json({"success": False, "error": err_msg}, status=status_code)
        except Exception:
            import traceback

            traceback.print_exc()
            self._send_json({"success": False, "error": "Internal server error"}, status=500)

    def _handle_upload(self, content_type: str) -> None:
        handle_file_upload(self, content_type)

    def _serve_file(self, filename: str, as_attachment: bool = False) -> None:
        serve_workspace_file(self, filename, as_attachment=as_attachment)

    def _handle_job_stream(self, job_id: str) -> None:
        stream_job_sse(self, job_id)

    def _dispatch_job_submission(self, action: str, p: Dict[str, Any], execution_mode: str = "thread") -> str:
        return dispatch_job_submission(action, p, execution_mode=execution_mode)

    def _stream_file_chunks(self, target_file: str, chunk_size: int = 65536) -> None:
        with open(target_file, "rb") as f:
            while True:
                chunk = f.read(chunk_size)
                if not chunk:
                    break
                self.wfile.write(chunk)

    def _serve_static_file(self, rel_path: str) -> None:
        """
        Stream static frontend assets from `dist/` (with SPA fallback) while
        strictly blocking `.py`, dotfiles (`.env`, `.git`), and injecting active
        ephemeral session tokens safely into loopback HTML entry responses.
        """
        clean_rel = rel_path.lstrip("/").replace("\\", "/") or "index.html"
        if "\x00" in clean_rel or ".." in [seg for seg in clean_rel.split("/") if seg]:
            self._send_json({"error": "Forbidden path traversal attempt"}, status=403)
            return
        norm_rel = os.path.normpath(clean_rel)
        if norm_rel.startswith("..") or os.path.isabs(norm_rel):
            self._send_json({"error": "Forbidden path traversal attempt"}, status=403)
            return

        rel_parts = [p.lower() for p in norm_rel.replace("\\", "/").split("/") if p and p != "."]
        base_name = os.path.basename(norm_rel).lower()
        ext = os.path.splitext(norm_rel)[1].lower()

        forbidden_files = {
            ".env", ".gitignore", ".dockerignore", "dockerfile",
            "requirements.txt", "pyproject.toml", "package.json", "package-lock.json", "tsconfig.json",
        }
        forbidden_extensions = {".py", ".pyc", ".env", ".git", ".log", ".bak", ".tmp", ".bat", ".sh", ".cmd", ".jar"}
        forbidden_dirs = {
            "__pycache__", "node_modules", "server", "core", "cli", "tests",
            "tools", "e2e", "scratch", "output", "uploads", "specs", "docs",
        }
        allowed_extensions = {
            ".html", ".css", ".js", ".mjs", ".json", ".png", ".jpg", ".jpeg",
            ".svg", ".ico", ".woff", ".woff2", ".ttf", ".webp", ".txt", ".map",
        }

        if (
            any(part.startswith(".") or part in forbidden_dirs for part in rel_parts)
            or base_name.startswith(".")
            or base_name in forbidden_files
            or ext in forbidden_extensions
        ):
            self._send_json({"error": "Forbidden: Access to sensitive file is prohibited"}, status=403)
            return
        if ext and ext not in allowed_extensions:
            self._send_json({"error": "Forbidden: Unsupported static file type"}, status=403)
            return

        target_file = None
        allowed_static_roots: List[str] = []
        if os.path.isdir(DIST_DIR):
            allowed_static_roots.append(os.path.realpath(DIST_DIR))
            dist_candidate = os.path.join(DIST_DIR, norm_rel)
            if os.path.isfile(dist_candidate):
                target_file = dist_candidate
            elif norm_rel == "index.html" and os.path.isfile(os.path.join(DIST_DIR, "index.html")):
                target_file = os.path.join(DIST_DIR, "index.html")

        public_dir = os.path.join(BASE_DIR, "public")
        if not target_file and os.path.isdir(public_dir):
            allowed_static_roots.append(os.path.realpath(public_dir))
            pub_candidate = os.path.join(public_dir, norm_rel)
            if os.path.isfile(pub_candidate) and ext in allowed_extensions:
                target_file = pub_candidate

        if not target_file and norm_rel == "index.html":
            root_index = os.path.join(BASE_DIR, "index.html")
            if os.path.isfile(root_index):
                allowed_static_roots.append(os.path.realpath(root_index))
                target_file = root_index

        if not target_file and os.path.isdir(DIST_DIR) and not norm_rel.startswith("api"):
            spa_index = os.path.join(DIST_DIR, "index.html")
            if os.path.isfile(spa_index):
                target_file = spa_index

        if not target_file or not os.path.isfile(target_file):
            self._send_json({"error": f"Static asset not found: {clean_rel}"}, status=404)
            return

        target_real = os.path.realpath(target_file)
        norm_real = os.path.normcase(target_real)
        if not allowed_static_roots or not any(
            os.path.commonpath([os.path.normcase(root), norm_real]) == os.path.normcase(root)
            for root in allowed_static_roots
        ):
            self._send_json({"error": "Forbidden path access"}, status=403)
            return

        target_ext = os.path.splitext(target_file)[1].lower()
        mime_types = {
            ".html": "text/html; charset=utf-8",
            ".js": "application/javascript; charset=utf-8",
            ".mjs": "application/javascript; charset=utf-8",
            ".css": "text/css; charset=utf-8",
            ".json": "application/json; charset=utf-8",
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".svg": "image/svg+xml",
            ".ico": "image/x-icon",
            ".woff": "font/woff",
            ".woff2": "font/woff2",
            ".ttf": "font/ttf",
            ".webp": "image/webp",
        }
        mime = mime_types.get(target_ext, "application/octet-stream")

        # For index.html when ephemeral token auth is active: inject <meta> + HttpOnly SameSite=Strict cookie
        active_tok = EPHEMERAL_SESSION_TOKEN
        if target_ext == ".html" and active_tok and os.path.basename(target_file).lower() == "index.html":
            with open(target_file, "r", encoding="utf-8", errors="replace") as fh:
                html_text = fh.read()
            meta_tag = f'<meta name="ag-session-token" content="{active_tok}" />'
            if "</head>" in html_text:
                html_text = html_text.replace("</head>", f"  {meta_tag}\n</head>", 1)
            else:
                html_text = meta_tag + "\n" + html_text
            rendered = html_text.encode("utf-8")
            self.send_response(200)
            self._send_cors_headers()
            self.send_header("Content-Type", mime)
            self.send_header("Content-Length", str(len(rendered)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("Set-Cookie", f"ag_session={active_tok}; Path=/; HttpOnly; SameSite=Strict")
            self.end_headers()
            self.wfile.write(rendered)
            return

        stat_res = os.stat(target_file)
        file_size = stat_res.st_size
        etag = f'W/"{file_size:x}-{int(stat_res.st_mtime):x}"'
        if (self.headers.get("If-None-Match") or "").strip() == etag:
            self.send_response(304)
            self._send_cors_headers()
            self.send_header("ETag", etag)
            self.end_headers()
            return

        norm_posix = clean_rel.replace("\\", "/")
        is_hashed_asset = norm_posix.startswith("assets/") and target_ext in (
            ".js", ".mjs", ".css", ".woff2", ".svg", ".png",
        )
        cache_hdr = "public, max-age=31536000, immutable" if is_hashed_asset else "no-cache"

        self.send_response(200)
        self._send_cors_headers()
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(file_size))
        self.send_header("ETag", etag)
        self.send_header("Cache-Control", cache_hdr)
        self.end_headers()
        self._stream_file_chunks(target_file)


StudioAPIHandler = OfficeApiHandler


def is_server_already_running(port: int = PORT, host: str = "127.0.0.1") -> bool:
    try:
        check_host = "127.0.0.1" if host in ("0.0.0.0", "") else host
        req = urllib.request.Request(
            f"http://{check_host}:{port}/api/health",
            headers={"User-Agent": "Antigravity-Probe"},
        )
        with urllib.request.urlopen(req, timeout=1.5) as res:
            if res.status == 200:
                return True
    except Exception:
        pass
    return False


def run_server(port: Optional[int] = None, host: Optional[str] = None) -> None:
    if port is None:
        port = int(os.environ.get("PORT", PORT))
    if host is None:
        host = os.environ.get("HOST", HOST)

    check_host = "127.0.0.1" if host in ("0.0.0.0", "") else host
    if is_server_already_running(port, check_host):
        print(f"✅ [Office API Bridge] Server is already running on http://{check_host}:{port} (healthy).")
        try:
            while is_server_already_running(port, check_host):
                time.sleep(2)
        except KeyboardInterrupt:
            return

    token = init_ephemeral_session_token()
    handler_class = getattr(http.server, "ThreadingHTTPServer", http.server.HTTPServer)
    httpd = handler_class((host, port), OfficeApiHandler)
    display_host = "127.0.0.1" if host in ("0.0.0.0", "") else host

    print(f"🚀 [Office API Bridge] Running on http://{display_host}:{port} (bound to {host}:{port}, pid {os.getpid()})")
    print(f"   Uploads directory: {UPLOAD_DIR}")
    print(f"   Outputs directory: {OUTPUT_DIR}")
    if token:
        print(f"🔐 [Local Session Auth] Ephemeral 256-bit token active.")
        print(f"   Browser URL: http://{display_host}:{port}/#ag_token={token}")
    if os.path.isdir(DIST_DIR):
        print(f"   Static bundle: Serving compiled Vite assets from {DIST_DIR}")

    srv_thread = threading.Thread(target=httpd.serve_forever, name="OfficeApiBridgeThread", daemon=True)
    srv_thread.start()

    try:
        while srv_thread.is_alive():
            time.sleep(0.25)
    except KeyboardInterrupt:
        print("\n[Office API Bridge] Shutting down gracefully.")
    finally:
        try:
            global_job_manager.close()
        except Exception:
            pass
        try:
            httpd.shutdown()
            httpd.server_close()
        except Exception:
            pass


if __name__ == "__main__":
    port_arg = int(sys.argv[1]) if len(sys.argv) > 1 and sys.argv[1].isdigit() else int(os.environ.get("PORT", PORT))
    host_arg = sys.argv[2] if len(sys.argv) > 2 else os.environ.get("HOST", HOST)
    run_server(port_arg, host_arg)
