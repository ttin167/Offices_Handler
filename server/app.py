"""

web_api_server.py — High-Performance Zero-Dependency Python Web API Bridge.



Serves RESTful endpoints for the Universal Office & Presentation Web Studio.

Designed to be lightweight, cross-platform, and standard-library based (zero external pip web frameworks).

Exposes:

  - GET  /api/health

  - GET  /api/info

  - POST /api/upload

  - POST /api/convert

  - POST /api/docx-to-pptx

  - POST /api/pdf-to-pptx

  - POST /api/render-diagram

  - GET  /api/download/<file>

  - GET  /api/preview/<file>

"""



from __future__ import annotations



import http.server

import json

import os

import re

import sys

import threading

import time

import urllib.parse

from typing import Any, Dict, List, Optional, Tuple, Union



if sys.platform == "win32":

    try:

        if hasattr(sys.stdout, "reconfigure"):

            getattr(sys.stdout, "reconfigure")(encoding="utf-8", errors="replace")

        if hasattr(sys.stderr, "reconfigure"):

            getattr(sys.stderr, "reconfigure")(encoding="utf-8", errors="replace")

    except Exception:

        pass



APP_VERSION = "5.2.0"



# Import core handlers

try:

    from core.converter.engine import convert_universal

    from core.pptx.docx_to_pptx import convert_docx_to_pptx, convert_pdf_to_pptx

    from core.pptx.writer import THEMES, write_pptx_from_spec

    from core.docx.writer import patch_docx_template, write_docx

    from core.docx.mail_merge import inspect_template_tokens

    from core.xlsx.writer import mutate_template_excel

    from core.xlsx.validator import validate_excel_sheet

    from core.xlsx.reader import read_xlsx

    from .db import record_history, get_recent_history, delete_history_item, clear_history, get_db_path

    from core.docx.math import parse_inline_math, add_math_to_paragraph

    from core.docx.presets import apply_preset_to_document, load_preset, list_available_presets, build_administrative_header

    from core.converter.pdf_toolkit import (

        merge_pdfs, split_pdf, rotate_and_clean_pdf, stamp_watermark_pdf, compress_pdf,

        redact_sensitive_pdf, protect_pdf, normalize_and_number_pdf, stamp_giap_lai_pdf,

        extract_pdf_tables_to_xlsx, render_pdf_thumbnails, reorganize_pdf_pages,

        convert_images_to_pdf, export_pdf_to_images_zip, sign_pdf_with_stamp, flatten_and_sanitize_pdf

    )

    from core.xlsx.writer import apply_worksheet_print_setup, UniversalExcelEngine

except (ImportError, ValueError):

    from core.converter.engine import convert_universal  # type: ignore

    from core.pptx.docx_to_pptx import convert_docx_to_pptx, convert_pdf_to_pptx  # type: ignore

    from core.pptx.writer import THEMES, write_pptx_from_spec  # type: ignore

    from core.docx.writer import patch_docx_template, write_docx  # type: ignore

    from core.docx.mail_merge import inspect_template_tokens  # type: ignore

    from core.xlsx.writer import mutate_template_excel  # type: ignore

    from core.xlsx.validator import validate_excel_sheet  # type: ignore

    from server.db import record_history, get_recent_history, delete_history_item, clear_history, get_db_path  # type: ignore

    from core.docx.math import parse_inline_math, add_math_to_paragraph  # type: ignore

    from core.docx.presets import apply_preset_to_document, load_preset, list_available_presets, build_administrative_header  # type: ignore

    from core.converter.pdf_toolkit import (  # type: ignore

        merge_pdfs, split_pdf, rotate_and_clean_pdf, stamp_watermark_pdf, compress_pdf,

        redact_sensitive_pdf, protect_pdf, normalize_and_number_pdf, stamp_giap_lai_pdf,

        extract_pdf_tables_to_xlsx, render_pdf_thumbnails, reorganize_pdf_pages,

        convert_images_to_pdf, export_pdf_to_images_zip, sign_pdf_with_stamp, flatten_and_sanitize_pdf

    )

    from core.xlsx.writer import apply_worksheet_print_setup, UniversalExcelEngine  # type: ignore



try:
    from .job_queue import PersistentJobQueue
    from core.env_doctor import run_doctor
except (ImportError, ValueError):
    from server.job_queue import PersistentJobQueue  # type: ignore
    from core.env_doctor import run_doctor  # type: ignore


global_job_manager = PersistentJobQueue.get_instance(db_path=get_db_path())




HOST = os.environ.get("HOST", "127.0.0.1")

PORT = int(os.environ.get("PORT", 8000))

LOCAL_ONLY_MODE = os.environ.get("ANTIGRAVITY_LOCAL_ONLY", "1").strip().lower() not in ("0", "false", "no")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DIST_DIR = os.path.join(BASE_DIR, "dist")

UPLOAD_DIR = os.path.join(BASE_DIR, ".web_uploads")

OUTPUT_DIR = os.path.join(BASE_DIR, ".web_outputs")



# Security & Quota Environment Configurations

API_SECRET_KEY = os.environ.get("API_KEY") or os.environ.get("OFFICE_API_KEY") or ""

MAX_UPLOAD_SIZE_MB = int(os.environ.get("MAX_UPLOAD_SIZE_MB", 50))

MAX_UPLOAD_SIZE_BYTES = MAX_UPLOAD_SIZE_MB * 1024 * 1024

ALLOWED_ORIGINS = [o.strip() for o in os.environ.get("ALLOWED_ORIGINS", "").split(",") if o.strip()]



os.makedirs(UPLOAD_DIR, exist_ok=True)

os.makedirs(OUTPUT_DIR, exist_ok=True)





def cleanup_old_temp_files(max_age_seconds: int = 7200) -> int:

    """

    Purges temporary files in UPLOAD_DIR and OUTPUT_DIR older than max_age_seconds (default 2h).

    Maintains local disk hygiene and prevents accumulation of sensitive workspace artifacts.

    """

    now = time.time()

    removed_count = 0

    for target_dir in (UPLOAD_DIR, OUTPUT_DIR):

        if not os.path.isdir(target_dir):

            continue

        try:

            for fname in os.listdir(target_dir):

                fpath = os.path.join(target_dir, fname)

                if os.path.isfile(fpath):

                    try:

                        mtime = os.path.getmtime(fpath)

                        if now - mtime > max_age_seconds:

                            os.remove(fpath)

                            removed_count += 1

                    except OSError:

                        pass

        except OSError:

            pass

    return removed_count





def export_pptx_slides(pptx_path: str, output_dir: str, slides_arg: Any = "all") -> list[dict[str, Any]]:

    """Exports presentation slides to high-res PNG images using Win32 COM with PyMuPDF fallback."""

    os.makedirs(output_dir, exist_ok=True)

    base_name = os.path.splitext(os.path.basename(pptx_path))[0]

    exported: list[dict[str, Any]] = []



    # 1. Native Windows PowerPoint COM automation (Pixel-perfect 1920x1080)

    if sys.platform == "win32":

        try:

            import win32com.client

            powerpoint = win32com.client.Dispatch("PowerPoint.Application")

            deck = powerpoint.Presentations.Open(os.path.abspath(pptx_path), WithWindow=False)

            total = deck.Slides.Count



            if str(slides_arg).lower() == "all":

                target_indices = list(range(1, total + 1))

            elif isinstance(slides_arg, list):

                target_indices = [int(x) for x in slides_arg if str(x).isdigit()]

            else:

                target_indices = []

                for part in str(slides_arg).split(","):

                    part = part.strip()

                    if "-" in part:

                        try:

                            p_start, p_end = part.split("-", 1)

                            target_indices.extend(range(int(p_start.strip()), int(p_end.strip()) + 1))

                        except Exception:

                            pass

                    elif part.isdigit():

                        target_indices.append(int(part))



            for s_idx in target_indices:

                if 1 <= s_idx <= total:

                    fname = f"preview_{base_name}_slide_{s_idx:02d}.png"

                    out_png = os.path.join(output_dir, fname)

                    deck.Slides(s_idx).Export(out_png, "PNG", 1920, 1080)

                    exported.append({

                        "slide": s_idx,

                        "filename": fname,

                        "path": out_png,

                        "preview_url": f"/api/preview/{fname}"

                    })



            deck.Close()

            powerpoint.Quit()

        except Exception as com_err:

            print(f"[WARN] PowerPoint COM export failed or not available: {com_err}")



    # 2. Headless LibreOffice + PyMuPDF fallback

    if not exported:

        try:

            import tempfile

            import subprocess

            import pymupdf  # type: ignore



            temp_pdf_dir = tempfile.mkdtemp()

            subprocess.run(

                ["soffice", "--headless", "--convert-to", "pdf", os.path.abspath(pptx_path), "--outdir", temp_pdf_dir],

                check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60

            )

            pdf_name = f"{base_name}.pdf"

            temp_pdf = os.path.join(temp_pdf_dir, pdf_name)

            if os.path.isfile(temp_pdf):

                doc = pymupdf.open(temp_pdf)

                total = len(doc)

                if str(slides_arg).lower() == "all":

                    target_indices = list(range(1, total + 1))

                elif isinstance(slides_arg, list):

                    target_indices = [int(x) for x in slides_arg if str(x).isdigit()]

                else:

                    target_indices = [int(x.strip()) for x in str(slides_arg).split(",") if x.strip().isdigit()]



                for s_idx in target_indices:

                    if 1 <= s_idx <= total:

                        page = doc[s_idx - 1]

                        pix = page.get_pixmap(dpi=150)

                        fname = f"preview_{base_name}_slide_{s_idx:02d}.png"

                        out_png = os.path.join(output_dir, fname)

                        pix.save(out_png)

                        exported.append({

                            "slide": s_idx,

                            "filename": fname,

                            "path": out_png,

                            "preview_url": f"/api/preview/{fname}"

                        })

                doc.close()

        except Exception as fb_err:

            print(f"[WARN] Headless fallback failed: {fb_err}")



    return exported





def resolve_file_path(path_str: Optional[str]) -> Optional[str]:

    """Safely resolves an input file path against allowed sandbox roots."""

    if not path_str or not isinstance(path_str, str):

        return None

    cleaned = path_str.strip()

    if not cleaned:

        return None



    import tempfile

    allowed_roots = [

        os.path.abspath(BASE_DIR),

        os.path.abspath(UPLOAD_DIR),

        os.path.abspath(OUTPUT_DIR),

        os.path.abspath(tempfile.gettempdir()),

    ]



    def _is_safe(candidate_abs: str) -> bool:

        norm_cand = os.path.normpath(candidate_abs)

        for r in allowed_roots:

            norm_r = os.path.normpath(r)

            try:

                if os.path.commonpath([norm_r, norm_cand]) == norm_r:

                    return True

            except (ValueError, OSError):

                continue

        return False



    # 1. Exact path or relative to current working directory

    if os.path.isfile(cleaned):

        abs_p = os.path.abspath(cleaned)

        if _is_safe(abs_p):

            return abs_p



    # 2. Check inside UPLOAD_DIR by basename

    safe_base = os.path.basename(cleaned)

    in_upload = os.path.join(UPLOAD_DIR, safe_base)

    if os.path.isfile(in_upload) and _is_safe(in_upload):

        return os.path.abspath(in_upload)



    # 3. Check inside OUTPUT_DIR by basename

    in_output = os.path.join(OUTPUT_DIR, safe_base)

    if os.path.isfile(in_output) and _is_safe(in_output):

        return os.path.abspath(in_output)



    # 3b. Check inside OUTPUT_DIR/pdf_previews by basename

    in_previews = os.path.join(OUTPUT_DIR, "pdf_previews", safe_base)

    if os.path.isfile(in_previews) and _is_safe(in_previews):

        return os.path.abspath(in_previews)



    # 4. Check relative to BASE_DIR

    in_base = os.path.join(BASE_DIR, cleaned)

    if os.path.isfile(in_base):

        abs_b = os.path.abspath(in_base)

        if _is_safe(abs_b):

            return abs_b



    return None





def _is_loopback_origin(origin: str) -> bool:
    """Returns True only for strict localhost, 127.0.0.1, ::1, or app:// desktop origins."""
    if not origin:
        return False
    if origin.startswith("app://"):
        return bool(re.fullmatch(r"app://[a-zA-Z0-9._-]+", origin))
    try:
        parsed = urllib.parse.urlparse(origin)
        if parsed.scheme not in ("http", "https"):
            return False
        if parsed.username or parsed.password or parsed.query or parsed.fragment or parsed.path not in ("", "/"):
            return False
        _ = parsed.port  # Force integer port validation (rejects :80.evil.com)
        host = (parsed.hostname or "").lower()
        return host in ("localhost", "127.0.0.1", "::1")
    except ValueError:
        return False
    except Exception:
        return False


class OfficeApiHandler(http.server.BaseHTTPRequestHandler):

    server_version = "AntigravityOfficeStudio/5.0"

    def _send_cors_headers(self) -> None:
        client_origin = (self.headers.get("Origin", "") or "").strip()
        if not ALLOWED_ORIGINS:
            if _is_loopback_origin(client_origin):
                self.send_header("Access-Control-Allow-Origin", client_origin)
        else:
            if "*" in ALLOWED_ORIGINS and not LOCAL_ONLY_MODE:
                self.send_header("Access-Control-Allow-Origin", "*")
            elif client_origin in ALLOWED_ORIGINS or _is_loopback_origin(client_origin):
                self.send_header("Access-Control-Allow-Origin", client_origin)
            elif ALLOWED_ORIGINS and ALLOWED_ORIGINS[0] != "*":
                self.send_header("Access-Control-Allow-Origin", ALLOWED_ORIGINS[0])

        self.send_header("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, Authorization, X-Requested-With, X-API-Key")
        self.send_header("Vary", "Origin")

    def _check_local_origin_guard(self, path: str) -> bool:
        """Blocks cross-origin API calls from external websites in Pure Local mode."""
        if not LOCAL_ONLY_MODE or not path.startswith("/api/"):
            return True
        client_origin = (self.headers.get("Origin", "") or "").strip()
        if not client_origin:
            return True
        if _is_loopback_origin(client_origin) or client_origin in ALLOWED_ORIGINS:
            return True
        self._send_json(
            {
                "success": False,
                "error": "Forbidden: External cross-origin request blocked in Pure Local mode (127.0.0.1 only).",
            },
            status=403,
        )
        return False



    def _check_auth(self, path: str) -> bool:

        """

        Validates API_SECRET_KEY if configured in environment.

        Exempts /api/health and static web assets.

        """

        if not API_SECRET_KEY:

            return True

        if path == "/api/health" or not path.startswith("/api/"):

            return True



        # Check Authorization header (Bearer token)

        auth_hdr = self.headers.get("Authorization", "").strip()

        if auth_hdr:

            token = auth_hdr[7:].strip() if auth_hdr.lower().startswith("bearer ") else auth_hdr

            if token == API_SECRET_KEY:

                return True



        # Check X-API-Key header

        x_key = self.headers.get("X-API-Key", "").strip()

        if x_key == API_SECRET_KEY:

            return True



        # Check query string (?api_key=...)

        parsed = urllib.parse.urlparse(self.path)

        qs = urllib.parse.parse_qs(parsed.query)

        q_key = qs.get("api_key", [None])[0]

        if q_key == API_SECRET_KEY:

            return True



        self._send_json({

            "success": False,

            "error": "Unauthorized: Missing or invalid API key. Set 'Authorization: Bearer <API_KEY>'."

        }, status=401)

        return False



    def do_OPTIONS(self) -> None:

        self.send_response(200)

        self._send_cors_headers()

        self.end_headers()



    def do_HEAD(self) -> None:

        """Handles HTTP HEAD requests from cloud load balancers and health probes."""

        parsed_url = urllib.parse.urlparse(self.path)

        path = parsed_url.path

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



    def _read_body_json(self) -> Dict[str, Any]:

        content_length = int(self.headers.get("Content-Length", 0))

        if content_length <= 0:

            return {}

        if content_length > MAX_UPLOAD_SIZE_BYTES:

            raise ValueError(f"Payload Too Large: {content_length} bytes exceeds maximum allowed {MAX_UPLOAD_SIZE_MB}MB")

        raw_body = self.rfile.read(content_length).decode("utf-8", errors="replace")

        return json.loads(raw_body) if raw_body else {}

    def _dispatch_modular_route(self, method: str, path: str) -> bool:
        """Dispatch request to modular Router; log and surface route exceptions instead of silent pass."""
        try:
            from server.routes import Router
        except ImportError:
            import traceback
            traceback.print_exc()
            return False

        try:
            return Router.get_instance().dispatch(self, method, path)
        except Exception:
            import traceback
            print(f"[server.app] Modular route error on {method} {path}:", file=sys.stderr)
            traceback.print_exc()
            raise



    def do_GET(self) -> None:

        try:

            parsed_url = urllib.parse.urlparse(self.path)

            path = parsed_url.path



            if not self._check_auth(path):

                return

            if not self._check_local_origin_guard(path):

                return

            if self._dispatch_modular_route("GET", path):
                return



            if path == "/api/info":
                self._send_json({
                    "name": "Antigravity Office Studio",
                    "version": APP_VERSION,
                    "capabilities": [
                        "docx-patch",
                        "xlsx-mutate",
                        "xlsx-validate",
                        "xlsx-read",
                        "pptx-create",
                        "pptx-build",
                        "pptx-preview",
                        "in-place-preservation",
                        "diagram-render",
                        "universal-convert",
                        "env-doctor",
                        "sse-job-queue",
                        "pdf-tools",
                        "pdf-redact",
                        "pdf-protect",
                        "pdf-giap-lai",
                        "pdf-normalize-a4",
                        "pdf-table-extract",
                        "pdf-organizer",
                    ],
                    "themes": list(THEMES.keys()),
                    "formats": [".docx", ".pptx", ".pdf", ".md", ".xlsx"],
                    "invariants": [
                        "PPTX_INV_01_TO_08",
                        "ERR_DOCX_001_TO_006",
                        "ERR_XLSX_001_TO_007",
                        "E1_TO_E14"
                    ],
                    "upload_dir": UPLOAD_DIR,
                    "output_dir": OUTPUT_DIR,
                })

            elif path == "/api/doctor":
                self._send_json(run_doctor())

            elif path.startswith("/api/jobs/"):
                parts = path.strip("/").split("/")
                if len(parts) >= 3 and parts[2] == "stream":
                    job_id = parts[1]
                    self._handle_job_stream(job_id)
                    return
                else:
                    job_id = parts[1]
                    job = global_job_manager.get_job(job_id)
                    if not job:
                        self._send_json({"error": f"Job not found: {job_id}"}, status=404)
                    else:
                        self._send_json(job)
                    return

            elif path == "/api/jobs":
                jobs = global_job_manager.list_jobs(limit=50)
                self._send_json({"jobs": jobs, "total": len(jobs)})
                return

            elif path == "/api/history":
                items = get_recent_history(limit=50)
                self._send_json({"items": items, "total": len(items)})



            elif path.startswith("/api/download/"):

                filename = urllib.parse.unquote(path[len("/api/download/"):])

                self._serve_file(filename, as_attachment=True)



            elif path.startswith("/api/preview/"):

                filename = urllib.parse.unquote(path[len("/api/preview/"):])

                self._serve_file(filename, as_attachment=False)



            elif path.startswith("/api/"):

                self._send_json({"error": f"Endpoint not found: {path}"}, status=404)



            else:

                self._serve_static_file(path)

        except Exception as exc:

            import traceback

            traceback.print_exc()

            self._send_json({"error": f"Internal server error: {str(exc)}"}, status=500)



    def do_DELETE(self) -> None:

        try:

            parsed_url = urllib.parse.urlparse(self.path)

            path = parsed_url.path



            if not self._check_auth(path):

                return

            if not self._check_local_origin_guard(path):

                return

            if self._dispatch_modular_route("DELETE", path):
                return



            if path.startswith("/api/history/"):

                id_str = path[len("/api/history/"):]

                if id_str.isdigit():

                    ok = delete_history_item(int(id_str))

                    self._send_json({"success": ok})

                    return

                self._send_json({"error": "Invalid history ID"}, status=400)

                return



            elif path == "/api/history":

                ok = clear_history()

                self._send_json({"success": ok})

                return



            self._send_json({"error": f"Endpoint not found: {path}"}, status=404)

        except Exception as exc:

            self._send_json({"error": f"Internal server error: {str(exc)}"}, status=500)



    def do_POST(self) -> None:

        parsed_url = urllib.parse.urlparse(self.path)

        path = parsed_url.path



        if not self._check_auth(path):

            return

        if not self._check_local_origin_guard(path):

            return

        content_type = self.headers.get("Content-Type", "")



        try:

            if self._dispatch_modular_route("POST", path):
                return

            # Endpoint 0: Asynchronous Job Submission (SSE Streaming Queue)

            if path == "/api/jobs/submit":

                payload = self._read_body_json()

                action = payload.get("action", "convert")

                job_payload = payload.get("payload", payload)

                job_id = self._dispatch_job_submission(action, job_payload)

                self._send_json({

                    "success": True,

                    "job_id": job_id,

                    "status": "pending",

                    "stream_url": f"/api/jobs/{job_id}/stream",

                    "status_url": f"/api/jobs/{job_id}/status",

                })

                return



            # Endpoint 1: File Upload (multipart or json base64)

            elif path == "/api/upload":

                self._handle_upload(content_type)

            else:

                self._send_json({"error": f"POST endpoint not found: {path}"}, status=404)



        except ValueError as exc:

            err_msg = str(exc)

            status_code = 413 if "Payload Too Large" in err_msg else 400

            self._send_json({"success": False, "error": err_msg}, status=status_code)

        except Exception as exc:

            import traceback

            traceback.print_exc()

            self._send_json({"success": False, "error": str(exc)}, status=500)



    def _handle_upload(self, content_type: str) -> None:

        """Handles binary file upload via multipart/form-data or application/octet-stream."""

        import base64

        import re



        try:

            cleanup_old_temp_files(max_age_seconds=7200)

        except Exception:

            pass



        content_length = int(self.headers.get("Content-Length", 0))

        if content_length > MAX_UPLOAD_SIZE_BYTES:

            self._send_json({

                "success": False,

                "error": f"Payload Too Large: {content_length} bytes exceeds maximum allowed {MAX_UPLOAD_SIZE_MB}MB"

            }, status=413)

            return



        if "multipart/form-data" in content_type:

            boundary = content_type.split("boundary=")[-1].strip()

            content_length = int(self.headers.get("Content-Length", 0))

            body = self.rfile.read(content_length)



            parts = body.split(b"--" + boundary.encode())

            saved_files = []



            for part in parts:

                if b'filename="' in part:

                    header_part, file_bytes = part.split(b"\r\n\r\n", 1)

                    # Strip trailing \r\n

                    file_bytes = file_bytes.rstrip(b"\r\n")



                    match = re.search(r'filename="([^"]+)"', header_part.decode("utf-8", errors="replace"))

                    fname = match.group(1) if match else f"upload_{int(time.time())}.bin"

                    fname = os.path.basename(fname)

                    saved_path = os.path.join(UPLOAD_DIR, fname)

                    try:

                        with open(saved_path, "wb") as f:

                            f.write(file_bytes)

                    except (PermissionError, OSError):

                        stem, ext = os.path.splitext(fname)

                        fname = f"{stem}_{int(time.time()*1000)}{ext}"

                        saved_path = os.path.join(UPLOAD_DIR, fname)

                        with open(saved_path, "wb") as f:

                            f.write(file_bytes)



                    saved_files.append({

                        "file_path": os.path.abspath(saved_path),

                        "filename": fname,

                        "size": len(file_bytes),

                        "preview_url": f"/api/preview/{urllib.parse.quote(fname)}"

                    })



            first_item = saved_files[0] if saved_files else None

            first_path = first_item["file_path"] if first_item else None

            self._send_json({

                "success": True,

                "filepath": first_path,

                "file_path": first_path,

                "files": saved_files,

                "first_file": first_item

            })

        else:

            # Fallback for base64 JSON payload

            payload = self._read_body_json()

            fname = os.path.basename(payload.get("filename", f"upload_{int(time.time())}.bin"))

            b64_content = payload.get("data", "")

            file_bytes = base64.b64decode(b64_content)

            saved_path = os.path.join(UPLOAD_DIR, fname)

            try:

                with open(saved_path, "wb") as f:

                    f.write(file_bytes)

            except (PermissionError, OSError):

                stem, ext = os.path.splitext(fname)

                fname = f"{stem}_{int(time.time()*1000)}{ext}"

                saved_path = os.path.join(UPLOAD_DIR, fname)

                with open(saved_path, "wb") as f:

                    f.write(file_bytes)



            saved_abs = os.path.abspath(saved_path)

            self._send_json({

                "success": True,

                "filepath": saved_abs,

                "file_path": saved_abs,

                "filename": fname,

                "output_file": fname,

                "size": len(file_bytes),

                "preview_url": f"/api/preview/{urllib.parse.quote(fname)}"

            })



    def _serve_file(self, filename: str, as_attachment: bool = False) -> None:

        """Safely streams a file strictly from either UPLOAD_DIR or OUTPUT_DIR, preventing path traversal."""

        import re

        safe_fname = os.path.basename(filename)

        if not safe_fname or safe_fname in (".", ".."):

            self._send_json({"error": "Invalid file path"}, status=400)

            return



        candidate_1 = os.path.join(OUTPUT_DIR, safe_fname)

        candidate_2 = os.path.join(UPLOAD_DIR, safe_fname)

        candidate_3 = os.path.join(OUTPUT_DIR, "pdf_previews", safe_fname)



        target_file = None

        if os.path.isfile(candidate_1):

            target_file = candidate_1

        elif os.path.isfile(candidate_2):

            target_file = candidate_2

        elif os.path.isfile(candidate_3):

            target_file = candidate_3



        if not target_file:

            self._send_json({"error": f"File not found: {safe_fname}"}, status=404)

            return



        # Double check containment inside allowed directories

        allowed_dirs = [os.path.abspath(OUTPUT_DIR), os.path.abspath(UPLOAD_DIR), os.path.abspath(os.path.join(OUTPUT_DIR, "pdf_previews"))]

        target_abs = os.path.abspath(target_file)

        if not any(os.path.commonpath([d, target_abs]) == d for d in allowed_dirs):

            self._send_json({"error": "Forbidden path access"}, status=403)

            return



        ext = os.path.splitext(safe_fname)[1].lower()

        mime_types = {

            ".png": "image/png",

            ".jpg": "image/jpeg",

            ".jpeg": "image/jpeg",

            ".svg": "image/svg+xml",

            ".pdf": "application/pdf",

            ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",

            ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",

            ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",

            ".json": "application/json",

            ".md": "text/markdown; charset=utf-8",

            ".txt": "text/plain; charset=utf-8",

            ".html": "text/html; charset=utf-8",

            ".zip": "application/zip",

        }

        mime = mime_types.get(ext, "application/octet-stream")



        with open(target_file, "rb") as f:

            content = f.read()



        self.send_response(200)

        self._send_cors_headers()

        self.send_header("Content-Type", mime)

        self.send_header("Content-Length", str(len(content)))

        if as_attachment:

            safe_ascii = re.sub(r'[^\x20-\x7E]', '_', safe_fname).replace('"', '')

            encoded_fn = urllib.parse.quote(safe_fname, encoding='utf-8')

            self.send_header("Content-Disposition", f'attachment; filename="{safe_ascii}"; filename*=UTF-8\'\'{encoded_fn}')

        self.end_headers()

        self.wfile.write(content)



    def _serve_static_file(self, rel_path: str) -> None:

        """

        Safely streams static web frontend files (index.html, assets/*, etc.).

        Prioritizes the production Vite build directory ('dist/'), then falls back

        to the root workspace directory, and implements SPA fallback to dist/index.html.

        Strictly blocks source code (.py), dotfiles (.env, .git), and backend configs.

        """

        clean_rel = rel_path.lstrip("/").replace("\\", "/")

        if not clean_rel or clean_rel == "":

            clean_rel = "index.html"



        norm_rel = os.path.normpath(clean_rel)

        if norm_rel.startswith("..") or os.path.isabs(norm_rel):

            self._send_json({"error": "Forbidden path traversal attempt"}, status=403)

            return



        # Security check: Block sensitive dotfiles and backend source files

        base_name = os.path.basename(norm_rel).lower()

        ext = os.path.splitext(norm_rel)[1].lower()



        FORBIDDEN_FILES = {".env", ".gitignore", ".dockerignore", "dockerfile", "requirements.txt", "pyproject.toml"}

        FORBIDDEN_EXTENSIONS = {".py", ".pyc", ".env", ".git", ".log", ".bak", ".tmp", ".bat", ".sh", ".cmd", ".jar"}

        ALLOWED_STATIC_EXTENSIONS = {

            ".html", ".css", ".js", ".mjs", ".json", ".png", ".jpg", ".jpeg",

            ".svg", ".ico", ".woff", ".woff2", ".ttf", ".webp", ".txt", ".map"

        }



        if base_name.startswith(".") or base_name in FORBIDDEN_FILES or ext in FORBIDDEN_EXTENSIONS:

            self._send_json({"error": "Forbidden: Access to sensitive file is prohibited"}, status=403)

            return



        if ext and ext not in ALLOWED_STATIC_EXTENSIONS:

            self._send_json({"error": "Forbidden: Unsupported static file type"}, status=403)

            return



        target_file = None



        # 1. First priority: Production build in dist/

        if os.path.isdir(DIST_DIR):

            dist_candidate = os.path.join(DIST_DIR, norm_rel)

            if os.path.isfile(dist_candidate):

                target_file = dist_candidate

            elif norm_rel == "index.html" and os.path.isfile(os.path.join(DIST_DIR, "index.html")):

                target_file = os.path.join(DIST_DIR, "index.html")



        # 2. Second priority: Root workspace (development files) - only if in allowed static extensions

        if not target_file:

            base_candidate = os.path.join(BASE_DIR, norm_rel)

            if os.path.isfile(base_candidate) and ext in ALLOWED_STATIC_EXTENSIONS:

                target_file = base_candidate



        # 3. Third priority: Single Page Application (SPA) fallback to dist/index.html

        if not target_file and os.path.isdir(DIST_DIR) and not norm_rel.startswith("api"):

            spa_index = os.path.join(DIST_DIR, "index.html")

            if os.path.isfile(spa_index):

                target_file = spa_index



        if not target_file or not os.path.isfile(target_file):

            self._send_json({"error": f"Static asset not found: {clean_rel}"}, status=404)

            return



        # Ensure target_file is within BASE_DIR or DIST_DIR

        target_abs = os.path.abspath(target_file)

        if os.path.commonpath([os.path.abspath(BASE_DIR), target_abs]) != os.path.abspath(BASE_DIR):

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



        with open(target_file, "rb") as f:

            content = f.read()



        self.send_response(200)

        self._send_cors_headers()

        self.send_header("Content-Type", mime)

        self.send_header("Content-Length", str(len(content)))

        self.end_headers()

        self.wfile.write(content)



    def _handle_job_stream(self, job_id: str) -> None:

        """Streams Server-Sent Events (SSE) for background job progress tracking."""

        job = global_job_manager.get_job(job_id)

        if not job:

            self._send_json({"error": f"Job not found: {job_id}"}, status=404)

            return



        self.send_response(200)

        self._send_cors_headers()

        self.send_header("Content-Type", "text/event-stream; charset=utf-8")

        self.send_header("Cache-Control", "no-cache, no-transform")

        self.send_header("Connection", "keep-alive")

        self.send_header("X-Accel-Buffering", "no")

        self.end_headers()



        initial_data = f"data: {json.dumps(job, ensure_ascii=False)}\n\n".encode("utf-8")

        try:

            self.wfile.write(initial_data)

            self.wfile.flush()

        except Exception:

            return



        if job["status"] in ("completed", "failed"):

            return



        import queue

        q = global_job_manager.subscribe(job_id)

        if not q:

            return



        try:

            while True:

                try:

                    event = q.get(timeout=25)

                    data_str = f"data: {json.dumps(event, ensure_ascii=False)}\n\n"

                    self.wfile.write(data_str.encode("utf-8"))

                    self.wfile.flush()

                    if event.get("status") in ("completed", "failed"):

                        break

                except queue.Empty:

                    self.wfile.write(b": keep-alive\n\n")

                    self.wfile.flush()

        except (BrokenPipeError, ConnectionResetError, Exception):

            pass

        finally:

            global_job_manager.unsubscribe(job_id, q)



    def _dispatch_job_submission(self, action: str, p: Dict[str, Any]) -> str:

        """Dispatches job payload to thread pool executor with progress reporting."""

        def _runner(payload: Dict[str, Any], cb: Any) -> Any:

            act = action.lower()

            if act in ("convert", "universal-convert"):

                src_param = (

                    payload.get("source_path")

                    or payload.get("input_path")

                    or payload.get("filepath")

                    or payload.get("file_path")

                    or payload.get("filename")

                )

                src = resolve_file_path(src_param)

                if not src:

                    raise FileNotFoundError(f"Source file not found: {src_param}")

                dest_ext = payload.get("target_ext", ".docx")

                pages = payload.get("page_range")

                base_name = os.path.splitext(os.path.basename(src))[0]

                target_path = os.path.join(OUTPUT_DIR, f"{base_name}_converted{dest_ext}")

                ok, res, elap = convert_universal(
                    source_path=src,
                    target_path=target_path,
                    target_ext=dest_ext,
                    page_range=pages,
                    theme=payload.get("theme"),
                    cover_page=bool(payload.get("cover_page", False)),
                    page_size=payload.get("page_size"),
                    deck_scope=payload.get("deck_scope"),
                    progress_callback=cb,
                )

                if not ok:
                    raise RuntimeError(res)

                out_name = os.path.basename(res)
                file_sz = os.path.getsize(res) if os.path.isfile(res) else 0
                record_history("convert", os.path.basename(src), out_name, res, file_sz)

                return {
                    "filename": out_name,
                    "download_url": f"/api/download/{urllib.parse.quote(out_name)}",
                    "preview_url": f"/api/preview/{urllib.parse.quote(out_name)}",
                    "elapsed": elap,
                }

            elif act in ("ocr-scan", "ocr_scan"):
                from core.converter.ocr_pipeline import VietnameseOcrPipeline

                src_param = (
                    payload.get("file_path")
                    or payload.get("filepath")
                    or payload.get("input_path")
                    or payload.get("filename")
                )
                src = resolve_file_path(src_param)
                if not src:
                    raise FileNotFoundError(f"Input file not found: {src_param}")

                cb(15.0, "Đang khởi tạo pipeline OCR tiếng Việt...")
                lang = payload.get("lang", "vie+eng")
                filter_stamp = bool(payload.get("filter_red_stamp", True))
                deskew_flag = bool(payload.get("deskew", True))
                out_format = str(payload.get("format", "md")).lower()
                base_name = os.path.splitext(os.path.basename(src))[0]
                if out_format == "docx":
                    out_ext = ".docx"
                elif out_format == "pdf":
                    out_ext = ".pdf"
                else:
                    out_ext = ".md"
                out_name = f"{base_name}_ocr{out_ext}"
                out_path = os.path.join(OUTPUT_DIR, out_name)

                cb(45.0, "Đang nhận dạng ký tự & lọc dấu đỏ...")
                pipeline = VietnameseOcrPipeline(lang=lang, filter_red_stamp=filter_stamp, deskew=deskew_flag)
                res = pipeline.process_document(src, output_path=out_path)
                file_sz = os.path.getsize(out_path) if os.path.isfile(out_path) else 0
                record_history("ocr_scan", os.path.basename(src), out_name, out_path, file_sz)
                summary = {k: v for k, v in res.items() if k != "pages"}
                summary["filename"] = out_name
                summary["download_url"] = f"/api/download/{urllib.parse.quote(out_name)}"
                return summary

            elif act in ("image-enhance", "image_enhance"):
                from core.converter.image_enhancer import enhance_document_or_photo

                src_param = (
                    payload.get("file_path")
                    or payload.get("filepath")
                    or payload.get("input_path")
                    or payload.get("filename")
                )
                src = resolve_file_path(src_param)
                if not src:
                    raise FileNotFoundError(f"Input file not found: {src_param}")

                cb(20.0, "Đang nắn phẳng phối cảnh & khử nhiễu ảnh...")
                mode = str(payload.get("mode", "natural")).strip().lower()
                scale = int(payload.get("scale", 2))
                out_fmt = str(payload.get("output_format", "png")).strip().lower().lstrip(".")
                ext = "jpg" if out_fmt in ("jpg", "jpeg") else "png"
                base_name = os.path.splitext(os.path.basename(src))[0]
                out_name = f"{base_name}_enhanced_{mode}_{scale}x.{ext}"
                out_path = os.path.join(OUTPUT_DIR, out_name)

                cb(60.0, "Đang khử nhòe quang học Richardson-Lucy & nâng độ phân giải...")
                res = enhance_document_or_photo(
                    input_path=src,
                    output_path=out_path,
                    mode=mode,
                    scale=scale,
                    auto_crop_perspective=bool(payload.get("auto_crop_perspective", True)),
                    corners=payload.get("corners"),
                    deblur_strength=float(payload.get("deblur_strength", 0.55)),
                    add_film_grain=bool(payload.get("add_film_grain", True)),
                    filter_red_stamp=bool(payload.get("filter_red_stamp", False)),
                    output_format=ext,
                    cloud_api_key=payload.get("cloud_api_key"),
                    cloud_prompt=payload.get("cloud_prompt"),
                )
                file_sz = os.path.getsize(out_path) if os.path.isfile(out_path) else 0
                record_history("image_enhance", os.path.basename(src), out_name, out_path, file_sz)
                res["filename"] = out_name
                res["download_url"] = f"/api/download/{urllib.parse.quote(out_name)}"
                res["preview_url"] = f"/api/preview/{urllib.parse.quote(out_name)}"
                return res

            elif act in ("mail-merge", "mail_merge"):
                from core.docx.mail_merge import execute_mail_merge

                tpl_param = payload.get("template") or payload.get("template_path")
                tpl = resolve_file_path(tpl_param)
                if not tpl:
                    raise FileNotFoundError(f"Template file not found: {tpl_param}")

                data_param = payload.get("data") or payload.get("data_source")
                data_source = resolve_file_path(data_param) if isinstance(data_param, str) else data_param
                if isinstance(data_param, str) and not data_source:
                    data_source = data_param
                if not data_source:
                    raise ValueError("data or data_source is required")

                cb(30.0, "Đang trộn thư hàng loạt từ khuôn mẫu Word...")
                out_dir = payload.get("output_dir") or os.path.join(OUTPUT_DIR, "generated_mail_merge")
                zip_name = payload.get("zip")
                zip_path = os.path.join(OUTPUT_DIR, zip_name) if zip_name else None
                res = execute_mail_merge(
                    template_path=tpl,
                    data_source=data_source,
                    output_dir=out_dir,
                    filename_pattern=payload.get("pattern"),
                    zip_output=zip_path,
                    field_mapping=payload.get("field_mapping") or payload.get("mapping"),
                )
                if res.get("zip_path"):
                    z_name = os.path.basename(res["zip_path"])
                    res["download_url"] = f"/api/download/{urllib.parse.quote(z_name)}"
                    res["filename"] = z_name
                return res

            elif act in ("pipeline-run", "pipeline_run"):
                import shutil
                from core.pipeline import run_pipeline

                input_param = payload.get("input_path") or payload.get("file_path") or payload.get("filepath") or payload.get("filename")
                src = resolve_file_path(input_param)
                if not src:
                    raise FileNotFoundError(f"Input file not found: {input_param}")
                spec = payload.get("pipeline_spec") or payload.get("spec")
                if not spec:
                    raise ValueError("pipeline_spec is required")

                cb(25.0, "Đang thực thi chuỗi tác vụ Workflow Pipeline...")
                res = run_pipeline(src, spec)
                out_file = res.get("output_file", "")
                out_name = os.path.basename(out_file)
                if out_file and os.path.isfile(out_file):
                    dest_in_out = os.path.join(OUTPUT_DIR, out_name)
                    if os.path.abspath(out_file) != os.path.abspath(dest_in_out):
                        shutil.copy2(out_file, dest_in_out)
                    record_history("pipeline_run", os.path.basename(src), out_name, dest_in_out)
                res["filename"] = out_name
                res["download_url"] = f"/api/download/{urllib.parse.quote(out_name)}"
                return res

            elif act in ("pipeline-batch", "pipeline_batch"):
                import tempfile
                import zipfile
                from core.pipeline import run_pipeline

                raw_inputs = payload.get("file_paths") or payload.get("files") or payload.get("inputs") or []
                resolved_files = [rf for item in raw_inputs if (rf := resolve_file_path(str(item))) is not None]
                if not resolved_files:
                    raise ValueError("No valid input files found for batch pipeline")
                spec = payload.get("pipeline_spec") or payload.get("spec")
                if not spec:
                    raise ValueError("pipeline_spec is required")

                zip_name = str(payload.get("output_name") or f"pipeline_batch_{int(time.time())}.zip")
                if not zip_name.lower().endswith(".zip"):
                    zip_name += ".zip"
                zip_path = os.path.join(OUTPUT_DIR, zip_name)
                results = []
                produced_files = []
                total = len(resolved_files)
                with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp_dir:
                    for idx, src in enumerate(resolved_files, start=1):
                        cb(10.0 + (80.0 * idx / total), f"Đang chạy Pipeline ({idx}/{total}): {os.path.basename(src)}")
                        try:
                            sub_dir = os.path.join(tmp_dir, f"item_{idx}")
                            os.makedirs(sub_dir, exist_ok=True)
                            r_one = run_pipeline(src, spec, work_dir=sub_dir)
                            out_f = r_one.get("output_file", "")
                            if out_f and os.path.isfile(out_f):
                                produced_files.append(out_f)
                                results.append({"source": os.path.basename(src), "success": True, "output_file": os.path.basename(out_f)})
                            else:
                                results.append({"source": os.path.basename(src), "success": False, "error": "Không có tệp kết quả"})
                        except Exception as exc:
                            results.append({"source": os.path.basename(src), "success": False, "error": str(exc)})

                    if not produced_files:
                        raise RuntimeError("Không có tệp nào hoàn thành Pipeline hàng loạt.")
                    used_names: Dict[str, int] = {}
                    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                        for fp in produced_files:
                            base = os.path.basename(fp)
                            cnt = used_names.get(base, 0)
                            used_names[base] = cnt + 1
                            arcname = base if cnt == 0 else f"{os.path.splitext(base)[0]}_{cnt}{os.path.splitext(base)[1]}"
                            zf.write(fp, arcname=arcname)

                record_history("pipeline_batch", f"{len(resolved_files)} files", zip_name, zip_path)
                return {
                    "success": True,
                    "filename": zip_name,
                    "output_path": zip_path,
                    "download_url": f"/api/download/{urllib.parse.quote(zip_name)}",
                    "total_files": len(resolved_files),
                    "succeeded_count": len(produced_files),
                    "failed_count": len(resolved_files) - len(produced_files),
                    "results": results,
                }

            elif act in ("batch-convert", "batch_convert"):
                import tempfile
                import zipfile

                raw_inputs = payload.get("file_paths") or payload.get("files") or payload.get("inputs") or []
                resolved_files = [rf for item in raw_inputs if (rf := resolve_file_path(str(item))) is not None]
                if not resolved_files:
                    raise ValueError("No valid input files found for batch conversion")

                dest_ext = str(payload.get("target_ext") or ".docx").strip()
                if not dest_ext.startswith("."):
                    dest_ext = f".{dest_ext}"

                zip_name = str(payload.get("output_name") or f"batch_converted_{int(time.time())}.zip")
                zip_path = os.path.join(OUTPUT_DIR, zip_name)
                results = []
                succeeded_paths = []
                total = len(resolved_files)
                with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp_dir:
                    for idx, src in enumerate(resolved_files, start=1):
                        cb(10.0 + (80.0 * idx / total), f"Đang chuyển đổi ({idx}/{total}): {os.path.basename(src)}")
                        base_name = os.path.splitext(os.path.basename(src))[0]
                        target_path = os.path.join(tmp_dir, f"{base_name}_converted{dest_ext}")
                        ok, res, elap = convert_universal(
                            source_path=src,
                            target_path=target_path,
                            target_ext=dest_ext,
                            page_range=payload.get("page_range"),
                            theme=payload.get("theme"),
                            cover_page=bool(payload.get("cover_page", False)),
                            page_size=payload.get("page_size"),
                            deck_scope=payload.get("deck_scope"),
                        )
                        if ok and os.path.isfile(res):
                            succeeded_paths.append(res)
                            results.append({"source": os.path.basename(src), "success": True, "output_file": os.path.basename(res), "elapsed": elap})
                        else:
                            results.append({"source": os.path.basename(src), "success": False, "error": str(res)})

                    if not succeeded_paths:
                        raise RuntimeError("Không có tệp nào được chuyển đổi thành công trong lô.")
                    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                        for fp in succeeded_paths:
                            zf.write(fp, arcname=os.path.basename(fp))

                file_sz = os.path.getsize(zip_path) if os.path.isfile(zip_path) else 0
                record_history("batch_convert", f"{total} files", zip_name, zip_path, file_sz)
                return {
                    "filename": zip_name,
                    "download_url": f"/api/download/{urllib.parse.quote(zip_name)}",
                    "total_files": total,
                    "succeeded_count": len(succeeded_paths),
                    "failed_count": total - len(succeeded_paths),
                    "results": results,
                }



            elif act in ("docx-to-pptx", "pptx-build"):

                src_param = payload.get("docx_path") or payload.get("source_path") or payload.get("filename")

                src = resolve_file_path(src_param)

                if not src:

                    raise FileNotFoundError(f"File not found: {src_param}")

                theme = payload.get("theme", "corporate_blue")

                base_name = os.path.splitext(os.path.basename(src))[0]

                target_pptx = os.path.join(OUTPUT_DIR, f"{base_name}_presentation.pptx")

                actual_path, _ = convert_docx_to_pptx(src, target_pptx, theme=theme, progress_callback=cb)

                preview_list = export_pptx_slides(actual_path, os.path.join(OUTPUT_DIR, "previews"))

                out_name = os.path.basename(actual_path)

                file_sz = os.path.getsize(actual_path) if os.path.isfile(actual_path) else 0

                record_history("docx_to_pptx", os.path.basename(src), out_name, actual_path, file_sz)

                return {

                    "filename": out_name,

                    "download_url": f"/api/download/{out_name}",

                    "slides_count": len(preview_list),

                    "previews": preview_list,

                }



            elif act == "pdf-to-pptx":

                src_param = payload.get("pdf_path") or payload.get("source_path") or payload.get("filename")

                src = resolve_file_path(src_param)

                if not src:

                    raise FileNotFoundError(f"File not found: {src_param}")

                theme = payload.get("theme", "corporate_blue")

                pages = payload.get("page_range")

                base_name = os.path.splitext(os.path.basename(src))[0]

                target_pptx = os.path.join(OUTPUT_DIR, f"{base_name}_pdf_presentation.pptx")

                actual_path, _ = convert_pdf_to_pptx(src, target_pptx, theme=theme, page_range=pages, progress_callback=cb)

                preview_list = export_pptx_slides(actual_path, os.path.join(OUTPUT_DIR, "previews"))

                out_name = os.path.basename(actual_path)

                file_sz = os.path.getsize(actual_path) if os.path.isfile(actual_path) else 0

                record_history("pdf_to_pptx", os.path.basename(src), out_name, actual_path, file_sz)

                return {

                    "filename": out_name,

                    "download_url": f"/api/download/{out_name}",

                    "slides_count": len(preview_list),

                    "previews": preview_list,

                }



            elif act in ("render-diagram", "diagram-render"):

                code = payload.get("code") or payload.get("mermaid_code") or payload.get("plantuml_code") or payload.get("xml_content") or ""

                lang = payload.get("engine") or payload.get("type", "mermaid")

                try:

                    from core.diagrams.bridge import render_diagram_code_to_png

                except (ImportError, ValueError):

                    from core.diagrams.bridge import render_diagram_code_to_png



                cb(20.0, f"Đang khởi động engine {lang}...")

                diag_res = render_diagram_code_to_png(code, lang, scale=payload.get("scale", 2))

                if not diag_res or not diag_res.get("png_path"):

                    raise RuntimeError(f"Lỗi render sơ đồ {lang}")

                png_path = diag_res["png_path"]

                out_name = os.path.basename(png_path)

                dest_path = os.path.join(OUTPUT_DIR, out_name)

                import shutil

                shutil.copy2(png_path, dest_path)

                cb(100.0, "Hoàn tất render sơ đồ!")

                file_sz = os.path.getsize(dest_path) if os.path.isfile(dest_path) else 0

                record_history("diagram_render", f"diag_{lang}", out_name, dest_path, file_sz)

                return {

                    "filename": out_name,

                    "download_url": f"/api/download/{out_name}",
                    "preview_url": f"/api/preview/{out_name}",
                    "dimensions_px": diag_res["dimensions_px"],
                }

            else:
                raise ValueError(f"Hành động không hợp lệ: {action}")



        return global_job_manager.submit_job(action, p, _runner)





StudioAPIHandler = OfficeApiHandler





def is_server_already_running(port: int = PORT, host: str = "127.0.0.1") -> bool:

    import urllib.request

    try:

        check_host = "127.0.0.1" if host in ("0.0.0.0", "") else host

        req = urllib.request.Request(f"http://{check_host}:{port}/api/health", headers={"User-Agent": "Antigravity-Probe"})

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



    server_address = (host, port)

    # Use ThreadingHTTPServer for non-blocking concurrent requests

    handler_class = getattr(http.server, "ThreadingHTTPServer", http.server.HTTPServer)

    httpd = handler_class(server_address, OfficeApiHandler)

    display_host = "127.0.0.1" if host in ("0.0.0.0", "") else host

    print(f"🚀 [Office API Bridge] Running on http://{display_host}:{port} (bound to {host}:{port}, pid {os.getpid()})")

    print(f"   Uploads directory: {UPLOAD_DIR}")

    print(f"   Outputs directory: {OUTPUT_DIR}")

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

