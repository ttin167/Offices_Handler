# -*- coding: utf-8 -*-
"""
server.routes.file_routes — Upload, Download, and Inline Preview Endpoints (v6.0).
"""

from __future__ import annotations

import base64
import mmap
import os
import re
import tempfile
import threading
import time
import urllib.parse
from typing import Any, Dict

from .base import (
    _is_sensitive_workspace_path,
    get_output_dir,
    get_upload_dir,
    read_json_body,
    router,
    send_json,
)

_LAST_TEMP_CLEANUP_TS = 0.0
_TEMP_CLEANUP_LOCK = threading.Lock()


def cleanup_old_temp_files(max_age_seconds: int = 7200) -> int:
    """Purge temporary files in `.web_uploads` and `.web_outputs` older than `max_age_seconds`."""
    now = time.time()
    removed_count = 0
    for target_dir in (get_upload_dir(), get_output_dir()):
        if not os.path.isdir(target_dir):
            continue
        try:
            for fname in os.listdir(target_dir):
                fpath = os.path.join(target_dir, fname)
                if os.path.isfile(fpath) and not fname.lower().endswith((".db", ".db-wal", ".db-shm")):
                    try:
                        if now - os.path.getmtime(fpath) > max_age_seconds:
                            os.remove(fpath)
                            removed_count += 1
                    except OSError:
                        pass
        except OSError:
            pass
    return removed_count


def _maybe_cleanup_temp_files(interval_seconds: int = 300) -> None:
    global _LAST_TEMP_CLEANUP_TS
    now = time.time()
    if now - _LAST_TEMP_CLEANUP_TS < interval_seconds:
        return
    if not _TEMP_CLEANUP_LOCK.acquire(blocking=False):
        return
    try:
        if time.time() - _LAST_TEMP_CLEANUP_TS >= interval_seconds:
            cleanup_old_temp_files(max_age_seconds=7200)
            _LAST_TEMP_CLEANUP_TS = time.time()
    except Exception:
        pass
    finally:
        _TEMP_CLEANUP_LOCK.release()


def iter_multipart_parts_spooled(spooled_file: Any, boundary_bytes: bytes):
    """Stream-scan multipart boundary offsets inside a SpooledTemporaryFile without full copies."""
    delim = b"--" + boundary_bytes
    spooled_file.seek(0)
    if getattr(spooled_file, "_rolled", False):
        mm = mmap.mmap(spooled_file.fileno(), 0, access=mmap.ACCESS_READ)
        try:
            pos = mm.find(delim)
            while pos != -1:
                next_pos = mm.find(delim, pos + len(delim))
                if next_pos == -1:
                    break
                header_end = mm.find(b"\r\n\r\n", pos + len(delim), next_pos)
                if header_end != -1:
                    header_bytes = mm[pos + len(delim) : header_end]
                    payload_start = header_end + 4
                    payload_end = next_pos - 2 if mm[next_pos - 2 : next_pos] == b"\r\n" else next_pos
                    yield header_bytes, spooled_file, payload_start, max(payload_start, payload_end)
                pos = next_pos
        finally:
            mm.close()
    else:
        raw = spooled_file.read()
        pos = raw.find(delim)
        while pos != -1:
            next_pos = raw.find(delim, pos + len(delim))
            if next_pos == -1:
                break
            header_end = raw.find(b"\r\n\r\n", pos + len(delim), next_pos)
            if header_end != -1:
                header_bytes = raw[pos + len(delim) : header_end]
                payload_start = header_end + 4
                payload_end = next_pos - 2 if raw[next_pos - 2 : next_pos] == b"\r\n" else next_pos
                yield header_bytes, raw, payload_start, max(payload_start, payload_end)
            pos = next_pos


def handle_file_upload(handler: Any, content_type: str = "") -> None:
    """Handle binary file upload via multipart/form-data or base64 JSON."""
    from server.app import MAX_UPLOAD_SIZE_BYTES, MAX_UPLOAD_SIZE_MB, UPLOAD_DIR

    _maybe_cleanup_temp_files(300)
    if not content_type:
        content_type = handler.headers.get("Content-Type", "")
    try:
        content_length = int(handler.headers.get("Content-Length", 0))
    except (TypeError, ValueError):
        send_json(handler, {"success": False, "error": "Invalid Content-Length header"}, status=400)
        return

    if content_length < 0:
        send_json(handler, {"success": False, "error": "Content-Length must be non-negative"}, status=400)
        return

    if content_length > MAX_UPLOAD_SIZE_BYTES:
        send_json(
            handler,
            {
                "success": False,
                "error": f"Payload Too Large: {content_length} bytes exceeds maximum allowed {MAX_UPLOAD_SIZE_MB}MB",
            },
            status=413,
        )
        return

    os.makedirs(UPLOAD_DIR, exist_ok=True)
    if "multipart/form-data" in content_type.lower():
        m_boundary = re.search(r'boundary=(?:"([^"]+)"|([^;\s]+))', content_type, re.IGNORECASE)
        boundary = (m_boundary.group(1) or m_boundary.group(2) or "").strip() if m_boundary else ""
        if not boundary:
            send_json(handler, {"success": False, "error": "Missing or invalid multipart boundary"}, status=400)
            return
        saved_files = []

        with tempfile.SpooledTemporaryFile(max_size=2 * 1024 * 1024, mode="w+b") as spool:
            remaining = content_length
            chunk_size = 65536
            while remaining > 0:
                chunk = handler.rfile.read(min(chunk_size, remaining))
                if not chunk:
                    break
                spool.write(chunk)
                remaining -= len(chunk)

            for header_bytes, source_obj, p_start, p_end in iter_multipart_parts_spooled(
                spool, boundary.encode("utf-8", errors="replace")
            ):
                if b'filename="' not in header_bytes:
                    continue
                match = re.search(r'filename="([^"]+)"', header_bytes.decode("utf-8", errors="replace"))
                fname = os.path.basename(match.group(1) if match else f"upload_{int(time.time())}.bin")
                saved_path = os.path.join(UPLOAD_DIR, fname)

                def _write_part_to_file(dest_p: str) -> int:
                    total_w = 0
                    with open(dest_p, "wb") as f:
                        if isinstance(source_obj, (bytes, bytearray)):
                            slice_mv = memoryview(source_obj)[p_start:p_end]
                            f.write(slice_mv)
                            total_w = len(slice_mv)
                        else:
                            source_obj.seek(p_start)
                            rem = p_end - p_start
                            while rem > 0:
                                buf = source_obj.read(min(65536, rem))
                                if not buf:
                                    break
                                f.write(buf)
                                total_w += len(buf)
                                rem -= len(buf)
                    return total_w

                try:
                    written_sz = _write_part_to_file(saved_path)
                except (PermissionError, OSError):
                    stem, ext = os.path.splitext(fname)
                    fname = f"{stem}_{int(time.time() * 1000)}{ext}"
                    saved_path = os.path.join(UPLOAD_DIR, fname)
                    written_sz = _write_part_to_file(saved_path)

                saved_files.append(
                    {
                        "file_path": os.path.abspath(saved_path),
                        "filename": fname,
                        "size": written_sz,
                        "preview_url": f"/api/preview/{urllib.parse.quote(fname)}",
                    }
                )

        first_item = saved_files[0] if saved_files else None
        first_path = first_item["file_path"] if first_item else None
        send_json(
            handler,
            {
                "success": True,
                "filepath": first_path,
                "file_path": first_path,
                "files": saved_files,
                "first_file": first_item,
            },
        )
        return

    try:
        payload = read_json_body(handler)
    except ValueError as exc:
        send_json(handler, {"success": False, "error": str(exc)}, status=400)
        return

    raw_fname = payload.get("filename")
    if raw_fname is not None and not isinstance(raw_fname, str):
        send_json(handler, {"success": False, "error": "Field 'filename' must be a string"}, status=400)
        return
    fname = os.path.basename((raw_fname or "").strip()) or f"upload_{int(time.time())}.bin"

    raw_data = payload.get("data", "")
    if not isinstance(raw_data, str):
        send_json(handler, {"success": False, "error": "Field 'data' must be a base64 string"}, status=400)
        return
    try:
        file_bytes = base64.b64decode(raw_data, validate=True)
    except Exception:
        send_json(handler, {"success": False, "error": "Field 'data' is not valid base64"}, status=400)
        return
    saved_path = os.path.join(UPLOAD_DIR, fname)
    try:
        with open(saved_path, "wb") as f:
            f.write(file_bytes)
    except (PermissionError, OSError):
        stem, ext = os.path.splitext(fname)
        fname = f"{stem}_{int(time.time() * 1000)}{ext}"
        saved_path = os.path.join(UPLOAD_DIR, fname)
        with open(saved_path, "wb") as f:
            f.write(file_bytes)

    saved_abs = os.path.abspath(saved_path)
    send_json(
        handler,
        {
            "success": True,
            "filepath": saved_abs,
            "file_path": saved_abs,
            "filename": fname,
            "output_file": fname,
            "size": len(file_bytes),
            "preview_url": f"/api/preview/{urllib.parse.quote(fname)}",
        },
    )


def serve_workspace_file(handler: Any, filename: str, as_attachment: bool = False) -> None:
    """Stream a file strictly from `OUTPUT_DIR` or `UPLOAD_DIR`, blocking path traversal, sensitive DBs, and preview XSS."""
    from server.app import OUTPUT_DIR, UPLOAD_DIR

    if not filename or "\x00" in filename or ".." in [p for p in re.split(r"[\\/]+", filename) if p]:
        send_json(handler, {"error": "Invalid file path"}, status=400)
        return

    safe_fname = os.path.basename(filename)
    if not safe_fname or safe_fname in (".", "..") or safe_fname.startswith("."):
        send_json(handler, {"error": "Invalid file path"}, status=400)
        return
    if _is_sensitive_workspace_path(safe_fname):
        send_json(handler, {"error": "Forbidden: Access to sensitive file is prohibited"}, status=403)
        return

    candidates = [
        os.path.join(OUTPUT_DIR, safe_fname),
        os.path.join(UPLOAD_DIR, safe_fname),
        os.path.join(OUTPUT_DIR, "pdf_previews", safe_fname),
    ]
    target_file = next((c for c in candidates if os.path.isfile(c)), None)
    if not target_file:
        send_json(handler, {"error": f"File not found: {safe_fname}"}, status=404)
        return

    if _is_sensitive_workspace_path(target_file):
        send_json(handler, {"error": "Forbidden: Access to sensitive file is prohibited"}, status=403)
        return

    allowed_dirs = [
        os.path.realpath(OUTPUT_DIR),
        os.path.realpath(UPLOAD_DIR),
        os.path.realpath(os.path.join(OUTPUT_DIR, "pdf_previews")),
    ]
    target_real = os.path.realpath(target_file)
    norm_target = os.path.normcase(target_real)
    if not any(
        os.path.commonpath([os.path.normcase(d), norm_target]) == os.path.normcase(d)
        for d in allowed_dirs
    ):
        send_json(handler, {"error": "Forbidden path access"}, status=403)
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
        ".htm": "text/html; charset=utf-8",
        ".zip": "application/zip",
    }
    mime = mime_types.get(ext, "application/octet-stream")
    file_size = os.path.getsize(target_file)

    handler.send_response(200)
    if hasattr(handler, "_send_cors_headers"):
        handler._send_cors_headers()
    handler.send_header("Content-Type", mime)
    handler.send_header("Content-Length", str(file_size))
    handler.send_header("X-Content-Type-Options", "nosniff")
    if not as_attachment and ext in (".html", ".htm", ".svg"):
        handler.send_header(
            "Content-Security-Policy",
            "sandbox; default-src 'none'; style-src 'unsafe-inline'; img-src data:;",
        )
    if as_attachment:
        safe_ascii = re.sub(r"[^\x20-\x7E]", "_", safe_fname).replace('"', "")
        encoded_fn = urllib.parse.quote(safe_fname, encoding="utf-8")
        handler.send_header(
            "Content-Disposition",
            f'attachment; filename="{safe_ascii}"; filename*=UTF-8\'\'{encoded_fn}',
        )
    handler.end_headers()

    with open(target_file, "rb") as f:
        while True:
            chunk = f.read(65536)
            if not chunk:
                break
            handler.wfile.write(chunk)


@router.post("/api/upload")
def route_upload(handler: Any) -> None:
    handle_file_upload(handler)


@router.get("/api/download/<filename>")
def route_download(handler: Any, filename: str) -> None:
    serve_workspace_file(handler, urllib.parse.unquote(filename), as_attachment=True)


@router.get("/api/preview/<filename>")
def route_preview(handler: Any, filename: str) -> None:
    serve_workspace_file(handler, urllib.parse.unquote(filename), as_attachment=False)
