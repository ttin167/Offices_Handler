# -*- coding: utf-8 -*-
"""
server.routes.template_routes — Local Office Template Library REST API (v5.1.0).
"""

from __future__ import annotations

import os
import urllib.parse
from typing import Any

from .base import (
    download_url_for,
    get_output_dir,
    read_json_body,
    resolve_body_file,
    router,
    send_error,
    send_json,
)


def _get_store():
    from core.templates_store import TemplateLibraryStore
    from server.db import get_db_path

    return TemplateLibraryStore(db_path=get_db_path())


@router.get("/api/templates")
def handle_list_templates(handler: Any) -> None:
    """List saved local templates filtered by optional category, doc_type, and q."""
    try:
        parsed = urllib.parse.urlparse(getattr(handler, "path", "/api/templates"))
        qs = urllib.parse.parse_qs(parsed.query)
        category = (qs.get("category") or [None])[0]
        doc_type = (qs.get("doc_type") or [None])[0]
        search = (qs.get("q") or qs.get("search") or [None])[0]

        items = _get_store().list_templates(category=category, doc_type=doc_type, search=search)
        send_json(handler, {"success": True, "count": len(items), "templates": items})
    except Exception as exc:
        send_error(handler, f"Lỗi tải thư viện mẫu: {exc}", status=500)


@router.post("/api/templates/save")
def handle_save_template(handler: Any) -> None:
    """Save a workspace file into the persistent local Template Library."""
    try:
        body = read_json_body(handler)
        raw_src, src = resolve_body_file(body, ("file_path", "filepath", "input_path", "filename"))
        if not src:
            send_error(handler, f"Không tìm thấy tệp nguồn hợp lệ để lưu mẫu: {raw_src}", status=400)
            return

        name = str(body.get("name") or os.path.splitext(os.path.basename(src))[0]).strip()
        item = _get_store().save_template(
            source_path=src,
            name=name,
            category=str(body.get("category") or "chung"),
            description=str(body.get("description") or ""),
            tags=str(body.get("tags") or ""),
        )
        send_json(handler, {"success": True, "template": item})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi lưu mẫu văn bản: {exc}", status=500)


@router.post("/api/templates/<template_id>/use")
def handle_use_template(handler: Any, template_id: str) -> None:
    """Copy a saved template into the workspace output folder for immediate use."""
    try:
        res = _get_store().instantiate_template(template_id, dest_dir=get_output_dir())
        fname = res["filename"]
        res["download_url"] = download_url_for(fname)
        res["preview_url"] = f"/api/preview/{urllib.parse.quote(fname)}"
        send_json(handler, {"success": True, **res})
    except FileNotFoundError as exc:
        send_error(handler, str(exc), status=404)
    except Exception as exc:
        send_error(handler, f"Lỗi khởi tạo từ mẫu: {exc}", status=500)


@router.delete("/api/templates/<template_id>")
def handle_delete_template(handler: Any, template_id: str) -> None:
    """Delete a saved template from SQLite and local storage."""
    try:
        deleted = _get_store().delete_template(template_id)
        if not deleted:
            send_error(handler, f"Không tìm thấy mẫu '{template_id}' để xóa.", status=404)
            return
        send_json(handler, {"success": True, "deleted_id": template_id})
    except Exception as exc:
        send_error(handler, f"Lỗi xóa mẫu: {exc}", status=500)
