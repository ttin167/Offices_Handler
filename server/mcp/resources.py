# -*- coding: utf-8 -*-
"""
server.mcp.resources — MCP v2 Workspace Resource Exposure (`resources/list`, `resources/read`).

Exposes safe read-only views into:
- `antigravity://workspace/uploads`
- `antigravity://workspace/outputs`
- `antigravity://workspace/templates`
- `antigravity://system/doctor`
- `antigravity://file/<filename>` (sandboxed via `resolve_workspace_file`)
"""

from __future__ import annotations

import json
import os
import urllib.parse
from typing import Any, Dict, List

from server.routes.base import get_output_dir, get_upload_dir, resolve_workspace_file

STATIC_RESOURCES: List[Dict[str, Any]] = [
    {
        "uri": "antigravity://workspace/uploads",
        "name": "Workspace Uploads",
        "description": "List of user-uploaded files currently staged in `.web_uploads/`.",
        "mimeType": "application/json",
    },
    {
        "uri": "antigravity://workspace/outputs",
        "name": "Workspace Outputs",
        "description": "List of generated output artifacts in `.web_outputs/`.",
        "mimeType": "application/json",
    },
    {
        "uri": "antigravity://workspace/templates",
        "name": "Local Office Template Library",
        "description": "Catalog of saved DOCX, XLSX, and PPTX templates in SQLite TemplateLibraryStore.",
        "mimeType": "application/json",
    },
    {
        "uri": "antigravity://system/doctor",
        "name": "Environment Doctor Report",
        "description": "Current workstation tooling diagnostics (COM, LibreOffice, Tesseract, Chromium).",
        "mimeType": "application/json",
    },
]


def _scan_dir_entries(folder: str, prefix: str = "") -> List[Dict[str, Any]]:
    if not os.path.isdir(folder):
        return []
    entries: List[Dict[str, Any]] = []
    for name in sorted(os.listdir(folder)):
        fp = os.path.join(folder, name)
        if not os.path.isfile(fp) or name.lower().endswith((".db", ".db-wal", ".db-shm")):
            continue
        entries.append(
            {
                "filename": name,
                "uri": f"antigravity://file/{urllib.parse.quote(name)}",
                "size_bytes": os.path.getsize(fp),
                "location": prefix or os.path.basename(folder),
            }
        )
    return entries


def list_resources() -> List[Dict[str, Any]]:
    """Return static resources plus dynamic workspace file entries."""
    items = list(STATIC_RESOURCES)
    for entry in _scan_dir_entries(get_upload_dir(), "uploads")[:25]:
        items.append(
            {
                "uri": entry["uri"],
                "name": f"Upload: {entry['filename']}",
                "description": f"Uploaded file ({entry['size_bytes']} bytes)",
                "mimeType": "text/plain",
            }
        )
    for entry in _scan_dir_entries(get_output_dir(), "outputs")[:25]:
        items.append(
            {
                "uri": entry["uri"],
                "name": f"Output: {entry['filename']}",
                "description": f"Generated artifact ({entry['size_bytes']} bytes)",
                "mimeType": "text/plain",
            }
        )
    return items


def read_resource(uri: str) -> Dict[str, Any]:
    """Read an `antigravity://` resource safely and return MCP `contents` list."""
    clean_uri = str(uri or "").strip()
    if clean_uri == "antigravity://workspace/uploads":
        payload = {"directory": get_upload_dir(), "files": _scan_dir_entries(get_upload_dir(), "uploads")}
        return {"contents": [{"uri": clean_uri, "mimeType": "application/json", "text": json.dumps(payload, indent=2, ensure_ascii=False)}]}

    if clean_uri == "antigravity://workspace/outputs":
        payload = {"directory": get_output_dir(), "files": _scan_dir_entries(get_output_dir(), "outputs")}
        return {"contents": [{"uri": clean_uri, "mimeType": "application/json", "text": json.dumps(payload, indent=2, ensure_ascii=False)}]}

    if clean_uri == "antigravity://workspace/templates":
        from core.templates_store import TemplateLibraryStore

        templates = TemplateLibraryStore().list_templates()
        return {"contents": [{"uri": clean_uri, "mimeType": "application/json", "text": json.dumps({"templates": templates}, indent=2, ensure_ascii=False)}]}

    if clean_uri == "antigravity://system/doctor":
        from core.env_doctor import run_doctor

        return {"contents": [{"uri": clean_uri, "mimeType": "application/json", "text": json.dumps(run_doctor(), indent=2, ensure_ascii=False)}]}

    if clean_uri.startswith("antigravity://file/"):
        raw_name = urllib.parse.unquote(clean_uri[len("antigravity://file/") :])
        resolved = resolve_workspace_file(raw_name)
        if not resolved or not os.path.isfile(resolved):
            raise FileNotFoundError(f"Sandbox file resource not found or forbidden: {clean_uri}")
        ext = os.path.splitext(resolved)[1].lower()
        if ext in (".md", ".txt", ".json", ".csv", ".yaml", ".yml", ".xml", ".svg", ".drawio"):
            with open(resolved, "r", encoding="utf-8", errors="replace") as fh:
                content_text = fh.read(200_000)
            mime = "application/json" if ext == ".json" else "text/plain"
            return {"contents": [{"uri": clean_uri, "mimeType": mime, "text": content_text}]}
        summary = {
            "filename": os.path.basename(resolved),
            "path": resolved,
            "extension": ext,
            "size_bytes": os.path.getsize(resolved),
        }
        return {"contents": [{"uri": clean_uri, "mimeType": "application/json", "text": json.dumps(summary, indent=2, ensure_ascii=False)}]}

    raise ValueError(f"Unknown MCP resource URI: {clean_uri}")
