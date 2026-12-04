# -*- coding: utf-8 -*-
"""
core.templates_store — Pure Local SQLite Office Template Library (v5.1.0).

Stores reusable personal/team Word, Excel, PowerPoint, and PDF templates locally
inside `.web_templates/` with metadata tracked in SQLite (`office_templates` table).
Zero external pip dependencies; adheres strictly to Guard G1 (WAL + busy_timeout).
"""

from __future__ import annotations

import os
import re
import shutil
import sqlite3
import threading
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional

_BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATES_DB = str(_BASE_DIR / ".web_outputs" / "studio_history.db")
DEFAULT_TEMPLATES_DIR = str(_BASE_DIR / ".web_templates")

ALLOWED_TEMPLATE_EXTS = {".docx", ".xlsx", ".xlsm", ".pptx", ".pdf", ".md"}
_SCHEMA_LOCK = threading.Lock()


def _recommend_tool_for_ext(ext: str) -> str:
    clean = ext.lower().lstrip(".")
    if clean == "docx":
        return "word-quick-patch"
    if clean in ("xlsx", "xlsm"):
        return "excel-template"
    if clean == "pptx":
        return "presentation-studio"
    if clean == "pdf":
        return "pdf-pro"
    return "convert-universal"


def _safe_filename(raw_name: str) -> str:
    base = os.path.basename(raw_name or "template.docx")
    cleaned = re.sub(r'[\\/*?:"<>|\x00-\x1f]+', "_", base).strip(". ")
    return cleaned or "template.docx"


class TemplateLibraryStore:
    """Thread-safe local SQLite + filesystem template store for Antigravity Office Studio."""

    def __init__(
        self,
        db_path: Optional[str] = None,
        templates_dir: Optional[str] = None,
    ) -> None:
        self.db_path = os.path.abspath(db_path or DEFAULT_TEMPLATES_DB)
        self.templates_dir = os.path.abspath(templates_dir or DEFAULT_TEMPLATES_DIR)
        os.makedirs(os.path.dirname(self.db_path), exist_ok=True)
        os.makedirs(self.templates_dir, exist_ok=True)
        self._ensure_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=10.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA busy_timeout = 5000;")
        return conn

    def _ensure_schema(self) -> None:
        with _SCHEMA_LOCK:
            conn = self._connect()
            try:
                conn.execute("PRAGMA journal_mode = WAL;")
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS office_templates (
                        id TEXT PRIMARY KEY,
                        name TEXT NOT NULL,
                        category TEXT NOT NULL DEFAULT 'chung',
                        doc_type TEXT NOT NULL,
                        description TEXT DEFAULT '',
                        tags TEXT DEFAULT '',
                        filename TEXT NOT NULL,
                        stored_path TEXT NOT NULL,
                        file_size INTEGER DEFAULT 0,
                        usage_count INTEGER DEFAULT 0,
                        created_at TIMESTAMP DEFAULT (datetime('now', 'localtime'))
                    );
                    """
                )
                conn.execute(
                    """
                    CREATE INDEX IF NOT EXISTS idx_templates_category_type
                    ON office_templates(category, doc_type);
                    """
                )
                conn.commit()
            finally:
                conn.close()

    @staticmethod
    def _row_to_dict(row: sqlite3.Row) -> Dict[str, Any]:
        stored = str(row["stored_path"])
        doc_type = str(row["doc_type"]).lower()
        return {
            "id": row["id"],
            "name": row["name"],
            "category": row["category"],
            "doc_type": doc_type,
            "description": row["description"] or "",
            "tags": row["tags"] or "",
            "filename": row["filename"],
            "stored_path": stored,
            "exists": os.path.isfile(stored),
            "file_size": row["file_size"] or 0,
            "usage_count": row["usage_count"] or 0,
            "created_at": row["created_at"],
            "recommended_tool": _recommend_tool_for_ext(doc_type),
        }

    def save_template(
        self,
        source_path: str,
        name: str,
        category: str = "chung",
        description: str = "",
        tags: str = "",
    ) -> Dict[str, Any]:
        """Copy an office document into `.web_templates/` and register it in SQLite."""
        src = Path(source_path)
        if not src.is_file():
            raise FileNotFoundError(f"Source template file not found: {source_path}")

        ext = src.suffix.lower()
        if ext not in ALLOWED_TEMPLATE_EXTS:
            raise ValueError(f"Định dạng mẫu '{ext}' chưa được hỗ trợ. Chấp nhận: {sorted(ALLOWED_TEMPLATE_EXTS)}")

        clean_name = (name or "").strip() or src.stem
        clean_cat = (category or "chung").strip().lower() or "chung"
        tpl_id = f"TPL-{uuid.uuid4().hex[:10].upper()}"
        safe_orig = _safe_filename(src.name)
        stored_name = f"{tpl_id}_{safe_orig}"
        stored_path = os.path.join(self.templates_dir, stored_name)
        shutil.copy2(str(src), stored_path)
        file_size = os.path.getsize(stored_path)

        conn = self._connect()
        try:
            conn.execute(
                """
                INSERT INTO office_templates
                (id, name, category, doc_type, description, tags, filename, stored_path, file_size)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    tpl_id,
                    clean_name,
                    clean_cat,
                    ext.lstrip("."),
                    (description or "").strip(),
                    (tags or "").strip(),
                    safe_orig,
                    stored_path,
                    file_size,
                ),
            )
            conn.commit()
            row = conn.execute("SELECT * FROM office_templates WHERE id = ?", (tpl_id,)).fetchone()
            assert row is not None
            return self._row_to_dict(row)
        finally:
            conn.close()

    def list_templates(
        self,
        category: Optional[str] = None,
        doc_type: Optional[str] = None,
        search: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        """List saved templates with optional category, file type, and keyword filters."""
        clauses: List[str] = []
        params: List[Any] = []
        if category and category.strip() and category.strip().lower() != "all":
            clauses.append("LOWER(category) = ?")
            params.append(category.strip().lower())
        if doc_type and doc_type.strip() and doc_type.strip().lower() != "all":
            clauses.append("LOWER(doc_type) = ?")
            params.append(doc_type.strip().lower().lstrip("."))
        if search and search.strip():
            like = f"%{search.strip().lower()}%"
            clauses.append("(LOWER(name) LIKE ? OR LOWER(description) LIKE ? OR LOWER(tags) LIKE ? OR LOWER(filename) LIKE ?)")
            params.extend([like, like, like, like])

        where_sql = (" WHERE " + " AND ".join(clauses)) if clauses else ""
        sql = f"SELECT * FROM office_templates{where_sql} ORDER BY usage_count DESC, created_at DESC"

        conn = self._connect()
        try:
            rows = conn.execute(sql, params).fetchall()
            return [self._row_to_dict(r) for r in rows]
        finally:
            conn.close()

    def get_template(self, template_id: str) -> Optional[Dict[str, Any]]:
        conn = self._connect()
        try:
            row = conn.execute("SELECT * FROM office_templates WHERE id = ?", (template_id,)).fetchone()
            return self._row_to_dict(row) if row is not None else None
        finally:
            conn.close()

    def instantiate_template(self, template_id: str, dest_dir: str) -> Dict[str, Any]:
        """Copy a stored template into a working directory and increment its usage counter."""
        tpl = self.get_template(template_id)
        if not tpl:
            raise FileNotFoundError(f"Không tìm thấy mẫu '{template_id}'.")
        if not os.path.isfile(tpl["stored_path"]):
            raise FileNotFoundError(f"Tệp vật lý của mẫu '{template_id}' không còn tồn tại trên đĩa.")

        os.makedirs(dest_dir, exist_ok=True)
        unique_name = f"tpl_{uuid.uuid4().hex[:6]}_{tpl['filename']}"
        dest_path = os.path.join(os.path.abspath(dest_dir), unique_name)
        shutil.copy2(tpl["stored_path"], dest_path)

        conn = self._connect()
        try:
            conn.execute(
                "UPDATE office_templates SET usage_count = usage_count + 1 WHERE id = ?",
                (template_id,),
            )
            conn.commit()
        finally:
            conn.close()

        return {
            "ok": True,
            "template_id": template_id,
            "name": tpl["name"],
            "filename": unique_name,
            "file_path": dest_path,
            "doc_type": tpl["doc_type"],
            "file_size": os.path.getsize(dest_path),
            "recommended_tool": tpl["recommended_tool"],
        }

    def delete_template(self, template_id: str) -> bool:
        """Delete a saved template record and remove its stored file on disk."""
        tpl = self.get_template(template_id)
        if not tpl:
            return False
        if os.path.isfile(tpl["stored_path"]):
            try:
                os.remove(tpl["stored_path"])
            except OSError:
                pass
        conn = self._connect()
        try:
            cur = conn.execute("DELETE FROM office_templates WHERE id = ?", (template_id,))
            conn.commit()
            return cur.rowcount > 0
        finally:
            conn.close()
