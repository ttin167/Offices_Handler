# -*- coding: utf-8 -*-
"""
server.routes.history_routes — History Listing & Purge Endpoints (v6.0).
"""

from __future__ import annotations

from typing import Any

from server.db import clear_history, delete_history_item, get_recent_history
from .base import router, send_error, send_json


@router.get("/api/history")
def handle_history_list(handler: Any) -> None:
    items = get_recent_history(limit=50)
    send_json(handler, {"items": items, "total": len(items)})


@router.delete("/api/history/<history_id>")
def handle_history_delete_item(handler: Any, history_id: str) -> None:
    if not str(history_id).isdigit():
        send_error(handler, "Invalid history ID", status=400)
        return
    ok = delete_history_item(int(history_id))
    send_json(handler, {"success": ok})


@router.delete("/api/history")
def handle_history_clear(handler: Any) -> None:
    ok = clear_history()
    send_json(handler, {"success": ok})
