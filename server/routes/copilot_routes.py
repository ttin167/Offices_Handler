# -*- coding: utf-8 -*-
"""
server.routes.copilot_routes — REST API Endpoints for Universal RAG & Hybrid AI Copilot Workspace.
"""

from __future__ import annotations

import json
import os
import urllib.parse
from typing import Any

import core.copilot.copilot_provider as _copilot_provider_mod
import core.copilot.universal_rag as _universal_rag_mod

from .base import router, send_json, send_error, read_json_body, resolve_body_file


def _is_cloud_ai_allowed() -> bool:
    """In Pure Local security mode, Cloud AI calls remain locked off unless explicitly opted in."""
    return os.environ.get("ANTIGRAVITY_ALLOW_CLOUD_AI", "0").strip().lower() in ("1", "true", "yes")


@router.get("/api/copilot/status")
def handle_copilot_status(handler: Any) -> None:
    """Returns Hybrid LLM connector status and Universal RAG index statistics."""
    try:
        cloud_allowed = _is_cloud_ai_allowed()
        orch = _copilot_provider_mod.CopilotOrchestrator()
        rag = _universal_rag_mod.UniversalRAGEngine()
        status_payload = orch.status()
        status_payload["local_only_enforced"] = not cloud_allowed
        if not cloud_allowed:
            status_payload["default_mode"] = "local"
            if isinstance(status_payload.get("cloud"), dict):
                status_payload["cloud"]["online"] = False
                status_payload["cloud"]["blocked_by_local_policy"] = True

        send_json(
            handler,
            {
                "success": True,
                "copilot": status_payload,
                "rag": rag.get_stats(),
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi kiểm tra trạng thái Copilot: {exc}", status=500)


@router.post("/api/copilot/index")
def handle_copilot_index(handler: Any) -> None:
    """Indexes a document or raw text into the Universal FTS5 RAG Knowledge Base."""
    body = read_json_body(handler)
    raw_path, resolved = resolve_body_file(
        body, ("file_path", "filepath", "path", "filename")
    )
    raw_text = body.get("content") or body.get("text")

    try:
        rag = _universal_rag_mod.UniversalRAGEngine()
        if raw_path:
            if not resolved:
                send_error(handler, f"Không tìm thấy tệp để lập chỉ mục RAG: {raw_path}", status=404)
                return
            res = rag.index_file(resolved)
            send_json(handler, res)
            return

        if raw_text:
            doc_id = str(body.get("doc_id") or "DOC-INLINE-001")
            fname = str(body.get("title") or "Inline_Note.md")
            res = rag.index_text(doc_id=doc_id, filename=fname, content=str(raw_text))
            send_json(handler, res)
            return

        send_error(handler, "Cần truyền 'file_path' hoặc 'content' để lập chỉ mục RAG.", status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi lập chỉ mục Universal RAG: {exc}", status=500)


@router.post("/api/copilot/search")
def handle_copilot_search(handler: Any) -> None:
    """Searches Universal RAG FTS5 index."""
    body = read_json_body(handler)
    query = str(body.get("query") or body.get("q") or "").strip()
    if not query:
        send_error(handler, "Tham số 'query' không được để trống.", status=400)
        return

    top_k = int(body.get("top_k") or body.get("limit") or 5)
    file_type = body.get("file_type")

    try:
        rag = _universal_rag_mod.UniversalRAGEngine()
        chunks = rag.search(query=query, top_k=top_k, file_type=file_type)
        send_json(
            handler,
            {
                "success": True,
                "query": query,
                "total": len(chunks),
                "results": chunks,
            },
        )
    except Exception as exc:
        send_error(handler, f"Lỗi tìm kiếm Universal RAG: {exc}", status=500)


@router.post("/api/copilot/chat")
def handle_copilot_chat(handler: Any) -> None:
    """Executes RAG-augmented chat (enforces Local Ollama / Offline FTS5 RAG by default)."""
    from server.schema_validator import validate_endpoint_payload

    body = read_json_body(handler)
    val_err = validate_endpoint_payload("POST", "/api/copilot/chat", body)
    if val_err:
        send_error(handler, val_err, status=400)
        return
    prompt = str(body.get("prompt") or body.get("message") or body.get("query") or "").strip()
    if not prompt:
        send_error(handler, "Tham số 'prompt' không được để trống.", status=400)
        return

    requested_mode = str(body.get("provider") or body.get("mode") or "local").lower()
    mode = requested_mode if _is_cloud_ai_allowed() else "local"
    top_k = int(body.get("top_k") or 5)
    _, active_resolved = resolve_body_file(body, ("active_file", "filepath", "file_path", "filename"))

    try:
        rag = _universal_rag_mod.UniversalRAGEngine()
        if active_resolved:
            try:
                rag.index_file(active_resolved)
            except Exception:
                pass

        chunks = rag.search(query=prompt, top_k=top_k, mode="hybrid")
        orch = _copilot_provider_mod.CopilotOrchestrator()
        resp = orch.chat(prompt=prompt, context_chunks=chunks, mode=mode)
        send_json(handler, resp.to_dict())
    except Exception as exc:
        send_error(handler, f"Lỗi xử lý AI Copilot Chat: {exc}", status=500)


@router.post("/api/copilot/chat/stream")
def handle_copilot_chat_stream(handler: Any) -> None:
    """Stream Copilot response tokens & executable Action Cards over SSE (`text/event-stream`)."""
    body = read_json_body(handler)
    prompt = str(body.get("prompt") or body.get("message") or body.get("query") or "").strip()
    if not prompt:
        send_error(handler, "Tham số 'prompt' không được để trống.", status=400)
        return

    requested_mode = str(body.get("provider") or body.get("mode") or "local").lower()
    mode = requested_mode if _is_cloud_ai_allowed() else "local"
    top_k = int(body.get("top_k") or 5)
    _, active_resolved = resolve_body_file(body, ("active_file", "filepath", "file_path", "filename"))

    rag = _universal_rag_mod.UniversalRAGEngine()
    if active_resolved:
        try:
            rag.index_file(active_resolved)
        except Exception:
            pass
    chunks = rag.search(query=prompt, top_k=top_k, mode="hybrid")
    orch = _copilot_provider_mod.CopilotOrchestrator()

    handler.send_response(200)
    if hasattr(handler, "_send_cors_headers"):
        handler._send_cors_headers()
    handler.send_header("Content-Type", "text/event-stream; charset=utf-8")
    handler.send_header("Cache-Control", "no-cache, no-transform")
    handler.send_header("Connection", "close")
    handler.send_header("X-Accel-Buffering", "no")
    handler.end_headers()
    handler.close_connection = True

    try:
        for ev in orch.stream_chat(prompt=prompt, context_chunks=chunks, mode=mode):
            chunk = f"data: {json.dumps(ev, ensure_ascii=False)}\n\n".encode("utf-8")
            handler.wfile.write(chunk)
            handler.wfile.flush()
    except (BrokenPipeError, ConnectionResetError, Exception):
        pass


@router.get("/api/copilot/documents")
def handle_copilot_documents_list(handler: Any) -> None:
    """Lists all indexed documents currently stored in the local FTS5 RAG vault."""
    try:
        rag = _universal_rag_mod.UniversalRAGEngine()
        docs = rag.list_documents()
        send_json(handler, {"success": True, "total": len(docs), "documents": docs})
    except Exception as exc:
        send_error(handler, f"Lỗi tải danh sách tài liệu RAG: {exc}", status=500)


@router.delete("/api/copilot/documents/<doc_id>")
def handle_copilot_document_delete(handler: Any, doc_id: str) -> None:
    """Deletes a specific indexed document and all its FTS5 chunks by doc_id."""
    try:
        decoded_id = urllib.parse.unquote(doc_id)
        res = _universal_rag_mod.UniversalRAGEngine().delete_document(decoded_id)
        if not res.get("removed"):
            send_error(handler, f"Không tìm thấy tài liệu RAG: {decoded_id}", status=404)
            return
        send_json(handler, res)
    except Exception as exc:
        send_error(handler, f"Lỗi xóa tài liệu RAG: {exc}", status=500)


@router.post("/api/copilot/clear")
def handle_copilot_clear_all(handler: Any) -> None:
    """Clears all indexed documents and chunks from the local FTS5 RAG vault."""
    try:
        res = _universal_rag_mod.UniversalRAGEngine().clear_all()
        send_json(handler, res)
    except Exception as exc:
        send_error(handler, f"Lỗi dọn sạch kho RAG: {exc}", status=500)

