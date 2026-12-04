# -*- coding: utf-8 -*-
"""
server.mcp.transport_http — MCP v2 Streamable HTTP / SSE Transport Endpoint (`/api/mcp`).

Allows MCP v2 clients (Claude Desktop, Cursor, Antigravity IDE, web agents) to connect
either via the Studio REST server (`POST/GET /api/mcp`) or via standalone HTTP server
(`python mcp_server.py --http --port 8765`).
"""

from __future__ import annotations

import http.server
import json
from typing import Any, Dict, List

from server.routes.base import read_json_body, router, send_json
from .prompts import list_prompts
from .registry import (
    MCP_PROTOCOL_VERSION,
    SERVER_NAME,
    SERVER_VERSION,
    TOOL_DEFINITIONS,
    handle_rpc_request,
    log_debug,
)
from .resources import list_resources


def handle_mcp_http_post(handler: Any, raw_payload: Any = None) -> None:
    """Process single or batch MCP JSON-RPC 2.0 HTTP POST (JSON or SSE response)."""
    if raw_payload is None:
        raw_payload = read_json_body(handler)

    accept_hdr = (handler.headers.get("Accept", "") or "").lower()
    wants_sse = "text/event-stream" in accept_hdr

    requests: List[Dict[str, Any]] = raw_payload if isinstance(raw_payload, list) else [raw_payload]

    if wants_sse:
        handler.send_response(200)
        if hasattr(handler, "_send_cors_headers"):
            handler._send_cors_headers()
        handler.send_header("Content-Type", "text/event-stream; charset=utf-8")
        handler.send_header("Cache-Control", "no-cache, no-transform")
        handler.send_header("X-Accel-Buffering", "no")
        handler.end_headers()

        def _emit_sse(event_obj: Dict[str, Any]) -> None:
            chunk = f"event: message\ndata: {json.dumps(event_obj, ensure_ascii=False)}\n\n".encode("utf-8")
            handler.wfile.write(chunk)
            handler.wfile.flush()

        for req in requests:
            if not isinstance(req, dict):
                continue
            resp = handle_rpc_request(req, progress_callback=_emit_sse)
            if resp is not None:
                _emit_sse(resp)
        return

    if isinstance(raw_payload, list):
        responses = [
            r for r in (handle_rpc_request(item) for item in requests if isinstance(item, dict)) if r is not None
        ]
        send_json(handler, responses, status=200)
        return

    if not isinstance(raw_payload, dict):
        send_json(
            handler,
            {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "Invalid Request"}},
            status=400,
        )
        return

    resp = handle_rpc_request(raw_payload)
    if resp is None:
        handler.send_response(202)
        if hasattr(handler, "_send_cors_headers"):
            handler._send_cors_headers()
        handler.send_header("Content-Length", "0")
        handler.end_headers()
        return

    send_json(handler, resp, status=200)


@router.get("/api/mcp")
def route_mcp_manifest(handler: Any) -> None:
    """Expose MCP v2 HTTP manifest and registered tool/resource/prompt counts."""
    send_json(
        handler,
        {
            "protocolVersion": MCP_PROTOCOL_VERSION,
            "transport": "streamable-http",
            "serverInfo": {"name": SERVER_NAME, "version": SERVER_VERSION},
            "capabilities": {
                "tools": len(TOOL_DEFINITIONS),
                "resources": len(list_resources()),
                "prompts": len(list_prompts()),
            },
        },
        status=200,
    )


@router.post("/api/mcp")
def route_mcp_rpc(handler: Any) -> None:
    """Handle JSON-RPC 2.0 POST requests (supports both JSON & `text/event-stream`)."""
    handle_mcp_http_post(handler)


class _StandaloneMcpHttpHandler(http.server.BaseHTTPRequestHandler):
    def _send_cors_headers(self) -> None:
        self.send_header("Access-Control-Allow-Origin", "http://127.0.0.1")

    def _send_json(self, data: Any, status: int = 200) -> None:
        encoded = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status)
        self._send_cors_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def _read_body_json(self) -> Any:
        length = int(self.headers.get("Content-Length", 0) or 0)
        if length <= 0:
            return {}
        return json.loads(self.rfile.read(length).decode("utf-8", errors="replace"))

    def do_GET(self) -> None:
        route_mcp_manifest(self)

    def do_POST(self) -> None:
        handle_mcp_http_post(self)


def run_http_mcp_server(host: str = "127.0.0.1", port: int = 8765) -> None:
    """Start standalone Streamable HTTP MCP v2 server bound strictly to `host`."""
    log_debug(f"Starting {SERVER_NAME} v{SERVER_VERSION} (MCP v2 HTTP/SSE on http://{host}:{port}/api/mcp)...")
    srv = http.server.ThreadingHTTPServer((host, port), _StandaloneMcpHttpHandler)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
