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
import os
import sys
import urllib.parse
from typing import Any, Dict, List, Optional

from server.middleware import (
    MiddlewareChain,
    MiddlewareContext,
    apply_cors_headers,
    check_local_origin_and_host,
    check_session_auth,
    generate_ephemeral_session_token,
)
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

_MCP_EPHEMERAL_TOKEN: str = ""
_DEFAULT_MAX_PAYLOAD_MB = int(os.environ.get("MAX_UPLOAD_SIZE_MB", 50))
_DEFAULT_MAX_PAYLOAD_BYTES = _DEFAULT_MAX_PAYLOAD_MB * 1024 * 1024


def init_mcp_http_token(*, force_new: bool = False, bind_host: str = "127.0.0.1") -> str:
    """
    Initialize or return the runtime 256-bit token for standalone MCP HTTP mode.
    Honors `ANTIGRAVITY_MCP_TOKEN`, `API_KEY`, `OFFICE_API_KEY`, or `ANTIGRAVITY_DEV_TOKEN`.
    Never disables authentication when bound to a non-loopback host.
    """
    global _MCP_EPHEMERAL_TOKEN
    is_loopback = bind_host.strip().lower() in ("127.0.0.1", "localhost", "::1")
    if is_loopback and os.environ.get("ANTIGRAVITY_DISABLE_LOCAL_TOKEN", "0").strip() == "1":
        _MCP_EPHEMERAL_TOKEN = ""
        return ""
    dev_token = (os.environ.get("ANTIGRAVITY_DEV_TOKEN") or "").strip()
    if dev_token and not force_new:
        _MCP_EPHEMERAL_TOKEN = dev_token
        return _MCP_EPHEMERAL_TOKEN
    if force_new or not _MCP_EPHEMERAL_TOKEN:
        _MCP_EPHEMERAL_TOKEN = generate_ephemeral_session_token()
    return _MCP_EPHEMERAL_TOKEN


def get_active_mcp_auth_tokens(bind_host: str = "127.0.0.1") -> List[str]:
    """Return active accepted tokens for standalone MCP HTTP requests."""
    tokens: List[str] = []
    for env_key in ("ANTIGRAVITY_MCP_TOKEN", "API_KEY", "OFFICE_API_KEY"):
        val = (os.environ.get(env_key) or "").strip()
        if val and val not in tokens:
            tokens.append(val)
    is_loopback = bind_host.strip().lower() in ("127.0.0.1", "localhost", "::1")
    if not tokens:
        tok = init_mcp_http_token(bind_host=bind_host)
        if tok:
            tokens.append(tok)
    elif _MCP_EPHEMERAL_TOKEN and _MCP_EPHEMERAL_TOKEN not in tokens:
        if not (is_loopback and os.environ.get("ANTIGRAVITY_DISABLE_LOCAL_TOKEN", "0").strip() == "1"):
            tokens.append(_MCP_EPHEMERAL_TOKEN)
    return tokens


class PayloadTooLargeError(ValueError):
    """Raised when incoming HTTP request body exceeds MAX_UPLOAD_SIZE_BYTES."""


def handle_mcp_http_post(handler: Any, raw_payload: Any = None) -> None:
    """Process single or batch MCP JSON-RPC 2.0 HTTP POST (JSON or SSE response)."""
    if raw_payload is None:
        raw_payload = read_json_body(handler, allow_list=True)

    if not isinstance(raw_payload, (dict, list)):
        send_json(
            handler,
            {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "Invalid Request"}},
            status=400,
        )
        return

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
    bind_host: str = "127.0.0.1"
    local_only_mode: bool = True
    allowed_origins: List[str] = [o.strip() for o in os.environ.get("ALLOWED_ORIGINS", "").split(",") if o.strip()]
    max_payload_bytes: int = _DEFAULT_MAX_PAYLOAD_BYTES

    def log_message(self, format: str, *args: Any) -> None:
        log_debug(format % args if args else format)

    def _send_cors_headers(self) -> None:
        apply_cors_headers(self, self.allowed_origins, local_only_mode=self.local_only_mode)

    def _send_json(self, data: Any, status: int = 200) -> None:
        encoded = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status)
        self._send_cors_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def _run_security_middleware(self, method: str, path: str) -> bool:
        tokens = get_active_mcp_auth_tokens(bind_host=self.bind_host)
        chain = MiddlewareChain([
            lambda ctx: check_session_auth(self, ctx.path, tokens, exempt_paths=()),
            lambda ctx: check_local_origin_and_host(
                self,
                ctx.path,
                self.allowed_origins,
                local_only_mode=self.local_only_mode,
                bind_host=self.bind_host,
            ),
        ])
        return chain.run(MiddlewareContext(handler=self, method=method, path=path))

    def _read_body_json(self) -> Any:
        raw_len = self.headers.get("Content-Length", "0")
        try:
            length = int(raw_len or 0)
        except (TypeError, ValueError) as exc:
            raise ValueError("Invalid Content-Length header.") from exc
        if length < 0:
            raise ValueError("Negative Content-Length header is invalid.")
        if length > self.max_payload_bytes:
            raise PayloadTooLargeError(
                f"Payload Too Large: {length} bytes exceeds maximum allowed {self.max_payload_bytes} bytes."
            )
        if length == 0:
            return {}
        raw_body = self.rfile.read(length).decode("utf-8", errors="replace")
        return json.loads(raw_body) if raw_body else {}

    def do_OPTIONS(self) -> None:
        path = urllib.parse.urlparse(self.path).path
        if not check_local_origin_and_host(
            self,
            path,
            self.allowed_origins,
            local_only_mode=self.local_only_mode,
            bind_host=self.bind_host,
        ):
            return
        self.send_response(204)
        self._send_cors_headers()
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self) -> None:
        path = urllib.parse.urlparse(self.path).path
        if path != "/api/mcp":
            self._send_json({"success": False, "error": f"Endpoint not found: {path}"}, status=404)
            return
        if not self._run_security_middleware("GET", path):
            return
        route_mcp_manifest(self)

    def do_POST(self) -> None:
        path = urllib.parse.urlparse(self.path).path
        if path != "/api/mcp":
            self._send_json({"success": False, "error": f"Endpoint not found: {path}"}, status=404)
            return
        if not self._run_security_middleware("POST", path):
            return
        try:
            handle_mcp_http_post(self)
        except PayloadTooLargeError as exc:
            self._send_json({"jsonrpc": "2.0", "id": None, "error": {"code": -32000, "message": str(exc)}}, status=413)
        except json.JSONDecodeError as exc:
            self._send_json(
                {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": f"Parse error: {exc}"}},
                status=400,
            )
        except ValueError as exc:
            self._send_json(
                {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": str(exc)}},
                status=400,
            )


def run_http_mcp_server(host: str = "127.0.0.1", port: int = 8765) -> None:
    """Start standalone Streamable HTTP MCP v2 server with auth, Host/Origin, and size guards."""
    clean_host = (host or "127.0.0.1").strip()
    is_loopback = clean_host.lower() in ("127.0.0.1", "localhost", "::1")
    local_only = is_loopback and os.environ.get("ANTIGRAVITY_LOCAL_ONLY", "1").strip().lower() not in ("0", "false", "no")
    tokens = get_active_mcp_auth_tokens(bind_host=clean_host)
    if not is_loopback:
        log_debug(
            f"[SECURITY WARNING] MCP HTTP server binding to non-loopback host '{clean_host}'; "
            "Bearer/X-Session-Token authentication is enforced."
        )
    if tokens:
        print(f"[MCP-HTTP] Auth Token Active: {tokens[0]}", file=sys.stderr)

    class _ConfiguredMcpHandler(_StandaloneMcpHttpHandler):
        bind_host = clean_host
        local_only_mode = local_only

    log_debug(f"Starting {SERVER_NAME} v{SERVER_VERSION} (MCP v2 HTTP/SSE on http://{clean_host}:{port}/api/mcp)...")
    srv = http.server.ThreadingHTTPServer((clean_host, port), _ConfiguredMcpHandler)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
