# -*- coding: utf-8 -*-
"""
server.middleware — Zero-Dependency Middleware Chain & Security Guards (v6.0).

Provides pure-stdlib request/response middleware helpers for `ThreadingHTTPServer`:
- Host header validation against DNS rebinding (`127.0.0.1`, `localhost`, `[::1]`)
- Local-only Origin firewall (`_is_loopback_origin`) & CORS headers
- Ephemeral 256-bit Session Token / Bearer / X-API-Key / SameSite=Strict Cookie Auth
  (strictly rejects `?api_key=` on query strings)
- Payload Content-Length quota enforcement (HTTP 413)
"""

from __future__ import annotations

import hmac
import re
import secrets
import urllib.parse
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence

_LOOPBACK_HOSTS = frozenset({"127.0.0.1", "localhost", "::1"})


def generate_ephemeral_session_token() -> str:
    """Return a URL-safe 256-bit (32-byte) cryptographic random session token."""
    return secrets.token_urlsafe(32)


def is_loopback_origin(origin: str) -> bool:
    """Return True only for strict `localhost`, `127.0.0.1`, `::1`, or `app://` origins."""
    if not origin:
        return False
    if origin.startswith("app://"):
        return bool(re.fullmatch(r"app://[a-zA-Z0-9._-]+", origin))
    try:
        parsed = urllib.parse.urlparse(origin)
        if parsed.scheme not in ("http", "https"):
            return False
        if (
            parsed.username
            or parsed.password
            or parsed.query
            or parsed.fragment
            or parsed.path not in ("", "/")
        ):
            return False
        _ = parsed.port
        host = (parsed.hostname or "").lower()
        return host in _LOOPBACK_HOSTS
    except Exception:
        return False


def is_valid_loopback_host_header(host_header: str, bind_host: str = "127.0.0.1") -> bool:
    """Reject DNS-rebinding `Host` headers when a browser spoofs an external hostname."""
    raw = (host_header or "").strip().lower()
    if not raw:
        return True
    # Extract hostname without optional :port (handles [::1]:8000 as well as localhost:8000)
    if raw.startswith("["):
        end_bracket = raw.find("]")
        hostname = raw[1:end_bracket] if end_bracket != -1 else raw
    else:
        hostname = raw.split(":", 1)[0]
    allowed = set(_LOOPBACK_HOSTS)
    if bind_host and bind_host not in ("0.0.0.0", ""):
        allowed.add(bind_host.lower())
    return hostname in allowed


def parse_cookies(cookie_header: str) -> Dict[str, str]:
    """Parse HTTP `Cookie:` header cleanly without external libraries."""
    cookies: Dict[str, str] = {}
    for segment in (cookie_header or "").split(";"):
        if "=" not in segment:
            continue
        k, v = segment.split("=", 1)
        k_clean = k.strip()
        if k_clean:
            cookies[k_clean] = v.strip().strip('"')
    return cookies


def apply_cors_headers(
    handler: Any,
    allowed_origins: Sequence[str],
    local_only_mode: bool = True,
) -> None:
    """Emit strict loopback CORS headers without wildcard leaks in local-only mode."""
    client_origin = (handler.headers.get("Origin", "") or "").strip()
    if not allowed_origins:
        if is_loopback_origin(client_origin):
            handler.send_header("Access-Control-Allow-Origin", client_origin)
    else:
        if "*" in allowed_origins and not local_only_mode:
            handler.send_header("Access-Control-Allow-Origin", "*")
        elif client_origin in allowed_origins or is_loopback_origin(client_origin):
            handler.send_header("Access-Control-Allow-Origin", client_origin)
        elif allowed_origins[0] != "*":
            handler.send_header("Access-Control-Allow-Origin", allowed_origins[0])

    handler.send_header("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
    handler.send_header(
        "Access-Control-Allow-Headers",
        "Content-Type, Authorization, X-Requested-With, X-API-Key, X-Session-Token",
    )
    handler.send_header("Access-Control-Allow-Credentials", "true")
    handler.send_header("Vary", "Origin")


def check_local_origin_and_host(
    handler: Any,
    path: str,
    allowed_origins: Sequence[str],
    local_only_mode: bool = True,
    bind_host: str = "127.0.0.1",
) -> bool:
    """Validate Host header (DNS rebinding) & Origin header (CORS/CSRF firewall)."""
    if not local_only_mode or not path.startswith("/api/"):
        return True

    host_hdr = (handler.headers.get("Host", "") or "").strip()
    if host_hdr and not is_valid_loopback_host_header(host_hdr, bind_host=bind_host):
        handler._send_json(
            {
                "success": False,
                "error": f"Forbidden: Invalid Host header '{host_hdr}' blocked in Pure Local mode.",
            },
            status=403,
        )
        return False

    client_origin = (handler.headers.get("Origin", "") or "").strip()
    if not client_origin:
        return True
    if is_loopback_origin(client_origin) or client_origin in allowed_origins:
        return True

    handler._send_json(
        {
            "success": False,
            "error": "Forbidden: External cross-origin request blocked in Pure Local mode (127.0.0.1 only).",
        },
        status=403,
    )
    return False


def check_session_auth(
    handler: Any,
    path: str,
    expected_tokens: Iterable[str],
    *,
    exempt_paths: Sequence[str] = ("/api/health",),
) -> bool:
    """
    Validate bearer/header/SameSite-cookie session authentication.
    Explicitly rejects `?api_key=` or `?token=` query string tokens (HTTP 401).
    """
    valid_tokens = [t for t in expected_tokens if t]
    if not valid_tokens:
        return True

    clean_path = urllib.parse.urlparse(path).path
    if clean_path in exempt_paths or not clean_path.startswith("/api/"):
        return True

    # Collect candidate credentials strictly from secure headers or HttpOnly SameSite cookie
    candidates: List[str] = []
    auth_hdr = (handler.headers.get("Authorization", "") or "").strip()
    if auth_hdr:
        tok = auth_hdr[7:].strip() if auth_hdr.lower().startswith("bearer ") else auth_hdr
        if tok:
            candidates.append(tok)

    for hdr_name in ("X-Session-Token", "X-API-Key"):
        val = (handler.headers.get(hdr_name, "") or "").strip()
        if val:
            candidates.append(val)

    cookies = parse_cookies(handler.headers.get("Cookie", "") or "")
    if cookies.get("ag_session"):
        candidates.append(cookies["ag_session"])

    for cand in candidates:
        for expected in valid_tokens:
            if hmac.compare_digest(cand.encode("utf-8"), expected.encode("utf-8")):
                return True

    handler._send_json(
        {
            "success": False,
            "error": (
                "Unauthorized: Missing or invalid session token / API key. "
                "Send 'Authorization: Bearer <TOKEN>' or 'X-Session-Token: <TOKEN>' "
                "(query string ?api_key= is disabled)."
            ),
        },
        status=401,
    )
    return False


@dataclass
class MiddlewareContext:
    handler: Any
    method: str
    path: str
    query: Dict[str, List[str]] = field(default_factory=dict)


MiddlewareStep = Callable[[MiddlewareContext], bool]


class MiddlewareChain:
    """Composable ordered guard pipeline executed prior to route dispatch."""

    def __init__(self, steps: Optional[Sequence[MiddlewareStep]] = None) -> None:
        self._steps: List[MiddlewareStep] = list(steps or [])

    def add(self, step: MiddlewareStep) -> MiddlewareChain:
        self._steps.append(step)
        return self

    def run(self, ctx: MiddlewareContext) -> bool:
        for step in self._steps:
            if not step(ctx):
                return False
        return True
