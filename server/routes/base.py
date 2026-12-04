# -*- coding: utf-8 -*-
"""
server.routes.base — Modular Route Base, Helpers & Registry for Antigravity Web Studio.
"""

from __future__ import annotations

import json
import os
import re
import tempfile
import time
import urllib.parse
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple, Union


class Router:
    """Singleton Route Registry and Request Dispatcher for Python http.server."""

    _instance: Optional[Router] = None

    def __init__(self) -> None:
        # Exact match: (METHOD, exact_path) -> handler_func
        self._exact_routes: Dict[Tuple[str, str], Callable] = {}
        # Pattern match: (METHOD, regex_pattern, param_names) -> handler_func
        self._pattern_routes: List[Tuple[str, re.Pattern, List[str], Callable]] = []

    @classmethod
    def get_instance(cls) -> Router:
        if cls._instance is None:
            cls._instance = Router()
        return cls._instance

    @classmethod
    def reset(cls) -> None:
        cls._instance = None

    def register(self, method: str, path: str, func: Callable) -> None:
        """Registers a route for an HTTP method and path."""
        method_upper = method.upper()
        if "<" in path and ">" in path:
            # Parametric route, e.g. /api/download/<filename>
            param_names = []

            def repl(m: re.Match) -> str:
                param_names.append(m.group(1))
                return r"([^/]+)"

            pattern_str = "^" + re.sub(r"<([a-zA-Z0-9_]+)>", repl, path) + "$"
            regex = re.compile(pattern_str)
            self._pattern_routes.append((method_upper, regex, param_names, func))
        else:
            self._exact_routes[(method_upper, path)] = func

    def get(self, path: str) -> Callable:
        def decorator(func: Callable) -> Callable:
            self.register("GET", path, func)
            return func
        return decorator

    def post(self, path: str) -> Callable:
        def decorator(func: Callable) -> Callable:
            self.register("POST", path, func)
            return func
        return decorator

    def delete(self, path: str) -> Callable:
        def decorator(func: Callable) -> Callable:
            self.register("DELETE", path, func)
            return func
        return decorator

    def match(self, method: str, path: str) -> Optional[Tuple[Callable, Dict[str, str]]]:
        """Resolve matching handler and route params for an HTTP method and path."""
        method_upper = method.upper()

        exact = self._exact_routes.get((method_upper, path))
        if exact is not None:
            return exact, {}

        for r_method, regex, param_names, func in self._pattern_routes:
            if r_method == method_upper:
                mo = regex.match(path)
                if mo:
                    return func, dict(zip(param_names, mo.groups()))

        return None

    def dispatch(self, handler: Any, method: str, path: str) -> bool:
        """
        Attempts to dispatch request to registered routes.
        Returns True if handled, False otherwise.
        """
        matched = self.match(method, path)
        if matched is None:
            return False
        func, params = matched
        func(handler, **params)
        return True


# Global decorator shortcuts
router = Router.get_instance()


def send_json(handler: Any, data: Any, status: int = 200) -> None:
    """Helper to send JSON response with CORS headers."""
    if hasattr(handler, "_send_json"):
        handler._send_json(data, status=status)
    else:
        encoded = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        handler.send_response(status)
        if hasattr(handler, "_send_cors_headers"):
            handler._send_cors_headers()
        handler.send_header("Content-Type", "application/json; charset=utf-8")
        handler.send_header("Content-Length", str(len(encoded)))
        handler.end_headers()
        handler.wfile.write(encoded)


def send_error(handler: Any, error_msg: str, status: int = 400) -> None:
    """Helper to send standardized error JSON response."""
    send_json(handler, {"success": False, "error": error_msg}, status=status)


def read_json_body(handler: Any) -> Dict[str, Any]:
    """Helper to read and parse JSON body from request."""
    if hasattr(handler, "_read_body_json"):
        return handler._read_body_json()

    content_length = int(handler.headers.get("Content-Length", 0))
    if content_length <= 0:
        return {}
    raw_body = handler.rfile.read(content_length).decode("utf-8", errors="replace")
    return json.loads(raw_body) if raw_body else {}


def get_base_dir() -> str:
    """Return workspace root directory."""
    return str(Path(__file__).resolve().parent.parent.parent)


def get_upload_dir() -> str:
    """Ensure and return `.web_uploads` directory."""
    d = os.path.join(get_base_dir(), ".web_uploads")
    os.makedirs(d, exist_ok=True)
    return d


def get_output_dir() -> str:
    """Ensure and return `.web_outputs` directory."""
    d = os.path.join(get_base_dir(), ".web_outputs")
    os.makedirs(d, exist_ok=True)
    return d


DEFAULT_FILE_INPUT_KEYS: Tuple[str, ...] = (
    "file_path",
    "filepath",
    "source_path",
    "input_path",
    "path",
    "filename",
    "file",
)


_SENSITIVE_FILENAMES = frozenset({
    ".env",
    ".env.local",
    ".gitignore",
    ".dockerignore",
    "dockerfile",
    "pyproject.toml",
    "package.json",
    "package-lock.json",
    "requirements.txt",
    ".agent_scratchpad.md",
})

_SENSITIVE_EXTENSIONS = frozenset({
    ".py",
    ".pyc",
    ".pyo",
    ".pyd",
    ".env",
    ".git",
    ".db",
    ".db-wal",
    ".db-shm",
    ".sqlite",
    ".sqlite3",
    ".key",
    ".pem",
    ".pfx",
    ".p12",
})


def _is_sensitive_workspace_path(candidate_path: str) -> bool:
    norm_p = candidate_path.replace("\\", "/")
    parts = [p.lower() for p in norm_p.split("/") if p]
    if any(p.startswith(".git") or p == "__pycache__" for p in parts):
        return True
    base = os.path.basename(candidate_path).lower()
    ext = os.path.splitext(base)[1].lower()
    return base in _SENSITIVE_FILENAMES or (base.startswith(".env")) or ext in _SENSITIVE_EXTENSIONS


def resolve_workspace_file(path_str: Optional[str]) -> Optional[str]:
    """
    Safely resolve a submitted file path strictly within managed sandbox directories:
    `.web_uploads/`, `.web_outputs/`, `.web_templates/`, `examples/`, `uploads/`,
    `output/`, OS temp directory, and optional `ANTIGRAVITY_ALLOWED_DIRS`.
    Rejects path traversal (`..`) and sensitive config/source/key/db files.
    """
    if not path_str or not isinstance(path_str, str):
        return None
    cleaned = path_str.strip()
    if not cleaned:
        return None

    # Guard against path traversal segments (`..`) before resolving any candidate paths.
    if ".." in [part for part in re.split(r"[\\/]+", cleaned) if part]:
        return None

    base_dir = get_base_dir()
    upload_dir = get_upload_dir()
    output_dir = get_output_dir()
    templates_dir = os.path.join(base_dir, ".web_templates")
    examples_dir = os.path.join(base_dir, "examples")
    legacy_uploads_dir = os.path.join(base_dir, "uploads")
    legacy_output_dir = os.path.join(base_dir, "output")
    previews_dir = os.path.join(output_dir, "pdf_previews")

    allowed_abs_roots = [
        os.path.abspath(upload_dir),
        os.path.abspath(output_dir),
        os.path.abspath(templates_dir),
        os.path.abspath(examples_dir),
        os.path.abspath(legacy_uploads_dir),
        os.path.abspath(legacy_output_dir),
        os.path.abspath(tempfile.gettempdir()),
    ]
    extra_dirs = os.environ.get("ANTIGRAVITY_ALLOWED_DIRS", "")
    for extra in extra_dirs.split(os.pathsep):
        if extra.strip():
            allowed_abs_roots.append(os.path.abspath(extra.strip()))

    allowed_real_roots = [os.path.realpath(root) for root in allowed_abs_roots]

    def _within_roots(candidate_path: str, roots: List[str]) -> bool:
        norm_cand = os.path.normpath(candidate_path)
        for root in roots:
            norm_root = os.path.normpath(root)
            try:
                if os.path.commonpath([norm_root, norm_cand]) == norm_root:
                    return True
            except (ValueError, OSError):
                continue
        return False

    def _is_safe(candidate_path: str) -> bool:
        if _is_sensitive_workspace_path(candidate_path):
            return False
        abs_p = os.path.abspath(candidate_path)
        real_p = os.path.realpath(candidate_path)
        return _within_roots(abs_p, allowed_abs_roots) and _within_roots(real_p, allowed_real_roots)

    direct_candidates = [cleaned]
    if not os.path.isabs(cleaned):
        direct_candidates.extend([
            os.path.join(upload_dir, cleaned),
            os.path.join(output_dir, cleaned),
            os.path.join(templates_dir, cleaned),
            os.path.join(examples_dir, cleaned),
            os.path.join(base_dir, cleaned),
            os.path.join(legacy_uploads_dir, cleaned),
        ])

    for cand in direct_candidates:
        if os.path.isfile(cand) and _is_safe(cand):
            return os.path.abspath(cand)

    # Reject mapping explicit outside-root absolute paths onto managed files by basename.
    if os.path.isabs(cleaned):
        return None

    safe_name = os.path.basename(cleaned)
    if not safe_name or safe_name in (".", ".."):
        return None

    managed_dirs = (
        upload_dir,
        output_dir,
        templates_dir,
        previews_dir,
        os.path.join(output_dir, "previews"),
        legacy_uploads_dir,
        legacy_output_dir,
    )
    for directory in managed_dirs:
        cand = os.path.join(directory, safe_name)
        if os.path.isfile(cand) and _is_safe(cand):
            return os.path.abspath(cand)

    return None


def resolve_body_file(
    body: Dict[str, Any],
    keys: Tuple[str, ...] = DEFAULT_FILE_INPUT_KEYS,
) -> Tuple[Optional[str], Optional[str]]:
    """Extract and sandbox-resolve the first matching file reference from a JSON request body."""
    first_raw: Optional[str] = None
    for key in keys:
        val = body.get(key)
        if val is None:
            continue
        text = str(val).strip()
        if not text:
            continue
        if first_raw is None:
            first_raw = text
        resolved = resolve_workspace_file(text)
        if resolved:
            return text, resolved
    return first_raw, None


def build_output_filepath(src_path: str, suffix: str, ext: Optional[str] = None) -> Tuple[str, str]:
    """Generate unique output filename and path in `.web_outputs` plus timestamp."""
    base_stem = os.path.splitext(os.path.basename(src_path))[0]
    safe_stem = re.sub(r"[^a-zA-Z0-9_\-\.]", "_", base_stem)[:50] or "output"
    target_ext = (ext or os.path.splitext(src_path)[1] or ".xlsx")
    if not target_ext.startswith("."):
        target_ext = f".{target_ext}"
    filename = f"{safe_stem}_{suffix}_{int(time.time())}{target_ext}"
    return filename, os.path.join(get_output_dir(), filename)


def download_url_for(filename: str) -> str:
    """Return encoded `/api/download/<filename>` URL."""
    return f"/api/download/{urllib.parse.quote(filename)}"


