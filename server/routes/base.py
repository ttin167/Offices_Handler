# -*- coding: utf-8 -*-
"""
server.routes.base — Modular Route Base, Helpers & Registry for Antigravity Web Studio.
"""

from __future__ import annotations

import json
import os
import re
import sys
import tempfile
import time
import urllib.parse
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple, Union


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


def read_json_body(handler: Any, *, allow_list: bool = False) -> Any:
    """Helper to read and parse JSON object (or list if allow_list=True) body from request."""
    valid_types: Any = (dict, list) if allow_list else dict
    if hasattr(handler, "_read_body_json"):
        import inspect

        fn = handler._read_body_json
        accepts_allow_list = False
        try:
            sig = inspect.signature(fn)
            accepts_allow_list = "allow_list" in sig.parameters
        except (TypeError, ValueError):
            accepts_allow_list = False
        parsed = fn(allow_list=allow_list) if accepts_allow_list else fn()
        if not isinstance(parsed, valid_types):
            raise ValueError("Request body must be a JSON object")
        return parsed

    try:
        content_length = int(handler.headers.get("Content-Length", 0))
    except (TypeError, ValueError):
        raise ValueError("Invalid Content-Length header")
    if content_length < 0:
        raise ValueError("Content-Length must be non-negative")
    if content_length == 0:
        return {}
    raw_body = handler.rfile.read(content_length).decode("utf-8", errors="replace")
    if not raw_body.strip():
        return {}
    try:
        parsed = json.loads(raw_body)
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid JSON request body: {exc.msg}") from exc
    if not isinstance(parsed, valid_types):
        raise ValueError("Request body must be a JSON object")
    return parsed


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
    ".db-journal",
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


def _is_path_within(candidate: str, root: str) -> bool:
    norm_cand = os.path.normcase(os.path.realpath(candidate))
    norm_root = os.path.normcase(os.path.realpath(root))
    try:
        return os.path.commonpath([norm_root, norm_cand]) == norm_root
    except (ValueError, OSError):
        return False


def resolve_allowed_pkcs11_library(raw_path: Optional[str]) -> Optional[str]:
    """
    Validate a caller-supplied PKCS#11 driver path against an explicit server-side
    allowlist (`ANTIGRAVITY_PKCS11_ALLOWLIST`) or trusted OS driver directories.
    Blocks UNC/network shares, traversal segments, uploaded workspace files, and temp paths.
    """
    if raw_path is None:
        return None
    if not isinstance(raw_path, str):
        raise ValueError("pkcs11_library must be a valid string path.")
    cleaned = raw_path.strip()
    if not cleaned:
        return None

    if cleaned.startswith("\\\\") or cleaned.startswith("//"):
        raise ValueError("UNC/network paths are prohibited for pkcs11_library.")
    if ".." in [part for part in re.split(r"[\\/]+", cleaned) if part]:
        raise ValueError("Path traversal segments ('..') are prohibited for pkcs11_library.")

    abs_p = os.path.abspath(cleaned)
    drive, _ = os.path.splitdrive(abs_p)
    if drive.startswith("\\\\"):
        raise ValueError("UNC/network paths are prohibited for pkcs11_library.")

    ext = os.path.splitext(abs_p)[1].lower()
    allowed_exts = (".dll",) if sys.platform == "win32" else (".so", ".dylib")
    if ext not in allowed_exts:
        raise ValueError(f"Unsupported PKCS#11 library extension '{ext}'; expected {', '.join(allowed_exts)}.")

    real_p = os.path.realpath(abs_p)
    if not os.path.isfile(real_p):
        raise FileNotFoundError(f"PKCS#11 library not found: {cleaned}")

    base_dir = get_base_dir()
    blocked_dirs = [
        get_upload_dir(),
        get_output_dir(),
        os.path.join(base_dir, ".web_templates"),
        os.path.join(base_dir, "uploads"),
        os.path.join(base_dir, "output"),
    ]
    if any(_is_path_within(real_p, bdir) for bdir in blocked_dirs):
        raise ValueError("Loading pkcs11_library from workspace upload or output directories is prohibited.")

    allowlist_raw = os.environ.get("ANTIGRAVITY_PKCS11_ALLOWLIST", "").strip()
    if allowlist_raw:
        norm_real = os.path.normcase(real_p)
        for entry in allowlist_raw.split(os.pathsep):
            entry_clean = entry.strip()
            if not entry_clean:
                continue
            entry_real = os.path.realpath(entry_clean)
            if os.path.isfile(entry_real):
                if norm_real == os.path.normcase(entry_real):
                    return real_p
            elif os.path.isdir(entry_real) and _is_path_within(real_p, entry_real):
                return real_p
        raise ValueError("pkcs11_library is not permitted by ANTIGRAVITY_PKCS11_ALLOWLIST.")

    if _is_path_within(real_p, tempfile.gettempdir()):
        raise ValueError("Loading pkcs11_library from temporary directories is prohibited.")

    trusted_roots: List[str] = []
    if sys.platform == "win32":
        sys_root = os.environ.get("SystemRoot")
        if sys_root:
            trusted_roots.append(os.path.join(sys_root, "System32"))
        for env_key in ("ProgramFiles", "ProgramFiles(x86)"):
            val = os.environ.get(env_key)
            if val:
                trusted_roots.append(val)
    else:
        trusted_roots.extend(["/usr/lib", "/usr/lib64", "/usr/local/lib", "/lib", "/opt"])

    if not any(_is_path_within(real_p, root) for root in trusted_roots if os.path.isdir(root)):
        raise ValueError(
            "pkcs11_library must reside in a trusted system driver directory or be configured in ANTIGRAVITY_PKCS11_ALLOWLIST."
        )
    return real_p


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


ALLOWED_CONVERT_EXTS: Tuple[str, ...] = (
    ".docx",
    ".pdf",
    ".md",
    ".markdown",
    ".html",
    ".htm",
    ".pptx",
    ".xlsx",
    ".csv",
    ".json",
)


def sanitize_target_ext(
    raw_ext: Optional[str],
    default_ext: str = ".docx",
    *,
    allowed_exts: Optional[Sequence[str]] = None,
) -> str:
    """Validate and normalize a file extension, rejecting path separators and traversal."""
    if raw_ext is None:
        return default_ext
    if not isinstance(raw_ext, str):
        raise ValueError("target_ext must be a string.")
    cleaned = raw_ext.strip()
    if not cleaned:
        return default_ext
    if not re.fullmatch(r"\.?[a-zA-Z0-9]{1,12}", cleaned):
        raise ValueError(f"Invalid target extension: {raw_ext}")
    normalized = cleaned.lower() if cleaned.startswith(".") else f".{cleaned.lower()}"
    if allowed_exts is not None:
        allowed_set = {
            e.lower() if e.startswith(".") else f".{e.lower()}"
            for e in allowed_exts
        }
        if normalized not in allowed_set:
            raise ValueError(f"Unsupported target extension '{normalized}'.")
    return normalized


def resolve_safe_output_path(
    output_dir: str,
    raw_name: Optional[str],
    default_name: str,
    *,
    required_ext: Optional[str] = None,
    allowed_exts: Optional[Sequence[str]] = None,
) -> Tuple[str, str]:
    """
    Validate a caller-supplied output filename strictly within `output_dir`.
    Rejects directory separators, drive letters, traversal (`..`), and disallowed extensions.
    """
    out_root = os.path.abspath(output_dir)
    real_out_root = os.path.realpath(out_root)

    if raw_name is None or (isinstance(raw_name, str) and not raw_name.strip()):
        candidate = default_name
    elif not isinstance(raw_name, str):
        raise ValueError("output_name must be a string.")
    else:
        candidate = raw_name.strip()
        if (
            ".." in candidate
            or candidate.startswith(".")
            or re.search(r'[<>:"/\\|?*\x00-\x1f]', candidate)
        ):
            raise ValueError(f"Invalid output filename: {raw_name}")

    if required_ext:
        req_ext = required_ext.lower() if required_ext.startswith(".") else f".{required_ext.lower()}"
        if not candidate.lower().endswith(req_ext):
            candidate = f"{candidate}{req_ext}"

    if allowed_exts is not None:
        ext = os.path.splitext(candidate)[1].lower()
        allowed_set = {
            e.lower() if e.startswith(".") else f".{e.lower()}"
            for e in allowed_exts
        }
        if ext not in allowed_set:
            raise ValueError(f"Unsupported output extension '{ext}' for '{candidate}'.")

    target_abs = os.path.abspath(os.path.join(out_root, candidate))
    real_target = os.path.realpath(target_abs)
    norm_root = os.path.normcase(real_out_root)
    norm_target = os.path.normcase(real_target)
    try:
        inside = os.path.commonpath([norm_root, norm_target]) == norm_root
    except (ValueError, OSError):
        inside = False
    if not inside or norm_target == norm_root:
        raise ValueError(f"Output path escapes sandbox directory: {raw_name}")
    return candidate, target_abs


def resolve_safe_output_subdir(
    output_dir: str,
    raw_dir: Optional[str],
    default_subdir: str,
) -> str:
    """Confine a caller-supplied output directory strictly within `output_dir`."""
    out_root = os.path.abspath(output_dir)
    real_out_root = os.path.realpath(out_root)
    if raw_dir is None or (isinstance(raw_dir, str) and not raw_dir.strip()):
        return os.path.join(out_root, default_subdir)
    if not isinstance(raw_dir, str):
        raise ValueError("output_dir must be a string.")
    cleaned = raw_dir.strip()
    if "\x00" in cleaned or ".." in [p for p in re.split(r"[\\/]+", cleaned) if p]:
        raise ValueError("Path traversal segments ('..') are prohibited in output_dir.")
    cand_abs = (
        os.path.abspath(cleaned)
        if os.path.isabs(cleaned)
        else os.path.abspath(os.path.join(out_root, cleaned))
    )
    real_cand = os.path.realpath(cand_abs)
    norm_root = os.path.normcase(real_out_root)
    norm_cand = os.path.normcase(real_cand)
    try:
        inside = os.path.commonpath([norm_root, norm_cand]) == norm_root
    except (ValueError, OSError):
        inside = False
    if not inside:
        raise ValueError("output_dir must reside within the managed output directory.")
    return cand_abs


def build_output_filepath(src_path: str, suffix: str, ext: Optional[str] = None) -> Tuple[str, str]:
    """Generate unique output filename and path in `.web_outputs` plus timestamp."""
    base_stem = os.path.splitext(os.path.basename(src_path))[0]
    safe_stem = re.sub(r"[^a-zA-Z0-9_\-\.]", "_", base_stem)[:50] or "output"
    safe_suffix = re.sub(r"[^a-zA-Z0-9_\-]", "_", str(suffix or "output"))[:50].strip("_") or "output"
    raw_ext = ext or os.path.splitext(src_path)[1] or ".xlsx"
    target_ext = sanitize_target_ext(raw_ext, default_ext=".xlsx")
    filename = f"{safe_stem}_{safe_suffix}_{int(time.time())}{target_ext}"
    return filename, os.path.join(get_output_dir(), filename)


def download_url_for(filename: str) -> str:
    """Return encoded `/api/download/<filename>` URL."""
    return f"/api/download/{urllib.parse.quote(filename)}"


