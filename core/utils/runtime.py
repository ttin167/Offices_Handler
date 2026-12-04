# -*- coding: utf-8 -*-
"""
core.utils.runtime — Cross-Platform Console UTF-8 & Workspace Path Helpers.
"""

from __future__ import annotations

import os
import sys


def configure_utf8_stdio() -> None:
    """Safely configure UTF-8 encoding on Windows stdout/stderr streams."""
    if sys.platform != "win32":
        return
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                getattr(stream, "reconfigure")(encoding="utf-8", errors="replace")
            except Exception:
                pass


def ensure_workspace_on_syspath(anchor_file: str, levels_up: int = 2) -> str:
    """Resolve workspace root relative to `anchor_file` and prepend to `sys.path` if absent."""
    curr = os.path.abspath(anchor_file)
    for _ in range(max(1, levels_up)):
        curr = os.path.dirname(curr)
    if curr not in sys.path:
        sys.path.insert(0, curr)
    return curr
