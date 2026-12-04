# -*- coding: utf-8 -*-
"""
core.utils — Shared Cross-Engine Utilities (Pure Layer 3 Core, Zero Server/CLI/UI Imports).
"""

from __future__ import annotations

from .runtime import configure_utf8_stdio, ensure_workspace_on_syspath
from .vn_text import remove_vietnamese_accents, strip_vietnamese_diacritics

__all__ = [
    "configure_utf8_stdio",
    "ensure_workspace_on_syspath",
    "remove_vietnamese_accents",
    "strip_vietnamese_diacritics",
]
