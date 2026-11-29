# -*- coding: utf-8 -*-
"""
server.routes — Modular REST API Route Handlers for Antigravity Universal Office Studio.
"""

from __future__ import annotations

from .base import Router, router, send_json, send_error, read_json_body

# Import route modules to auto-register decorators
from . import system_routes
from . import file_routes
from . import history_routes
from . import job_routes
from . import print_routes
from . import doc_routes
from . import copilot_routes
from . import xlsx_routes
from . import docx_routes
from . import convert_routes
from . import pdf_routes
from . import visual_routes
from . import qa_routes
from . import template_routes
from server.mcp import transport_http as mcp_http_routes

__all__ = [
    "Router",
    "router",
    "send_json",
    "send_error",
    "read_json_body",
]

