# -*- coding: utf-8 -*-
"""
server.mcp — Modular Model Context Protocol (MCP v2) Package (v6.0).
"""

from .registry import (
    MCP_PROTOCOL_VERSION,
    SERVER_NAME,
    SERVER_VERSION,
    TOOL_DEFINITIONS,
    TOOL_DISPATCHER,
    handle_rpc_request,
    log_debug,
    run_stdio_server,
)

__all__ = [
    "MCP_PROTOCOL_VERSION",
    "SERVER_NAME",
    "SERVER_VERSION",
    "TOOL_DEFINITIONS",
    "TOOL_DISPATCHER",
    "handle_rpc_request",
    "run_stdio_server",
    "log_debug",
]
