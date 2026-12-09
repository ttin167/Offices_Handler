# -*- coding: utf-8 -*-
"""
server.mcp.registry — Unified MCP v2 Protocol Dispatcher & Registry (v6.0).

Combines all 7 domain tool modules (60 tools) plus MCP v2 capabilities:
- `tools/list`, `tools/call` (with `_meta.progressToken` `notifications/progress`)
- `resources/list`, `resources/read` (`antigravity://workspace/*`, `antigravity://file/*`)
- `prompts/list`, `prompts/get` (Vietnamese NĐ30, Excel Audit, Security, PDF Legal Sign)
"""

from __future__ import annotations

import json
import sys
import traceback
from typing import Any, Callable, Dict, List, Optional

from . import (
    tools_copilot,
    tools_diagrams,
    tools_docs,
    tools_pdf,
    tools_security,
    tools_system,
    tools_xlsx,
)
from .prompts import get_prompt, list_prompts
from .resources import list_resources, read_resource

MCP_PROTOCOL_VERSION = "2024-11-05"
SERVER_NAME = "antigravity-doc-handler"
SERVER_VERSION = "6.0.0"

_DOMAIN_MODULES = (
    tools_security,
    tools_diagrams,
    tools_system,
    tools_docs,
    tools_pdf,
    tools_xlsx,
    tools_copilot,
)

# Preserve deterministic ordering matching original TOOL_DEFINITIONS
_RAW_TOOL_MAP: Dict[str, Dict[str, Any]] = {}
TOOL_DISPATCHER: Dict[str, Callable[[Dict[str, Any]], Dict[str, Any]]] = {}
for _mod in _DOMAIN_MODULES:
    for _schema in _mod.TOOL_DEFINITIONS:
        _RAW_TOOL_MAP[_schema["name"]] = _schema
    TOOL_DISPATCHER.update(_mod.TOOL_DISPATCHER)

_ORDERED_TOOL_NAMES = [
    "doc_convert",
    "doc_inspect",
    "doc_insert_diagram",
    "diagram_render",
    "pptx_synthesize",
    "env_doctor",
    "docx_apply_preset",
    "pdf_quick_tools",
    "doc_mail_merge",
    "doc_redline_diff",
    "doc_ocr_scan",
    "xlsx_set_cell",
    "xlsx_set_range",
    "xlsx_insert_rows",
    "xlsx_find_anchor",
    "docx_inspect_placeholders",
    "docx_replace_text",
    "docx_insert_paragraph",
    "docx_insert_table",
    "xlsx_formula_helper",
    "doc_security_audit",
    "pdf_crypto_sign_and_pdfa",
    "xlsx_to_brief_report",
    "xlsx_consolidate_workbooks",
    "doc_run_pipeline",
    "diagram_from_code",
    "doc_list_printers",
    "doc_print_job",
    "doc_printer_status",
    "xlsx_evaluate_formulas",
    "universal_rag_search",
    "copilot_assist",
    "system_maintenance",
    "xlsx_power_clean",
    "xlsx_transform_columns",
    "xlsx_pivot_chart",
    "xlsx_xlookup_join",
    "xlsx_split_by_column",
    "xlsx_diff_visual",
    "docx_polish",
    "docx_merge",
    "docx_split",
    "docx_watermark_hf",
    "doc_writing_style",
    "xlsx_unmerge_and_fill",
    "xlsx_unpivot",
    "xlsx_reconcile_key",
    "xlsx_vn_enrich_and_sheets",
    "xlsx_finalize_cleanup",
    "xlsx_tracker_manage",
    "docx_clean_revisions",
    "pdf_verify_signature",
    "pdf_advanced_split_stamp",
    "pptx_template_patch",
    "pptx_toolkit",
    "doc_clean_before_send",
    "doc_image_enhance",
    "email_process",
    "xlsx_security_lock",
    "pdf_list_win_certs",
]

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    _RAW_TOOL_MAP[name] for name in _ORDERED_TOOL_NAMES if name in _RAW_TOOL_MAP
] + [
    schema for name, schema in _RAW_TOOL_MAP.items() if name not in _ORDERED_TOOL_NAMES
]


def log_debug(message: str) -> None:
    """Log debug message to stderr so STDIO JSON-RPC transport remains clean."""
    print(f"[MCP-SERVER] {message}", file=sys.stderr, flush=True)


def _emit_progress(
    progress_callback: Optional[Callable[[Dict[str, Any]], None]],
    progress_token: Any,
    progress: float,
    message: str,
) -> None:
    if progress_callback is None or progress_token is None:
        return
    progress_callback(
        {
            "jsonrpc": "2.0",
            "method": "notifications/progress",
            "params": {
                "progressToken": progress_token,
                "progress": round(float(progress), 1),
                "total": 100,
                "message": message,
            },
        }
    )


def handle_rpc_request(
    request: Any,
    *,
    progress_callback: Optional[Callable[[Dict[str, Any]], None]] = None,
) -> Optional[Dict[str, Any]]:
    """Process single JSON-RPC 2.0 request dictionary and return response dict."""
    if not isinstance(request, dict):
        return {
            "jsonrpc": "2.0",
            "id": None,
            "error": {"code": -32600, "message": "Invalid Request: payload must be a JSON object"},
        }

    req_id = request.get("id")
    method = request.get("method")
    if not isinstance(method, str) or not method.strip():
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": {"code": -32600, "message": "Invalid Request: missing or non-string 'method'"},
        }

    raw_params = request.get("params")
    if raw_params is not None and not isinstance(raw_params, dict):
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": {"code": -32602, "message": "Invalid params: 'params' must be a JSON object"},
        }
    params: Dict[str, Any] = raw_params or {}

    if req_id is None and method in ("notifications/initialized", "notifications/cancelled"):
        log_debug(f"Received notification: {method}")
        return None

    if method == "initialize":
        client_proto = str(params.get("protocolVersion") or MCP_PROTOCOL_VERSION)
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": client_proto or MCP_PROTOCOL_VERSION,
                "capabilities": {
                    "tools": {"listChanged": False},
                    "resources": {"subscribe": False, "listChanged": False},
                    "prompts": {"listChanged": False},
                },
                "serverInfo": {
                    "name": SERVER_NAME,
                    "version": SERVER_VERSION,
                },
            },
        }

    if method == "ping":
        return {"jsonrpc": "2.0", "id": req_id, "result": {}}

    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOL_DEFINITIONS}}

    if method == "tools/call":
        tool_name = params.get("name")
        raw_args = params.get("arguments")
        if raw_args is not None and not isinstance(raw_args, dict):
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32602, "message": "Invalid params: 'arguments' must be a JSON object"},
            }
        arguments: Dict[str, Any] = raw_args or {}
        raw_meta = params.get("_meta")
        meta = raw_meta if isinstance(raw_meta, dict) else {}
        progress_token = meta.get("progressToken")

        handler = TOOL_DISPATCHER.get(tool_name)
        if not handler:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32601, "message": f"Unknown tool: '{tool_name}'"},
            }

        try:
            _emit_progress(progress_callback, progress_token, 10, f"Running {tool_name}...")
            result_data = handler(arguments)
            _emit_progress(progress_callback, progress_token, 100, f"Completed {tool_name}")
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps(result_data, indent=2, ensure_ascii=False),
                        }
                    ],
                    "isError": False,
                },
            }
        except Exception as exc:
            err_msg = str(exc)
            log_debug(f"Error executing {tool_name}: {err_msg}\n{traceback.format_exc()}")
            _emit_progress(progress_callback, progress_token, 100, f"Failed {tool_name}: {type(exc).__name__}")
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps(
                                {"error": err_msg, "error_type": type(exc).__name__},
                                indent=2,
                                ensure_ascii=False,
                            ),
                        }
                    ],
                    "isError": True,
                },
            }

    if method == "resources/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"resources": list_resources()}}

    if method == "resources/read":
        uri = params.get("uri", "")
        try:
            res_payload = read_resource(uri)
            return {"jsonrpc": "2.0", "id": req_id, "result": res_payload}
        except Exception as exc:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32602, "message": str(exc)},
            }

    if method == "prompts/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"prompts": list_prompts()}}

    if method == "prompts/get":
        p_name = params.get("name", "")
        raw_p_args = params.get("arguments")
        if raw_p_args is not None and not isinstance(raw_p_args, dict):
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32602, "message": "Invalid params: 'arguments' must be a JSON object"},
            }
        p_args = raw_p_args or {}
        try:
            prompt_payload = get_prompt(p_name, p_args)
            return {"jsonrpc": "2.0", "id": req_id, "result": prompt_payload}
        except Exception as exc:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32602, "message": str(exc)},
            }

    return {
        "jsonrpc": "2.0",
        "id": req_id,
        "error": {"code": -32601, "message": f"Method not found: '{method}'"},
    }


def run_stdio_server() -> None:
    """Read NDJSON JSON-RPC requests from stdin and stream responses + progress notifications to stdout."""
    log_debug(f"Starting {SERVER_NAME} v{SERVER_VERSION} (MCP v2 STDIO transport)...")

    def _emit_stdio_notification(note: Dict[str, Any]) -> None:
        sys.stdout.write(json.dumps(note, ensure_ascii=False) + "\n")
        sys.stdout.flush()

    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            request = json.loads(line)
        except Exception as exc:
            err_res = {
                "jsonrpc": "2.0",
                "id": None,
                "error": {"code": -32700, "message": f"Parse error: {str(exc)}"},
            }
            sys.stdout.write(json.dumps(err_res) + "\n")
            sys.stdout.flush()
            continue

        response = handle_rpc_request(request, progress_callback=_emit_stdio_notification)
        if response is not None:
            sys.stdout.write(json.dumps(response, ensure_ascii=False) + "\n")
            sys.stdout.flush()
