# -*- coding: utf-8 -*-
"""
server.mcp_server — Backward-Compatible Model Context Protocol (MCP v2) Facade (v6.0).

Supports:
- STDIO JSON-RPC 2.0 (`python mcp_server.py`)
- Streamable HTTP/SSE JSON-RPC 2.0 (`python mcp_server.py --http --port 8765` or `/api/mcp`)
- 100% backward-compatible re-exports of all 60 `execute_*` functions, `TOOL_DEFINITIONS`,
  `TOOL_DISPATCHER`, `handle_rpc_request`, and `run_stdio_server`.
"""

from __future__ import annotations

import argparse
import sys

from core.utils.runtime import configure_utf8_stdio

configure_utf8_stdio()

from server.mcp.prompts import get_prompt, list_prompts
from server.mcp.registry import (
    MCP_PROTOCOL_VERSION,
    SERVER_NAME,
    TOOL_DEFINITIONS,
    TOOL_DISPATCHER,
    handle_rpc_request,
    log_debug,
    run_stdio_server,
)

SERVER_VERSION = "5.2.0"
from server.mcp.resources import list_resources, read_resource
from server.mcp.tools_copilot import execute_copilot_assist, execute_universal_rag_search
from server.mcp.tools_diagrams import (
    execute_diagram_from_code,
    execute_diagram_render,
    execute_doc_image_enhance,
    execute_pptx_synthesize,
    execute_pptx_template_patch,
    execute_pptx_toolkit,
)
from server.mcp.tools_docs import (
    execute_doc_mail_merge,
    execute_doc_redline_diff,
    execute_doc_writing_style,
    execute_docx_apply_preset,
    execute_docx_clean_revisions,
    execute_docx_insert_paragraph,
    execute_docx_insert_table,
    execute_docx_inspect_placeholders,
    execute_docx_merge,
    execute_docx_polish,
    execute_docx_replace_text,
    execute_docx_split,
    execute_docx_watermark_hf,
)
from server.mcp.tools_pdf import (
    execute_doc_ocr_scan,
    execute_pdf_advanced_split_stamp,
    execute_pdf_crypto_sign_and_pdfa,
    execute_pdf_list_win_certs,
    execute_pdf_quick_tools,
    execute_pdf_verify_signature,
)
from server.mcp.tools_security import (
    execute_doc_clean_before_send,
    execute_doc_convert,
    execute_doc_insert_diagram,
    execute_doc_inspect,
    execute_doc_run_pipeline,
    execute_doc_security_audit,
    execute_email_process,
)
from server.mcp.tools_system import (
    execute_doc_list_printers,
    execute_doc_print_job,
    execute_doc_printer_status,
    execute_env_doctor,
    execute_system_maintenance,
)
from server.mcp.tools_xlsx import (
    execute_xlsx_consolidate_workbooks,
    execute_xlsx_diff_visual,
    execute_xlsx_evaluate_formulas,
    execute_xlsx_finalize_cleanup,
    execute_xlsx_find_anchor,
    execute_xlsx_formula_helper,
    execute_xlsx_insert_rows,
    execute_xlsx_pivot_chart,
    execute_xlsx_power_clean,
    execute_xlsx_reconcile_key,
    execute_xlsx_security_lock,
    execute_xlsx_set_cell,
    execute_xlsx_set_range,
    execute_xlsx_split_by_column,
    execute_xlsx_to_brief_report,
    execute_xlsx_tracker_manage,
    execute_xlsx_transform_columns,
    execute_xlsx_unmerge_and_fill,
    execute_xlsx_unpivot,
    execute_xlsx_vn_enrich_and_sheets,
    execute_xlsx_xlookup_join,
)
from server.mcp.transport_http import handle_mcp_http_post, run_http_mcp_server


def main() -> None:
    """Entry point supporting both default STDIO and Streamable HTTP (`--http`) transports."""
    parser = argparse.ArgumentParser(description="Antigravity Office MCP v2 Server")
    parser.add_argument("--http", action="store_true", help="Serve MCP v2 over Streamable HTTP/SSE")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host for --http mode (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8765, help="Port for --http mode (default: 8765)")
    args, _unknown = parser.parse_known_args(sys.argv[1:])

    if args.http:
        run_http_mcp_server(host=args.host, port=args.port)
    else:
        run_stdio_server()


__all__ = [
    "MCP_PROTOCOL_VERSION",
    "SERVER_NAME",
    "SERVER_VERSION",
    "TOOL_DEFINITIONS",
    "TOOL_DISPATCHER",
    "log_debug",
    "handle_rpc_request",
    "run_stdio_server",
    "run_http_mcp_server",
    "handle_mcp_http_post",
    "list_resources",
    "read_resource",
    "list_prompts",
    "get_prompt",
    "main",
    *[f"execute_{t['name']}" for t in TOOL_DEFINITIONS],
]


if __name__ == "__main__":
    main()
