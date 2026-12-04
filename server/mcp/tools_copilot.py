# -*- coding: utf-8 -*-
"""server.mcp.tools_copilot — MCP v2 Domain Tool Group (2 tools)."""

from __future__ import annotations

import json
import os
import sys
import tempfile
import time
import traceback
from typing import Any, Dict, List, Optional

# Ensure standard UTF-8 handling on Windows
if sys.platform == "win32":
    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if hasattr(sys.stderr, "reconfigure"):
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# Core imports with dual-fallback
try:
    from core.converter.engine import convert_universal
    from core.docx.reader import read_docx, read_docx_to_json
    from core.pptx.reader import read_pptx
    from core.xlsx.reader import read_xlsx
    from core.docx.writer import inject_diagram_into_docx
    from core.pptx.engine import insert_diagram_into_pptx, parse_markdown_to_slides_spec
    from core.pptx.writer import write_pptx_from_spec
    from core.pptx.docx_to_pptx import convert_docx_to_pptx, convert_pdf_to_pptx
    from core.diagrams.bridge import render_diagram_file_to_png, render_diagram_code_to_png
    from core.env_doctor import run_doctor
    from core.xlsx.writer import UniversalExcelEngine
    from core.docx.writer import patch_docx_template
    from core.docx.mail_merge import inspect_template_tokens
except (ImportError, ValueError):
    from core.converter.engine import convert_universal  # type: ignore
    from core.docx.reader import read_docx, read_docx_to_json  # type: ignore
    from core.pptx.reader import read_pptx  # type: ignore
    from core.xlsx.reader import read_xlsx  # type: ignore
    from core.docx.writer import inject_diagram_into_docx, patch_docx_template  # type: ignore
    from core.pptx.engine import insert_diagram_into_pptx, parse_markdown_to_slides_spec  # type: ignore
    from core.pptx.writer import write_pptx_from_spec  # type: ignore
    from core.pptx.docx_to_pptx import convert_docx_to_pptx, convert_pdf_to_pptx  # type: ignore
    from core.diagrams.bridge import render_diagram_file_to_png, render_diagram_code_to_png  # type: ignore
    from core.env_doctor import run_doctor  # type: ignore
    from core.xlsx.writer import UniversalExcelEngine  # type: ignore
    from core.docx.mail_merge import inspect_template_tokens  # type: ignore

def execute_universal_rag_search(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.copilot.universal_rag import UniversalRAGEngine

    rag = UniversalRAGEngine()
    indexed_info = None
    if args.get("index_file_path"):
        indexed_info = rag.index_file(os.path.abspath(args["index_file_path"]))

    hits = rag.search(
        query=args["query"],
        top_k=int(args.get("top_k", 5)),
        file_type=args.get("doc_type") or args.get("file_type"),
    )
    return {
        "success": True,
        "query": args["query"],
        "indexed": indexed_info,
        "count": len(hits),
        "results": hits,
    }

def execute_copilot_assist(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.copilot.copilot_provider import CopilotOrchestrator
    from core.copilot.universal_rag import UniversalRAGEngine

    rag = UniversalRAGEngine()
    if args.get("index_file_path"):
        rag.index_file(os.path.abspath(args["index_file_path"]))

    top_k = int(args.get("top_k", 5))
    rag_hits = rag.search(args["prompt"], top_k=top_k)

    mode = str(args.get("provider_mode", "hybrid")).lower()
    orchestrator = CopilotOrchestrator(default_mode=mode)
    resp = orchestrator.chat(
        prompt=args["prompt"],
        context_chunks=rag_hits,
        mode=mode,
    )
    return resp.to_dict()

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    {
        "name": "universal_rag_search",
        "description": "Universal Multi-Format SQLite FTS5 Semantic RAG Engine (v5.0): Indexes and searches across PDF, DOCX, XLSX, CSV, JSON, and Markdown files with unaccented Vietnamese support (<5ms latency).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "query": {
                    "type": "string",
                    "description": "Search query or keywords"
                },
                "index_file_path": {
                    "type": "string",
                    "description": "Optional document path (.pdf, .docx, .xlsx, .csv, .json, .md) to index immediately before searching"
                },
                "top_k": {
                    "type": "integer",
                    "default": 5,
                    "description": "Maximum number of relevant semantic chunks to return"
                },
                "doc_type": {
                    "type": "string",
                    "enum": ["pdf", "docx", "xlsx", "csv", "json", "md"],
                    "description": "Optional document format filter"
                }
            },
            "required": ["query"]
        }
    },
    {
        "name": "copilot_assist",
        "description": "Hybrid AI Copilot Workspace Assistant (v5.0): Connects to Local Ollama (localhost:11434), Google Gemini API (1M+ context), or Offline RAG Synthesizer to answer questions with document citations and executable Action Cards.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "prompt": {
                    "type": "string",
                    "description": "User question, analysis request, or document automation instruction"
                },
                "provider_mode": {
                    "type": "string",
                    "enum": ["hybrid", "local", "cloud"],
                    "default": "hybrid",
                    "description": "LLM Connector mode: 'hybrid', 'local' (Ollama), or 'cloud' (Gemini)"
                },
                "index_file_path": {
                    "type": "string",
                    "description": "Optional document path to index into Universal RAG before querying"
                },
                "top_k": {
                    "type": "integer",
                    "default": 5,
                    "description": "Number of RAG chunks to supply as context"
                }
            },
            "required": ["prompt"]
        }
    }
]

TOOL_DISPATCHER: Dict[str, Any] = {
    "universal_rag_search": execute_universal_rag_search,
    "copilot_assist": execute_copilot_assist,
}
