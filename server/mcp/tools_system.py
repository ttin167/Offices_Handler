# -*- coding: utf-8 -*-
"""server.mcp.tools_system — MCP v2 Domain Tool Group (5 tools)."""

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

def execute_env_doctor(args: Dict[str, Any]) -> Dict[str, Any]:
    return run_doctor()

def execute_system_maintenance(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.system_maintenance import SystemMaintenanceEngine
    engine = SystemMaintenanceEngine()
    dry_run = bool(args.get("dry_run", False))
    clean_locks = bool(args.get("clean_locks", True))
    clean_temp = bool(args.get("clean_temp", True))
    reap_processes = bool(args.get("reap_processes", True))
    vacuum_db = bool(args.get("vacuum_db", True))
    clear_cache = bool(args.get("clear_cache", True))
    rotate_logs = bool(args.get("rotate_logs", True))
    prune_outputs = bool(args.get("prune_outputs", False))
    prune_days = int(args.get("prune_days", 7))
    check_mpo = bool(args.get("check_mpo", True))
    fix_mpo = bool(args.get("fix_mpo", False))

    report = engine.run_all(
        dry_run=dry_run,
        clean_locks=clean_locks,
        clean_temp=clean_temp,
        reap_processes=reap_processes,
        vacuum_db=vacuum_db,
        clear_cache=clear_cache,
        rotate_logs=rotate_logs,
        prune_outputs=prune_outputs,
        prune_days=prune_days,
        check_mpo=check_mpo,
        fix_mpo=fix_mpo,
    )
    return report.to_dict()

def execute_doc_list_printers(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.printing import PrinterManager

    printers = PrinterManager.list_printers()
    default_p = PrinterManager.get_default_printer()
    return {
        "success": True,
        "total_printers": len(printers),
        "default_printer": default_p,
        "printers": printers,
    }

def execute_doc_printer_status(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.printing import PrinterManager

    return PrinterManager.get_printer_status(args.get("printer_name"))

def execute_doc_print_job(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.printing import PrinterManager

    opt_options = {
        "grayscale": args.get("grayscale", False),
        "vector_grayscale": bool(args.get("vector_grayscale", True)),
        "n_up": int(args.get("n_up", 1)),
        "booklet": args.get("booklet", False),
        "creep_compensation": bool(args.get("creep_compensation", False)),
        "paper_thickness_pt": float(args.get("paper_thickness_pt", 0.28)),
        "watermark": args.get("watermark"),
        "page_range": args.get("page_range"),
        "page_size": args.get("page_size", "a4"),
        "scaling": args.get("scaling", "fit"),
    }
    return PrinterManager.print_file(
        file_path=args["file_path"],
        printer_name=args.get("printer_name"),
        copies=int(args.get("copies", 1)),
        optimizer_options=opt_options,
        tray_id=args.get("tray_id"),
        duplex=args.get("duplex"),
        page_range=args.get("page_range"),
        page_size=args.get("page_size", "a4"),
        scaling=args.get("scaling", "fit"),
    )

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    {
        "name": "env_doctor",
        "description": "Run Zero-Setup Environment Doctor diagnostics to verify Java/PlantUML, Chromium/Edge, Word COM, LibreOffice, Tesseract, and Python libraries.",
        "inputSchema": {
            "type": "object",
            "properties": {}
        }
    },
    {
        "name": "system_maintenance",
        "description": "Execute periodic workspace maintenance, purge zombie lock files (~$*), reap orphaned headless processes, vacuum SQLite databases, clean bytecode cache, and diagnose Windows MPO stuttering.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "dry_run": {
                    "type": "boolean",
                    "description": "Simulation mode without modifying files or terminating processes",
                    "default": False
                },
                "clean_locks": {
                    "type": "boolean",
                    "description": "Pillar 1: Purge zombie lock files (~$*.docx, .~lock.*#)",
                    "default": True
                },
                "clean_temp": {
                    "type": "boolean",
                    "description": "Pillar 1: Purge temporary pipeline files (step_*_temp.*, scoped_dir*)",
                    "default": True
                },
                "reap_processes": {
                    "type": "boolean",
                    "description": "Pillar 2: Terminate orphaned headless processes (soffice, headless chromium)",
                    "default": True
                },
                "vacuum_db": {
                    "type": "boolean",
                    "description": "Pillar 3: Vacuum and checkpoint SQLite databases (studio_history.db, FTS5)",
                    "default": True
                },
                "clear_cache": {
                    "type": "boolean",
                    "description": "Pillar 4: Remove __pycache__, *.pyc, and .pytest_cache directories",
                    "default": True
                },
                "rotate_logs": {
                    "type": "boolean",
                    "description": "Pillar 5: Rotate logs exceeding 10MB and prune old task logs",
                    "default": True
                },
                "prune_outputs": {
                    "type": "boolean",
                    "description": "Pillar 5: Prune old generated outputs in .web_outputs/ (opt-in)",
                    "default": False
                },
                "prune_days": {
                    "type": "integer",
                    "description": "Retention period in days for output pruning (default: 7)",
                    "default": 7
                },
                "check_mpo": {
                    "type": "boolean",
                    "description": "Pillar 6: Check Windows DWM Multiplane Overlay (MPO) mouse stuttering status",
                    "default": True
                }
            }
        }
    },
    {
        "name": "doc_list_printers",
        "description": "Discovers and lists all physical, network, and virtual system printers available on the host machine.",
        "inputSchema": {
            "type": "object",
            "properties": {}
        }
    },
    {
        "name": "doc_printer_status",
        "description": "Inspects hardware printer status, paper availability (JOB_STATUS_PAPEROUT), paper jam (PRINTER_STATUS_PAPER_JAM), and spooler active queue.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "printer_name": {
                    "type": "string",
                    "description": "Optional printer name (defaults to system default printer)"
                }
            }
        }
    },
    {
        "name": "doc_print_job",
        "description": "Submits a document (PDF, DOCX, XLSX) to a system printer with silent spooling, native vector /DeviceGray grayscale, Booklet Shingling Creep compensation, DEVMODE tray/duplex (Guard G2), and Margin Guard ERR_PRINT_001.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to document file to print (.pdf, .docx, or .xlsx)"
                },
                "printer_name": {
                    "type": "string",
                    "description": "Optional printer name (defaults to system default printer)"
                },
                "copies": {
                    "type": "integer",
                    "default": 1
                },
                "grayscale": {
                    "type": "boolean",
                    "default": False,
                    "description": "Convert pages to grayscale to save color toner"
                },
                "vector_grayscale": {
                    "type": "boolean",
                    "default": True,
                    "description": "Preserve infinite vector text clarity via /DeviceGray operator conversion"
                },
                "n_up": {
                    "type": "integer",
                    "enum": [1, 2, 4],
                    "default": 1,
                    "description": "Pages per sheet (1, 2, or 4)"
                },
                "booklet": {
                    "type": "boolean",
                    "default": False,
                    "description": "Arrange pages in 2-sided booklet order"
                },
                "creep_compensation": {
                    "type": "boolean",
                    "default": False,
                    "description": "Enable Booklet Shingling Creep compensation for inner sheets"
                },
                "paper_thickness_pt": {
                    "type": "number",
                    "default": 0.28,
                    "description": "Paper thickness in pt for creep calculation (default: 0.28pt)"
                },
                "tray_id": {
                    "type": "integer",
                    "description": "Optional hardware paper tray bin ID (validated via DeviceCapabilities DC_BINS Guard G2)"
                },
                "duplex": {
                    "type": "string",
                    "enum": ["simplex", "vertical", "horizontal"],
                    "description": "Optional hardware duplex mode"
                },
                "page_range": {
                    "type": "string",
                    "description": "Optional page range to print (e.g. '1-5, 8, 11-20' or 'all')"
                },
                "page_size": {
                    "type": "string",
                    "enum": ["a4", "letter", "a3"],
                    "default": "a4",
                    "description": "Optional target paper size"
                },
                "scaling": {
                    "type": "string",
                    "enum": ["fit", "actual"],
                    "default": "fit",
                    "description": "Page scaling: 'fit' to printable area (ERR_PRINT_001) or 'actual' (100%)"
                },
                "watermark": {
                    "type": "string",
                    "description": "Optional security watermark text"
                }
            },
            "required": ["file_path"]
        }
    }
]

TOOL_DISPATCHER: Dict[str, Any] = {
    "env_doctor": execute_env_doctor,
    "system_maintenance": execute_system_maintenance,
    "doc_list_printers": execute_doc_list_printers,
    "doc_printer_status": execute_doc_printer_status,
    "doc_print_job": execute_doc_print_job,
}
