# -*- coding: utf-8 -*-
"""server.mcp.tools_security — MCP v2 Domain Tool Group (7 tools)."""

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

def execute_doc_convert(args: Dict[str, Any]) -> Dict[str, Any]:
    src = os.path.abspath(args["source_path"])
    target_ext = args.get("target_ext", ".docx")
    if not target_ext.startswith("."):
        target_ext = "." + target_ext

    out_path = args.get("output_path")
    if not out_path:
        base, _ = os.path.splitext(src)
        out_path = f"{base}_converted{target_ext}"
    else:
        out_path = os.path.abspath(out_path)

    page_range = args.get("page_range")
    ok, res, elap = convert_universal(src, out_path, page_range=page_range)
    if not ok:
        raise RuntimeError(f"Conversion failed: {res}")

    return {
        "success": True,
        "output_path": out_path,
        "elapsed_sec": round(elap, 3),
        "source_format": os.path.splitext(src)[1],
        "target_format": target_ext,
    }

def execute_doc_inspect(args: Dict[str, Any]) -> Dict[str, Any]:
    file_path = os.path.abspath(args["file_path"])
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")

    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".docx":
        return read_docx(file_path)
    elif ext == ".pptx":
        return read_pptx(file_path)
    elif ext in (".xlsx", ".xlsm", ".xls", ".xlsb"):
        sheet_name = args.get("sheet_name")
        return read_xlsx(file_path, sheet_name=sheet_name, password=args.get("password"))
    else:
        raise ValueError(f"Unsupported document format for inspect: {ext}")

def execute_doc_insert_diagram(args: Dict[str, Any]) -> Dict[str, Any]:
    doc_path = os.path.abspath(args["doc_path"])
    image_path = os.path.abspath(args["image_path"])
    heading = args.get("heading")
    caption = args.get("caption")
    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else doc_path

    if not os.path.isfile(doc_path):
        raise FileNotFoundError(f"Document not found: {doc_path}")
    if not os.path.isfile(image_path):
        raise FileNotFoundError(f"Diagram image not found: {image_path}")

    ext = os.path.splitext(doc_path)[1].lower()
    if ext == ".docx":
        saved = inject_diagram_into_docx(
            docx_path=doc_path,
            png_path=image_path,
            heading=heading,
            caption=caption,
            output_path=out_path,
        )
        return {"success": True, "output_path": saved, "document_type": "docx"}
    elif ext == ".pptx":
        slide_idx = args.get("slide_index")
        saved = insert_diagram_into_pptx(
            pptx_path=doc_path,
            image_path=image_path,
            slide_index=slide_idx,
            title=heading,
            caption=caption,
            output_path=out_path,
        )
        return {"success": True, "output_path": saved, "document_type": "pptx"}
    else:
        raise ValueError(f"Unsupported document format for diagram insertion: {ext}")

def execute_doc_security_audit(args: Dict[str, Any]) -> Dict[str, Any]:
    file_path = args.get("file_path")
    if not file_path:
        raise ValueError("file_path is required")
    abs_path = os.path.abspath(file_path)
    if not os.path.exists(abs_path):
        raise FileNotFoundError(f"File not found: {abs_path}")

    from core.security.document_auditor import DocumentSecurityAuditor
    auditor = DocumentSecurityAuditor()
    report = auditor.audit_file(abs_path)

    result = {
        "success": True,
        "target": report.target,
        "is_clean": report.is_clean,
        "critical_count": report.critical_count,
        "warning_count": report.warning_count,
        "info_count": report.info_count,
        "report": report.to_dict(),
    }

    if args.get("sanitize", False) or args.get("deep_cdr", False) or args.get("redact_pii", False):
        from core.security.sanitizer import DocumentSanitizer
        sanitizer = DocumentSanitizer()
        san_res = sanitizer.sanitize(
            abs_path,
            output_path=args.get("output_path"),
            defuse_formulas=args.get("defuse_formulas", True),
            strip_metadata=args.get("strip_metadata", True),
            unhide_sheets=args.get("unhide_sheets", True),
            deep_cdr=args.get("deep_cdr", True),
            redact_pii=args.get("redact_pii", False),
            pii_types=args.get("pii_types"),
        )
        result["sanitization"] = san_res

    return result

def execute_doc_run_pipeline(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.pipeline import run_bulk_directory_pipeline, run_pipeline

    spec = args["pipeline_spec"]
    if args.get("batch_dir"):
        out_dir = args.get("output_path") or os.path.join(os.path.abspath(args["batch_dir"]), "pipeline_output")
        return run_bulk_directory_pipeline(
            input_dir=args["batch_dir"],
            output_dir=out_dir,
            pipeline_spec=spec,
            file_pattern=str(args.get("file_pattern", "*.*")),
            max_workers=args.get("max_workers"),
        )
    if not args.get("input_path"):
        raise ValueError("Either 'input_path' or 'batch_dir' is required.")
    return run_pipeline(
        input_path=args["input_path"],
        pipeline_spec=spec,
        output_path=args.get("output_path"),
    )

def execute_doc_clean_before_send(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.security.clean_before_send import clean_before_send

    return clean_before_send(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        redact_pii=bool(args.get("redact_pii", False)),
        paste_excel_values=bool(args.get("paste_excel_values", False)),
        strip_pptx_notes=bool(args.get("strip_pptx_notes", False)),
        compress_pptx=bool(args.get("compress_pptx", False)),
        convert_pdfa=bool(args.get("convert_pdfa", False)),
    )

def execute_email_process(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.converter.email_handler import (
        convert_email_to_document,
        extract_email_attachments,
        parse_email_file,
    )

    src = os.path.abspath(args["input_path"])
    action = str(args.get("action", "inspect")).strip().lower()
    if action == "inspect":
        return parse_email_file(src)
    if action == "extract_attachments":
        return extract_email_attachments(src, output_zip_path=args.get("output_path"))
    if action == "convert":
        target_ext = str(args.get("target_ext") or ".pdf")
        if not target_ext.startswith("."):
            target_ext = f".{target_ext}"
        out_path = args.get("output_path") or f"{os.path.splitext(src)[0]}{target_ext}"
        ok, res = convert_email_to_document(src, out_path, target_ext=target_ext)
        if not ok:
            raise RuntimeError(res)
        return {"ok": True, "output_path": res}
    raise ValueError(f"Unsupported email_process action: {action}")

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    {
        "name": "doc_convert",
        "description": "Universal document conversion between DOCX, PDF, Markdown, PPTX, and Excel (.xlsx) with OpenXML table repair and semantic table extraction.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_path": {
                    "type": "string",
                    "description": "Absolute path to source document (.docx, .pdf, .md, .pptx)"
                },
                "target_ext": {
                    "type": "string",
                    "description": "Target extension (.docx, .pdf, .md, .pptx, .xlsx, .html)",
                    "default": ".docx"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path. If omitted, writes next to source file."
                },
                "page_range": {
                    "type": "string",
                    "description": "Optional page range for PDF sources (e.g. '1-5', '3')"
                }
            },
            "required": ["source_path"]
        }
    },
    {
        "name": "doc_inspect",
        "description": "Extract structured JSON AST (headings, paragraphs, tables, slide geometries, cell values) from DOCX, PPTX, or XLSX.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Absolute path to .docx, .pptx, or .xlsx document"
                },
                "sheet_name": {
                    "type": "string",
                    "description": "Optional worksheet name when inspecting XLSX files"
                }
            },
            "required": ["file_path"]
        }
    },
    {
        "name": "doc_insert_diagram",
        "description": "Surgically inject a high-resolution diagram image into Word DOCX or PowerPoint PPTX with caption and keepNext chaining.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "doc_path": {
                    "type": "string",
                    "description": "Absolute path to target .docx or .pptx document"
                },
                "image_path": {
                    "type": "string",
                    "description": "Absolute path to diagram PNG or JPG image"
                },
                "heading": {
                    "type": "string",
                    "description": "Target section heading in DOCX or slide title in PPTX"
                },
                "caption": {
                    "type": "string",
                    "description": "Caption text under the diagram (e.g. 'Figure 1: Architecture Overview')"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path (defaults to safe in-place update)"
                },
                "slide_index": {
                    "type": "integer",
                    "description": "1-based slide number for PPTX target (appends new slide if omitted)"
                }
            },
            "required": ["doc_path", "image_path"]
        }
    },
    {
        "name": "doc_security_audit",
        "description": "Audit & sanitize document security threats, malicious formulas/DDE, OLE binaries, Zip Slip, XXE, and sensitive PII leaks (Cloudflare Harness ERR_SEC_001–005).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to document to audit (.docx, .xlsx, .pptx, .pdf, .csv, .drawio, .xml, .zip)"
                },
                "sanitize": {
                    "type": "boolean",
                    "description": "Whether to sanitize/defuse detected threats",
                    "default": False
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path for sanitized file"
                },
                "defuse_formulas": {
                    "type": "boolean",
                    "description": "Defuse formula/DDE injection by prepending apostrophe",
                    "default": True
                },
                "strip_metadata": {
                    "type": "boolean",
                    "description": "Strip author and sensitive metadata from OpenXML core properties",
                    "default": True
                },
                "unhide_sheets": {
                    "type": "boolean",
                    "description": "Unhide veryHidden sheets in Excel workbooks",
                    "default": True
                },
                "deep_cdr": {
                    "type": "boolean",
                    "description": "Enable Deep CDR (strip vbaProject.bin, OLE PE binaries, PDF JS, and promote ContentType)",
                    "default": True
                },
                "redact_pii": {
                    "type": "boolean",
                    "description": "Redact Vietnamese PII (CCCD, Phone, Contextual Bank Account, MST, Email)",
                    "default": False
                },
                "pii_types": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional list of PII types to redact: ['cccd', 'phone', 'bank_account', 'mst', 'email']"
                }
            },
            "required": ["file_path"]
        }
    },
    {
        "name": "doc_run_pipeline",
        "description": "Execute a declarative multi-step workflow pipeline on a single document or an entire directory (ERR_PIPE_001 memory-safe concurrency & deterministic temp cleanup).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "pipeline_spec": {
                    "type": "object",
                    "description": "Pipeline specification object containing 'name' and 'steps' array"
                },
                "input_path": {
                    "type": "string",
                    "description": "Single input file path (mutually exclusive with batch_dir)"
                },
                "batch_dir": {
                    "type": "string",
                    "description": "Directory path for bulk folder processing"
                },
                "output_path": {
                    "type": "string",
                    "description": "Output file path (single mode) or output directory path (batch mode)"
                },
                "file_pattern": {
                    "type": "string",
                    "description": "Glob pattern when running in batch_dir mode (e.g. '*.docx')",
                    "default": "*.*"
                },
                "max_workers": {
                    "type": "integer",
                    "description": "Optional worker limit (defaults to MAX_JOB_WORKERS env or 2)"
                }
            },
            "required": ["pipeline_spec"]
        }
    },
    {
        "name": "doc_clean_before_send",
        "description": "1-Click Clean Before Send external-delivery finalizer for DOCX/XLSX/PDF/PPTX (accepts revisions, strips comments/metadata, Deep CDR, optional PII redact & paste values).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "redact_pii": {"type": "boolean", "default": False},
                "paste_excel_values": {"type": "boolean", "default": False},
                "strip_pptx_notes": {"type": "boolean", "default": False},
                "compress_pptx": {"type": "boolean", "default": False},
                "convert_pdfa": {"type": "boolean", "default": False}
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "email_process",
        "description": "Inspect Office Email (.eml / .msg), convert email metadata & body to PDF/DOCX/MD/HTML, or extract attachments to ZIP.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["inspect", "convert", "extract_attachments"], "default": "inspect"},
                "input_path": {"type": "string", "description": "Path to .eml or .msg file"},
                "output_path": {"type": "string", "description": "Target output file (.pdf/.docx/.md/.html or .zip)"},
                "target_ext": {"type": "string", "enum": [".pdf", ".docx", ".md", ".html"]}
            },
            "required": ["input_path"]
        }
    }
]

TOOL_DISPATCHER: Dict[str, Any] = {
    "doc_convert": execute_doc_convert,
    "doc_inspect": execute_doc_inspect,
    "doc_insert_diagram": execute_doc_insert_diagram,
    "doc_security_audit": execute_doc_security_audit,
    "doc_run_pipeline": execute_doc_run_pipeline,
    "doc_clean_before_send": execute_doc_clean_before_send,
    "email_process": execute_email_process,
}
