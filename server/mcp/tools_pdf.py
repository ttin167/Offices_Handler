# -*- coding: utf-8 -*-
"""server.mcp.tools_pdf — MCP v2 Domain Tool Group (6 tools)."""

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

def execute_pdf_quick_tools(args: Dict[str, Any]) -> Dict[str, Any]:
    try:
        from core.converter.pdf_toolkit import (
            merge_pdfs,
            split_pdf,
            rotate_and_clean_pdf,
            stamp_watermark_pdf,
            compress_pdf,
            redact_sensitive_pdf,
            protect_pdf,
            normalize_and_number_pdf,
            stamp_giap_lai_pdf,
            extract_pdf_tables_to_xlsx,
        )
    except (ImportError, ValueError):
        from core.converter.pdf_toolkit import (  # type: ignore
            merge_pdfs,
            split_pdf,
            rotate_and_clean_pdf,
            stamp_watermark_pdf,
            compress_pdf,
            redact_sensitive_pdf,
            protect_pdf,
            normalize_and_number_pdf,
            stamp_giap_lai_pdf,
            extract_pdf_tables_to_xlsx,
        )

    action = args["action"]
    inp = args.get("input_path")
    out = args.get("output_path")

    if action == "merge":
        inputs = args.get("inputs") or ([inp] if inp else [])
        if not inputs or len(inputs) < 2:
            raise ValueError("'merge' requires at least 2 input paths")
        res = merge_pdfs(inputs, out or "merged.pdf")
        return {"success": True, "output_path": res, "merged_files": inputs}

    elif action == "split":
        if not inp:
            raise ValueError("'split' requires 'input_path'")
        files = split_pdf(inp, out or "./split_output", page_ranges=args.get("ranges"))
        return {"success": True, "generated_files": files, "count": len(files)}

    elif action in ("rotate", "clean"):
        if not inp:
            raise ValueError(f"'{action}' requires 'input_path'")
        return rotate_and_clean_pdf(
            inp,
            out or inp,
            rotation=int(args.get("angle", 0) if action == "rotate" else 0),
            remove_blank=bool(args.get("remove_blank", False) or action == "clean"),
        )

    elif action == "watermark":
        if not inp:
            raise ValueError("'watermark' requires 'input_path'")
        text = args.get("watermark_text", "BẢN QUYỀN")
        res = stamp_watermark_pdf(inp, out or inp, watermark_text=text)
        return {"success": True, "output_path": res, "watermark": text}

    elif action == "compress":
        if not inp:
            raise ValueError("'compress' requires 'input_path'")
        return compress_pdf(inp, out or inp)

    elif action == "redact":
        if not inp:
            raise ValueError("'redact' requires 'input_path'")
        return redact_sensitive_pdf(
            inp,
            out or os.path.splitext(inp)[0] + "_redacted.pdf",
            patterns=args.get("patterns"),
            custom_terms=args.get("custom_terms"),
        )

    elif action == "protect":
        if not inp:
            raise ValueError("'protect' requires 'input_path'")
        return protect_pdf(
            inp,
            out or os.path.splitext(inp)[0] + "_protected.pdf",
            user_password=args.get("user_password"),
            owner_password=args.get("owner_password"),
            allow_print=bool(args.get("allow_print", True)),
            allow_copy=bool(args.get("allow_copy", False)),
            allow_modify=bool(args.get("allow_modify", False)),
        )

    elif action in ("normalize_a4", "normalize-a4"):
        if not inp:
            raise ValueError("'normalize_a4' requires 'input_path'")
        return normalize_and_number_pdf(
            inp,
            out or os.path.splitext(inp)[0] + "_a4.pdf",
            bates_prefix=args.get("bates_prefix"),
        )

    elif action in ("giap_lai", "giap-lai"):
        if not inp:
            raise ValueError("'giap_lai' requires 'input_path'")
        stamp = args.get("stamp_image_path")
        if not stamp:
            raise ValueError("'giap_lai' requires 'stamp_image_path'")
        return stamp_giap_lai_pdf(
            inp,
            out or os.path.splitext(inp)[0] + "_giap_lai.pdf",
            stamp,
            side=args.get("side", "right"),
        )

    elif action in ("extract_tables", "extract-tables"):
        if not inp:
            raise ValueError("'extract_tables' requires 'input_path'")
        return extract_pdf_tables_to_xlsx(
            inp,
            out or os.path.splitext(inp)[0] + "_tables.xlsx",
        )

    elif action in ("inspect_form", "inspect-form"):
        if not inp:
            raise ValueError("'inspect_form' requires 'input_path'")
        from core.converter.pdf_toolkit import inspect_pdf_form_fields
        return inspect_pdf_form_fields(inp)

    elif action in ("fill_form", "fill-form"):
        if not inp:
            raise ValueError("'fill_form' requires 'input_path'")
        from core.converter.pdf_toolkit import fill_pdf_form_fields
        form_data = args.get("form_data") or {}
        flatten = bool(args.get("flatten", False))
        out_p = out or os.path.splitext(inp)[0] + "_filled.pdf"
        return fill_pdf_form_fields(inp, out_p, form_data, flatten=flatten)

    else:
        raise ValueError(f"Unknown PDF action: {action}")

def execute_doc_ocr_scan(args: Dict[str, Any]) -> Dict[str, Any]:
    try:
        from core.converter.ocr_pipeline import VietnameseOcrPipeline
    except (ImportError, ValueError):
        from core.converter.ocr_pipeline import VietnameseOcrPipeline  # type: ignore

    inp = args.get("input_path")
    if not inp:
        raise ValueError("input_path is required for doc_ocr_scan")

    out = args.get("output_path")
    lang = args.get("lang", "vie+eng")
    filter_stamp = bool(args.get("filter_red_stamp", True))

    pipeline = VietnameseOcrPipeline(lang=lang, filter_red_stamp=filter_stamp)
    return pipeline.process_document(inp, output_path=out)

def execute_pdf_crypto_sign_and_pdfa(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.converter.pdf_toolkit import convert_to_pdfa, crypto_sign_pdf

    src = os.path.abspath(args["file_path"])
    mode = str(args.get("mode", "both")).strip().lower()
    if mode not in ("crypto_sign", "pdfa", "both"):
        raise ValueError(f"Unsupported pdf_crypto_sign_and_pdfa mode: '{mode}'. Expected 'crypto_sign', 'pdfa', or 'both'.")
    out_path = args.get("output_path")
    if not out_path:
        out_path = f"{os.path.splitext(src)[0]}_archival_signed.pdf"
    out_path = os.path.abspath(out_path)

    res: Dict[str, Any] = {"success": True, "mode": mode}
    curr_in = src
    tmp_pdfa: Optional[str] = None

    try:
        # Convert to PDF/A BEFORE cryptographic signing in 'both' mode so PDF/A
        # object normalization does not invalidate the signed /ByteRange digest.
        if mode in ("pdfa", "both"):
            target_pdfa_out = out_path if mode == "pdfa" else f"{os.path.splitext(out_path)[0]}__tmp_pdfa.pdf"
            if mode == "both":
                tmp_pdfa = target_pdfa_out
            pdfa_info = convert_to_pdfa(
                curr_in,
                target_pdfa_out,
                part=int(args.get("pdfa_part", 2)),
                conformance=str(args.get("pdfa_conformance", "B")),
            )
            res["pdfa"] = pdfa_info
            curr_in = target_pdfa_out

        if mode in ("crypto_sign", "both"):
            raw_pkcs11 = args.get("pkcs11_library")
            if raw_pkcs11:
                from server.routes.base import resolve_allowed_pkcs11_library

                validated_pkcs11 = resolve_allowed_pkcs11_library(str(raw_pkcs11))
            else:
                validated_pkcs11 = None

            sig_info = crypto_sign_pdf(
                curr_in,
                out_path,
                signer_name=str(args.get("signer_name", "Antigravity Authority")),
                reason=str(args.get("reason", "Phê duyệt & Xác thực tài liệu (PAdES/PKCS#7)")),
                location=str(args.get("location", "Việt Nam")),
                pfx_path=args.get("pfx_path"),
                pfx_password=args.get("pfx_password"),
                cert_thumbprint=args.get("cert_thumbprint"),
                pkcs11_library=validated_pkcs11,
                pkcs11_pin=args.get("pkcs11_pin"),
            )
            res["crypto_signature"] = sig_info

        res["output_path"] = out_path
        return res
    finally:
        if tmp_pdfa and os.path.isfile(tmp_pdfa) and tmp_pdfa != out_path:
            try:
                os.remove(tmp_pdfa)
            except OSError:
                pass

def execute_pdf_verify_signature(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.converter.pdf_toolkit import verify_pdf_crypto_signature

    return verify_pdf_crypto_signature(args["pdf_path"])

def execute_pdf_advanced_split_stamp(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.converter.pdf_toolkit import (
        split_pdf_by_bookmarks,
        split_pdf_by_size,
        stamp_business_badge_pdf,
    )

    act = str(args["action"]).strip().lower()
    if act == "split_size":
        return split_pdf_by_size(args["pdf_path"], max_mb=float(args.get("max_mb", 2.0)), output_zip=args["output_path"])
    if act == "split_bookmarks":
        return split_pdf_by_bookmarks(args["pdf_path"], output_zip=args["output_path"], level=int(args.get("level", 1)))
    if act == "dynamic_stamp":
        return stamp_business_badge_pdf(
            args["pdf_path"],
            args["output_path"],
            preset=str(args.get("preset", "DA_THANH_TOAN")),
            custom_text=args.get("custom_text"),
            subtitle=args.get("subtitle"),
            include_date=bool(args.get("include_date", True)),
            position=str(args.get("position", "top_right")),
            color=args.get("color"),
            pages=args.get("pages", "all"),
        )
    raise ValueError(f"Unsupported pdf_advanced_split_stamp action: '{act}'")

def execute_pdf_list_win_certs(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.security.win_cert_signer import list_windows_personal_certs

    certs = list_windows_personal_certs(require_private_key=bool(args.get("require_private_key", True)))
    return {"ok": True, "count": len(certs), "certs": certs}

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    {
        "name": "pdf_quick_tools",
        "description": "Comprehensive PDF Toolkit: merge, split, rotate, remove blank pages, watermark, compress, permanent redact sensitive info (CCCD/phone/email/salary), protect with AES-256 password & permissions, normalize to standard A4 with Bates Numbering, apply Giáp Lai stamp across pages, extract tables to Excel (.xlsx), inspect interactive AcroForm fields, and fill PDF form fields.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "description": "Action: 'merge', 'split', 'rotate', 'clean', 'watermark', 'compress', 'redact', 'protect', 'normalize_a4', 'giap_lai', 'extract_tables', 'inspect_form', 'fill_form'",
                    "enum": ["merge", "split", "rotate", "clean", "watermark", "compress", "redact", "protect", "normalize_a4", "giap_lai", "extract_tables", "inspect_form", "fill_form"]
                },
                "input_path": {
                    "type": "string",
                    "description": "Path to primary input PDF"
                },
                "inputs": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "List of input PDF paths (for 'merge')"
                },
                "output_path": {
                    "type": "string",
                    "description": "Output PDF file path or output directory (for split) or Excel file path"
                },
                "ranges": {
                    "type": "string",
                    "description": "Page ranges for 'split' (e.g. '1-3, 4-5')"
                },
                "watermark_text": {
                    "type": "string",
                    "description": "Watermark text string (for 'watermark')"
                },
                "angle": {
                    "type": "integer",
                    "description": "Rotation angle (90, 180, 270)"
                },
                "patterns": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Sensitive pattern categories for 'redact' (e.g. ['cccd', 'phone', 'email', 'bank_card', 'salary'])"
                },
                "custom_terms": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Custom keywords or phrases to redact"
                },
                "user_password": {
                    "type": "string",
                    "description": "User password to open PDF (for 'protect')"
                },
                "owner_password": {
                    "type": "string",
                    "description": "Owner password for full permissions (for 'protect')"
                },
                "stamp_image_path": {
                    "type": "string",
                    "description": "Path to round/oval stamp image file (for 'giap_lai')"
                },
                "bates_prefix": {
                    "type": "string",
                    "description": "Prefix for Bates numbering (e.g. 'HD-2026')"
                },
                "remove_blank": {
                    "type": "boolean",
                    "description": "Remove blank pages when rotating/cleaning PDF",
                    "default": False
                },
                "allow_print": {
                    "type": "boolean",
                    "description": "Allow printing for protected PDF (for 'protect')",
                    "default": True
                },
                "allow_copy": {
                    "type": "boolean",
                    "description": "Allow text/content copying for protected PDF (for 'protect')",
                    "default": False
                },
                "allow_modify": {
                    "type": "boolean",
                    "description": "Allow document modification for protected PDF (for 'protect')",
                    "default": False
                },
                "side": {
                    "type": "string",
                    "description": "Margin edge for Giáp Lai stamp: 'right' or 'left' (for 'giap_lai')",
                    "enum": ["right", "left"],
                    "default": "right"
                },
                "form_data": {
                    "type": "object",
                    "description": "Key-value mapping of AcroForm field names to values (for 'fill_form')"
                },
                "flatten": {
                    "type": "boolean",
                    "description": "Flatten filled AcroForm fields into static page content (for 'fill_form')",
                    "default": False
                }
            },
            "required": ["action"]
        }
    },
    {
        "name": "doc_ocr_scan",
        "description": "Vietnamese OCR Pipeline for scanned PDFs and images: deskews, neutralizes red stamps (ERR_CONV_005), and recovers text/tables into Markdown or DOCX.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {
                    "type": "string",
                    "description": "Path to scanned PDF or image file (.png, .jpg, .jpeg, .tiff)"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path (.md or .docx)"
                },
                "lang": {
                    "type": "string",
                    "description": "OCR languages (default: 'vie+eng')",
                    "default": "vie+eng"
                },
                "filter_red_stamp": {
                    "type": "boolean",
                    "description": "Whether to filter and neutralize red circular seal stamps (ERR_CONV_005)",
                    "default": True
                }
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "pdf_crypto_sign_and_pdfa",
        "description": "Apply PAdES/PKCS#7 cryptographic digital signature seal and/or convert PDF to ISO 19005-2 archival PDF/A-2b.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Absolute path to source .pdf file"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional output PDF path"
                },
                "mode": {
                    "type": "string",
                    "description": "Operation mode: 'crypto_sign', 'pdfa', or 'both'",
                    "enum": ["crypto_sign", "pdfa", "both"],
                    "default": "both"
                },
                "signer_name": {
                    "type": "string",
                    "description": "Signer common name or authority",
                    "default": "Antigravity Authority"
                },
                "reason": {
                    "type": "string",
                    "description": "Signing reason",
                    "default": "Phê duyệt & Xác thực tài liệu (PAdES/PKCS#7)"
                },
                "location": {
                    "type": "string",
                    "description": "Signing location",
                    "default": "Việt Nam"
                },
                "pfx_path": {
                    "type": "string",
                    "description": "Optional PKCS#12 (.pfx/.p12) file path"
                },
                "pfx_password": {
                    "type": "string",
                    "description": "Optional password for .pfx/.p12"
                },
                "cert_thumbprint": {
                    "type": "string",
                    "description": "Windows MY Store / USB Token SHA-1 certificate thumbprint"
                },
                "pkcs11_library": {
                    "type": "string",
                    "description": "Optional PKCS#11 middleware .dll/.so path"
                },
                "pkcs11_pin": {
                    "type": "string",
                    "description": "PIN for direct PKCS#11 token session"
                },
                "pdfa_part": {
                    "type": "integer",
                    "description": "PDF/A part number (1, 2, or 3)",
                    "default": 2
                },
                "pdfa_conformance": {
                    "type": "string",
                    "description": "PDF/A conformance level ('A', 'B', or 'U')",
                    "default": "B"
                }
            },
            "required": ["file_path"]
        }
    },
    {
        "name": "pdf_verify_signature",
        "description": "Verify embedded PKCS#7 / PAdES cryptographic signature dictionary and SHA-256 ByteRange integrity of a PDF.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "pdf_path": {"type": "string"}
            },
            "required": ["pdf_path"]
        }
    },
    {
        "name": "pdf_advanced_split_stamp",
        "description": "Split PDF by size limit (MB) or by TOC Bookmarks into ZIP, OR stamp a dynamic Vietnamese business badge (ĐÃ THANH TOÁN, SAO Y BẢN CHÍNH, etc.).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["split_size", "split_bookmarks", "dynamic_stamp"]},
                "pdf_path": {"type": "string"},
                "output_path": {"type": "string"},
                "max_mb": {"type": "number", "default": 2.0},
                "level": {"type": "integer", "default": 1},
                "preset": {"type": "string", "default": "DA_THANH_TOAN"},
                "custom_text": {"type": "string"},
                "subtitle": {"type": "string"},
                "include_date": {"type": "boolean", "default": True},
                "position": {"type": "string", "default": "top_right"},
                "color": {"type": "string"},
                "pages": {"type": "string", "default": "all"}
            },
            "required": ["action", "pdf_path", "output_path"]
        }
    },
    {
        "name": "pdf_list_win_certs",
        "description": "List personal X.509 certificates and inserted CA USB Tokens from Windows Certificate Store (CurrentUser MY).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "require_private_key": {"type": "boolean", "default": True}
            }
        }
    }
]

TOOL_DISPATCHER: Dict[str, Any] = {
    "pdf_quick_tools": execute_pdf_quick_tools,
    "doc_ocr_scan": execute_doc_ocr_scan,
    "pdf_crypto_sign_and_pdfa": execute_pdf_crypto_sign_and_pdfa,
    "pdf_verify_signature": execute_pdf_verify_signature,
    "pdf_advanced_split_stamp": execute_pdf_advanced_split_stamp,
    "pdf_list_win_certs": execute_pdf_list_win_certs,
}
