"""
server/mcp_server.py — Standard Model Context Protocol (MCP) STDIO Server (v4.0).

Enables AI Agents (Antigravity IDE, Claude Desktop, Cursor, Roo-Code) to invoke
the Antigravity Office Engine via standard JSON-RPC 2.0 over STDIO.

Registered Tools:
  1. doc_convert        — High-fidelity bidirectional document conversion.
  2. doc_inspect        — Parse DOCX / PPTX / XLSX into structured JSON AST.
  3. doc_insert_diagram — Surgically insert diagram into Word DOCX or PowerPoint PPTX.
  4. diagram_render     — Multi-engine diagram renderer (Mermaid, PlantUML, Draw.io, Canvas).
  5. pptx_synthesize    — Synthesize 16:9 presentation deck from DOCX, PDF, or Markdown.
  6. env_doctor         — Zero-Setup Environment Doctor diagnostic suite.
"""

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


MCP_PROTOCOL_VERSION = "2024-11-05"
SERVER_NAME = "antigravity-doc-handler"
SERVER_VERSION = "5.2.0"

TOOL_DEFINITIONS = [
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
        "name": "diagram_render",
        "description": "Render technical diagram spec file or source code (Mermaid, PlantUML, Draw.io XML, Canvas Spec JSON) to high-res PNG (300 DPI, A4-clamped).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to diagram source file (.json, .puml, .mmd, .drawio, .xml)"
                },
                "code": {
                    "type": "string",
                    "description": "Optional raw diagram source code string if file_path is omitted"
                },
                "engine": {
                    "type": "string",
                    "description": "Engine name for raw code: 'mermaid', 'plantuml', 'drawio', 'canvas'",
                    "default": "canvas"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path for rendered PNG"
                },
                "scale": {
                    "type": "number",
                    "description": "Resolution scale multiplier (default: 2)",
                    "default": 2
                }
            }
        }
    },
    {
        "name": "pptx_synthesize",
        "description": "Synthesize a 16:9 widescreen presentation deck from Word (.docx), PDF, or Markdown with Executive Deck Sizing.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_path": {
                    "type": "string",
                    "description": "Absolute path to source document (.docx, .pdf, or .md)"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path for the synthesized .pptx deck"
                },
                "theme": {
                    "type": "string",
                    "description": "Visual theme: 'thesis_blue', 'corporate_blue', 'modern_dark', 'academic_light'",
                    "default": "thesis_blue"
                },
                "template": {
                    "type": "string",
                    "description": "Optional path to base .pptx / .potx template for layout inheritance"
                },
                "deck_scope": {
                    "type": "string",
                    "description": "Presentation scope: 'executive' (15-25 slides for >= 50-100 page docs), 'standard' (30-45 slides), 'comprehensive' (full AST), or 'auto'",
                    "enum": ["auto", "executive", "standard", "comprehensive"],
                    "default": "auto"
                }
            },
            "required": ["source_path"]
        }
    },
    {
        "name": "env_doctor",
        "description": "Run Zero-Setup Environment Doctor diagnostics to verify Java/PlantUML, Chromium/Edge, Word COM, LibreOffice, Tesseract, and Python libraries.",
        "inputSchema": {
            "type": "object",
            "properties": {}
        }
    },
    {
        "name": "docx_apply_preset",
        "description": "Apply standard Vietnamese Administrative styling (Decree 30/2020/ND-CP), Academic Thesis, or Corporate Report preset to DOCX.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Absolute path to target .docx file"
                },
                "preset": {
                    "type": "string",
                    "description": "Preset name: 'nd30', 'academic_thesis', 'corporate_report'",
                    "default": "nd30"
                },
                "add_header": {
                    "type": "boolean",
                    "description": "Whether to insert 2-column administrative header at the top",
                    "default": False
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path"
                }
            },
            "required": ["file_path"]
        }
    },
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
                }
            },
            "required": ["action"]
        }
    },
    {
        "name": "doc_mail_merge",
        "description": "Batch Mail Merge Studio: inject structured Excel/JSON rows into Word template with leading zero preservation (ERR_XLSX_007), conditions {{IF:...}} and ZIP bundling.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "template_path": {
                    "type": "string",
                    "description": "Path to Word .docx template with {{Token}} placeholders"
                },
                "data_source": {
                    "description": "Path to .xlsx / .json file or direct list of dictionaries"
                },
                "output_dir": {
                    "type": "string",
                    "description": "Output directory for merged .docx documents",
                    "default": "./mail_merge_output"
                },
                "filename_pattern": {
                    "type": "string",
                    "description": "Pattern for naming output files, e.g. 'HDLD_{{MaNV}}_{{HoTen}}.docx'"
                },
                "zip_output": {
                    "type": "string",
                    "description": "Optional ZIP archive path to bundle all generated documents"
                },
                "inspect_only": {
                    "type": "boolean",
                    "description": "Inspect and return all {{Token}} placeholders without generating documents",
                    "default": False
                }
            },
            "required": ["template_path"]
        }
    },
    {
        "name": "doc_redline_diff",
        "description": "Compare two Word documents and generate a legal redline Track Changes (<w:ins>, <w:del>) document with comments (ERR_DOCX_008).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "doc_a_path": {
                    "type": "string",
                    "description": "Path to original/baseline .docx document"
                },
                "doc_b_path": {
                    "type": "string",
                    "description": "Path to revised/modified .docx document"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path for redline .docx (defaults to <doc_b>_redline.docx)"
                },
                "author": {
                    "type": "string",
                    "description": "Author name for revisions and comments",
                    "default": "AI Reviewer"
                }
            },
            "required": ["doc_a_path", "doc_b_path"]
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
        "name": "xlsx_set_cell",
        "description": "Set value, formula, or formatting for an Excel cell in-place preserving DrawingML logos (ERR_XLSX_006) and safe merged cells (ERR_XLSX_004).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to target .xlsx document"
                },
                "coordinate": {
                    "type": "string",
                    "description": "Cell coordinate (e.g. 'F12', 'B5')"
                },
                "value": {
                    "description": "New value to assign to cell"
                },
                "formula": {
                    "type": "string",
                    "description": "Optional formula string starting with '=', e.g. '=SUM(B2:B10)'"
                },
                "sheet_name": {
                    "type": "string",
                    "description": "Optional worksheet name (defaults to active sheet)"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path (defaults to in-place update)"
                }
            },
            "required": ["file_path", "coordinate"]
        }
    },
    {
        "name": "xlsx_set_range",
        "description": "Batch update multiple cells in Excel workbook in-place, e.g. {'B5': '1,500,000', 'C5': 'Approved'}.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to target .xlsx document"
                },
                "updates": {
                    "type": "object",
                    "description": "Dictionary mapping cell coordinates to values/formula objects"
                },
                "sheet_name": {
                    "type": "string",
                    "description": "Optional worksheet name"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path"
                }
            },
            "required": ["file_path", "updates"]
        }
    },
    {
        "name": "xlsx_insert_rows",
        "description": "Insert N rows at specified index, cloning prototype formatting (ERR_XLSX_001) and shifting downstream formulas via Regex AST (ERR_XLSX_002).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to target .xlsx document"
                },
                "sheet_name": {
                    "type": "string",
                    "description": "Worksheet name"
                },
                "start_row": {
                    "type": "integer",
                    "description": "1-based row index where new rows are inserted"
                },
                "count": {
                    "type": "integer",
                    "description": "Number of rows to insert",
                    "default": 1
                },
                "prototype_row": {
                    "type": "integer",
                    "description": "Optional row index to clone formatting from"
                },
                "shift_formulas": {
                    "type": "boolean",
                    "description": "Whether to shift downstream formulas",
                    "default": True
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path"
                }
            },
            "required": ["file_path", "sheet_name", "start_row"]
        }
    },
    {
        "name": "xlsx_find_anchor",
        "description": "Semantic Anchor Discovery (ERR_XLSX_003): Scans worksheet to discover row and column coordinates of a keyword.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to target .xlsx document"
                },
                "sheet_name": {
                    "type": "string",
                    "description": "Worksheet name"
                },
                "keyword": {
                    "type": "string",
                    "description": "Keyword string to search for"
                },
                "max_row": {
                    "type": "integer",
                    "description": "Maximum rows to scan (default: 150)",
                    "default": 150
                }
            },
            "required": ["file_path", "sheet_name", "keyword"]
        }
    },
    {
        "name": "docx_inspect_placeholders",
        "description": "Inspect all {{TOKEN}} variables, {{IF:...}} conditions, and {{BLOCK:...}} anchors in a Word .docx template.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "template_path": {
                    "type": "string",
                    "description": "Path to Word .docx template file"
                }
            },
            "required": ["template_path"]
        }
    },
    {
        "name": "docx_replace_text",
        "description": "Replace text/placeholders in Word DOCX body, tables, and headers/footers in-place preserving run formatting (ERR_DOCX_002).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "doc_path": {
                    "type": "string",
                    "description": "Path to target Word .docx document"
                },
                "replacements": {
                    "type": "object",
                    "description": "Dict of {'KEY': 'Val'} or {'{{KEY}}': 'Val'} or {'old_text': 'new_text'}"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path"
                }
            },
            "required": ["doc_path", "replacements"]
        }
    },
    {
        "name": "docx_insert_paragraph",
        "description": "Insert a paragraph with explicit typography (style, bold, italic, color) after a heading or at document end.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "doc_path": {
                    "type": "string",
                    "description": "Path to target Word .docx document"
                },
                "text": {
                    "type": "string",
                    "description": "Paragraph text content"
                },
                "after_heading": {
                    "type": "string",
                    "description": "Optional heading text to insert after"
                },
                "style": {
                    "type": "string",
                    "description": "Style name ('Normal', 'Heading 1', 'List Bullet')",
                    "default": "Normal"
                },
                "bold": {
                    "type": "boolean",
                    "description": "Bold text",
                    "default": False
                },
                "italic": {
                    "type": "boolean",
                    "description": "Italic text",
                    "default": False
                },
                "font_size": {
                    "type": "number",
                    "description": "Font size in pt"
                },
                "color": {
                    "type": "string",
                    "description": "Hex color string (e.g. '003057')"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path"
                }
            },
            "required": ["doc_path", "text"]
        }
    },
    {
        "name": "docx_insert_table",
        "description": "Insert an OpenXML-compliant table (<w:cantSplit/>, <w:tblHeader/>, centered) into Word document.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "doc_path": {
                    "type": "string",
                    "description": "Path to target Word .docx document"
                },
                "headers": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Table header column titles"
                },
                "rows": {
                    "type": "array",
                    "items": {
                        "type": "array",
                        "items": {"type": "string"}
                    },
                    "description": "2D table rows data"
                },
                "after_heading": {
                    "type": "string",
                    "description": "Optional heading text to insert after"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path"
                }
            },
            "required": ["doc_path", "headers", "rows"]
        }
    },
    {
        "name": "xlsx_formula_helper",
        "description": "Look up Excel formulas, syntax templates, real-world use cases, and technical architectural rationales across 32+ curated formulas.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "category": {
                    "type": "string",
                    "description": "Optional category filter: 'lookup', 'aggregation', 'text', 'logic', 'dynamic', 'financial', or 'all'",
                    "default": "all"
                },
                "search": {
                    "type": "string",
                    "description": "Optional search query by function name, keywords, or scenario"
                }
            }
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
        "name": "xlsx_to_brief_report",
        "description": "Convert multi-sheet Excel workbooks (.xlsx) into Word (.docx), Markdown (.md), or PDF (.pdf) reports with Dual-Workbook formula evaluation (ERR_XLSX_015) and OpenXML table invariants.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "xlsx_path": {
                    "type": "string",
                    "description": "Absolute path to source .xlsx workbook"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional output path (.docx, .md, or .pdf)"
                },
                "target_format": {
                    "type": "string",
                    "description": "Target format: 'docx', 'md', or 'pdf'",
                    "enum": ["docx", "md", "pdf"],
                    "default": "docx"
                },
                "title": {
                    "type": "string",
                    "description": "Optional custom report title"
                },
                "include_kpi_summary": {
                    "type": "boolean",
                    "description": "Include automatic KPI summary tables per sheet",
                    "default": True
                }
            },
            "required": ["xlsx_path"]
        }
    },
    {
        "name": "xlsx_consolidate_workbooks",
        "description": "Consolidate multiple departmental/branch Excel workbooks (.xlsx) sharing a template into a single Master Workbook with schema validation and live summary formulas.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_paths": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "List of source .xlsx file paths to consolidate"
                },
                "output_path": {
                    "type": "string",
                    "description": "Destination path for the consolidated Master .xlsx"
                },
                "mode": {
                    "type": "string",
                    "description": "Consolidation mode: 'append_rows' or 'merge_sheets'",
                    "enum": ["append_rows", "merge_sheets"],
                    "default": "append_rows"
                },
                "strict_schema": {
                    "type": "boolean",
                    "description": "Enforce identical column header schema across files",
                    "default": True
                }
            },
            "required": ["input_paths", "output_path"]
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
        "name": "diagram_from_code",
        "description": "AST Code-to-Diagram generator: scans Python (.py / folder) or SQL/Prisma (.sql / .prisma) to generate Class Diagrams or ERDs in JSON Spec, Native Draw.io (.drawio), Vector SVG (.svg), and PNG (.png) with optional auto-injection into Word (.docx) or PowerPoint (.pptx).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_path": {
                    "type": "string",
                    "description": "Path to Python file/folder, SQL DDL file, Prisma schema, or raw code string"
                },
                "diagram_type": {
                    "type": "string",
                    "description": "Diagram type: 'auto', 'class', 'erd', or 'c4'",
                    "enum": ["auto", "class", "erd", "c4"],
                    "default": "auto"
                },
                "output_png_path": {
                    "type": "string",
                    "description": "Optional destination path for rendered PNG"
                },
                "output_drawio_path": {
                    "type": "string",
                    "description": "Optional destination path for native .drawio XML"
                },
                "output_svg_path": {
                    "type": "string",
                    "description": "Optional destination path for pure vector .svg"
                },
                "inject_into": {
                    "type": "string",
                    "description": "Optional path to target .docx or .pptx to inject the diagram into"
                },
                "title": {
                    "type": "string",
                    "description": "Optional title or caption for the injected diagram"
                }
            },
            "required": ["source_path"]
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
        "name": "xlsx_evaluate_formulas",
        "description": "Offline Python AST Formula Evaluator (v5.0): Evaluates 30+ Excel functions (SUM, AVERAGE, COUNT, COUNTA, COUNTIF, COUNTIFS, SUMIF, SUMIFS, AVERAGEIF, AVERAGEIFS, IF, IFS, IFERROR, XLOOKUP, VLOOKUP, INDEX, MATCH, TEXTJOIN, etc.) and injects cached <v> values into OpenXML.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to .xlsx workbook to evaluate and populate cached <v> values"
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional output .xlsx path (defaults to in-place update)"
                }
            },
            "required": ["file_path"]
        }
    },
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
        "name": "xlsx_power_clean",
        "description": "Clean Excel sheets: standardize spaces, Vietnamese dates (dd/mm/yyyy), protect phone/CCCD '@' text format, and remove duplicates.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Path to source .xlsx file"},
                "output_path": {"type": "string", "description": "Optional destination .xlsx path"},
                "sheet_name": {"type": "string", "description": "Optional worksheet name"},
                "dedup_columns": {"type": "array", "items": {"type": "string"}, "description": "Columns for deduplication or ['*']"},
                "case_mode": {"type": "string", "enum": ["preserve", "vn_name", "upper", "lower"], "default": "preserve"}
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "xlsx_transform_columns",
        "description": "Split Vietnamese full names ([Họ, Tên đệm, Tên]), split a column by delimiter, or merge multiple columns into one.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "mode": {"type": "string", "enum": ["split_vn_fullname", "split_delimiter", "merge_columns"]},
                "source_columns": {"type": "array", "items": {"type": "string"}},
                "delimiter": {"type": "string", "default": " "},
                "new_column_name": {"type": "string"},
                "output_path": {"type": "string"}
            },
            "required": ["input_path", "mode", "source_columns"]
        }
    },
    {
        "name": "xlsx_pivot_chart",
        "description": "Build a live Pivot_Summary sheet using SUMIFS/COUNTIFS/AVERAGEIFS formulas plus an embedded native Bar/Line/Pie chart.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "group_by_col": {"type": "string"},
                "value_cols": {"type": "array", "items": {"type": "string"}},
                "agg_func": {"type": "string", "enum": ["SUM", "COUNT", "AVERAGE"], "default": "SUM"},
                "chart_type": {"type": "string", "enum": ["bar", "line", "pie"], "default": "bar"},
                "output_path": {"type": "string"}
            },
            "required": ["input_path", "group_by_col"]
        }
    },
    {
        "name": "xlsx_xlookup_join",
        "description": "No-code XLOOKUP join bringing lookup columns from another sheet or workbook onto the left table.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "left_path": {"type": "string"},
                "right_path": {"type": "string"},
                "left_key": {"type": "string"},
                "right_key": {"type": "string"},
                "return_cols": {"type": "array", "items": {"type": "string"}},
                "output_path": {"type": "string"}
            },
            "required": ["left_path", "left_key", "return_cols"]
        }
    },
    {
        "name": "xlsx_split_by_column",
        "description": "Split a master Excel workbook by unique column values into separate .xlsx files bundled as a .zip archive.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "split_col": {"type": "string"},
                "output_path": {"type": "string"},
                "as_zip": {"type": "boolean", "default": True}
            },
            "required": ["input_path", "split_col"]
        }
    },
    {
        "name": "xlsx_diff_visual",
        "description": "Compare two Excel workbooks visually cell-by-cell with Amber/Emerald/Rose fills, Comments, and clickable _Diff_Summary sheet.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "v1_path": {"type": "string"},
                "v2_path": {"type": "string"},
                "output_path": {"type": "string"}
            },
            "required": ["v1_path", "v2_path"]
        }
    },
    {
        "name": "docx_polish",
        "description": "Polish Word .docx with Vietnamese Decree 30/2020/ND-CP or Executive presets, OpenXML table guards, typography cleanup, optional writing style refinement, and Page X/Y footer.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "preset": {"type": "string", "default": "nd30"},
                "add_page_numbers": {"type": "boolean", "default": True},
                "writing_style": {
                    "type": "string",
                    "description": "Optional prose register (hanh_chinh, hoc_thuat, doanh_nghiep, phap_ly, ky_thuat)"
                },
                "writing_style_mode": {
                    "type": "string",
                    "enum": ["safe", "strict"],
                    "default": "safe"
                }
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "docx_merge",
        "description": "Merge multiple Word .docx files sequentially while remapping image/hyperlink relationships.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_paths": {"type": "array", "items": {"type": "string"}},
                "output_path": {"type": "string"},
                "add_page_breaks": {"type": "boolean", "default": True}
            },
            "required": ["input_paths", "output_path"]
        }
    },
    {
        "name": "docx_split",
        "description": "Split a large Word .docx document by Heading level into separate chapter .docx files bundled into ZIP.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "heading_level": {"type": "integer", "default": 1}
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "docx_watermark_hf",
        "description": "Apply native diagonal VML watermark, Header/Footer text, and Page X/Y numbering to a Word .docx document.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "watermark_text": {"type": "string"},
                "header_text": {"type": "string"},
                "footer_text": {"type": "string"}
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "doc_writing_style",
        "description": "Vietnamese & Enterprise Writing Style Engine (Văn phong / Hành văn): list style registers, analyze prose quality, deterministically refine or Hybrid-AI rewrite text/.docx files, and retrieve standard phrase templates.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": ["list", "analyze", "refine", "rewrite", "templates", "apply_docx"],
                    "default": "analyze"
                },
                "style_id": {
                    "type": "string",
                    "description": "Target prose register: hanh_chinh, hoc_thuat, doanh_nghiep, phap_ly, ky_thuat",
                    "default": "hanh_chinh"
                },
                "text": {"type": "string", "description": "Source plain text or Markdown prose"},
                "file_path": {"type": "string", "description": "Optional path to .docx, .md, or .txt file"},
                "output_path": {"type": "string", "description": "Optional destination path for apply_docx"},
                "mode": {"type": "string", "enum": ["safe", "strict"], "default": "safe"},
                "doc_type": {"type": "string", "description": "Optional subtype for templates (e.g. cong_van, to_trinh, abstract)"},
                "use_ai": {"type": "boolean", "default": False},
                "preserve_quotes": {"type": "boolean", "default": True}
            },
            "required": ["action"]
        }
    },
    # --- v5.1.0 Deep Pure Office IT Mastery Tools (12 Tools -> 56 Total) ---
    {
        "name": "xlsx_unmerge_and_fill",
        "description": "Unmerge all merged cells in an Excel workbook and fill top-left values & styles downward (ideal for ERP/accounting exports).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "sheet_name": {"type": "string"},
                "all_sheets": {"type": "boolean", "default": False}
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "xlsx_unpivot",
        "description": "Transform a wide cross-tab Excel sheet (e.g., Jan..Dec columns) into a tidy vertical table ready for Pivot/SUMIFS.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "id_columns": {"type": "string", "description": "Comma-separated ID columns to keep"},
                "value_columns": {"type": "string", "description": "Optional comma-separated columns to unpivot"},
                "attribute_name": {"type": "string", "default": "ThuocTinh"},
                "value_name": {"type": "string", "default": "GiaTri"},
                "drop_empty": {"type": "boolean", "default": True},
                "sheet_name": {"type": "string"},
                "output_path": {"type": "string"}
            },
            "required": ["input_path", "id_columns"]
        }
    },
    {
        "name": "xlsx_reconcile_key",
        "description": "Reconcile two Excel tables/workbooks by business key (Invoice, Employee ID, Tax ID) with optional amount variance tolerance.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "left_path": {"type": "string"},
                "right_path": {"type": "string"},
                "left_key": {"type": "string"},
                "right_key": {"type": "string"},
                "left_amount_col": {"type": "string"},
                "right_amount_col": {"type": "string"},
                "left_sheet": {"type": "string"},
                "right_sheet": {"type": "string"},
                "tolerance": {"type": "number", "default": 0.01},
                "output_path": {"type": "string"}
            },
            "required": ["left_path", "right_path", "left_key"]
        }
    },
    {
        "name": "xlsx_vn_enrich_and_sheets",
        "description": "Append Vietnamese amount-in-words (VNĐ) or diacritic-stripped/slug columns, OR merge all sheets / split each sheet into a ZIP.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": ["amount_to_vn_words", "strip_vietnamese_diacritics", "ascii_slug", "merge_all_sheets", "split_each_sheet"]
                },
                "input_path": {"type": "string"},
                "source_column": {"type": "string"},
                "target_column": {"type": "string"},
                "currency": {"type": "string", "default": "đồng"},
                "sheet_names": {"type": "string"},
                "sheet_name": {"type": "string"},
                "output_path": {"type": "string"}
            },
            "required": ["action", "input_path"]
        }
    },
    {
        "name": "xlsx_finalize_cleanup",
        "description": "Finalize an Excel workbook: remove ghost blank rows/cols, convert formulas to values via offline AST, strip comments, and protect/unprotect sheets.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "remove_blank_rows": {"type": "boolean", "default": True},
                "remove_blank_cols": {"type": "boolean", "default": True},
                "paste_values": {"type": "boolean", "default": False},
                "strip_comments": {"type": "boolean", "default": False},
                "protect_password": {"type": "string"},
                "unprotect": {"type": "boolean", "default": False},
                "sheet_name": {"type": "string"},
                "all_sheets": {"type": "boolean", "default": False}
            },
            "required": ["input_path"]
        }
    },
    {
        "name": "xlsx_tracker_manage",
        "description": "Full CRUD management for Office Work Tracker (project_tracking.xlsx & task_tracking.xlsx): init, add, list, update, delete, sync_daily, inspect.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["init", "add", "list", "update", "delete", "sync_daily", "inspect"]},
                "project_file": {"type": "string"},
                "task_file": {"type": "string"},
                "row": {"type": "integer"},
                "module": {"type": "string"},
                "code": {"type": "string"},
                "new_code": {"type": "string"},
                "name": {"type": "string"},
                "change_type": {"type": "string"},
                "rules": {"type": "string"},
                "ui": {"type": "string"},
                "status": {"type": "string"},
                "notes": {"type": "string"},
                "date_str": {"type": "string"},
                "apply_to_task_tracking": {"type": "boolean", "default": False}
            },
            "required": ["action"]
        }
    },
    {
        "name": "docx_clean_revisions",
        "description": "Finalize a Word (.docx) document by accepting all Track Changes (<w:ins>/<w:del>) and stripping all margin comments cleanly.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string"},
                "output_path": {"type": "string"},
                "accept_track_changes": {"type": "boolean", "default": True},
                "strip_comments": {"type": "boolean", "default": True}
            },
            "required": ["input_path"]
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
        "name": "pptx_template_patch",
        "description": "Inspect {{KEY}} placeholders, patch a PowerPoint (.pptx) template, or run batch Mail Merge from Excel/CSV/JSON into a ZIP.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["inspect", "patch", "mail_merge"]},
                "template_path": {"type": "string"},
                "output_path": {"type": "string"},
                "replacements": {"type": "object"},
                "image_replacements": {"type": "object"},
                "data_source": {"type": "string"},
                "filename_pattern": {"type": "string", "default": "slide_{index}"}
            },
            "required": ["action", "template_path"]
        }
    },
    {
        "name": "pptx_toolkit",
        "description": "Post-production PowerPoint operations: compress embedded images, merge decks, split slide ranges, or extract Speaker Notes to MD/DOCX.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["compress", "merge", "split", "extract_notes"]},
                "input_path": {"type": "string"},
                "input_paths": {"type": "array", "items": {"type": "string"}},
                "output_path": {"type": "string"},
                "max_dimension": {"type": "integer", "default": 1600},
                "jpeg_quality": {"type": "integer", "default": 80},
                "slide_ranges": {"type": "string"},
                "target_format": {"type": "string", "enum": ["md", "docx"], "default": "md"}
            },
            "required": ["action"]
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
        "name": "doc_image_enhance",
        "description": "Flatten 4-corner perspective, remove JPEG noise, optically deblur (Richardson-Lucy, zero uncanny face-pasting), and upscale photographed documents or photos to 300 DPI.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Path to source image (.png, .jpg, .webp, .tiff) or .pdf"},
                "output_path": {"type": "string", "description": "Optional output file path"},
                "mode": {"type": "string", "enum": ["natural", "document", "cloud_hybrid"], "default": "natural"},
                "scale": {"type": "integer", "enum": [1, 2, 4], "default": 2},
                "auto_crop_perspective": {"type": "boolean", "default": True},
                "deblur_strength": {"type": "number", "default": 0.55},
                "add_film_grain": {"type": "boolean", "default": True},
                "filter_red_stamp": {"type": "boolean", "default": False},
                "output_format": {"type": "string", "enum": ["png", "jpg"], "default": "png"}
            },
            "required": ["input_path"]
        }
    }
]


def log_debug(message: str) -> None:
    """Logs debug message to stderr so stdout remains clean JSON-RPC."""
    print(f"[MCP-SERVER] {message}", file=sys.stderr, flush=True)


# ---------------------------------------------------------------------------
# Tool Implementations
# ---------------------------------------------------------------------------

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
    elif ext in (".xlsx", ".xlsm"):
        sheet_name = args.get("sheet_name")
        return read_xlsx(file_path, sheet_name=sheet_name)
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


def execute_diagram_render(args: Dict[str, Any]) -> Dict[str, Any]:
    file_path = args.get("file_path")
    code = args.get("code")
    out_path = args.get("output_path")
    scale = int(args.get("scale", 2))

    if file_path:
        res = render_diagram_file_to_png(file_path, output_png=out_path, scale=scale)
        if not res or not res.get("success"):
            raise RuntimeError(f"Failed to render diagram file: {file_path}")
        return res
    elif code:
        engine = args.get("engine", "canvas")
        res = render_diagram_code_to_png(code, lang=engine, output_png=out_path, scale=scale)
        if not res or not res.get("success"):
            raise RuntimeError(f"Failed to render diagram code via {engine}")
        return res
    else:
        raise ValueError("Either 'file_path' or 'code' must be provided.")


def execute_pptx_synthesize(args: Dict[str, Any]) -> Dict[str, Any]:
    src = os.path.abspath(args["source_path"])
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source file not found: {src}")

    theme = args.get("theme", "thesis_blue")
    template = args.get("template")
    deck_scope = args.get("deck_scope", args.get("scope", "auto"))

    out_path = args.get("output_path")
    if not out_path:
        base, _ = os.path.splitext(src)
        out_path = f"{base}_presentation.pptx"
    else:
        out_path = os.path.abspath(out_path)

    ext = os.path.splitext(src)[1].lower()
    if ext == ".docx":
        final_pptx, _ = convert_docx_to_pptx(
            src, out_path, theme=theme, template_path=template, deck_scope=deck_scope
        )
        res_path = final_pptx
    elif ext == ".pdf":
        final_pptx, _ = convert_pdf_to_pptx(
            src, out_path, theme=theme, template_path=template, deck_scope=deck_scope
        )
        res_path = final_pptx
    elif ext in (".md", ".markdown"):
        with open(src, "r", encoding="utf-8") as f:
            md_text = f.read()
        slides_spec = parse_markdown_to_slides_spec(md_text, default_theme=theme)
        res_path = write_pptx_from_spec(slides_spec, out_path, template_path=template)
    else:
        raise ValueError(f"Unsupported source format for presentation synthesis: {ext}")


    return {
        "success": True,
        "output_path": res_path,
        "theme": theme,
        "source_format": ext,
    }


def execute_env_doctor(args: Dict[str, Any]) -> Dict[str, Any]:
    return run_doctor()


def execute_docx_apply_preset(args: Dict[str, Any]) -> Dict[str, Any]:
    import docx
    try:
        from core.docx.presets import apply_preset_to_document, build_administrative_header
        from core.docx.advanced_engine import safe_save_docx
    except (ImportError, ValueError):
        from core.docx.presets import apply_preset_to_document, build_administrative_header  # type: ignore
        from core.docx.advanced_engine import safe_save_docx  # type: ignore

    file_path = os.path.abspath(args["file_path"])
    preset = args.get("preset", "nd30")
    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else file_path

    doc = docx.Document(file_path)
    res = apply_preset_to_document(doc, preset=preset)
    if args.get("add_header", False):
        build_administrative_header(
            doc,
            agency_parent=args.get("agency_parent", "BỘ THÔNG TIN VÀ TRUYỀN THÔNG"),
            agency_name=args.get("agency_name", "CỤC CÔNG NGHỆ THÔNG TIN"),
            document_no=args.get("doc_no", "Số: 01/QĐ-CNTT"),
            location_date=args.get("date", "Hà Nội, ngày 18 tháng 10 năm 2026"),
            insert_at_top=True,
        )
    saved = safe_save_docx(doc, out_path)
    return {
        "success": True,
        "output_path": saved,
        "preset": preset,
        "details": res,
    }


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


def execute_doc_mail_merge(args: Dict[str, Any]) -> Dict[str, Any]:
    try:
        from core.docx.mail_merge import execute_mail_merge, inspect_template_tokens
    except (ImportError, ValueError):
        from core.docx.mail_merge import execute_mail_merge, inspect_template_tokens  # type: ignore

    template_path = args.get("template_path")
    if not template_path:
        raise ValueError("template_path is required for doc_mail_merge")
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"Template DOCX file not found: {template_path}")

    if args.get("inspect_only"):
        tokens = inspect_template_tokens(template_path)
        return {"success": True, "template": template_path, "tokens": tokens}

    data_source = args.get("data_source")
    if not data_source:
        raise ValueError("data_source (.xlsx, .json or list) is required for mail merge")

    out_dir = args.get("output_dir", "./mail_merge_output")
    pattern = args.get("filename_pattern")
    zip_out = args.get("zip_output")

    return execute_mail_merge(
        template_path=template_path,
        data_source=data_source,
        output_dir=out_dir,
        filename_pattern=pattern,
        zip_output=zip_out,
    )


def execute_doc_redline_diff(args: Dict[str, Any]) -> Dict[str, Any]:
    try:
        from core.docx.diff_engine import compare_docx_documents
    except (ImportError, ValueError):
        from core.docx.diff_engine import compare_docx_documents  # type: ignore

    doc_a = args.get("doc_a_path")
    doc_b = args.get("doc_b_path")
    if not doc_a or not doc_b:
        raise ValueError("doc_a_path and doc_b_path are required for doc_redline_diff")

    out = args.get("output_path") or os.path.splitext(doc_b)[0] + "_redline.docx"
    author = args.get("author", "AI Reviewer")

    return compare_docx_documents(doc_a, doc_b, out, author=author)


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


def execute_xlsx_set_cell(args: Dict[str, Any]) -> Dict[str, Any]:
    file_path = os.path.abspath(args["file_path"])
    coord_param = args.get("coordinate") or args.get("cell")
    if not coord_param:
        raise KeyError("'coordinate' or 'cell' must be provided")
    coordinate = str(coord_param).strip().upper()
    value = args.get("value")
    formula = args.get("formula")
    sheet_name = args.get("sheet_name")
    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else file_path

    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"Excel file not found: {file_path}")

    engine = UniversalExcelEngine(file_path)
    sheet_obj = engine.get_sheet(sheet_name) if sheet_name else engine.wb.active
    ws = sheet_obj if sheet_obj is not None else engine.wb.worksheets[0]
    engine.safe_set_cell(ws, coordinate, value=value, formula=formula)
    engine.save(out_path)
    sheet_title = getattr(ws, "title", "Sheet")
    return {"success": True, "output_path": out_path, "coordinate": coordinate, "sheet": sheet_title}


def execute_xlsx_set_range(args: Dict[str, Any]) -> Dict[str, Any]:
    file_path = os.path.abspath(args["file_path"])
    updates = args["updates"]
    sheet_name = args.get("sheet_name")
    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else file_path

    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"Excel file not found: {file_path}")
    if not isinstance(updates, dict):
        raise ValueError("'updates' must be a dictionary of cell coordinates to values/specs")

    engine = UniversalExcelEngine(file_path)
    sheet_obj = engine.get_sheet(sheet_name) if sheet_name else engine.wb.active
    ws = sheet_obj if sheet_obj is not None else engine.wb.worksheets[0]
    for coord, val in updates.items():
        coord_clean = str(coord).strip().upper()
        if isinstance(val, dict):
            engine.safe_set_cell(ws, coord_clean, value=val.get("value"), formula=val.get("formula"))
        else:
            engine.safe_set_cell(ws, coord_clean, value=val)
    engine.save(out_path)
    sheet_title = getattr(ws, "title", "Sheet")
    return {"success": True, "output_path": out_path, "updated_cells": len(updates), "sheet": sheet_title}


def execute_xlsx_insert_rows(args: Dict[str, Any]) -> Dict[str, Any]:
    file_path = os.path.abspath(args["file_path"])
    sheet_name = args["sheet_name"]
    start_row = int(args["start_row"])
    count = int(args.get("count", 1))
    proto_row = args.get("prototype_row")
    if proto_row is not None:
        proto_row = int(proto_row)
    shift_formulas = bool(args.get("shift_formulas", True))
    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else file_path

    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"Excel file not found: {file_path}")

    engine = UniversalExcelEngine(file_path)
    created_rows = engine.expand_table_rows(
        sheet_name=sheet_name,
        start_row=start_row,
        count=count,
        prototype_row=proto_row,
        shift_formulas=shift_formulas,
    )
    engine.save(out_path)
    return {"success": True, "output_path": out_path, "created_rows": created_rows, "count": count, "sheet": sheet_name}


def execute_xlsx_find_anchor(args: Dict[str, Any]) -> Dict[str, Any]:
    from openpyxl.utils import get_column_letter

    file_path = os.path.abspath(args["file_path"])
    sheet_name = args["sheet_name"]
    keyword = str(args["keyword"])
    max_row = int(args.get("max_row", 150))

    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"Excel file not found: {file_path}")

    engine = UniversalExcelEngine(file_path)
    coord = engine.find_anchor(sheet_name, keyword, max_row=max_row)
    if coord:
        r, c = coord
        return {
            "success": True,
            "found": True,
            "row": r,
            "col": c,
            "coordinate": f"{get_column_letter(c)}{r}",
            "sheet": sheet_name,
        }
    return {"success": True, "found": False, "keyword": keyword, "sheet": sheet_name}


def execute_docx_inspect_placeholders(args: Dict[str, Any]) -> Dict[str, Any]:
    template_path = os.path.abspath(args["template_path"])
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"Word template not found: {template_path}")
    return inspect_template_tokens(template_path)


def execute_docx_replace_text(args: Dict[str, Any]) -> Dict[str, Any]:
    doc_path = os.path.abspath(args["doc_path"])
    replacements = args["replacements"]
    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else doc_path

    if not os.path.isfile(doc_path):
        raise FileNotFoundError(f"Word document not found: {doc_path}")
    if not isinstance(replacements, dict):
        raise ValueError("'replacements' must be a dictionary")

    # Normalize token keys: support both "KEY" and "{{KEY}}"
    normalized_rep: Dict[str, str] = {}
    for k, v in replacements.items():
        k_str = str(k).strip()
        v_str = str(v)
        normalized_rep[k_str] = v_str
        if not k_str.startswith("{{") and not k_str.endswith("}}"):
            normalized_rep[f"{{{{{k_str}}}}}"] = v_str

    res_path = patch_docx_template(doc_path, out_path, text_replacements=normalized_rep)
    return {"success": True, "output_path": res_path, "replacements_count": len(replacements)}


def execute_docx_insert_paragraph(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.writer import insert_paragraph_at_anchor

    doc_path = os.path.abspath(args["doc_path"])
    text = str(args["text"])
    out_path = insert_paragraph_at_anchor(
        doc_path=doc_path,
        text=text,
        after_heading=args.get("after_heading"),
        style=args.get("style", "Normal"),
        bold=bool(args.get("bold", False)),
        italic=bool(args.get("italic", False)),
        font_size=args.get("font_size"),
        color=args.get("color"),
        font_name=args.get("font_name"),
        output_path=os.path.abspath(args["output_path"]) if args.get("output_path") else doc_path,
    )
    return {"success": True, "output_path": out_path, "text": text}


def execute_docx_insert_table(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.writer import insert_table_at_anchor

    doc_path = os.path.abspath(args["doc_path"])
    headers = args["headers"]
    rows = args["rows"]
    out_path = insert_table_at_anchor(
        doc_path=doc_path,
        headers=headers,
        rows=rows,
        after_heading=args.get("after_heading"),
        theme=args.get("theme"),
        output_path=os.path.abspath(args["output_path"]) if args.get("output_path") else doc_path,
    )
    return {"success": True, "output_path": out_path, "total_rows": len(rows) + 1, "cols": len(headers)}


def execute_xlsx_formula_helper(args: Dict[str, Any]) -> Dict[str, Any]:
    cat = args.get("category", "all")
    search = args.get("search")
    try:
        from core.xlsx.formula_playbook import get_formula_catalog
    except (ImportError, ValueError):
        from formula_playbook import get_formula_catalog  # type: ignore

    formulas = get_formula_catalog(category=cat, search=search)
    return {
        "success": True,
        "category": cat,
        "search": search,
        "total_count": len(formulas),
        "formulas": formulas,
    }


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


def execute_pdf_crypto_sign_and_pdfa(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.converter.pdf_toolkit import convert_to_pdfa, crypto_sign_pdf

    src = os.path.abspath(args["file_path"])
    mode = str(args.get("mode", "both")).strip().lower()
    out_path = args.get("output_path")
    if not out_path:
        out_path = f"{os.path.splitext(src)[0]}_archival_signed.pdf"
    out_path = os.path.abspath(out_path)

    res: Dict[str, Any] = {"success": True, "mode": mode}
    curr_in = src
    tmp_signed = None

    try:
        if mode in ("crypto_sign", "both"):
            target_sig_out = out_path if mode == "crypto_sign" else f"{os.path.splitext(out_path)[0]}__tmp_sig.pdf"
            if mode == "both":
                tmp_signed = target_sig_out
            sig_info = crypto_sign_pdf(
                curr_in,
                target_sig_out,
                signer_name=str(args.get("signer_name", "Antigravity Authority")),
                reason=str(args.get("reason", "Phê duyệt & Xác thực tài liệu (PAdES/PKCS#7)")),
                location=str(args.get("location", "Việt Nam")),
            )
            res["crypto_signature"] = sig_info
            curr_in = target_sig_out

        if mode in ("pdfa", "both"):
            pdfa_info = convert_to_pdfa(
                curr_in,
                out_path,
                part=int(args.get("pdfa_part", 2)),
                conformance=str(args.get("pdfa_conformance", "B")),
            )
            res["pdfa"] = pdfa_info

        res["output_path"] = out_path
        return res
    finally:
        if tmp_signed and os.path.isfile(tmp_signed) and tmp_signed != out_path:
            try:
                os.remove(tmp_signed)
            except OSError:
                pass


def execute_xlsx_to_brief_report(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.reporting import excel_to_brief

    return excel_to_brief(
        xlsx_path=args["xlsx_path"],
        output_path=args.get("output_path"),
        target_format=str(args.get("target_format", "docx")),
        title=args.get("title"),
        include_kpi_summary=bool(args.get("include_kpi_summary", True)),
    )


def execute_xlsx_consolidate_workbooks(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.reporting import consolidate_workbooks

    return consolidate_workbooks(
        input_paths=list(args["input_paths"]),
        output_path=str(args["output_path"]),
        mode=str(args.get("mode", "append_rows")),
        strict_schema=bool(args.get("strict_schema", True)),
    )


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


def execute_diagram_from_code(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.diagrams.code_to_diagram import generate_diagram_from_code

    return generate_diagram_from_code(
        source_path=args["source_path"],
        diagram_type=str(args.get("diagram_type", "auto")),
        output_png_path=args.get("output_png_path"),
        output_drawio_path=args.get("output_drawio_path"),
        output_svg_path=args.get("output_svg_path"),
        inject_into=args.get("inject_into"),
        title=args.get("title"),
    )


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


def execute_xlsx_evaluate_formulas(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.formula_evaluator import ASTFormulaEvaluator, populate_cached_values
    import openpyxl

    src = os.path.abspath(args["file_path"])
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Excel workbook not found: {src}")

    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else src
    if out_path != src:
        import shutil
        shutil.copy2(src, out_path)

    wb = openpyxl.load_workbook(out_path, data_only=False)
    evaluator = ASTFormulaEvaluator(wb)
    eval_map = evaluator.evaluate_workbook()
    total_formulas = sum(len(sheet_vals) for sheet_vals in eval_map.values())
    populated = populate_cached_values(out_path)
    return {
        "success": True,
        "output_path": out_path,
        "formulas_evaluated": total_formulas,
        "xml_cached_values_injected": populated,
        "sheets": eval_map,
    }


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


def execute_xlsx_power_clean(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.power_tools import clean_and_standardize_workbook
    return clean_and_standardize_workbook(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        sheet_name=args.get("sheet_name"),
        dedup_columns=args.get("dedup_columns"),
        case_mode=args.get("case_mode", "preserve"),
    )


def execute_xlsx_transform_columns(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.power_tools import transform_workbook_columns
    return transform_workbook_columns(
        input_path=args["input_path"],
        mode=args["mode"],
        source_columns=args["source_columns"],
        output_path=args.get("output_path"),
        delimiter=args.get("delimiter", " "),
        joiner=args.get("delimiter", " "),
        new_column_name=args.get("new_column_name"),
    )


def execute_xlsx_pivot_chart(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.power_tools import build_pivot_summary_and_chart
    return build_pivot_summary_and_chart(
        input_path=args["input_path"],
        group_by_col=args["group_by_col"],
        value_cols=args.get("value_cols"),
        agg_func=args.get("agg_func", "SUM"),
        chart_type=args.get("chart_type", "bar"),
        output_path=args.get("output_path"),
    )


def execute_xlsx_xlookup_join(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.power_tools import xlookup_join_workbooks
    return xlookup_join_workbooks(
        left_path=args["left_path"],
        right_path=args.get("right_path"),
        left_key=args["left_key"],
        right_key=args.get("right_key") or args["left_key"],
        return_cols=args["return_cols"],
        output_path=args.get("output_path"),
    )


def execute_xlsx_split_by_column(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.power_tools import split_workbook_by_column
    return split_workbook_by_column(
        input_path=args["input_path"],
        split_col=args["split_col"],
        output_path=args.get("output_path"),
        as_zip=bool(args.get("as_zip", True)),
    )


def execute_xlsx_diff_visual(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.power_tools import diff_workbooks_visual
    return diff_workbooks_visual(
        v1_path=args["v1_path"],
        v2_path=args["v2_path"],
        output_path=args.get("output_path"),
    )


def execute_docx_polish(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.toolkit import polish_docx_document
    return polish_docx_document(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        preset=args.get("preset", "nd30"),
        add_page_numbers=bool(args.get("add_page_numbers", True)),
        writing_style=args.get("writing_style"),
        writing_style_mode=args.get("writing_style_mode", "safe"),
    )


def execute_docx_merge(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.toolkit import merge_docx_files
    return merge_docx_files(
        input_paths=args["input_paths"],
        output_path=args["output_path"],
        add_page_breaks=bool(args.get("add_page_breaks", True)),
    )


def execute_docx_split(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.toolkit import split_docx_by_heading
    return split_docx_by_heading(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        heading_level=int(args.get("heading_level", 1)),
    )


def execute_docx_watermark_hf(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.toolkit import apply_docx_watermark_and_hf
    return apply_docx_watermark_and_hf(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        watermark_text=args.get("watermark_text"),
        header_text=args.get("header_text"),
        footer_text=args.get("footer_text"),
    )


def execute_doc_writing_style(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.writing_style import (
        analyze_docx_writing_style,
        analyze_writing_style,
        apply_writing_style_to_docx,
        get_phrase_templates,
        list_writing_styles,
        refine_writing_style,
        rewrite_with_style,
    )

    action = str(args.get("action") or "analyze").strip().lower()
    style_id = str(args.get("style_id") or "hanh_chinh").strip()
    mode = str(args.get("mode") or "safe").strip().lower()
    preserve_quotes = bool(args.get("preserve_quotes", True))
    file_path = args.get("file_path")

    if action == "list":
        return {"success": True, "styles": list_writing_styles()}
    if action == "templates":
        return {"success": True, **get_phrase_templates(style_id=style_id, doc_type=args.get("doc_type"))}
    if action == "apply_docx":
        if not file_path:
            raise ValueError("action='apply_docx' requires 'file_path'.")
        return apply_writing_style_to_docx(
            input_path=str(file_path),
            output_path=args.get("output_path"),
            style_id=style_id,
            mode=mode,
            preserve_quotes=preserve_quotes,
        )

    if file_path:
        p_str = str(file_path)
        if p_str.lower().endswith(".docx"):
            if action == "analyze":
                return {"success": True, **analyze_docx_writing_style(p_str, style_id=style_id)}
            return apply_writing_style_to_docx(
                input_path=p_str,
                output_path=args.get("output_path"),
                style_id=style_id,
                mode=mode,
                preserve_quotes=preserve_quotes,
            )
        with open(p_str, "r", encoding="utf-8", errors="replace") as f:
            text_val = f.read()
    else:
        text_val = str(args.get("text") or "")

    if not text_val.strip():
        raise ValueError("Provide 'text' or 'file_path' for writing style analysis/refinement.")

    if action == "analyze":
        return {"success": True, **analyze_writing_style(text_val, style_id=style_id).to_dict()}
    if action == "refine":
        return refine_writing_style(
            text_val,
            style_id=style_id,
            mode=mode,
            preserve_quotes=preserve_quotes,
        ).to_dict()
    if action == "rewrite":
        return rewrite_with_style(
            text_val,
            style_id=style_id,
            mode=mode,
            use_ai=bool(args.get("use_ai", False)),
            document_type=args.get("doc_type"),
            preserve_quotes=preserve_quotes,
        ).to_dict()

    raise ValueError(f"Unsupported writing style action: '{action}'")


# ---------------------------------------------------------------------------
# v5.1.0 Deep Pure Office IT Mastery MCP Handlers
# ---------------------------------------------------------------------------

def execute_xlsx_unmerge_and_fill(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.office_ops import unmerge_and_fill_down

    return unmerge_and_fill_down(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        sheet_name=args.get("sheet_name"),
        all_sheets=bool(args.get("all_sheets", False)),
    )


def execute_xlsx_unpivot(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.office_ops import unpivot_worksheet

    return unpivot_worksheet(
        input_path=args["input_path"],
        id_columns=args["id_columns"],
        value_columns=args.get("value_columns"),
        attribute_name=str(args.get("attribute_name", "ThuocTinh")),
        value_name=str(args.get("value_name", "GiaTri")),
        drop_empty=bool(args.get("drop_empty", True)),
        output_path=args.get("output_path"),
        sheet_name=args.get("sheet_name"),
    )


def execute_xlsx_reconcile_key(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.office_ops import reconcile_workbooks_by_key

    return reconcile_workbooks_by_key(
        left_path=args["left_path"],
        right_path=args["right_path"],
        left_key=args["left_key"],
        right_key=args.get("right_key"),
        left_amount_col=args.get("left_amount_col"),
        right_amount_col=args.get("right_amount_col"),
        left_sheet=args.get("left_sheet"),
        right_sheet=args.get("right_sheet"),
        tolerance=float(args.get("tolerance", 0.01)),
        output_path=args.get("output_path"),
    )


def execute_xlsx_vn_enrich_and_sheets(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.office_ops import enrich_vietnamese_columns, merge_or_split_sheets

    act = str(args["action"]).strip().lower()
    if act in ("merge_all_sheets", "split_each_sheet"):
        return merge_or_split_sheets(
            input_path=args["input_path"],
            mode=act,
            sheet_names=args.get("sheet_names"),
            output_path=args.get("output_path"),
        )
    if not args.get("source_column"):
        raise ValueError("'source_column' is required for Vietnamese column enrichment.")
    return enrich_vietnamese_columns(
        input_path=args["input_path"],
        mode=act,
        source_column=args["source_column"],
        target_column=args.get("target_column"),
        currency=str(args.get("currency", "đồng")),
        output_path=args.get("output_path"),
        sheet_name=args.get("sheet_name"),
    )


def execute_xlsx_finalize_cleanup(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.office_ops import cleanup_and_finalize_workbook

    return cleanup_and_finalize_workbook(
        input_path=args["input_path"],
        remove_blank_rows=bool(args.get("remove_blank_rows", True)),
        remove_blank_cols=bool(args.get("remove_blank_cols", True)),
        paste_values=bool(args.get("paste_values", False)),
        strip_comments=bool(args.get("strip_comments", False)),
        protect_password=args.get("protect_password"),
        unprotect=bool(args.get("unprotect", False)),
        output_path=args.get("output_path"),
        sheet_name=args.get("sheet_name"),
        all_sheets=bool(args.get("all_sheets", False)),
    )


def execute_xlsx_tracker_manage(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.tracker import OfficeWorkTracker

    tracker = OfficeWorkTracker(
        project_file=args.get("project_file") or "project_tracking.xlsx",
        task_file=args.get("task_file") or "task_tracking.xlsx",
    )
    act = str(args["action"]).strip().lower()
    if act == "init":
        return tracker.init_project_tracking(force=bool(args.get("force", False)))
    if act == "add":
        return tracker.add_entry(
            module=str(args.get("module", "")),
            code=str(args.get("code", "")),
            name=str(args.get("name", "")),
            change_type=str(args.get("change_type", "Tạo mới")),
            rules=str(args.get("rules", "")),
            ui=str(args.get("ui", "")),
            status=str(args.get("status", "Đang soạn thảo")),
            notes=str(args.get("notes", "")),
            date_str=args.get("date_str"),
        )
    if act == "update":
        return tracker.update_entry(
            row=args.get("row"),
            code=args.get("code"),
            module=args.get("module"),
            new_code=args.get("new_code"),
            name=args.get("name"),
            change_type=args.get("change_type"),
            rules=args.get("rules"),
            ui=args.get("ui"),
            status=args.get("status"),
            notes=args.get("notes"),
            date_str=args.get("date_str"),
        )
    if act == "delete":
        return tracker.delete_entry(row=args.get("row"), code=args.get("code"))
    if act == "sync_daily":
        return tracker.sync_daily_report(
            date_str=args.get("date_str"),
            apply_to_task_tracking=bool(args.get("apply_to_task_tracking", False)),
        )
    if act == "inspect":
        return tracker.inspect_workbooks()
    return {"ok": True, "entries": tracker.list_entries(date_filter=args.get("date_str"), module_filter=args.get("module"), status_filter=args.get("status"))}


def execute_docx_clean_revisions(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.toolkit import accept_revisions_and_clean_comments

    return accept_revisions_and_clean_comments(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        accept_track_changes=bool(args.get("accept_track_changes", True)),
        strip_comments=bool(args.get("strip_comments", True)),
    )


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


def execute_pptx_template_patch(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.pptx.toolkit import batch_mail_merge_pptx, inspect_pptx_tokens, patch_pptx_template

    act = str(args["action"]).strip().lower()
    tpl = args["template_path"]
    if act == "inspect":
        return inspect_pptx_tokens(tpl)
    if act == "mail_merge":
        out_zip = args.get("output_path") or (os.path.splitext(tpl)[0] + "_merged.zip")
        return batch_mail_merge_pptx(tpl, args["data_source"], out_zip, filename_pattern=str(args.get("filename_pattern", "slide_{index}")))
    out_p = args.get("output_path") or (os.path.splitext(tpl)[0] + "_patched.pptx")
    return patch_pptx_template(tpl, out_p, replacements=args.get("replacements") or {}, image_replacements=args.get("image_replacements"))


def execute_pptx_toolkit(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.pptx.toolkit import (
        compress_pptx_images,
        extract_pptx_notes_and_text,
        merge_pptx_files,
        split_pptx_slides,
    )

    act = str(args["action"]).strip().lower()
    if act == "compress":
        return compress_pptx_images(
            args["input_path"],
            output_path=args.get("output_path"),
            max_dimension=int(args.get("max_dimension", 1600)),
            jpeg_quality=int(args.get("jpeg_quality", 80)),
        )
    if act == "merge":
        return merge_pptx_files(args["input_paths"], args["output_path"])
    if act == "split":
        return split_pptx_slides(args["input_path"], args["slide_ranges"], args["output_path"])
    fmt = str(args.get("target_format", "md")).lower()
    out_p = args.get("output_path") or (os.path.splitext(args["input_path"])[0] + (".docx" if fmt == "docx" else ".md"))
    return extract_pptx_notes_and_text(args["input_path"], out_p, target_format=fmt)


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


def execute_doc_image_enhance(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.converter.image_enhancer import enhance_document_or_photo

    return enhance_document_or_photo(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        mode=str(args.get("mode", "natural")),
        scale=int(args.get("scale", 2)),
        auto_crop_perspective=bool(args.get("auto_crop_perspective", True)),
        deblur_strength=float(args.get("deblur_strength", 0.55)),
        add_film_grain=bool(args.get("add_film_grain", True)),
        filter_red_stamp=bool(args.get("filter_red_stamp", False)),
        output_format=str(args.get("output_format", "png")),
    )


TOOL_DISPATCHER = {
    "doc_convert": execute_doc_convert,
    "doc_inspect": execute_doc_inspect,
    "doc_insert_diagram": execute_doc_insert_diagram,
    "diagram_render": execute_diagram_render,
    "pptx_synthesize": execute_pptx_synthesize,
    "env_doctor": execute_env_doctor,
    "docx_apply_preset": execute_docx_apply_preset,
    "pdf_quick_tools": execute_pdf_quick_tools,
    "doc_mail_merge": execute_doc_mail_merge,
    "doc_redline_diff": execute_doc_redline_diff,
    "doc_ocr_scan": execute_doc_ocr_scan,
    # Atomic Office Tools
    "xlsx_set_cell": execute_xlsx_set_cell,
    "xlsx_set_range": execute_xlsx_set_range,
    "xlsx_insert_rows": execute_xlsx_insert_rows,
    "xlsx_find_anchor": execute_xlsx_find_anchor,
    "docx_inspect_placeholders": execute_docx_inspect_placeholders,
    "docx_replace_text": execute_docx_replace_text,
    "docx_insert_paragraph": execute_docx_insert_paragraph,
    "docx_insert_table": execute_docx_insert_table,
    "xlsx_formula_helper": execute_xlsx_formula_helper,
    # Printing Tools
    "doc_list_printers": execute_doc_list_printers,
    "doc_printer_status": execute_doc_printer_status,
    "doc_print_job": execute_doc_print_job,
    # Cloudflare Security Audit Tool
    "doc_security_audit": execute_doc_security_audit,
    # Enterprise Omni-Pipeline & Reporting Tools
    "pdf_crypto_sign_and_pdfa": execute_pdf_crypto_sign_and_pdfa,
    "xlsx_to_brief_report": execute_xlsx_to_brief_report,
    "xlsx_consolidate_workbooks": execute_xlsx_consolidate_workbooks,
    "doc_run_pipeline": execute_doc_run_pipeline,
    "diagram_from_code": execute_diagram_from_code,
    "system_maintenance": execute_system_maintenance,
    # v5.0 Enterprise Omni-Studio Tools
    "xlsx_evaluate_formulas": execute_xlsx_evaluate_formulas,
    "universal_rag_search": execute_universal_rag_search,
    "copilot_assist": execute_copilot_assist,
    # Pure Office Excel & Word Power Suite
    "xlsx_power_clean": execute_xlsx_power_clean,
    "xlsx_transform_columns": execute_xlsx_transform_columns,
    "xlsx_pivot_chart": execute_xlsx_pivot_chart,
    "xlsx_xlookup_join": execute_xlsx_xlookup_join,
    "xlsx_split_by_column": execute_xlsx_split_by_column,
    "xlsx_diff_visual": execute_xlsx_diff_visual,
    "docx_polish": execute_docx_polish,
    "docx_merge": execute_docx_merge,
    "docx_split": execute_docx_split,
    "docx_watermark_hf": execute_docx_watermark_hf,
    "doc_writing_style": execute_doc_writing_style,
    # v5.1 Deep Pure Office IT Mastery Tools
    "xlsx_unmerge_and_fill": execute_xlsx_unmerge_and_fill,
    "xlsx_unpivot": execute_xlsx_unpivot,
    "xlsx_reconcile_key": execute_xlsx_reconcile_key,
    "xlsx_vn_enrich_and_sheets": execute_xlsx_vn_enrich_and_sheets,
    "xlsx_finalize_cleanup": execute_xlsx_finalize_cleanup,
    "xlsx_tracker_manage": execute_xlsx_tracker_manage,
    "docx_clean_revisions": execute_docx_clean_revisions,
    "pdf_verify_signature": execute_pdf_verify_signature,
    "pdf_advanced_split_stamp": execute_pdf_advanced_split_stamp,
    "pptx_template_patch": execute_pptx_template_patch,
    "pptx_toolkit": execute_pptx_toolkit,
    "doc_clean_before_send": execute_doc_clean_before_send,
    "doc_image_enhance": execute_doc_image_enhance,
}



# ---------------------------------------------------------------------------
# JSON-RPC Message Dispatcher
# ---------------------------------------------------------------------------

def handle_rpc_request(request: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Process single JSON-RPC 2.0 request dictionary and return response dict."""
    req_id = request.get("id")
    method = request.get("method")
    params = request.get("params", {})

    # Notification without id
    if req_id is None and method == "notifications/initialized":
        log_debug("Client initialized.")
        return None

    if method == "initialize":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": MCP_PROTOCOL_VERSION,
                "capabilities": {
                    "tools": {}
                },
                "serverInfo": {
                    "name": SERVER_NAME,
                    "version": SERVER_VERSION
                }
            }
        }

    elif method == "ping":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {}
        }

    elif method == "tools/list":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "tools": TOOL_DEFINITIONS
            }
        }

    elif method == "tools/call":
        tool_name = params.get("name")
        arguments = params.get("arguments", {})

        handler = TOOL_DISPATCHER.get(tool_name)
        if not handler:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {
                    "code": -32601,
                    "message": f"Unknown tool: '{tool_name}'"
                }
            }

        try:
            result_data = handler(arguments)
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps(result_data, indent=2, ensure_ascii=False)
                        }
                    ],
                    "isError": False
                }
            }
        except Exception as exc:
            err_msg = str(exc)
            log_debug(f"Error executing {tool_name}: {err_msg}")
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps({
                                "error": err_msg,
                                "traceback": traceback.format_exc()
                            }, indent=2, ensure_ascii=False)
                        }
                    ],
                    "isError": True
                }
            }

    else:
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": {
                "code": -32601,
                "message": f"Method not found: '{method}'"
            }
        }


def run_stdio_server() -> None:
    """Reads NDJSON RPC requests from stdin and writes responses to stdout."""
    log_debug(f"Starting {SERVER_NAME} v{SERVER_VERSION} (STDIO transport)...")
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
                "error": {
                    "code": -32700,
                    "message": f"Parse error: {str(exc)}"
                }
            }
            sys.stdout.write(json.dumps(err_res) + "\n")
            sys.stdout.flush()
            continue

        response = handle_rpc_request(request)
        if response is not None:
            sys.stdout.write(json.dumps(response, ensure_ascii=False) + "\n")
            sys.stdout.flush()


def main() -> None:
    """Entry point for console scripts."""
    run_stdio_server()


if __name__ == "__main__":
    main()

