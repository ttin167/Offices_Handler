# -*- coding: utf-8 -*-
"""server.mcp.tools_docs — MCP v2 Domain Tool Group (13 tools)."""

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
            if action in ("refine", "rewrite", "apply_docx"):
                return apply_writing_style_to_docx(
                    input_path=p_str,
                    output_path=args.get("output_path"),
                    style_id=style_id,
                    mode=mode,
                    preserve_quotes=preserve_quotes,
                )
            raise ValueError(f"Unsupported writing style action: '{action}'")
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

def execute_docx_clean_revisions(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.docx.toolkit import accept_revisions_and_clean_comments

    return accept_revisions_and_clean_comments(
        input_path=args["input_path"],
        output_path=args.get("output_path"),
        accept_track_changes=bool(args.get("accept_track_changes", True)),
        strip_comments=bool(args.get("strip_comments", True)),
    )

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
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
    }
]

TOOL_DISPATCHER: Dict[str, Any] = {
    "docx_apply_preset": execute_docx_apply_preset,
    "doc_mail_merge": execute_doc_mail_merge,
    "doc_redline_diff": execute_doc_redline_diff,
    "docx_inspect_placeholders": execute_docx_inspect_placeholders,
    "docx_replace_text": execute_docx_replace_text,
    "docx_insert_paragraph": execute_docx_insert_paragraph,
    "docx_insert_table": execute_docx_insert_table,
    "docx_polish": execute_docx_polish,
    "docx_merge": execute_docx_merge,
    "docx_split": execute_docx_split,
    "docx_watermark_hf": execute_docx_watermark_hf,
    "doc_writing_style": execute_doc_writing_style,
    "docx_clean_revisions": execute_docx_clean_revisions,
}
