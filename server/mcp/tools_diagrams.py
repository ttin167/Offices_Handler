# -*- coding: utf-8 -*-
"""server.mcp.tools_diagrams — MCP v2 Domain Tool Group (6 tools)."""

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

def execute_pptx_template_patch(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.pptx.toolkit import batch_mail_merge_pptx, inspect_pptx_tokens, patch_pptx_template

    act = str(args["action"]).strip().lower()
    tpl = args["template_path"]
    if act == "inspect":
        return inspect_pptx_tokens(tpl)
    if act == "mail_merge":
        out_zip = args.get("output_path") or (os.path.splitext(tpl)[0] + "_merged.zip")
        return batch_mail_merge_pptx(tpl, args["data_source"], out_zip, filename_pattern=str(args.get("filename_pattern", "slide_{index}")))
    if act == "patch":
        out_p = args.get("output_path") or (os.path.splitext(tpl)[0] + "_patched.pptx")
        return patch_pptx_template(tpl, out_p, replacements=args.get("replacements") or {}, image_replacements=args.get("image_replacements"))
    raise ValueError(f"Unsupported pptx_template_patch action: '{act}'")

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
    if act == "extract_notes":
        fmt = str(args.get("target_format", "md")).lower()
        out_p = args.get("output_path") or (os.path.splitext(args["input_path"])[0] + (".docx" if fmt == "docx" else ".md"))
        return extract_pptx_notes_and_text(args["input_path"], out_p, target_format=fmt)
    raise ValueError(f"Unsupported pptx_toolkit action: '{act}'")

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

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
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

TOOL_DISPATCHER: Dict[str, Any] = {
    "diagram_render": execute_diagram_render,
    "pptx_synthesize": execute_pptx_synthesize,
    "diagram_from_code": execute_diagram_from_code,
    "pptx_template_patch": execute_pptx_template_patch,
    "pptx_toolkit": execute_pptx_toolkit,
    "doc_image_enhance": execute_doc_image_enhance,
}
