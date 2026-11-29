# -*- coding: utf-8 -*-
"""
cli.ai_tools — Unified AI & Terminal Document Editing CLI Coordinator (v6.0).
"""

from __future__ import annotations

import argparse
import glob
import json
import os
import sys
import time
from typing import Any, Dict, List, cast

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.utils.runtime import configure_utf8_stdio
configure_utf8_stdio()

from cli.docx_commands import cmd_docx_read, cmd_docx_write, cmd_docx_inject, cmd_docx_patch, cmd_docx_page_numbers, cmd_docx_caption_fix, cmd_docx_sanitize_icons, cmd_docx_sanitize_vietnamese, cmd_docx_apply_preset, cmd_docx_mail_merge, cmd_docx_diff, cmd_docx_translate, cmd_docx_tokens, cmd_docx_replace
from cli.xlsx_commands import cmd_xlsx_read, cmd_xlsx_write, cmd_xlsx_mutate, cmd_xlsx_validate, cmd_xlsx_set, cmd_xlsx_insert_rows, cmd_xlsx_formulas, cmd_qa_audit, cmd_doc_security
from cli.convert_commands import cmd_pdf_tools, cmd_ocr_scan, cmd_image_enhance, cmd_md_toc, cmd_convert, cmd_doctor, cmd_validate_project
from cli.diagram_commands import cmd_mermaid_render, cmd_plantuml_render, cmd_diagram_render, cmd_spec_render, cmd_diagram_editor, cmd_pptx_create, cmd_pptx_from_md, cmd_docx_to_pptx, cmd_pdf_to_pptx, cmd_pptx_insert_diagram, cmd_pptx_inspect, cmd_pptx_preview, cmd_felo_generate
from cli.docx_commands import _flatten_body

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="ai_tools_cli",
        description=(
            "AI Document Editing Toolkit — Read/write DOCX and XLSX as JSON snapshots.\n"
            "Designed for Antigravity IDE to edit non-source-code files directly."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Read DOCX to JSON snapshot:
  python ai_tools_cli.py docx-read report.docx -o report_snap.json

  # Write modified snapshot back to DOCX (with original as style anchor):
  python ai_tools_cli.py docx-write report_snap.json --template report.docx -o report_v2.docx

  # Compare two snapshots (before AI edit vs after):
  python ai_tools_cli.py docx-diff before.json after.json -o diff.json

  # Read XLSX (specific sheet + range):
  python ai_tools_cli.py xlsx-read data.xlsx --sheet "Q1 Report" --range "A1:H50" -o snap.json

  # Write XLSX from snapshot (with original as template):
  python ai_tools_cli.py xlsx-write snap.json --template data.xlsx -o data_v2.xlsx
        """,
    )

    sub = parser.add_subparsers(dest="command", required=True)

    # --- docx-read ---
    p_dr = sub.add_parser("docx-read", help="Read DOCX → JSON snapshot")
    p_dr.add_argument("file", help="Path to source .docx file")
    p_dr.add_argument("-o", "--output", default=None,
                      help="Output JSON file path (prints to stdout if omitted)")
    p_dr.set_defaults(func=cmd_docx_read)

    # --- docx-write ---
    p_dw = sub.add_parser("docx-write", help="Write JSON snapshot → DOCX")
    p_dw.add_argument("snapshot", help="Path to .json snapshot file")
    p_dw.add_argument("--template", default=None,
                      help="Path to original .docx to use as style anchor (recommended)")
    p_dw.add_argument("--theme", choices=["modern_tech", "executive_classic", "nghidinh30"], default="modern_tech",
                      help="Document theme palette: modern_tech, executive_classic, nghidinh30")
    p_dw.add_argument("--cover-page", action="store_true",
                      help="Inject executive cover page at document beginning")
    p_dw.add_argument("-o", "--output", default=None,
                      help="Output .docx path (default: <snapshot>_written.docx)")
    p_dw.set_defaults(func=cmd_docx_write)

    # --- docx-inject ---
    p_di = sub.add_parser(
        "docx-inject",
        help="Surgically inject paragraphs, runs, and images into an existing DOCX without rewriting",
    )
    p_di.add_argument("file", help="Path to source/target .docx file")
    p_di.add_argument("spec", help="Path to injection spec .json file")
    p_di.add_argument(
        "-o", "--output", default=None,
        help="Output .docx path (defaults to in-place overwrite of source file)",
    )
    p_di.set_defaults(func=cmd_docx_inject)

    # --- docx-patch ---
    p_dp = sub.add_parser(
        "docx-patch",
        help="In-place template patching for DOCX (text placeholders and block insertion without wiping layout)",
    )
    p_dp.add_argument("template", help="Path to source .docx template file")
    p_dp.add_argument("patch", help="Path to patch spec .json file")
    p_dp.add_argument("-o", "--output", default=None, help="Output .docx path (default: <template>_patched.docx)")
    p_dp.set_defaults(func=cmd_docx_patch)

    # --- mermaid-render ---
    p_mr = sub.add_parser(
        "mermaid-render",
        help="Render Mermaid diagram from spec JSON to high-res PNG and optionally inject into DOCX",
    )
    p_mr.add_argument("spec", help="Path to mermaid diagram spec .json file")
    p_mr.add_argument("-o", "--output", default=None,
                      help="Override output PNG path")
    p_mr.add_argument("--inject", default=None,
                      help="Override target .docx to inject into")
    p_mr.add_argument("--theme", default=None,
                      help="Override theme preset ('clean_modern', 'enterprise', or json path)")
    p_mr.add_argument("--scale", type=int, default=None,
                      help="Override scale factor (default: 2)")
    p_mr.set_defaults(func=cmd_mermaid_render)

    # --- plantuml-render ---
    p_pr = sub.add_parser(
        "plantuml-render",
        help="Render PlantUML diagram from spec JSON to high-res PNG and optionally inject into DOCX",
    )
    p_pr.add_argument("spec", help="Path to plantuml diagram spec .json file")
    p_pr.add_argument("-o", "--output", default=None,
                      help="Override output PNG path")
    p_pr.add_argument("--inject", default=None,
                      help="Override target .docx to inject into")
    p_pr.add_argument("--dpi", type=int, default=300,
                      help="Override DPI (default: 300)")
    p_pr.set_defaults(func=cmd_plantuml_render)

    # --- diagram-render (Unified Dispatcher) ---
    p_dr = sub.add_parser(
        "diagram-render",
        help="Unified multi-engine diagram dispatcher (reads 'engine': 'canvas' | 'mermaid' | 'plantuml')",
    )
    p_dr.add_argument("spec", help="Path to unified diagram spec .json file")
    p_dr.add_argument("-o", "--output", default=None,
                      help="Override output PNG path")
    p_dr.add_argument("--inject", default=None,
                      help="Override target .docx to inject into")
    p_dr.add_argument("--scale", type=int, default=None,
                      help="Override scale factor for canvas engine (default: 3)")
    p_dr.set_defaults(func=cmd_diagram_render)

    # --- spec-render ---
    p_sr = sub.add_parser(
        "spec-render",
        help="Render Precision Technical & Architecture diagram from spec JSON to high-res PNG (Chromium 300+ DPI)",
    )
    p_sr.add_argument("spec", help="Path to precision diagram spec .json file")
    p_sr.add_argument("-o", "--output", default=None,
                      help="Override output PNG path")
    p_sr.add_argument("--scale", type=int, default=None,
                      help="Override scale factor (default: 3)")
    p_sr.set_defaults(func=cmd_spec_render)

    # --- diagram-editor ---
    p_de = sub.add_parser(
        "diagram-editor",
        help="Launch Interactive Canvas Editor for Precision Diagram JSON specs",
    )
    p_de.add_argument("spec", nargs="?", default=None, help="Path to precision diagram spec .json file (optional)")
    p_de.set_defaults(func=cmd_diagram_editor)


    # --- docx-page-numbers ---
    p_dpn = sub.add_parser("docx-page-numbers", help="Inject dynamic OpenXML page numbering into footers")
    p_dpn.add_argument("file", help="Path to .docx file")
    p_dpn.add_argument("-o", "--output", default=None, help="Output .docx path (default: in-place safe save)")
    p_dpn.add_argument("--font", default="Times New Roman", help="Font family (default: Times New Roman)")
    p_dpn.add_argument("--size", type=float, default=10.0, help="Font size in pt (default: 10.0)")
    p_dpn.set_defaults(func=cmd_docx_page_numbers)

    # --- docx-caption-fix ---
    p_dcf = sub.add_parser("docx-caption-fix", help="Normalize figure/table captions with En-dash and styling")
    p_dcf.add_argument("file", help="Path to .docx file")
    p_dcf.add_argument("-o", "--output", default=None, help="Output .docx path (default: in-place safe save)")
    p_dcf.add_argument("--font", default="Times New Roman", help="Font family (default: Times New Roman)")
    p_dcf.add_argument("--size", type=float, default=10.5, help="Font size in pt (default: 10.5)")
    p_dcf.set_defaults(func=cmd_docx_caption_fix)

    # --- docx-sanitize-icons ---
    p_dsi = sub.add_parser("docx-sanitize-icons", help="Remove emojis and special symbols from Word docx")
    p_dsi.add_argument("file", help="Path to .docx file")
    p_dsi.add_argument("-o", "--output", default=None, help="Output .docx path (default: in-place safe save)")
    p_dsi.set_defaults(func=cmd_docx_sanitize_icons)

    # --- docx-translate ---
    p_dt = sub.add_parser("docx-translate", help="Translate document while strictly protecting quoted terms")
    p_dt.add_argument("file", help="Path to .docx file")
    p_dt.add_argument("-o", "--output", default=None, help="Output .docx path (default: in-place safe save)")
    p_dt.add_argument("--sl", default="vi", help="Source language (default: vi)")
    p_dt.add_argument("--tl", default="en", help="Target language (default: en)")
    p_dt.set_defaults(func=cmd_docx_translate)

    # --- docx-diff (v4.0 Legal Redline & Snapshot Diff) ---
    p_dd = sub.add_parser(
        "docx-diff",
        help="Compare two Word documents (.docx) or JSON snapshots and generate diff report / track changes (ERR_DOCX_008)"
    )
    p_dd.add_argument("before", help="Path to original Word .docx document or 'before' JSON snapshot")
    p_dd.add_argument("after", help="Path to revised Word .docx document or 'after' JSON snapshot")
    p_dd.add_argument("-o", "--output", default=None, help="Output diff path (.docx or .json)")
    p_dd.add_argument("--author", default="AI Reviewer", help="Reviewer author name for track changes")
    p_dd.set_defaults(func=cmd_docx_diff)

    # --- xlsx-read ---
    p_xr = sub.add_parser("xlsx-read", help="Read XLSX → JSON snapshot (auto-hybrid, headless openpyxl fallback)")
    p_xr.add_argument("file", help="Path to source .xlsx file")
    p_xr.add_argument("--sheet", default=None,
                      help="Sheet name to export (exports all sheets if omitted)")
    p_xr.add_argument("--range", default=None,
                      help="Cell range to limit export, e.g. 'A1:H20' (requires --sheet)")
    p_xr.add_argument("--engine", default="auto", choices=["auto", "openpyxl", "xlwings"],
                      help="Reading engine: auto (default), openpyxl (headless), or xlwings (requires Excel)")
    p_xr.add_argument("-o", "--output", default=None,
                      help="Output JSON file path (prints to stdout if omitted)")
    p_xr.set_defaults(func=cmd_xlsx_read)

    # --- xlsx-write ---
    p_xw = sub.add_parser("xlsx-write", help="Write JSON snapshot → XLSX")
    p_xw.add_argument("snapshot", help="Path to .json snapshot file")
    p_xw.add_argument("--template", default=None,
                      help="Path to original .xlsx to use as base (optional)")
    p_xw.add_argument("-o", "--output", default=None,
                      help="Output .xlsx path (default: <snapshot>_written.xlsx)")
    p_xw.set_defaults(func=cmd_xlsx_write)

    # --- xlsx-mutate ---
    p_xm = sub.add_parser(
        "xlsx-mutate",
        help="Mutate Excel template in-place with row/col expansion, style cloning, and formula shifting",
    )
    p_xm.add_argument("template", help="Path to base .xlsx template file")
    p_xm.add_argument("spec", help="Path to mutation spec .json file")
    p_xm.add_argument("-o", "--output", default=None, help="Output .xlsx path (default: <template>_mutated.xlsx)")
    p_xm.add_argument("--validate", action="store_true", help="Automatically run 12 Quality Gates diff after mutating (Invariant E6)")
    p_xm.add_argument("--ref-sheet", default=None, help="Reference sheet for validation (default: auto-discover Example/Template)")
    p_xm.set_defaults(func=cmd_xlsx_mutate)

    # --- xlsx-validate ---
    p_xv = sub.add_parser(
        "xlsx-validate",
        help="Validate an Excel sheet against in-template reference sheet across 12 Quality Gates (Invariant E6)",
    )
    p_xv.add_argument("file", help="Path to .xlsx workbook")
    p_xv.add_argument("--target", required=True, help="Target sheet name to validate")
    p_xv.add_argument("--ref", default=None, help="Reference sheet name (default: auto-discover Example/Template)")
    p_xv.set_defaults(func=cmd_xlsx_validate)

    # --- pptx-create / pptx-build ---
    for cmd_name in ["pptx-create", "pptx-build"]:
        p_pc = sub.add_parser(cmd_name, help="Generate 16:9 PowerPoint deck from structured JSON spec")
        p_pc.add_argument("spec", nargs="?", default=None, help="Path to slide spec .json file")
        p_pc.add_argument("-s", "--spec", dest="spec_opt", default=None, help="Path to slide spec .json file (flag option)")
        p_pc.add_argument("-o", "--output", default=None, help="Output .pptx path")
        p_pc.add_argument("--theme", default="thesis_blue",
                          choices=["thesis_blue", "corporate_blue", "modern_dark", "academic_light"],
                          help="Visual theme (default: thesis_blue)")
        p_pc.add_argument("--template", default=None, help="Path to base .pptx / .potx template")
        p_pc.set_defaults(func=cmd_pptx_create)

    # --- pptx-from-md ---
    p_pm = sub.add_parser("pptx-from-md", help="Compile Markdown slide deck ('---' delimiter) to .pptx")
    p_pm.add_argument("file", help="Path to markdown slides .md file")
    p_pm.add_argument("-o", "--output", default=None, help="Output .pptx path")
    p_pm.add_argument("--theme", default="thesis_blue",
                      choices=["thesis_blue", "corporate_blue", "modern_dark", "academic_light"],
                      help="Visual theme (default: thesis_blue)")
    p_pm.add_argument("--template", default=None, help="Path to base .pptx / .potx template")
    p_pm.set_defaults(func=cmd_pptx_from_md)

    # --- docx-to-pptx ---
    p_dtp = sub.add_parser("docx-to-pptx", help="Synthesize 16:9 PowerPoint presentation deck from Word .docx document")
    p_dtp.add_argument("file", help="Path to source Word .docx file")
    p_dtp.add_argument("-o", "--output", default=None, help="Output .pptx path")
    p_dtp.add_argument("--spec-out", default=None, help="Path to save intermediate slide_spec.json")
    p_dtp.add_argument("--theme", default="thesis_blue",
                       choices=["thesis_blue", "corporate_blue", "modern_dark", "academic_light"],
                       help="Visual theme (default: thesis_blue)")
    p_dtp.add_argument("--template", default=None, help="Path to base .pptx / .potx template")
    p_dtp.add_argument("--scope", default="auto",
                       choices=["auto", "executive", "standard", "comprehensive"],
                       help="Target presentation deck scope (default: auto)")
    p_dtp.set_defaults(func=cmd_docx_to_pptx)

    # --- pdf-to-pptx ---
    p_ptp = sub.add_parser("pdf-to-pptx", help="Synthesize 16:9 PowerPoint presentation deck directly from PDF document")
    p_ptp.add_argument("file", help="Path to source PDF file")
    p_ptp.add_argument("-o", "--output", default=None, help="Output .pptx path")
    p_ptp.add_argument("--spec-out", default=None, help="Path to save intermediate slide_spec.json")
    p_ptp.add_argument("--pages", default=None, help="Page range to extract, e.g. '1-10' or '1,3,5'")
    p_ptp.add_argument("--theme", default="thesis_blue",
                       choices=["thesis_blue", "corporate_blue", "modern_dark", "academic_light"],
                       help="Visual theme (default: thesis_blue)")
    p_ptp.add_argument("--template", default=None, help="Path to base .pptx / .potx template")
    p_ptp.add_argument("--scope", default="auto",
                       choices=["auto", "executive", "standard", "comprehensive"],
                       help="Target presentation deck scope (default: auto)")
    p_ptp.set_defaults(func=cmd_pdf_to_pptx)


    # --- pptx-insert-diagram ---
    p_pid = sub.add_parser("pptx-insert-diagram", help="Insert technical diagram image into a PowerPoint slide")
    p_pid.add_argument("file", help="Path to .pptx file")
    p_pid.add_argument("image", help="Path to diagram image file (.png/.jpg)")
    p_pid.add_argument("--slide", type=int, default=None, help="Slide number (1-based); appends new slide if omitted")
    p_pid.add_argument("--title", default=None, help="Slide title")
    p_pid.add_argument("--caption", default=None, help="Figure caption underneath diagram")
    p_pid.add_argument("-o", "--output", default=None, help="Output .pptx path (default: in-place safe save)")
    p_pid.add_argument("--theme", default="corporate_blue", help="Visual theme for newly created slide")
    p_pid.set_defaults(func=cmd_pptx_insert_diagram)

    # --- pptx-inspect ---
    p_pi = sub.add_parser("pptx-inspect", help="Extract PowerPoint structure, slides, text and tables into JSON AST")
    p_pi.add_argument("file", help="Path to .pptx file")
    p_pi.add_argument("-o", "--output", default=None, help="Output JSON path (prints to stdout if omitted)")
    p_pi.set_defaults(func=cmd_pptx_inspect)

    # --- pptx-preview ---
    p_pp = sub.add_parser("pptx-preview", help="Export PowerPoint slides as high-res PNG previews for QA")
    p_pp.add_argument("file", help="Path to .pptx presentation file")
    p_pp.add_argument("-o", "--output-dir", default=None, help="Directory to save preview PNGs (default: <dir>/preview_slides)")
    p_pp.add_argument("--slides", default="all", help="Comma-separated slide indices, e.g. '1,5,11,15', or 'all' (default: all)")
    p_pp.add_argument("--dpi", type=int, default=150, help="Image resolution DPI (default: 150)")
    p_pp.set_defaults(func=cmd_pptx_preview)

    # --- felo-generate ---
    p_fg = sub.add_parser("felo-generate", help="Generate AI presentation via Felo Open Platform cloud service")
    p_fg.add_argument("query", help="Presentation prompt / topic")
    p_fg.add_argument("--file", default=None, help="Optional context file or image to upload")
    p_fg.add_argument("--theme", default=None, help="Felo PPT theme ID")
    p_fg.add_argument("--task-id", default=None, help="Resume polling an existing task")
    p_fg.set_defaults(func=cmd_felo_generate)

    # --- doctor ---
    p_doc = sub.add_parser("doctor", help="Run Zero-Setup Environment Doctor diagnostic suite")
    p_doc.add_argument("--json", action="store_true", help="Output machine-readable JSON format")
    p_doc.set_defaults(func=cmd_doctor)

    # --- validate-project ---
    p_val = sub.add_parser(
        "validate-project",
        help="Run unified project validation across Python static/layer checks, env_doctor, version/docs sync, frontend build, pytest, and optional E2E",
    )
    p_val.add_argument("--quick", action="store_true", help="Fast check: skip vite build, pytest, and E2E")
    p_val.add_argument("--e2e", action="store_true", help="Include Playwright browser E2E suite")
    p_val.add_argument("--fail-fast", action="store_true", help="Stop immediately on first failing gate")
    p_val.add_argument("--strict-env", action="store_true", help="Treat env_doctor degraded warnings as FAIL")
    p_val.add_argument("--gate", action="append", default=None, help="Run specific gate(s) only (comma-separated or repeatable)")
    p_val.add_argument("--timeout", type=int, default=300, help="Per-gate timeout in seconds (default: 300)")
    p_val.add_argument("--json", action="store_true", help="Output machine-readable JSON report")
    p_val.set_defaults(func=cmd_validate_project)

    # --- docx-apply-preset ---
    p_dap = sub.add_parser("docx-apply-preset", help="Apply document preset (nd30, academic_thesis, corporate_report) to DOCX")
    p_dap.add_argument("file", help="Path to .docx file")
    p_dap.add_argument("--preset", default="nd30", help="Preset name (default: nd30)")
    p_dap.add_argument("--add-header", action="store_true", help="Insert administrative 2-column header (ND30)")
    p_dap.add_argument("--agency-parent", default="BỘ THÔNG TIN VÀ TRUYỀN THÔNG", help="Parent agency name")
    p_dap.add_argument("--agency-name", default="CỤC CÔNG NGHỆ THÔNG TIN", help="Agency name")
    p_dap.add_argument("--doc-no", default="Số: 01/QĐ-CNTT", help="Document number")
    p_dap.add_argument("--date", default="Hà Nội, ngày 18 tháng 10 năm 2026", help="Date & location string")
    p_dap.add_argument("-o", "--output", default=None, help="Output .docx path")
    p_dap.set_defaults(func=cmd_docx_apply_preset)

    # --- docx-sanitize-vietnamese ---
    p_dsv = sub.add_parser("docx-sanitize-vietnamese", help="Sanitize Vietnamese typography (Unicode NFC, punctuation spacing, En-dash) in DOCX")
    p_dsv.add_argument("file", help="Path to .docx file")
    p_dsv.add_argument("-o", "--output", default=None, help="Output .docx path")
    p_dsv.set_defaults(func=cmd_docx_sanitize_vietnamese)

    # --- pdf-tools (Everyday & Pro Toolkit) ---
    p_pdft = sub.add_parser("pdf-tools", help="PDF Pro & Everyday Toolkit: merge, split, rotate, watermark, compress, redact, protect, normalize-a4, giap-lai, extract-tables, images-to-pdf, export-images-zip, sign, flatten, reorganize")
    p_pdft.add_argument("action", choices=["merge", "split", "rotate", "clean", "watermark", "compress", "redact", "protect", "normalize-a4", "giap-lai", "extract-tables", "images-to-pdf", "export-images-zip", "sign", "flatten", "reorganize"], help="Action to perform")
    p_pdft.add_argument("-i", "--input", default=None, help="Input PDF file path")
    p_pdft.add_argument("--inputs", nargs="+", default=[], help="Multiple input PDF/image paths (for merge or images-to-pdf)")
    p_pdft.add_argument("-o", "--output", default=None, help="Output PDF path, Excel path, ZIP path, or directory")
    p_pdft.add_argument("--ranges", default=None, help="Page ranges for split (e.g. '1-3, 4-5')")
    p_pdft.add_argument("--angle", type=int, default=90, help="Rotation angle in degrees (90, 180, 270)")
    p_pdft.add_argument("--text", default="BẢN QUYỀN", help="Watermark text")
    p_pdft.add_argument("--opacity", type=float, default=0.25, help="Watermark opacity (0.0 - 1.0)")
    p_pdft.add_argument("--remove-blank", action="store_true", help="Remove blank pages when rotating or cleaning")
    p_pdft.add_argument("--patterns", default="cccd,phone,email", help="Comma-separated sensitive patterns for redaction (e.g. 'cccd,phone,email,bank_card,salary')")
    p_pdft.add_argument("--terms", default=None, help="Comma-separated custom keywords to redact")
    p_pdft.add_argument("--user-pwd", default=None, help="User password required to open protected PDF")
    p_pdft.add_argument("--owner-pwd", default=None, help="Owner password to manage protected PDF permissions")
    p_pdft.add_argument("--no-print", action="store_true", help="Disallow printing for protected PDF")
    p_pdft.add_argument("--allow-copy", action="store_true", help="Allow text copying for protected PDF")
    p_pdft.add_argument("--allow-modify", action="store_true", help="Allow modifications for protected PDF")
    p_pdft.add_argument("--orientation", default="auto", choices=["auto", "portrait", "landscape"], help="Orientation for A4 normalization / images-to-pdf")
    p_pdft.add_argument("--page-size", default="A4", help="Page size for images-to-pdf (default: A4)")
    p_pdft.add_argument("--margin", type=float, default=36.0, help="Margin padding in points for images-to-pdf (default: 36)")
    p_pdft.add_argument("--bates-prefix", default=None, help="Prefix for Bates Numbering (e.g. 'HD-2026')")
    p_pdft.add_argument("--stamp", default=None, help="Path to stamp or signature image")
    p_pdft.add_argument("--signature", default=None, help="Alias for --stamp")
    p_pdft.add_argument("--side", default="right", choices=["right", "left"], help="Side for Giáp Lai stamp (right or left)")
    p_pdft.add_argument("--page", type=int, default=1, help="Target page number (1-based) for sign/stamp")
    p_pdft.add_argument("--x-pct", type=float, default=0.65, help="X coordinate percentage (0.0 to 1.0)")
    p_pdft.add_argument("--y-pct", type=float, default=0.75, help="Y coordinate percentage (0.0 to 1.0)")
    p_pdft.add_argument("--w-pct", type=float, default=0.25, help="Width percentage (0.0 to 1.0)")
    p_pdft.add_argument("--h-pct", type=float, default=0.15, help="Height percentage (0.0 to 1.0)")
    p_pdft.add_argument("--strict", action="store_true", help="Strict raster flattening (render pages to static images)")
    p_pdft.add_argument("--dpi", type=int, default=300, help="Image export DPI (default: 300)")
    p_pdft.add_argument("--format", default="png", choices=["png", "jpg", "jpeg"], help="Image export format")
    p_pdft.add_argument("--plan", default=None, help="Reorganization plan string (e.g. '1,3,blank,2' or JSON)")
    p_pdft.set_defaults(func=cmd_pdf_tools)

    # --- docx-mail-merge (v4.0) ---
    p_mm = sub.add_parser("docx-mail-merge", help="Batch Mail Merge Studio: Word template + Excel/JSON dataset ➔ batch DOCX / ZIP")
    p_mm.add_argument("template", help="Path to Word .docx template with {{Token}} fields")
    p_mm.add_argument("-d", "--data", default=None, help="Path to data source (.xlsx or .json)")
    p_mm.add_argument("-o", "--output", default=None, help="Output directory path (default: ./mail_merge_output)")
    p_mm.add_argument("--pattern", default=None, help="Filename pattern, e.g. 'HDLD_{{MaNV}}_{{HoTen}}.docx'")
    p_mm.add_argument("--zip", default=None, help="Optional ZIP bundle output path, e.g. 'contracts.zip'")
    p_mm.add_argument("--inspect", action="store_true", help="Inspect and list all {{Tokens}} in template without merging")
    p_mm.set_defaults(func=cmd_docx_mail_merge)


    # --- ocr-scan (v4.0) ---
    p_ocr = sub.add_parser("ocr-scan", help="Vietnamese OCR Pipeline: extract text & tables from scanned PDFs/images (ERR_CONV_005)")
    p_ocr.add_argument("file", help="Path to scanned PDF or image file (.png, .jpg, etc.)")
    p_ocr.add_argument("-o", "--output", default=None, help="Output path (.md, .txt, or .docx)")
    p_ocr.add_argument("--lang", default="vie+eng", help="OCR languages (default: vie+eng)")
    p_ocr.add_argument("--no-red-stamp", action="store_true", help="Disable HSV red-stamp filter")
    p_ocr.add_argument("--no-deskew", action="store_true", help="Disable automatic deskewing")
    p_ocr.set_defaults(func=cmd_ocr_scan)

    # --- image-enhance (Perspective Flatten & Optical Deblur) ---
    p_img = sub.add_parser("image-enhance", help="Flatten 4-corner perspective, optically deblur (Richardson-Lucy), and upscale photos/scans")
    p_img.add_argument("file", help="Path to source image (.png, .jpg, .webp, .tiff) or .pdf")
    p_img.add_argument("-o", "--output", default=None, help="Output image path")
    p_img.add_argument("--mode", choices=["natural", "document", "cloud_hybrid"], default="natural", help="Enhancement mode (default: natural)")
    p_img.add_argument("--scale", type=int, choices=[1, 2, 4], default=2, help="Upscale factor (default: 2)")
    p_img.add_argument("--no-auto-crop", action="store_true", help="Keep original full framing without 4-corner perspective flatten")
    p_img.add_argument("--no-grain", action="store_true", help="Disable subtle micro-grain finish in natural mode")
    p_img.add_argument("--filter-red-stamp", action="store_true", help="Neutralize red ink stamps in document mode")
    p_img.add_argument("--deblur", type=float, default=0.55, help="Optical deblurring strength [0.0-1.0] (default: 0.55)")
    p_img.add_argument("--format", choices=["png", "jpg"], default="png", help="Output format (default: png)")
    p_img.add_argument("--json", action="store_true", help="Print JSON metadata")
    p_img.set_defaults(func=cmd_image_enhance)

    # --- qa-audit (v4.0) ---
    p_qa = sub.add_parser("qa-audit", help="Run Enterprise Unified QA Diagnostic (DOCX, XLSX, PPTX, Draw.io, Scans)")
    p_qa.add_argument("--xlsx", default=None, help="Path to Excel workbook (.xlsx)")
    p_qa.add_argument("--docx", default=None, help="Path to Word document (.docx)")
    p_qa.add_argument("--pptx", default=None, help="Path to PowerPoint presentation (.pptx)")
    p_qa.add_argument("--diagram", default=None, help="Path to Draw.io / vector diagram (.drawio, .xml, .png)")
    p_qa.add_argument("--all", default=None, help="Directory containing documents to recursively scan")
    p_qa.add_argument("--mode", choices=["diagnose", "audit-fix"], default="diagnose",
                      help="Operation mode: 'diagnose' (read-only audit) or 'audit-fix' (safe repair)")
    p_qa.add_argument("--in-place", action="store_true",
                      help="Allow in-place repair (creates a .bak file before modifying)")
    p_qa.add_argument("--format", choices=["terminal", "json", "sarif"], default="terminal",
                      help="Output report format")
    p_qa.add_argument("-o", "--output", default=None, help="Optional output file path for the report/log")
    p_qa.add_argument("--security", action="store_true", help="Enable Gate 13: Enterprise Document Security & PII Audit (Cloudflare Harness)")
    p_qa.add_argument("--sanitize", action="store_true", help="Sanitize detected security threats and PII")
    p_qa.set_defaults(func=cmd_qa_audit)

    # --- doc-security (Cloudflare Harness Document Security & Sanitizer) ---
    p_sec = sub.add_parser("doc-security", help="Audit & sanitize document security threats, DDE/formulas, and PII (Cloudflare Harness)")
    p_sec.add_argument("file", help="Path to document to audit (.docx, .xlsx, .pptx, .pdf, .csv, .drawio)")
    p_sec.add_argument("--sanitize", action="store_true", help="Sanitize and defuse detected security threats")
    p_sec.add_argument("-o", "--output", default=None, help="Output path for sanitized file or JSON report")
    p_sec.add_argument("--format", choices=["terminal", "json"], default="terminal", help="Report format")
    p_sec.set_defaults(func=cmd_doc_security)

    # --- convert (Unified Converter Dispatcher) ---
    p_conv = sub.add_parser("convert", help="Universal multi-format document conversion (PDF ↔ DOCX ↔ MD ↔ PPTX ↔ XLSX)")
    p_conv.add_argument("input", help="Source file path (.pdf, .docx, .md)")
    p_conv.add_argument("-o", "--output", default=None, help="Output file path (.docx, .pdf, .md, .pptx, .xlsx)")
    p_conv.add_argument("-t", "--target", choices=["docx", "pdf", "md", "pptx", "xlsx"], default=None, help="Target format extension")
    p_conv.add_argument("--style", default=None, help="Path to style YAML stylesheet (for Markdown/HTML conversions)")
    p_conv.add_argument("--pages", default=None, help="Page range (e.g. '1-5, 8')")
    p_conv.add_argument("--scope", choices=["auto", "executive", "standard", "comprehensive"], default="auto", help="Presentation deck scope (for PPTX target)")
    p_conv.set_defaults(func=cmd_convert)

    # --- md-toc (Interactive Markdown Table of Contents) ---
    p_toc = sub.add_parser("md-toc", help="Generate or update interactive Table of Contents for Markdown (.md) documents")
    p_toc.add_argument("file", help="Path to Markdown (.md) file")
    p_toc.add_argument("--max-level", type=int, default=3, help="Maximum heading level (default: 3)")
    p_toc.add_argument("--min-level", type=int, default=2, help="Minimum heading level (default: 2)")
    p_toc.add_argument("--in-place", action="store_true", help="Update TOC directly in the file")
    p_toc.add_argument("--check", action="store_true", help="Print generated TOC preview without modifying file")
    p_toc.add_argument("-o", "--output", default=None, help="Save TOC to separate file")
    p_toc.set_defaults(func=cmd_md_toc)

    # --- xlsx-set (Atomic Excel Cell Update) ---
    p_xs = sub.add_parser("xlsx-set", help="Atomic Excel tool: set cell value or formula with merged-cell protection")
    p_xs.add_argument("file", help="Path to .xlsx file")
    p_xs.add_argument("--sheet", default=None, help="Worksheet name (default: active sheet)")
    p_xs.add_argument("--cell", required=True, help="Cell coordinate, e.g. 'A1', 'C7'")
    p_xs.add_argument("--value", default=None, help="Cell value to set")
    p_xs.add_argument("--formula", default=None, help="Excel formula string (e.g. '=SUM(C2:C6)')")
    p_xs.add_argument("-o", "--output", default=None, help="Output .xlsx path (default: in-place safe save)")
    p_xs.set_defaults(func=cmd_xlsx_set)

    # --- xlsx-insert-rows (Atomic Excel Row Expansion) ---
    p_xi = sub.add_parser("xlsx-insert-rows", help="Atomic Excel tool: insert blank or prototype-cloned rows with formula shifting")
    p_xi.add_argument("file", help="Path to .xlsx file")
    p_xi.add_argument("--sheet", default=None, help="Worksheet name (default: active sheet)")
    p_xi.add_argument("--start-row", type=int, required=True, help="Start row index (1-based)")
    p_xi.add_argument("--count", type=int, default=1, help="Number of rows to insert (default: 1)")
    p_xi.add_argument("--proto", type=int, default=None, help="Prototype row index to clone styles/formulas from")
    p_xi.add_argument("--no-shift-formulas", action="store_true", help="Disable automatic formula range shifting")
    p_xi.add_argument("-o", "--output", default=None, help="Output .xlsx path (default: in-place safe save)")
    p_xi.set_defaults(func=cmd_xlsx_insert_rows)

    # --- docx-tokens (Atomic Word Placeholders Inspection) ---
    p_dtk = sub.add_parser("docx-tokens", help="Atomic Word tool: inspect template placeholders and variables")
    p_dtk.add_argument("template", help="Path to .docx template file")
    p_dtk.add_argument("--json", action="store_true", help="Output machine-readable JSON format")
    p_dtk.set_defaults(func=cmd_docx_tokens)

    # --- docx-replace (Atomic Word Text Replacement) ---
    p_drp = sub.add_parser("docx-replace", help="Atomic Word tool: replace text tokens preserving run styles")
    p_drp.add_argument("file", help="Path to .docx file")
    p_drp.add_argument("--data", required=True, help="Path to JSON file or raw JSON string with token replacements")
    p_drp.add_argument("-o", "--output", default=None, help="Output .docx path (default: in-place safe save)")
    p_drp.set_defaults(func=cmd_docx_replace)

    # --- xlsx-formulas (Excel Formula Playbook & Cheat Sheet) ---
    p_xf = sub.add_parser("xlsx-formulas", help="Browse, filter, and export the Excel Formula Playbook & Cheat Sheet")
    p_xf.add_argument("--category", choices=["all", "lookup", "aggregation", "text", "logic", "dynamic", "financial"], default="all", help="Filter by formula category")
    p_xf.add_argument("--search", default=None, help="Search by function name, keywords, or use cases")
    p_xf.add_argument("--export", default=None, help="Export dual-sheet cheat sheet Excel file (.xlsx)")
    p_xf.add_argument("--json", action="store_true", help="Output machine-readable JSON")
    p_xf.set_defaults(func=cmd_xlsx_formulas)

    from cli.v46_commands import register_v46_subcommands
    register_v46_subcommands(sub, p_pdft, p_sec, cmd_pdf_tools, cmd_doc_security)

    from cli.print_commands import register_print_subcommands
    register_print_subcommands(sub)

    from cli.maintenance_commands import register_maintenance_subcommands
    register_maintenance_subcommands(sub)

    from cli.office_power_commands import register_office_power_subcommands
    register_office_power_subcommands(sub)

    return parser


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


def main_spec_render() -> int:
    parser = argparse.ArgumentParser(description="Render Precision Technical Diagram from spec JSON to PNG")
    parser.add_argument("spec", help="Path to diagram spec JSON file")
    parser.add_argument("-o", "--output", default=None, help="Output PNG path")
    parser.add_argument("--scale", type=float, default=3.0, help="Resolution scale factor (default: 3.0)")
    args = parser.parse_args()
    return cmd_spec_render(args)


if __name__ == "__main__":
    sys.exit(main())

__all__ = ['cmd_docx_read', 'cmd_docx_write', 'cmd_docx_inject', 'cmd_docx_patch', 'cmd_docx_page_numbers', 'cmd_docx_caption_fix', 'cmd_docx_sanitize_icons', 'cmd_docx_sanitize_vietnamese', 'cmd_docx_apply_preset', 'cmd_docx_mail_merge', 'cmd_docx_diff', 'cmd_docx_translate', 'cmd_docx_tokens', 'cmd_docx_replace', 'cmd_xlsx_read', 'cmd_xlsx_write', 'cmd_xlsx_mutate', 'cmd_xlsx_validate', 'cmd_xlsx_set', 'cmd_xlsx_insert_rows', 'cmd_xlsx_formulas', 'cmd_qa_audit', 'cmd_doc_security', 'cmd_pdf_tools', 'cmd_ocr_scan', 'cmd_image_enhance', 'cmd_md_toc', 'cmd_convert', 'cmd_doctor', 'cmd_validate_project', 'cmd_mermaid_render', 'cmd_plantuml_render', 'cmd_diagram_render', 'cmd_spec_render', 'cmd_diagram_editor', 'cmd_pptx_create', 'cmd_pptx_from_md', 'cmd_docx_to_pptx', 'cmd_pdf_to_pptx', 'cmd_pptx_insert_diagram', 'cmd_pptx_inspect', 'cmd_pptx_preview', 'cmd_felo_generate', '_flatten_body', 'build_parser', 'main', 'main_spec_render']
