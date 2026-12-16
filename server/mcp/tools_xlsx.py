# -*- coding: utf-8 -*-
"""server.mcp.tools_xlsx — MCP v2 Domain Tool Group (21 tools)."""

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

def execute_xlsx_evaluate_formulas(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.formula_evaluator import ASTFormulaEvaluator, patch_workbook_xml_cached_values
    import openpyxl

    src = os.path.abspath(args["file_path"])
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Excel workbook not found: {src}")

    out_path = os.path.abspath(args["output_path"]) if args.get("output_path") else src
    if out_path != src:
        import shutil
        shutil.copy2(src, out_path)

    wb = openpyxl.load_workbook(out_path, data_only=False)
    try:
        evaluator = ASTFormulaEvaluator(wb)
        eval_map = evaluator.evaluate_workbook()
    finally:
        wb.close()
    total_formulas = sum(len(sheet_vals) for sheet_vals in eval_map.values())
    populated = patch_workbook_xml_cached_values(out_path, eval_map, out_path)
    return {
        "success": True,
        "output_path": out_path,
        "formulas_evaluated": total_formulas,
        "xml_cached_values_injected": populated,
        "sheets": eval_map,
    }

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
        pivot_mode=args.get("pivot_mode", "formula"),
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
        left_sheet=args.get("left_sheet"),
        right_sheet=args.get("right_sheet"),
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
    if act == "init_month":
        import datetime

        today = datetime.date.today()
        return tracker.init_monthly_tracking(
            year=int(args.get("year") or today.year),
            month=int(args.get("month") or today.month),
            force=bool(args.get("force", False)),
        )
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
            task_id=args.get("task_id"),
        )
    if act == "task_add":
        return tracker.add_task(
            module=str(args.get("module", "HRM")),
            feature_code=str(args.get("feature_code") or args.get("code") or ""),
            work_type=str(args.get("work_type") or "Nghiên cứu / FSD"),
            name=str(args.get("name", "")),
            deadline=args.get("deadline"),
            notes=str(args.get("notes", "")),
            task_id=args.get("task_id"),
        )
    if act == "task_list":
        return {
            "ok": True,
            "tasks": tracker.list_tasks(
                module_filter=args.get("module"),
                status_filter=args.get("status"),
            ),
        }
    if act == "log_daily":
        return tracker.log_daily_task(
            date_str=str(args.get("date_str") or ""),
            task_id=str(args.get("task_id") or ""),
            status=str(args.get("status") or "Đang thực hiện"),
            notes=str(args.get("notes", "")),
            module=str(args.get("module") or ""),
            feature_code=str(args.get("feature_code") or ""),
            name=str(args.get("name") or ""),
            work_type=str(args.get("work_type") or ""),
        )
    if act == "issue_add":
        return tracker.add_issue(
            task_id=str(args.get("task_id") or ""),
            description=str(args.get("description") or args.get("rules") or ""),
            feature_code=str(args.get("feature_code") or ""),
            issue_type=str(args.get("issue_type") or "Bug QA"),
            severity=str(args.get("severity") or "Medium"),
            found_date=args.get("date_str"),
            status=str(args.get("status") or "Mở"),
            notes=str(args.get("notes", "")),
            issue_id=args.get("issue_id"),
        )
    if act == "issue_update":
        return tracker.update_issue(
            issue_id=str(args.get("issue_id") or ""),
            status=args.get("status"),
            severity=args.get("severity"),
            notes=args.get("notes"),
        )
    if act == "issue_list":
        return {
            "ok": True,
            "issues": tracker.list_issues(
                task_id_filter=args.get("task_id"),
                severity_filter=args.get("severity"),
                status_filter=args.get("status"),
            ),
        }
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
    if act == "list":
        return {"ok": True, "entries": tracker.list_entries(date_filter=args.get("date_str"), module_filter=args.get("module"), status_filter=args.get("status"))}
    raise ValueError(f"Unsupported xlsx_tracker_manage action: '{act}'")

def execute_xlsx_security_lock(args: Dict[str, Any]) -> Dict[str, Any]:
    from core.xlsx.advanced_formats import lock_xlsx_with_password, unlock_encrypted_xlsx

    action = str(args.get("action", "unlock")).strip().lower()
    src = os.path.abspath(args["input_path"])
    pwd = str(args["password"])
    if action == "lock":
        return lock_xlsx_with_password(src, password=pwd, output_path=args.get("output_path"))
    if action == "unlock":
        return unlock_encrypted_xlsx(src, password=pwd, output_path=args.get("output_path"))
    raise ValueError(f"Unsupported xlsx_security_lock action: '{action}'")

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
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
                "agg_func": {"type": "string", "enum": ["SUM", "COUNT", "AVERAGE", "MAX", "MIN"], "default": "SUM"},
                "chart_type": {"type": "string", "enum": ["bar", "line", "pie"], "default": "bar"},
                "pivot_mode": {"type": "string", "enum": ["formula", "native"], "default": "formula"},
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
                "left_sheet": {"type": "string"},
                "right_sheet": {"type": "string"},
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
        "description": "Full CRUD management for Office Work Tracker v1 & v2 (FSD_Mockup_Log, Master_Tasks, Issue_Bug_Log, Daily sheets): init, init_month, add, list, update, delete, sync_daily, inspect, task_add, task_list, log_daily, issue_add, issue_update, issue_list.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": [
                        "init",
                        "init_month",
                        "add",
                        "list",
                        "update",
                        "delete",
                        "sync_daily",
                        "inspect",
                        "task_add",
                        "task_list",
                        "log_daily",
                        "issue_add",
                        "issue_update",
                        "issue_list",
                    ],
                },
                "project_file": {"type": "string"},
                "task_file": {"type": "string"},
                "force": {"type": "boolean", "default": False},
                "year": {"type": "integer"},
                "month": {"type": "integer"},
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
                "task_id": {"type": "string"},
                "feature_code": {"type": "string"},
                "work_type": {"type": "string"},
                "deadline": {"type": "string"},
                "issue_id": {"type": "string"},
                "issue_type": {"type": "string"},
                "severity": {"type": "string"},
                "description": {"type": "string"},
                "apply_to_task_tracking": {"type": "boolean", "default": False}
            },
            "required": ["action"]
        }
    },
    {
        "name": "xlsx_security_lock",
        "description": "Unlock (decrypt) or Lock (AES open-file password encrypt) Microsoft Excel workbooks (.xlsx/.xlsm/.xls/.xlsb).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["unlock", "lock"], "default": "unlock"},
                "input_path": {"type": "string"},
                "password": {"type": "string"},
                "output_path": {"type": "string"}
            },
            "required": ["input_path", "password"]
        }
    }
]

TOOL_DISPATCHER: Dict[str, Any] = {
    "xlsx_set_cell": execute_xlsx_set_cell,
    "xlsx_set_range": execute_xlsx_set_range,
    "xlsx_insert_rows": execute_xlsx_insert_rows,
    "xlsx_find_anchor": execute_xlsx_find_anchor,
    "xlsx_formula_helper": execute_xlsx_formula_helper,
    "xlsx_to_brief_report": execute_xlsx_to_brief_report,
    "xlsx_consolidate_workbooks": execute_xlsx_consolidate_workbooks,
    "xlsx_evaluate_formulas": execute_xlsx_evaluate_formulas,
    "xlsx_power_clean": execute_xlsx_power_clean,
    "xlsx_transform_columns": execute_xlsx_transform_columns,
    "xlsx_pivot_chart": execute_xlsx_pivot_chart,
    "xlsx_xlookup_join": execute_xlsx_xlookup_join,
    "xlsx_split_by_column": execute_xlsx_split_by_column,
    "xlsx_diff_visual": execute_xlsx_diff_visual,
    "xlsx_unmerge_and_fill": execute_xlsx_unmerge_and_fill,
    "xlsx_unpivot": execute_xlsx_unpivot,
    "xlsx_reconcile_key": execute_xlsx_reconcile_key,
    "xlsx_vn_enrich_and_sheets": execute_xlsx_vn_enrich_and_sheets,
    "xlsx_finalize_cleanup": execute_xlsx_finalize_cleanup,
    "xlsx_tracker_manage": execute_xlsx_tracker_manage,
    "xlsx_security_lock": execute_xlsx_security_lock,
}
