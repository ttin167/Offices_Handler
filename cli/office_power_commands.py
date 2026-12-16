"""
cli/office_power_commands.py — Pure Office Excel & Word Power Suite CLI Subcommands.

Exposes 11 high-frequency everyday Office IT operations:
- Excel: xlsx-power-clean, xlsx-transform-cols, xlsx-pivot-chart,
  xlsx-xlookup-join, xlsx-split-col, xlsx-diff, xlsx-track
- Word: docx-polish, docx-merge, docx-split, docx-watermark
"""

from __future__ import annotations

import argparse
import json
import sys
from typing import Any, Dict


def _print_result(res: Dict[str, Any], as_json: bool) -> int:
    if as_json:
        print(json.dumps(res, ensure_ascii=False, indent=2, default=str))
    else:
        for k, v in res.items():
            if isinstance(v, (list, dict)) and len(str(v)) > 140:
                print(f"  {k}: ({len(v)} items)")
            else:
                print(f"  {k}: {v}")
    return 0


def cmd_xlsx_power_clean(args: argparse.Namespace) -> int:
    from core.xlsx.power_tools import clean_and_standardize_workbook

    try:
        dedup = [c.strip() for c in args.dedup.split(",") if c.strip()] if args.dedup else None
        res = clean_and_standardize_workbook(
            input_path=args.file,
            output_path=args.output,
            sheet_name=args.sheet,
            dedup_columns=dedup,
            normalize_dates=not args.no_dates,
            normalize_phones_and_ids=not args.no_ids,
            trim_whitespace=not args.no_trim,
            case_mode=args.case_mode,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] xlsx-power-clean failed: {exc}", file=sys.stderr)
        return 2


def cmd_xlsx_transform_cols(args: argparse.Namespace) -> int:
    from core.xlsx.power_tools import transform_workbook_columns

    try:
        src_cols = [c.strip() for c in args.columns.split(",") if c.strip()]
        tgt_cols = [c.strip() for c in args.target_columns.split(",") if c.strip()] if args.target_columns else None
        res = transform_workbook_columns(
            input_path=args.file,
            mode=args.mode,
            source_columns=src_cols,
            output_path=args.output,
            sheet_name=args.sheet,
            delimiter=args.delimiter,
            joiner=args.delimiter,
            target_columns=tgt_cols,
            new_column_name=args.new_column,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] xlsx-transform-cols failed: {exc}", file=sys.stderr)
        return 2


def cmd_xlsx_pivot_chart(args: argparse.Namespace) -> int:
    from core.xlsx.power_tools import build_pivot_summary_and_chart

    try:
        val_cols = [c.strip() for c in args.values.split(",") if c.strip()] if args.values else None
        res = build_pivot_summary_and_chart(
            input_path=args.file,
            group_by_col=args.group_by,
            value_cols=val_cols,
            agg_func=args.agg,
            chart_type=args.chart,
            output_path=args.output,
            source_sheet=args.sheet,
            summary_sheet_name=args.summary_sheet,
            pivot_mode=getattr(args, "pivot_mode", "formula"),
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] xlsx-pivot-chart failed: {exc}", file=sys.stderr)
        return 2


def cmd_xlsx_xlookup_join(args: argparse.Namespace) -> int:
    from core.xlsx.power_tools import xlookup_join_workbooks

    try:
        ret_cols = [c.strip() for c in args.return_cols.split(",") if c.strip()]
        res = xlookup_join_workbooks(
            left_path=args.left_file,
            right_path=args.right_file,
            left_key=args.left_key,
            right_key=args.right_key or args.left_key,
            return_cols=ret_cols,
            output_path=args.output,
            left_sheet=args.left_sheet,
            right_sheet=args.right_sheet,
            not_found_value=args.not_found,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] xlsx-xlookup-join failed: {exc}", file=sys.stderr)
        return 2


def cmd_xlsx_split_col(args: argparse.Namespace) -> int:
    from core.xlsx.power_tools import split_workbook_by_column

    try:
        res = split_workbook_by_column(
            input_path=args.file,
            split_col=args.column,
            output_path=args.output,
            sheet_name=args.sheet,
            as_zip=not args.no_zip,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] xlsx-split-col failed: {exc}", file=sys.stderr)
        return 2


def cmd_xlsx_diff(args: argparse.Namespace) -> int:
    from core.xlsx.power_tools import diff_workbooks_visual

    try:
        sheets = [s.strip() for s in args.sheets.split(",") if s.strip()] if args.sheets else None
        res = diff_workbooks_visual(
            v1_path=args.v1,
            v2_path=args.v2,
            output_path=args.output,
            sheets=sheets,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] xlsx-diff failed: {exc}", file=sys.stderr)
        return 2


def cmd_xlsx_track(args: argparse.Namespace) -> int:
    from core.xlsx.tracker import OfficeWorkTracker

    try:
        tracker = OfficeWorkTracker(project_file=args.project_file, task_file=args.task_file)
        if args.action == "init":
            res = tracker.init_project_tracking(force=args.force)
        elif args.action == "init-month":
            import datetime

            today = datetime.date.today()
            year = int(args.year or today.year)
            month = int(args.month or today.month)
            res = tracker.init_monthly_tracking(year=year, month=month, force=args.force)
        elif args.action == "add":
            if not (args.module and args.code and args.name and args.rules):
                raise ValueError("add requires --module, --code, --name, --rules")
            res = tracker.add_entry(
                module=args.module,
                code=args.code,
                name=args.name,
                change_type=args.change_type,
                rules=args.rules,
                ui=args.ui or "",
                status=args.status,
                notes=args.notes or "",
                date_str=args.date,
                task_id=args.task_id,
            )
        elif args.action == "task-add":
            if not (args.module and args.feature_code and args.name):
                raise ValueError("task-add requires --module, --feature-code, --name")
            res = tracker.add_task(
                module=args.module,
                feature_code=args.feature_code,
                work_type=args.work_type or "Nghiên cứu / FSD",
                name=args.name,
                deadline=args.deadline,
                notes=args.notes or "",
                task_id=args.task_id,
            )
        elif args.action == "task-list":
            res = {
                "ok": True,
                "tasks": tracker.list_tasks(
                    module_filter=args.module,
                    status_filter=args.status_filter,
                ),
            }
        elif args.action == "log-daily":
            if not (args.date and (args.task_id or args.name) and args.status):
                raise ValueError("log-daily requires --date, --status, and either --task-id or --name")
            res = tracker.log_daily_task(
                date_str=args.date,
                task_id=args.task_id or "",
                status=args.status,
                notes=args.notes or "",
                module=args.module or "",
                feature_code=args.feature_code or args.code or "",
                name=args.name or "",
                work_type=args.work_type or "",
            )
        elif args.action == "issue-add":
            if not (args.task_id and args.description):
                raise ValueError("issue-add requires --task-id, --description")
            res = tracker.add_issue(
                task_id=args.task_id,
                description=args.description,
                feature_code=args.feature_code or "",
                issue_type=args.issue_type or "Bug QA",
                severity=args.severity or "Medium",
                found_date=args.date,
                status=args.issue_status or "Mở",
                notes=args.notes or "",
                issue_id=args.issue_id,
            )
        elif args.action == "issue-update":
            if not args.issue_id:
                raise ValueError("issue-update requires --issue-id")
            res = tracker.update_issue(
                issue_id=args.issue_id,
                status=args.issue_status,
                severity=args.severity,
                notes=args.notes if args.notes else None,
            )
        elif args.action == "issue-list":
            res = {
                "ok": True,
                "issues": tracker.list_issues(
                    task_id_filter=args.task_id,
                    severity_filter=args.severity,
                    status_filter=args.issue_status,
                ),
            }
        elif args.action == "sync-daily":
            res = tracker.sync_daily_report(date_str=args.date, apply_to_task_tracking=args.apply)
        elif args.action == "update":
            res = tracker.update_entry(
                row=args.row,
                code=args.code,
                module=args.module,
                new_code=args.new_code,
                name=args.name,
                change_type=args.change_type if args.change_type != "Tạo mới" else None,
                rules=args.rules,
                ui=args.ui if args.ui else None,
                status=args.status if args.status else None,
                notes=args.notes if args.notes else None,
                date_str=args.date,
            )
        elif args.action == "delete":
            res = tracker.delete_entry(row=args.row, code=args.code)
        elif args.action == "inspect":
            res = tracker.inspect_workbooks()
        else:
            res = {"ok": True, "entries": tracker.list_entries(date_filter=args.date, module_filter=args.module)}
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] xlsx-track failed: {exc}", file=sys.stderr)
        return 2


def cmd_docx_polish(args: argparse.Namespace) -> int:
    from core.docx.toolkit import polish_docx_document

    try:
        hide_first = None
        if getattr(args, "hide_first_page_number", False):
            hide_first = True
        elif getattr(args, "show_first_page_number", False):
            hide_first = False
        res = polish_docx_document(
            input_path=args.file,
            output_path=args.output,
            preset=args.preset,
            add_page_numbers=not args.no_page_numbers,
            sanitize_typography=not args.no_typo,
            fix_tables=not args.no_fix_tables,
            writing_style=getattr(args, "writing_style", None),
            writing_style_mode=getattr(args, "writing_style_mode", "safe"),
            hide_first_page_number=hide_first,
            clean_revisions_comments=bool(getattr(args, "clean_revisions", False)),
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] docx-polish failed: {exc}", file=sys.stderr)
        return 2


def cmd_docx_style(args: argparse.Namespace) -> int:
    from core.writing_style import (
        analyze_docx_writing_style,
        analyze_writing_style,
        apply_writing_style_to_docx,
        get_phrase_templates,
        list_writing_styles,
        rewrite_with_style,
    )

    try:
        action = args.action
        if action == "list":
            return _print_result({"styles": list_writing_styles()}, args.json)
        if action == "templates":
            res = get_phrase_templates(style_id=args.style, doc_type=args.doc_type)
            return _print_result(res, args.json)

        if args.file:
            if args.file.lower().endswith(".docx"):
                if action == "analyze":
                    res = analyze_docx_writing_style(args.file, style_id=args.style)
                else:
                    res = apply_writing_style_to_docx(
                        input_path=args.file,
                        output_path=args.output,
                        style_id=args.style,
                        mode=args.mode,
                        preserve_quotes=not args.no_preserve_quotes,
                    )
                return _print_result(res, args.json)
            with open(args.file, "r", encoding="utf-8", errors="replace") as f:
                src_text = f.read()
        else:
            src_text = args.text or ""

        if not src_text.strip():
            raise ValueError("Provide --text or --file for writing-style analysis/refinement.")

        if action == "analyze":
            res = analyze_writing_style(src_text, style_id=args.style).to_dict()
            return _print_result(res, args.json)

        res_obj = rewrite_with_style(
            text=src_text,
            style_id=args.style,
            mode=args.mode,
            use_ai=args.ai,
            document_type=args.doc_type,
            preserve_quotes=not args.no_preserve_quotes,
        )
        res = res_obj.to_dict()
        if args.output and res_obj.refined_text:
            with open(args.output, "w", encoding="utf-8") as f:
                f.write(res_obj.refined_text)
            res["output_path"] = args.output
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] docx-style failed: {exc}", file=sys.stderr)
        return 2


def cmd_docx_merge(args: argparse.Namespace) -> int:
    from core.docx.toolkit import merge_docx_files

    try:
        res = merge_docx_files(
            input_paths=args.files,
            output_path=args.output,
            add_page_breaks=not args.no_page_breaks,
            normalize_page_numbers=not args.no_page_numbers,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] docx-merge failed: {exc}", file=sys.stderr)
        return 2


def cmd_docx_split(args: argparse.Namespace) -> int:
    from core.docx.toolkit import split_docx_by_heading

    try:
        res = split_docx_by_heading(
            input_path=args.file,
            output_path=args.output,
            heading_level=args.heading_level,
            as_zip=not args.no_zip,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] docx-split failed: {exc}", file=sys.stderr)
        return 2


def cmd_docx_watermark(args: argparse.Namespace) -> int:
    from core.docx.toolkit import apply_docx_watermark_and_hf

    try:
        res = apply_docx_watermark_and_hf(
            input_path=args.file,
            output_path=args.output,
            watermark_text=args.text,
            header_text=args.header,
            footer_text=args.footer,
            add_page_numbers=not args.no_page_numbers,
        )
        return _print_result(res, args.json)
    except Exception as exc:
        print(f"[ERROR] docx-watermark failed: {exc}", file=sys.stderr)
        return 2


def register_office_power_subcommands(sub: argparse._SubParsersAction) -> None:
    """Register Pure Office Excel & Word Power Suite subcommands."""
    p_clean = sub.add_parser("xlsx-power-clean", help="Clean spaces, standardize VN dates, protect phones/IDs '@', dedup rows")
    p_clean.add_argument("file", help="Input Excel .xlsx file")
    p_clean.add_argument("-o", "--output", default=None)
    p_clean.add_argument("--sheet", default=None)
    p_clean.add_argument("--dedup", default=None, help="Comma-separated columns for dedup, or '*'")
    p_clean.add_argument("--case-mode", default="preserve", choices=["preserve", "vn_name", "upper", "lower"])
    p_clean.add_argument("--no-dates", action="store_true")
    p_clean.add_argument("--no-ids", action="store_true")
    p_clean.add_argument("--no-trim", action="store_true")
    p_clean.add_argument("--json", action="store_true")
    p_clean.set_defaults(func=cmd_xlsx_power_clean)

    p_tr = sub.add_parser("xlsx-transform-cols", help="Split VN full names, split by delimiter, or merge Excel columns")
    p_tr.add_argument("file")
    p_tr.add_argument("--mode", required=True, choices=["split_vn_fullname", "split_delimiter", "merge_columns"])
    p_tr.add_argument("--columns", required=True, help="Comma-separated source column names/letters")
    p_tr.add_argument("--delimiter", default=" ")
    p_tr.add_argument("--target-columns", default=None)
    p_tr.add_argument("--new-column", default=None)
    p_tr.add_argument("--sheet", default=None)
    p_tr.add_argument("-o", "--output", default=None)
    p_tr.add_argument("--json", action="store_true")
    p_tr.set_defaults(func=cmd_xlsx_transform_cols)

    p_piv = sub.add_parser("xlsx-pivot-chart", help="Create live formula Pivot_Summary sheet + embedded native chart or Native PivotTable")
    p_piv.add_argument("file")
    p_piv.add_argument("--group-by", required=True)
    p_piv.add_argument("--values", default=None)
    p_piv.add_argument("--agg", default="SUM", choices=["SUM", "COUNT", "AVERAGE", "MAX", "MIN"])
    p_piv.add_argument("--chart", default="bar", choices=["bar", "line", "pie"])
    p_piv.add_argument("--pivot-mode", default="formula", choices=["formula", "native"])
    p_piv.add_argument("--sheet", default=None)
    p_piv.add_argument("--summary-sheet", default="Pivot_Summary")
    p_piv.add_argument("-o", "--output", default=None)
    p_piv.add_argument("--json", action="store_true")
    p_piv.set_defaults(func=cmd_xlsx_pivot_chart)

    p_xlk = sub.add_parser("xlsx-xlookup-join", help="No-code XLOOKUP join between sheets or workbooks")
    p_xlk.add_argument("left_file")
    p_xlk.add_argument("--right-file", default=None)
    p_xlk.add_argument("--left-key", required=True)
    p_xlk.add_argument("--right-key", default=None)
    p_xlk.add_argument("--return-cols", required=True)
    p_xlk.add_argument("--left-sheet", default=None)
    p_xlk.add_argument("--right-sheet", default=None)
    p_xlk.add_argument("--not-found", default="N/A")
    p_xlk.add_argument("-o", "--output", default=None)
    p_xlk.add_argument("--json", action="store_true")
    p_xlk.set_defaults(func=cmd_xlsx_xlookup_join)

    p_spl = sub.add_parser("xlsx-split-col", help="Split Excel workbook by unique column values into separate files / ZIP")
    p_spl.add_argument("file")
    p_spl.add_argument("--column", required=True)
    p_spl.add_argument("--sheet", default=None)
    p_spl.add_argument("-o", "--output", default=None)
    p_spl.add_argument("--no-zip", action="store_true")
    p_spl.add_argument("--json", action="store_true")
    p_spl.set_defaults(func=cmd_xlsx_split_col)

    p_diff = sub.add_parser("xlsx-diff", help="Visual cell-by-cell Excel comparison with Comments and _Diff_Summary")
    p_diff.add_argument("v1")
    p_diff.add_argument("v2")
    p_diff.add_argument("--sheets", default=None)
    p_diff.add_argument("-o", "--output", default=None)
    p_diff.add_argument("--json", action="store_true")
    p_diff.set_defaults(func=cmd_xlsx_diff)

    p_trk = sub.add_parser("xlsx-track", help="Manage Office Work Log and Daily Task Tracker workbooks")
    p_trk.add_argument(
        "action",
        choices=[
            "init",
            "init-month",
            "add",
            "list",
            "update",
            "delete",
            "sync-daily",
            "inspect",
            "task-add",
            "task-list",
            "log-daily",
            "issue-add",
            "issue-update",
            "issue-list",
        ],
    )
    p_trk.add_argument("--project-file", default="project_tracking.xlsx")
    p_trk.add_argument("--task-file", default="task_tracking.xlsx")
    p_trk.add_argument("--force", action="store_true")
    p_trk.add_argument("--year", type=int, default=None)
    p_trk.add_argument("--month", type=int, default=None)
    p_trk.add_argument("--row", type=int, default=None)
    p_trk.add_argument("--module", default=None)
    p_trk.add_argument("--code", default=None)
    p_trk.add_argument("--new-code", default=None)
    p_trk.add_argument("--name", default=None)
    p_trk.add_argument("--change-type", default="Tạo mới")
    p_trk.add_argument("--rules", default=None)
    p_trk.add_argument("--ui", default="")
    p_trk.add_argument("--status", default="Đang soạn thảo")
    p_trk.add_argument("--status-filter", default=None)
    p_trk.add_argument("--notes", default="")
    p_trk.add_argument("--date", default=None)
    p_trk.add_argument("--task-id", default=None)
    p_trk.add_argument("--feature-code", default=None)
    p_trk.add_argument("--work-type", default=None)
    p_trk.add_argument("--deadline", default=None)
    p_trk.add_argument("--issue-id", default=None)
    p_trk.add_argument("--issue-type", default=None)
    p_trk.add_argument("--severity", default=None)
    p_trk.add_argument("--issue-status", default=None)
    p_trk.add_argument("--description", default=None)
    p_trk.add_argument("--apply", action="store_true")
    p_trk.add_argument("--json", action="store_true")
    p_trk.set_defaults(func=cmd_xlsx_track)

    p_dpol = sub.add_parser("docx-polish", help="Polish Word DOCX with NĐ 30 / Executive presets, table fixes & Page X/Y")
    p_dpol.add_argument("file")
    p_dpol.add_argument("-o", "--output", default=None)
    p_dpol.add_argument("--preset", default="nd30")
    p_dpol.add_argument("--writing-style", default=None, help="Optional prose register (hanh_chinh, hoc_thuat, doanh_nghiep, phap_ly, ky_thuat)")
    p_dpol.add_argument("--writing-style-mode", default="safe", choices=["safe", "strict"])
    p_dpol.add_argument("--no-page-numbers", action="store_true")
    p_dpol.add_argument("--hide-first-page-number", action="store_true")
    p_dpol.add_argument("--show-first-page-number", action="store_true")
    p_dpol.add_argument("--clean-revisions", action="store_true")
    p_dpol.add_argument("--no-typo", action="store_true")
    p_dpol.add_argument("--no-fix-tables", action="store_true")
    p_dpol.add_argument("--json", action="store_true")
    p_dpol.set_defaults(func=cmd_docx_polish)

    p_dst = sub.add_parser("docx-style", help="Analyze or refine Vietnamese/enterprise prose writing style (Văn phong / Hành văn)")
    p_dst.add_argument("action", choices=["list", "analyze", "refine", "templates"])
    p_dst.add_argument("--file", default=None, help="Input .docx, .md, or .txt file")
    p_dst.add_argument("--text", default=None, help="Inline text to analyze or refine")
    p_dst.add_argument("--style", default="hanh_chinh", help="Target style (hanh_chinh, hoc_thuat, doanh_nghiep, phap_ly, ky_thuat)")
    p_dst.add_argument("--mode", default="safe", choices=["safe", "strict"])
    p_dst.add_argument("--doc-type", default=None, help="Subtype for phrase templates (e.g. cong_van, to_trinh, abstract)")
    p_dst.add_argument("--ai", action="store_true", help="Enable Hybrid AI Copilot rewriting with offline fallback")
    p_dst.add_argument("--no-preserve-quotes", action="store_true")
    p_dst.add_argument("-o", "--output", default=None)
    p_dst.add_argument("--json", action="store_true")
    p_dst.set_defaults(func=cmd_docx_style)

    p_dmrg = sub.add_parser("docx-merge", help="Merge multiple Word .docx files preserving media and tables")
    p_dmrg.add_argument("files", nargs="+")
    p_dmrg.add_argument("-o", "--output", required=True)
    p_dmrg.add_argument("--no-page-breaks", action="store_true")
    p_dmrg.add_argument("--no-page-numbers", action="store_true")
    p_dmrg.add_argument("--json", action="store_true")
    p_dmrg.set_defaults(func=cmd_docx_merge)

    p_dspl = sub.add_parser("docx-split", help="Split a Word .docx file by Heading level into chapter files / ZIP")
    p_dspl.add_argument("file")
    p_dspl.add_argument("-o", "--output", default=None)
    p_dspl.add_argument("--heading-level", type=int, default=1)
    p_dspl.add_argument("--no-zip", action="store_true")
    p_dspl.add_argument("--json", action="store_true")
    p_dspl.set_defaults(func=cmd_docx_split)

    p_dwm = sub.add_parser("docx-watermark", help="Apply diagonal VML watermark, Header/Footer, and Page X/Y to DOCX")
    p_dwm.add_argument("file")
    p_dwm.add_argument("-o", "--output", default=None)
    p_dwm.add_argument("--text", default="BẢN NHÁP")
    p_dwm.add_argument("--header", default=None)
    p_dwm.add_argument("--footer", default=None)
    p_dwm.add_argument("--no-page-numbers", action="store_true")
    p_dwm.add_argument("--json", action="store_true")
    p_dwm.set_defaults(func=cmd_docx_watermark)

    # --- v5.1.0 Deep Pure Office IT CLI Commands ---
    def _cmd_xlsx_unmerge(args: argparse.Namespace) -> int:
        from core.xlsx.office_ops import unmerge_and_fill_down
        try:
            return _print_result(unmerge_and_fill_down(args.file, output_path=args.output, sheet_name=args.sheet, all_sheets=args.all_sheets), args.json)
        except Exception as exc:
            print(f"[ERROR] xlsx-unmerge failed: {exc}", file=sys.stderr)
            return 2

    p_unm = sub.add_parser("xlsx-unmerge", help="Unmerge merged cells and fill top-left values & styles downward")
    p_unm.add_argument("file")
    p_unm.add_argument("-o", "--output", default=None)
    p_unm.add_argument("--sheet", default=None)
    p_unm.add_argument("--all-sheets", action="store_true")
    p_unm.add_argument("--json", action="store_true")
    p_unm.set_defaults(func=_cmd_xlsx_unmerge)

    def _cmd_xlsx_unpivot(args: argparse.Namespace) -> int:
        from core.xlsx.office_ops import unpivot_worksheet
        try:
            return _print_result(
                unpivot_worksheet(
                    args.file,
                    id_columns=args.id_cols,
                    value_columns=args.value_cols,
                    attribute_name=args.attr_name,
                    value_name=args.val_name,
                    drop_empty=not args.keep_empty,
                    output_path=args.output,
                    sheet_name=args.sheet,
                ),
                args.json,
            )
        except Exception as exc:
            print(f"[ERROR] xlsx-unpivot failed: {exc}", file=sys.stderr)
            return 2

    p_unp = sub.add_parser("xlsx-unpivot", help="Unpivot wide matrix worksheet into tidy vertical rows")
    p_unp.add_argument("file")
    p_unp.add_argument("--id-cols", required=True)
    p_unp.add_argument("--value-cols", default=None)
    p_unp.add_argument("--attr-name", default="ThuocTinh")
    p_unp.add_argument("--val-name", default="GiaTri")
    p_unp.add_argument("--keep-empty", action="store_true")
    p_unp.add_argument("--sheet", default=None)
    p_unp.add_argument("-o", "--output", default=None)
    p_unp.add_argument("--json", action="store_true")
    p_unp.set_defaults(func=_cmd_xlsx_unpivot)

    def _cmd_xlsx_reconcile(args: argparse.Namespace) -> int:
        from core.xlsx.office_ops import reconcile_workbooks_by_key
        try:
            return _print_result(
                reconcile_workbooks_by_key(
                    args.left,
                    args.right,
                    left_key=args.left_key,
                    right_key=args.right_key,
                    left_amount_col=args.left_amount,
                    right_amount_col=args.right_amount,
                    left_sheet=args.left_sheet,
                    right_sheet=args.right_sheet,
                    tolerance=args.tolerance,
                    output_path=args.output,
                ),
                args.json,
            )
        except Exception as exc:
            print(f"[ERROR] xlsx-reconcile failed: {exc}", file=sys.stderr)
            return 2

    p_rec = sub.add_parser("xlsx-reconcile", help="Key-based accounting/ledger reconciliation between 2 Excel workbooks")
    p_rec.add_argument("left")
    p_rec.add_argument("right")
    p_rec.add_argument("--left-key", required=True)
    p_rec.add_argument("--right-key", default=None)
    p_rec.add_argument("--left-amount", default=None)
    p_rec.add_argument("--right-amount", default=None)
    p_rec.add_argument("--left-sheet", default=None)
    p_rec.add_argument("--right-sheet", default=None)
    p_rec.add_argument("--tolerance", type=float, default=0.01)
    p_rec.add_argument("-o", "--output", default=None)
    p_rec.add_argument("--json", action="store_true")
    p_rec.set_defaults(func=_cmd_xlsx_reconcile)

    def _cmd_xlsx_vn_enrich(args: argparse.Namespace) -> int:
        from core.xlsx.office_ops import enrich_vietnamese_columns
        try:
            return _print_result(
                enrich_vietnamese_columns(
                    args.file,
                    mode=args.mode,
                    source_column=args.col,
                    target_column=args.target_col,
                    currency=args.currency,
                    output_path=args.output,
                    sheet_name=args.sheet,
                ),
                args.json,
            )
        except Exception as exc:
            print(f"[ERROR] xlsx-vn-enrich failed: {exc}", file=sys.stderr)
            return 2

    p_vne = sub.add_parser("xlsx-vn-enrich", help="Append Vietnamese amount-in-words or diacritic-stripped column")
    p_vne.add_argument("file")
    p_vne.add_argument("--mode", default="amount_to_vn_words", choices=["amount_to_vn_words", "strip_vietnamese_diacritics", "ascii_slug"])
    p_vne.add_argument("--col", required=True)
    p_vne.add_argument("--target-col", default=None)
    p_vne.add_argument("--currency", default="đồng")
    p_vne.add_argument("--sheet", default=None)
    p_vne.add_argument("-o", "--output", default=None)
    p_vne.add_argument("--json", action="store_true")
    p_vne.set_defaults(func=_cmd_xlsx_vn_enrich)

    def _cmd_xlsx_sheet_ops(args: argparse.Namespace) -> int:
        from core.xlsx.office_ops import merge_or_split_sheets
        try:
            return _print_result(merge_or_split_sheets(args.file, mode=args.mode, sheet_names=args.sheets, output_path=args.output), args.json)
        except Exception as exc:
            print(f"[ERROR] xlsx-sheet-ops failed: {exc}", file=sys.stderr)
            return 2

    p_sho = sub.add_parser("xlsx-sheet-ops", help="Merge all sheets in one workbook or split each sheet into a ZIP")
    p_sho.add_argument("file")
    p_sho.add_argument("--mode", default="merge_all_sheets", choices=["merge_all_sheets", "split_each_sheet"])
    p_sho.add_argument("--sheets", default=None)
    p_sho.add_argument("-o", "--output", default=None)
    p_sho.add_argument("--json", action="store_true")
    p_sho.set_defaults(func=_cmd_xlsx_sheet_ops)

    def _cmd_xlsx_finalize(args: argparse.Namespace) -> int:
        from core.xlsx.office_ops import cleanup_and_finalize_workbook
        try:
            return _print_result(
                cleanup_and_finalize_workbook(
                    args.file,
                    remove_blank_rows=not args.keep_blank_rows,
                    remove_blank_cols=not args.keep_blank_cols,
                    paste_values=args.paste_values,
                    strip_comments=args.strip_comments,
                    protect_password=args.protect_password,
                    unprotect=args.unprotect,
                    output_path=args.output,
                    sheet_name=args.sheet,
                    all_sheets=args.all_sheets,
                ),
                args.json,
            )
        except Exception as exc:
            print(f"[ERROR] xlsx-finalize failed: {exc}", file=sys.stderr)
            return 2

    p_fin = sub.add_parser("xlsx-finalize", help="Remove blank rows/cols, paste values (AST), strip comments, protect sheets")
    p_fin.add_argument("file")
    p_fin.add_argument("--keep-blank-rows", action="store_true")
    p_fin.add_argument("--keep-blank-cols", action="store_true")
    p_fin.add_argument("--paste-values", action="store_true")
    p_fin.add_argument("--strip-comments", action="store_true")
    p_fin.add_argument("--protect-password", default=None)
    p_fin.add_argument("--unprotect", action="store_true")
    p_fin.add_argument("--sheet", default=None)
    p_fin.add_argument("--all-sheets", action="store_true")
    p_fin.add_argument("-o", "--output", default=None)
    p_fin.add_argument("--json", action="store_true")
    p_fin.set_defaults(func=_cmd_xlsx_finalize)

    def _cmd_docx_clean_revisions(args: argparse.Namespace) -> int:
        from core.docx.toolkit import accept_revisions_and_clean_comments
        try:
            return _print_result(
                accept_revisions_and_clean_comments(
                    args.file,
                    output_path=args.output,
                    accept_track_changes=not args.keep_revisions,
                    strip_comments=not args.keep_comments,
                ),
                args.json,
            )
        except Exception as exc:
            print(f"[ERROR] docx-clean-revisions failed: {exc}", file=sys.stderr)
            return 2

    p_dcr = sub.add_parser("docx-clean-revisions", help="Accept all Word Track Changes and strip all comments cleanly")
    p_dcr.add_argument("file")
    p_dcr.add_argument("-o", "--output", default=None)
    p_dcr.add_argument("--keep-revisions", action="store_true")
    p_dcr.add_argument("--keep-comments", action="store_true")
    p_dcr.add_argument("--json", action="store_true")
    p_dcr.set_defaults(func=_cmd_docx_clean_revisions)

    def _cmd_pdf_verify_sign(args: argparse.Namespace) -> int:
        from core.converter.pdf_toolkit import verify_pdf_crypto_signature
        try:
            return _print_result(verify_pdf_crypto_signature(args.file), args.json)
        except Exception as exc:
            print(f"[ERROR] pdf-verify-sign failed: {exc}", file=sys.stderr)
            return 2

    p_pvs = sub.add_parser("pdf-verify-sign", help="Verify embedded PDF PKCS#7 / PAdES cryptographic signature")
    p_pvs.add_argument("file")
    p_pvs.add_argument("--json", action="store_true")
    p_pvs.set_defaults(func=_cmd_pdf_verify_sign)

    def _cmd_pdf_dynamic_stamp(args: argparse.Namespace) -> int:
        from core.converter.pdf_toolkit import stamp_business_badge_pdf
        try:
            return _print_result(
                stamp_business_badge_pdf(
                    args.file,
                    args.output,
                    preset=args.preset,
                    custom_text=args.text,
                    subtitle=args.subtitle,
                    include_date=not args.no_date,
                    position=args.position,
                    color=args.color,
                    pages=args.pages,
                ),
                args.json,
            )
        except Exception as exc:
            print(f"[ERROR] pdf-dynamic-stamp failed: {exc}", file=sys.stderr)
            return 2

    p_pds = sub.add_parser("pdf-dynamic-stamp", help="Stamp dynamic Vietnamese business badge onto PDF pages")
    p_pds.add_argument("file")
    p_pds.add_argument("-o", "--output", required=True)
    p_pds.add_argument("--preset", default="DA_THANH_TOAN")
    p_pds.add_argument("--text", default=None)
    p_pds.add_argument("--subtitle", default=None)
    p_pds.add_argument("--no-date", action="store_true")
    p_pds.add_argument("--position", default="top_right")
    p_pds.add_argument("--color", default=None)
    p_pds.add_argument("--pages", default="all")
    p_pds.add_argument("--json", action="store_true")
    p_pds.set_defaults(func=_cmd_pdf_dynamic_stamp)

    def _cmd_pptx_patch(args: argparse.Namespace) -> int:
        from core.pptx.toolkit import batch_mail_merge_pptx, inspect_pptx_tokens, patch_pptx_template
        try:
            if args.inspect:
                return _print_result(inspect_pptx_tokens(args.template), args.json)
            if args.batch_data:
                out_zip = args.output or (args.template.rsplit(".", 1)[0] + "_merged.zip")
                return _print_result(batch_mail_merge_pptx(args.template, args.batch_data, out_zip), args.json)
            data = json.loads(open(args.data, "r", encoding="utf-8").read()) if args.data and args.data.endswith(".json") else json.loads(args.data or "{}")
            out_p = args.output or (args.template.rsplit(".", 1)[0] + "_patched.pptx")
            return _print_result(patch_pptx_template(args.template, out_p, replacements=data), args.json)
        except Exception as exc:
            print(f"[ERROR] pptx-patch failed: {exc}", file=sys.stderr)
            return 2

    p_pp = sub.add_parser("pptx-patch", help="Inspect, fill {{KEY}} tokens, or batch mail merge PowerPoint templates")
    p_pp.add_argument("template")
    p_pp.add_argument("--inspect", action="store_true")
    p_pp.add_argument("--data", default=None, help="JSON file path or inline JSON string")
    p_pp.add_argument("--batch-data", default=None, help="Excel/CSV/JSON dataset for batch PPTX merge (.zip)")
    p_pp.add_argument("-o", "--output", default=None)
    p_pp.add_argument("--json", action="store_true")
    p_pp.set_defaults(func=_cmd_pptx_patch)

    def _cmd_pptx_compress(args: argparse.Namespace) -> int:
        from core.pptx.toolkit import compress_pptx_images
        try:
            return _print_result(compress_pptx_images(args.file, output_path=args.output, max_dimension=args.max_dim, jpeg_quality=args.quality), args.json)
        except Exception as exc:
            print(f"[ERROR] pptx-compress failed: {exc}", file=sys.stderr)
            return 2

    p_pc = sub.add_parser("pptx-compress", help="Compress embedded images inside a PowerPoint (.pptx) deck")
    p_pc.add_argument("file")
    p_pc.add_argument("-o", "--output", default=None)
    p_pc.add_argument("--max-dim", type=int, default=1600)
    p_pc.add_argument("--quality", type=int, default=80)
    p_pc.add_argument("--json", action="store_true")
    p_pc.set_defaults(func=_cmd_pptx_compress)

    def _cmd_clean_before_send(args: argparse.Namespace) -> int:
        from core.security.clean_before_send import clean_before_send
        try:
            return _print_result(
                clean_before_send(
                    args.file,
                    output_path=args.output,
                    redact_pii=args.redact_pii,
                    paste_excel_values=args.paste_values,
                    strip_pptx_notes=args.strip_notes,
                    compress_pptx=args.compress_pptx,
                    convert_pdfa=args.pdfa,
                ),
                args.json,
            )
        except Exception as exc:
            print(f"[ERROR] clean-before-send failed: {exc}", file=sys.stderr)
            return 2

    p_cbs = sub.add_parser("clean-before-send", help="1-Click external delivery cleaner for DOCX/XLSX/PDF/PPTX")
    p_cbs.add_argument("file")
    p_cbs.add_argument("-o", "--output", default=None)
    p_cbs.add_argument("--redact-pii", action="store_true")
    p_cbs.add_argument("--paste-values", action="store_true")
    p_cbs.add_argument("--strip-notes", action="store_true")
    p_cbs.add_argument("--compress-pptx", action="store_true")
    p_cbs.add_argument("--pdfa", action="store_true")
    p_cbs.add_argument("--json", action="store_true")
    p_cbs.set_defaults(func=_cmd_clean_before_send)

    def _cmd_templates(args: argparse.Namespace) -> int:
        from core.templates_store import TemplateLibraryStore
        try:
            store = TemplateLibraryStore()
            if args.action == "save":
                if not args.file:
                    raise ValueError("--file is required for save")
                return _print_result(store.save_template(args.file, name=args.name or "", category=args.category, description=args.desc, tags=args.tags), args.json)
            if args.action == "delete":
                if not args.id:
                    raise ValueError("--id is required for delete")
                return _print_result({"ok": store.delete_template(args.id), "id": args.id}, args.json)
            return _print_result({"ok": True, "templates": store.list_templates(category=args.category if args.category != "chung" else None, search=args.search)}, args.json)
        except Exception as exc:
            print(f"[ERROR] templates failed: {exc}", file=sys.stderr)
            return 2

    p_tpl = sub.add_parser("templates", help="Manage local SQLite Office Template Library (list, save, delete)")
    p_tpl.add_argument("action", choices=["list", "save", "delete"])
    p_tpl.add_argument("--file", default=None)
    p_tpl.add_argument("--id", default=None)
    p_tpl.add_argument("--name", default="")
    p_tpl.add_argument("--category", default="chung")
    p_tpl.add_argument("--desc", default="")
    p_tpl.add_argument("--tags", default="")
    p_tpl.add_argument("--search", default=None)
    p_tpl.add_argument("--json", action="store_true")
    p_tpl.set_defaults(func=_cmd_templates)

    def _cmd_xlsx_unlock(args: argparse.Namespace) -> int:
        from core.xlsx.advanced_formats import lock_xlsx_with_password, unlock_encrypted_xlsx
        try:
            if args.lock:
                res = lock_xlsx_with_password(args.file, password=args.password, output_path=args.output)
            else:
                res = unlock_encrypted_xlsx(args.file, password=args.password, output_path=args.output)
            return _print_result(res, args.json)
        except Exception as exc:
            print(f"[ERROR] xlsx-unlock failed: {exc}", file=sys.stderr)
            return 2

    p_ul = sub.add_parser("xlsx-unlock", help="Decrypt or password-protect an Excel workbook (.xlsx/.xlsm/.xls/.xlsb)")
    p_ul.add_argument("file")
    p_ul.add_argument("--password", required=True)
    p_ul.add_argument("--lock", action="store_true", help="Encrypt open password instead of decrypting")
    p_ul.add_argument("-o", "--output", default=None)
    p_ul.add_argument("--json", action="store_true")
    p_ul.set_defaults(func=_cmd_xlsx_unlock)

    def _cmd_email_tools(args: argparse.Namespace) -> int:
        from core.converter.email_handler import (
            convert_email_to_document,
            extract_email_attachments,
            parse_email_file,
        )
        try:
            if args.action == "inspect":
                return _print_result(parse_email_file(args.file), args.json)
            if args.action == "extract-attachments":
                return _print_result(extract_email_attachments(args.file, output_zip_path=args.output), args.json)
            out_p = args.output or (args.file.rsplit(".", 1)[0] + f".{args.to}")
            ok, out_res = convert_email_to_document(args.file, out_p, target_ext=f".{args.to}")
            if not ok:
                raise RuntimeError(out_res)
            return _print_result({"ok": True, "output_path": out_res}, args.json)
        except Exception as exc:
            print(f"[ERROR] email-tools failed: {exc}", file=sys.stderr)
            return 2

    p_em = sub.add_parser("email-tools", help="Inspect .eml/.msg emails, convert to PDF/DOCX/MD/HTML, or extract ZIP attachments")
    p_em.add_argument("action", choices=["inspect", "convert", "extract-attachments"])
    p_em.add_argument("file")
    p_em.add_argument("--to", default="pdf", choices=["pdf", "docx", "md", "html"])
    p_em.add_argument("-o", "--output", default=None)
    p_em.add_argument("--json", action="store_true")
    p_em.set_defaults(func=_cmd_email_tools)

    def _cmd_pdf_certs(args: argparse.Namespace) -> int:
        from core.security.win_cert_signer import list_windows_personal_certs
        certs = list_windows_personal_certs(require_private_key=not args.all_certs)
        return _print_result({"ok": True, "count": len(certs), "certs": certs}, args.json)

    p_cert = sub.add_parser("pdf-certs", help="List personal certificates / USB Tokens in Windows MY Store")
    p_cert.add_argument("--all-certs", action="store_true", help="Include certs without local private keys")
    p_cert.add_argument("--json", action="store_true")
    p_cert.set_defaults(func=_cmd_pdf_certs)

