# -*- coding: utf-8 -*-
"""cli.xlsx_commands — Domain CLI Subcommand Handlers (v6.0)."""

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

def cmd_xlsx_read(args: argparse.Namespace) -> int:
    try:
        from core.xlsx.reader import read_xlsx_to_json
    except (ImportError, ValueError):
        from core.xlsx.reader import read_xlsx_to_json

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] File not found: {src}", file=sys.stderr)
        return 1

    t0 = time.time()
    try:
        result = read_xlsx_to_json(
            src,
            output_path=args.output,
            sheet_name=args.sheet,
            cell_range=args.range,
            engine=getattr(args, "engine", "auto"),
        )
    except ImportError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 3
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    if args.output:
        print(f"[OK] Snapshot written to: {result}  ({elapsed:.2f}s)")
    else:
        print(result)
    return 0

def cmd_xlsx_write(args: argparse.Namespace) -> int:
    try:
        from core.xlsx.writer import write_xlsx_from_json_file
    except (ImportError, ValueError):
        from core.xlsx.writer import write_xlsx_from_json_file

    json_path = os.path.abspath(args.snapshot)
    if not os.path.isfile(json_path):
        print(f"[ERROR] Snapshot not found: {json_path}", file=sys.stderr)
        return 1

    template_path = os.path.abspath(args.template) if args.template else None
    if template_path and not os.path.isfile(template_path):
        print(f"[ERROR] Template XLSX not found: {template_path}", file=sys.stderr)
        return 1

    output_path = args.output or os.path.splitext(json_path)[0] + "_written.xlsx"
    output_path = os.path.abspath(output_path)

    t0 = time.time()
    try:
        result = write_xlsx_from_json_file(json_path, output_path, template_path)
    except ImportError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 3
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    print(f"[OK] XLSX written to: {result}  ({elapsed:.2f}s)")
    return 0

def cmd_xlsx_mutate(args: argparse.Namespace) -> int:
    try:
        try:
            from core.xlsx.writer import mutate_template_excel
        except (ImportError, ValueError):
            from core.xlsx.writer import mutate_template_excel
    except (ImportError, ValueError):
        from core.xlsx.writer import mutate_template_excel  # type: ignore

    template_path = os.path.abspath(args.template)
    if not os.path.isfile(template_path):
        print(f"[ERROR] Template XLSX not found: {template_path}", file=sys.stderr)
        return 1

    spec_path = os.path.abspath(args.spec)
    if not os.path.isfile(spec_path):
        print(f"[ERROR] Mutation JSON spec not found: {spec_path}", file=sys.stderr)
        return 1

    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    out_path = os.path.abspath(args.output) if args.output else os.path.splitext(template_path)[0] + "_mutated.xlsx"

    t0 = time.time()
    try:
        result = mutate_template_excel(template_path, out_path, spec)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    elapsed = time.time() - t0
    print(f"[OK] Mutated XLSX written to: {result}  ({elapsed:.2f}s)")

    if getattr(args, "validate", False):
        try:
            from core.xlsx.validator import validate_excel_sheet
        except (ImportError, ValueError):
            from core.xlsx.validator import validate_excel_sheet  # type: ignore

        sheets_spec = spec.get("sheets", {})
        for sheet_name in sheets_spec:
            try:
                res = validate_excel_sheet(
                    result,
                    target_sheet=sheet_name,
                    ref_sheet=getattr(args, "ref_sheet", None),
                    verbose=True,
                )
                if not res.passed:
                    print(f"[WARN] Invariant E6: {len(res.diffs)} format discrepancy(ies) on sheet '{sheet_name}'.", file=sys.stderr)
            except Exception as v_exc:
                print(f"[WARN] Validation skipped for sheet '{sheet_name}': {v_exc}")

    return 0

def cmd_xlsx_validate(args: argparse.Namespace) -> int:
    try:
        try:
            from core.xlsx.validator import validate_excel_sheet
        except (ImportError, ValueError):
            from core.xlsx.validator import validate_excel_sheet
    except (ImportError, ValueError):
        from core.xlsx.validator import validate_excel_sheet  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Workbook not found: {src}", file=sys.stderr)
        return 2

    t0 = time.time()
    try:
        res = validate_excel_sheet(
            src,
            target_sheet=args.target,
            ref_sheet=args.ref,
            verbose=True,
        )
        elapsed = time.time() - t0
        if res.passed:
            print(f"[OK] Sheet '{args.target}' passed all 12 Quality Gates! ({elapsed:.2f}s)")
            return 0
        else:
            print(f"[ERROR] Sheet '{args.target}' failed {res.gates_failed} Quality Gate(s) ({elapsed:.2f}s)", file=sys.stderr)
            return 1
    except Exception as exc:
        print(f"[ERROR] Validation failed: {exc}", file=sys.stderr)
        return 2

def cmd_xlsx_set(args: argparse.Namespace) -> int:
    try:
        from core.xlsx.writer import UniversalExcelEngine
    except (ImportError, ValueError):
        from core.xlsx.writer import UniversalExcelEngine  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Excel file not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        engine = UniversalExcelEngine(src)
        sheet_name = args.sheet
        if sheet_name and sheet_name in engine.wb.sheetnames:
            ws = engine.wb[sheet_name]
        else:
            ws = engine.wb.active or engine.wb.worksheets[0]
        cell_coord = args.cell.strip().upper()
        engine.safe_set_cell(ws, cell_coord, value=args.value, formula=args.formula)
        engine.save(out_path)
        sheet_title = getattr(ws, "title", "Sheet")
        print(f"[OK] Cell {cell_coord} updated in '{sheet_title}' -> {out_path}")
        return 0
    except Exception as exc:
        print(f"[ERROR] Failed to set cell: {exc}", file=sys.stderr)
        return 2

def cmd_xlsx_insert_rows(args: argparse.Namespace) -> int:
    try:
        from core.xlsx.writer import UniversalExcelEngine
    except (ImportError, ValueError):
        from core.xlsx.writer import UniversalExcelEngine  # type: ignore

    src = os.path.abspath(args.file)
    if not os.path.isfile(src):
        print(f"[ERROR] Excel file not found: {src}", file=sys.stderr)
        return 1

    out_path = os.path.abspath(args.output) if args.output else src
    try:
        engine = UniversalExcelEngine(src)
        sheet_name = args.sheet
        if not sheet_name or sheet_name not in engine.wb.sheetnames:
            sheet_name = engine.wb.sheetnames[0]
        proto_row = int(args.proto) if args.proto is not None else None
        created = engine.expand_table_rows(
            sheet_name=sheet_name,
            start_row=int(args.start_row),
            count=int(args.count),
            prototype_row=proto_row,
            shift_formulas=not getattr(args, "no_shift_formulas", False),
        )
        engine.save(out_path)
        print(f"[OK] Inserted {len(created)} row(s) starting at row {args.start_row} in sheet '{sheet_name}' -> {out_path}")
        return 0
    except Exception as exc:
        print(f"[ERROR] Failed to insert rows: {exc}", file=sys.stderr)
        return 2

def cmd_xlsx_formulas(args: argparse.Namespace) -> int:
    try:
        from core.xlsx.formula_playbook import get_formula_catalog, generate_formula_playbook_xlsx
    except (ImportError, ValueError):
        try:
            from formula_playbook import get_formula_catalog, generate_formula_playbook_xlsx  # type: ignore
        except (ImportError, ValueError):
            print("[ERROR] Failed to import core.xlsx.formula_playbook", file=sys.stderr)
            return 1

    if getattr(args, "export", None):
        dest = os.path.abspath(args.export)
        ok, res = generate_formula_playbook_xlsx(dest)
        if ok:
            print(f"[OK] Exported Excel Formula Playbook -> {res}")
            return 0
        else:
            print(f"[ERROR] Failed to export formula playbook: {res}", file=sys.stderr)
            return 1

    cat = getattr(args, "category", "all")
    search = getattr(args, "search", None)
    items = get_formula_catalog(category=cat, search=search)

    if getattr(args, "json", False):
        print(json.dumps(items, ensure_ascii=False, indent=2))
        return 0

    print("=" * 80)
    print(f" EXCEL FORMULA PLAYBOOK & CHEAT SHEET ({len(items)} functions)")
    if cat != "all":
        print(f" Category: {cat}")
    if search:
        print(f" Search: {search}")
    print("=" * 80)

    for idx, item in enumerate(items, start=1):
        print(f"\n[{idx:02d}] {item['name']}  |  {item['category_vi']}")
        print(f"  Cú Pháp:   {item['template']}")
        print(f"  Ví Dụ:     {item['example']}")
        print(f"  Khi Nào:   {item['when_to_use']}")
        print(f"  Tại Sao:   {item['why_choose']}")
        print("-" * 80)

    return 0

def cmd_qa_audit(args: argparse.Namespace) -> int:
    try:
        from tools.unified_qa_diagnostic import run_pipeline
    except ImportError:
        import importlib.util
        spec_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools", "unified_qa_diagnostic.py")
        if not os.path.exists(spec_path):
            spec_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tools", "unified_qa_diagnostic.py")
        spec = importlib.util.spec_from_file_location("unified_qa_diagnostic", spec_path)
        if spec and spec.loader:
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            run_pipeline = getattr(mod, "run_pipeline")
        else:
            raise ImportError(f"Could not load unified_qa_diagnostic from {spec_path}")

    return run_pipeline(args)

def cmd_doc_security(args: argparse.Namespace) -> int:
    try:
        from core.security.document_auditor import DocumentSecurityAuditor
        from core.security.sanitizer import DocumentSanitizer
    except ImportError:
        import sys
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        if base_dir not in sys.path:
            sys.path.insert(0, base_dir)
        from core.security.document_auditor import DocumentSecurityAuditor
        from core.security.sanitizer import DocumentSanitizer

    auditor = DocumentSecurityAuditor()
    report = auditor.audit_file(args.file)

    if getattr(args, "sanitize", False):
        sanitizer = DocumentSanitizer()
        out_p = getattr(args, "output", None)
        san_res = sanitizer.sanitize(args.file, output_path=out_p)
        print(f"[SECURITY SANITIZE] Cleaned file saved to: {san_res.get('output_file')}")
        for act in san_res.get("actions_taken", []):
            print(f"  + {act}")

    if getattr(args, "format", "terminal") == "json":
        import json
        out_str = json.dumps(report.to_dict(), indent=2, ensure_ascii=False)
        if getattr(args, "output", None) and not getattr(args, "sanitize", False):
            with open(args.output, "w", encoding="utf-8") as f:
                f.write(out_str)
            print(f"Security report saved to: {args.output}")
        else:
            print(out_str)
    else:
        print("=" * 80)
        print("       ENTERPRISE DOCUMENT SECURITY AUDIT (CLOUDFLARE HARNESS)")
        print("=" * 80)
        print(f"Target File: {report.target}")
        print(f"Timestamp:   {report.timestamp}")
        print(f"Status:      {'100% CLEAN' if report.is_clean else 'THREATS DETECTED'}")
        print(f"Counts:      Critical: {report.critical_count} | Warning: {report.warning_count} | Info: {report.info_count}")
        print("-" * 80)
        for cat in ("confirmed", "needs_validation", "rejected"):
            items = report.findings.get(cat, [])
            if items:
                print(f"[{cat.upper()} ({len(items)})]")
                for item in items:
                    sev = item.get("severity", "-")
                    code = item.get("invariant_code", "-")
                    title = item.get("title", "")
                    evidence = item.get("evidence", "")
                    print(f"  * [{sev}] {code} - {title}")
                    if evidence:
                        print(f"    Evidence: {evidence}")
                    if item.get("fix_proposal"):
                        print(f"    Fix: {item.get('fix_proposal')}")
                print("-" * 80)

    return 2 if report.critical_count > 0 else (1 if report.warning_count > 0 else 0)
