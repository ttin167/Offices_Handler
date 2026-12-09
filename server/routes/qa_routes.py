# -*- coding: utf-8 -*-
"""
server.routes.qa_routes — QA Audit, Security Auditor/CDR, Word Presets/Patch/Diff/MailMerge & Excel Reporting Endpoints.
"""

from __future__ import annotations

import os
import time
import urllib.parse
from typing import Any, Dict

from .base import (
    download_url_for,
    get_base_dir,
    get_output_dir,
    read_json_body,
    resolve_body_file,
    resolve_safe_output_path,
    resolve_safe_output_subdir,
    resolve_workspace_file,
    router,
    sanitize_target_ext,
    send_json,
)


def _record_safe(task_type: str, source_name: str, out_name: str, out_path: str) -> None:
    try:
        from server.db import record_history
        record_history(task_type, source_name, out_name, out_path)
    except Exception:
        pass


@router.get("/api/presets")
def handle_get_presets(handler: Any) -> None:
    try:
        from core.docx.presets import list_available_presets
        presets = list_available_presets()
    except Exception:
        presets = ["nd30", "academic_thesis", "corporate_report"]
    send_json(handler, {"success": True, "presets": presets})


@router.post("/api/docx/preset")
def handle_docx_preset(handler: Any) -> None:
    from docx import Document
    from core.docx.presets import apply_preset_to_document, build_administrative_header

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "source_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"File not found: {raw_src}"}, status=400)
        return

    preset_name = body.get("preset", "nd30")
    add_header = bool(body.get("add_header", False))
    out_param = body.get("output_path")

    doc = Document(src)
    preset_res = apply_preset_to_document(doc, preset_name)
    if add_header:
        build_administrative_header(
            doc,
            agency_parent=body.get("agency_parent", "BỘ THÔNG TIN VÀ TRUYỀN THÔNG"),
            agency_name=body.get("agency_name", "CỤC CÔNG NGHỆ THÔNG TIN"),
            document_no=body.get("document_no", "Số: 01/QĐ-CNTT"),
            location_date=body.get("location_date", "Hà Nội, ngày 18 tháng 10 năm 2026"),
            insert_at_top=True,
        )

    base_name = os.path.splitext(os.path.basename(src))[0]
    resolved_out = resolve_workspace_file(out_param) if out_param else None
    actual_target = resolved_out or os.path.join(get_output_dir(), f"{base_name}_{preset_name}.docx")
    doc.save(actual_target)
    out_name = os.path.basename(actual_target)
    send_json(handler, {
        "success": True,
        "filename": out_name,
        "output_file": out_name,
        "download_url": download_url_for(out_name),
        "details": preset_res,
    })


@router.post("/api/docx/inspect-tokens")
def handle_docx_inspect_tokens(handler: Any) -> None:
    from core.docx.mail_merge import inspect_template_tokens

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("template_path", "source_path", "input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Template DOCX file not found: {raw_src}"}, status=400)
        return

    try:
        res = inspect_template_tokens(src)
        send_json(handler, {
            "success": True,
            "template_file": res.get("template_file"),
            "variables": res.get("variables", []),
            "conditionals": res.get("conditionals", []),
            "blocks": res.get("blocks", []),
            "total_unique_tokens": res.get("total_unique_tokens", 0),
        })
    except Exception as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=500)


@router.post("/api/docx/patch")
def handle_docx_patch(handler: Any) -> None:
    from core.docx.writer import patch_docx_template

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("template_path", "source_path", "input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Template DOCX file not found: {raw_src}"}, status=400)
        return

    text_rep = body.get("text_replacements") or body.get("replacements") or (body.get("patch_spec") or {}).get("text_replacements", {})
    block_rep = body.get("block_replacements") or (body.get("patch_spec") or {}).get("block_replacements", {})
    if isinstance(text_rep, dict):
        norm: Dict[str, str] = {}
        for k, v in text_rep.items():
            k_str = str(k).strip()
            v_str = str(v)
            norm[k_str] = v_str
            if not k_str.startswith("{{") and not k_str.endswith("}}"):
                norm[f"{{{{{k_str}}}}}"] = v_str
        text_rep = norm

    base_name = os.path.splitext(os.path.basename(src))[0]
    try:
        out_name, out_path = resolve_safe_output_path(
            get_output_dir(),
            body.get("output_name"),
            f"{base_name}_patched.docx",
            required_ext=".docx",
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return

    t0 = time.time()
    try:
        res_path = patch_docx_template(src, out_path, text_rep, block_rep)
        bname = os.path.basename(res_path)
        qbname = urllib.parse.quote(bname)
        send_json(handler, {
            "success": True,
            "result_path": res_path,
            "filename": bname,
            "output_file": bname,
            "download_url": f"/api/download/{qbname}",
            "preview_url": f"/api/preview/{qbname}",
            "elapsed": time.time() - t0,
        })
    except Exception as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=500)


@router.post("/api/docx/diff")
@router.post("/api/docx-diff")
def handle_docx_diff(handler: Any) -> None:
    from core.docx.diff_engine import compare_docx_documents

    body = read_json_body(handler)
    doc_a_param = body.get("doc_a") or body.get("doc_a_path") or body.get("original")
    doc_b_param = body.get("doc_b") or body.get("doc_b_path") or body.get("revised")
    doc_a = resolve_workspace_file(doc_a_param)
    doc_b = resolve_workspace_file(doc_b_param)
    if not doc_a:
        send_json(handler, {"success": False, "error": f"Original document not found: {doc_a_param}"}, status=400)
        return
    if not doc_b:
        send_json(handler, {"success": False, "error": f"Revised document not found: {doc_b_param}"}, status=400)
        return

    author = body.get("author", "AI Reviewer")
    try:
        out_name, out_path = resolve_safe_output_path(
            get_output_dir(),
            body.get("output_name"),
            f"{os.path.splitext(os.path.basename(doc_b))[0]}_redline.docx",
            required_ext=".docx",
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return
    res = compare_docx_documents(doc_a, doc_b, out_path, author=author)
    res["insertions"] = res.get("insertions_count", 0)
    res["deletions"] = res.get("deletions_count", 0)
    res["download_url"] = download_url_for(out_name)
    res["filename"] = out_name
    send_json(handler, res)


@router.post("/api/mail-merge/inspect")
@router.post("/api/mail_merge/inspect")
def handle_mail_merge_inspect(handler: Any) -> None:
    from core.docx.mail_merge import inspect_template_tokens

    body = read_json_body(handler)
    raw_tpl, tpl = resolve_body_file(body, ("template", "template_path", "filepath", "file_path"))
    if not tpl:
        send_json(handler, {"success": False, "error": f"Template file not found: {raw_tpl}"}, status=400)
        return
    tokens = inspect_template_tokens(tpl)
    send_json(handler, {"success": True, "template": os.path.basename(tpl), "tokens": tokens})


@router.post("/api/mail-merge")
@router.post("/api/mail_merge")
def handle_mail_merge_execute(handler: Any) -> None:
    from core.docx.mail_merge import execute_mail_merge

    body = read_json_body(handler)
    raw_tpl, tpl = resolve_body_file(body, ("template", "template_path", "filepath", "file_path"))
    if not tpl:
        send_json(handler, {"success": False, "error": f"Template file not found: {raw_tpl}"}, status=400)
        return

    data_param = body.get("data") or body.get("data_source")
    if isinstance(data_param, str):
        data_source = resolve_workspace_file(data_param)
        if not data_source:
            send_json(
                handler,
                {"success": False, "error": f"Data source not found or outside sandbox: {data_param}"},
                status=400,
            )
            return
    else:
        data_source = data_param
    if not data_source:
        send_json(handler, {"success": False, "error": "data or data_source is required"}, status=400)
        return

    try:
        out_root = get_output_dir()
        out_dir = resolve_safe_output_subdir(out_root, body.get("output_dir"), "generated_mail_merge")
        zip_name_raw = body.get("zip")
        zip_path = (
            resolve_safe_output_path(
                out_root,
                zip_name_raw,
                f"mail_merge_{int(time.time())}.zip",
                required_ext=".zip",
            )[1]
            if zip_name_raw
            else None
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return
    res = execute_mail_merge(
        template_path=tpl,
        data_source=data_source,
        output_dir=out_dir,
        filename_pattern=body.get("pattern"),
        zip_output=zip_path,
        field_mapping=body.get("field_mapping") or body.get("mapping"),
    )
    if res.get("zip_path"):
        z_name = os.path.basename(res["zip_path"])
        res["download_url"] = download_url_for(z_name)
    send_json(handler, res)


@router.post("/api/xlsx/mutate")
def handle_xlsx_mutate(handler: Any) -> None:
    from core.xlsx.writer import mutate_template_excel

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("template_path", "source_path", "input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Template XLSX file not found: {raw_src}"}, status=400)
        return

    base_name = os.path.splitext(os.path.basename(src))[0]
    try:
        out_name, out_path = resolve_safe_output_path(
            get_output_dir(),
            body.get("output_name"),
            f"{base_name}_mutated.xlsx",
            allowed_exts=(".xlsx", ".xlsm"),
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return

    t0 = time.time()
    try:
        res_path = mutate_template_excel(src, out_path, body.get("spec", {}))
        bname = os.path.basename(res_path)
        send_json(handler, {
            "success": True,
            "result_path": res_path,
            "filename": bname,
            "output_file": bname,
            "download_url": download_url_for(bname),
            "elapsed": time.time() - t0,
        })
    except Exception as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=500)


@router.post("/api/xlsx/validate")
def handle_xlsx_validate(handler: Any) -> None:
    from core.xlsx.validator import validate_excel_sheet

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "template_path", "source_path", "xlsx_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Excel file not found: {raw_src}"}, status=400)
        return

    target_sheet = body.get("target_sheet") or body.get("sheet_name")
    if target_sheet and str(target_sheet).strip().lower() in ("none", "null", ""):
        target_sheet = None
    ref_sheet = body.get("ref_sheet")
    if ref_sheet and str(ref_sheet).strip().lower() in ("none", "null", ""):
        ref_sheet = None

    t0 = time.time()
    try:
        res = validate_excel_sheet(src, target_sheet=target_sheet, ref_sheet=ref_sheet, verbose=False)
        send_json(handler, {
            "success": True,
            "passed": res.passed,
            "target_sheet": res.target_sheet,
            "ref_sheet": res.ref_sheet,
            "gates_evaluated": res.gates_evaluated,
            "gates_failed": res.gates_failed,
            "diffs": res.diffs,
            "diff_count": len(res.diffs),
            "elapsed": time.time() - t0,
        })
    except Exception as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=500)


@router.post("/api/xlsx/read")
def handle_xlsx_read(handler: Any) -> None:
    from core.xlsx.reader import read_xlsx

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "template_path", "source_path", "xlsx_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Excel file not found: {raw_src}"}, status=400)
        return

    sheet_name = body.get("sheet_name") or body.get("sheet")
    if sheet_name and str(sheet_name).strip().lower() in ("none", "null", ""):
        sheet_name = None
    engine = body.get("engine", "auto")
    cell_range = body.get("cell_range")
    if cell_range and str(cell_range).strip().lower() in ("none", "null", ""):
        cell_range = None

    row_offset = max(0, int(body.get("row_offset") or 0))
    raw_limit = body.get("row_limit")
    if body.get("all_rows") or cell_range:
        row_limit = None
    elif raw_limit is not None:
        row_limit = max(1, min(2000, int(raw_limit)))
    else:
        row_limit = 200

    raw_max_cols = body.get("max_cols")
    max_cols = max(1, min(200, int(raw_max_cols))) if raw_max_cols is not None else 60
    password = body.get("password") or None

    t0 = time.time()
    try:
        snapshot = read_xlsx(
            xlsx_path=src,
            sheet_name=sheet_name,
            cell_range=cell_range,
            engine=engine,
            row_offset=row_offset,
            row_limit=row_limit,
            max_cols=max_cols,
            password=password,
        )
        sheet_names = [s.get("sheet_name") for s in snapshot.get("sheets", []) if s.get("sheet_name")]
        send_json(handler, {
            "success": True,
            "engine": engine,
            "snapshot": snapshot,
            "sheet_names": sheet_names,
            "elapsed": time.time() - t0,
        })
    except Exception as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=500)


@router.post("/api/xlsx/print-setup")
def handle_xlsx_print_setup(handler: Any) -> None:
    from core.xlsx.writer import UniversalExcelEngine

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "source_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Excel file not found: {raw_src}"}, status=400)
        return

    engine = UniversalExcelEngine(src)
    res = engine.apply_print_setup(sheet_name=body.get("sheet_name"), orientation=body.get("orientation"))
    engine.save(src)
    send_json(handler, {"success": True, "filename": os.path.basename(src), "details": res})


@router.post("/api/xlsx/to-brief")
def handle_xlsx_to_brief(handler: Any) -> None:
    from core.xlsx.reporting import excel_to_brief

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("xlsx_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Excel file not found: {raw_src}"}, status=400)
        return

    try:
        fmt_ext = sanitize_target_ext(
            body.get("target_format", body.get("format", "docx")),
            default_ext=".docx",
            allowed_exts=(".docx", ".pdf", ".md"),
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return
    fmt = fmt_ext.lstrip(".")
    base_name = os.path.splitext(os.path.basename(src))[0]
    out_name = f"{base_name}_brief.{fmt}"
    out_path = os.path.join(get_output_dir(), out_name)
    details = excel_to_brief(
        src,
        output_path=out_path,
        target_format=fmt,
        title=body.get("title"),
        include_kpi_summary=bool(body.get("include_kpi_summary", True)),
        theme=str(body.get("theme") or "modern_tech"),
    )
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})


@router.post("/api/xlsx/consolidate")
def handle_xlsx_consolidate(handler: Any) -> None:
    from core.xlsx.reporting import consolidate_workbooks

    body = read_json_body(handler)
    raw_inputs = body.get("inputs") or body.get("input_paths") or []
    resolved = [rf for p in raw_inputs if (rf := resolve_workspace_file(p)) is not None]
    if not resolved:
        send_json(handler, {"success": False, "error": "No valid input Excel files found"}, status=400)
        return

    try:
        out_name, out_path = resolve_safe_output_path(
            get_output_dir(),
            body.get("output_name"),
            f"master_consolidated_{int(time.time())}.xlsx",
            required_ext=".xlsx",
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return
    details = consolidate_workbooks(
        resolved,
        out_path,
        mode=str(body.get("mode", "append_rows")),
        strict_schema=bool(body.get("strict_schema", True)),
    )
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})


@router.get("/api/xlsx/formulas")
def handle_xlsx_formulas_list(handler: Any) -> None:
    from core.xlsx.formula_playbook import get_formula_catalog

    parsed = urllib.parse.urlparse(getattr(handler, "path", "/api/xlsx/formulas"))
    query_params = urllib.parse.parse_qs(parsed.query)
    cat = query_params.get("category", ["all"])[0]
    q = query_params.get("search", [None])[0]
    items = get_formula_catalog(category=cat, search=q)
    send_json(handler, {"success": True, "count": len(items), "formulas": items})


@router.get("/api/xlsx/formulas/export")
def handle_xlsx_formulas_export(handler: Any) -> None:
    from core.xlsx.formula_playbook import generate_formula_playbook_xlsx

    export_filename = "Excel_Formula_Playbook.xlsx"
    dest = os.path.join(get_output_dir(), export_filename)
    ok, res = generate_formula_playbook_xlsx(dest)
    if not ok:
        send_json(handler, {"success": False, "error": res}, status=500)
        return

    _record_safe("xlsx-playbook", export_filename, export_filename, res)
    if hasattr(handler, "_serve_file"):
        handler._serve_file(export_filename, as_attachment=True)
    else:
        send_json(handler, {"success": True, "filename": export_filename, "download_url": download_url_for(export_filename)})


@router.post("/api/qa/audit")
@router.post("/api/qa/validate")
def handle_qa_audit(handler: Any) -> None:
    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Target document not found: {raw_src}"}, status=400)
        return

    repair_flag = bool(body.get("repair", False))
    ext = os.path.splitext(src)[1].lower()
    out_dir = get_output_dir()

    try:
        from tools.unified_qa_diagnostic import (
            DiagramAndConversionEngine as DiagramDiagnosticEngine,
            DocxDiagnosticEngine as WordDiagnosticEngine,
            ExcelDiagnosticEngine,
            PptxDiagnosticEngine as PowerPointDiagnosticEngine,
        )
    except (ImportError, ValueError):
        import importlib.util

        qa_path = os.path.join(get_base_dir(), "tools", "unified_qa_diagnostic.py")
        spec = importlib.util.spec_from_file_location("unified_qa_diagnostic", qa_path)
        mod = importlib.util.module_from_spec(spec) if spec is not None and spec.loader is not None else None
        if spec is not None and spec.loader is not None and mod is not None:
            spec.loader.exec_module(mod)
            ExcelDiagnosticEngine = getattr(mod, "ExcelDiagnosticEngine", None)
            WordDiagnosticEngine = getattr(mod, "DocxDiagnosticEngine", None) or getattr(mod, "WordDiagnosticEngine", None)
            PowerPointDiagnosticEngine = getattr(mod, "PptxDiagnosticEngine", None) or getattr(mod, "PowerPointDiagnosticEngine", None)
            DiagramDiagnosticEngine = getattr(mod, "DiagramAndConversionEngine", None) or getattr(mod, "DiagramDiagnosticEngine", None)
        else:
            ExcelDiagnosticEngine = WordDiagnosticEngine = PowerPointDiagnosticEngine = DiagramDiagnosticEngine = None

    t0 = time.time()
    issues = []
    metrics: Dict[str, Any] = {}
    repaired = False
    repair_actions = []
    out_name = None
    out_path = ""

    if ext in (".xlsx", ".xlsm"):
        if ExcelDiagnosticEngine is None:
            send_json(handler, {"success": False, "error": "Excel diagnostic engine could not be loaded"}, status=500)
            return
        issues, metrics = ExcelDiagnosticEngine.diagnose(src)
        if repair_flag:
            out_name = f"repaired_{os.path.basename(src)}"
            out_path = os.path.join(out_dir, out_name)
            repaired, repair_actions = ExcelDiagnosticEngine.repair(src, out_path)
    elif ext in (".docx", ".doc"):
        if WordDiagnosticEngine is None:
            send_json(handler, {"success": False, "error": "Word diagnostic engine could not be loaded"}, status=500)
            return
        issues, metrics = WordDiagnosticEngine.diagnose(src)
        if repair_flag:
            out_name = f"repaired_{os.path.basename(src)}"
            out_path = os.path.join(out_dir, out_name)
            repaired, repair_actions = WordDiagnosticEngine.repair(src, out_path)
    elif ext in (".pptx", ".potx"):
        if PowerPointDiagnosticEngine is None:
            send_json(handler, {"success": False, "error": "PowerPoint diagnostic engine could not be loaded"}, status=500)
            return
        issues, metrics = PowerPointDiagnosticEngine.diagnose(src)
        if repair_flag:
            out_name = f"repaired_{os.path.basename(src)}"
            out_path = os.path.join(out_dir, out_name)
            repaired, repair_actions = PowerPointDiagnosticEngine.repair(src, out_path)
    elif ext in (".drawio", ".xml", ".svg"):
        if DiagramDiagnosticEngine is None:
            send_json(handler, {"success": False, "error": "Diagram diagnostic engine could not be loaded"}, status=500)
            return
        issues, metrics = DiagramDiagnosticEngine.diagnose_diagram_file(src)
    elif ext == ".pdf":
        pass
    else:
        send_json(handler, {"success": False, "error": f"Unsupported format for QA audit: '{ext}'"}, status=400)
        return

    security_flag = bool(body.get("security", False))
    deep_cdr_flag = bool(body.get("deep_cdr", True))
    redact_pii_flag = bool(body.get("redact_pii", False))
    if security_flag:
        try:
            from tools.unified_qa_diagnostic import DocumentSecurityDiagnosticEngine

            sec_issues, sec_metrics = DocumentSecurityDiagnosticEngine.diagnose(src)
            issues.extend(sec_issues)
            metrics["security"] = sec_metrics
            if repair_flag and (sec_issues or deep_cdr_flag or redact_pii_flag):
                if not out_name:
                    out_name = f"repaired_{os.path.basename(src)}"
                    out_path = os.path.join(out_dir, out_name)
                from core.security.sanitizer import sanitize_document

                san_res = sanitize_document(
                    out_path if (out_path and os.path.exists(out_path)) else src,
                    output_path=out_path,
                    deep_cdr=deep_cdr_flag,
                    redact_pii=redact_pii_flag,
                )
                if san_res.get("success"):
                    repaired = True
                    repair_actions.extend(san_res.get("actions_taken", []))
                    metrics["cdr_metrics"] = san_res.get("metrics", {})
        except Exception as exc:
            metrics["security_error"] = str(exc)
            issues.append(
                {
                    "severity": "CRITICAL",
                    "code": "ERR_SEC_AUDIT_FAIL",
                    "message": f"Security scan or sanitization failed: {exc}",
                }
            )

    def _issue_severity(item: Any) -> str:
        if isinstance(item, dict):
            return str(item.get("severity", "")).upper()
        return str(getattr(item, "severity", "")).upper()

    critical_count = sum(1 for i in issues if _issue_severity(i) == "CRITICAL")
    warning_count = sum(1 for i in issues if _issue_severity(i) == "WARNING")
    has_security_error = bool(metrics.get("security_error"))
    res: Dict[str, Any] = {
        "success": True,
        "target_file": os.path.basename(src),
        "format": ext,
        "elapsed": round(time.time() - t0, 3),
        "total_issues": len(issues),
        "critical_count": critical_count,
        "warning_count": warning_count,
        "passed": (critical_count == 0) and not has_security_error,
        "metrics": metrics,
        "issues": [
            i if isinstance(i, dict) else (i.to_dict() if hasattr(i, "to_dict") else vars(i))
            for i in issues
        ],
        "repaired": repaired,
        "repair_actions": repair_actions,
        "security_scanned": security_flag,
    }
    if repaired and out_name:
        res["download_url"] = download_url_for(out_name)
        res["repaired_file"] = out_name
    send_json(handler, res)


@router.post("/api/security/scan")
def handle_security_scan(handler: Any) -> None:
    from core.security.document_auditor import DocumentSecurityAuditor

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Target document not found: {raw_src}"}, status=400)
        return
    try:
        report = DocumentSecurityAuditor().audit_file(src)
        send_json(handler, {"success": True, "report": report.to_dict()})
    except Exception as exc:
        send_json(handler, {"success": False, "error": str(exc)}, status=500)


@router.post("/api/security/sanitize")
def handle_security_sanitize(handler: Any) -> None:
    from core.security.sanitizer import DocumentSanitizer

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Target document not found: {raw_src}"}, status=400)
        return

    base_name = os.path.basename(src)
    out_name = f"sanitized_{base_name}"
    out_path = os.path.join(get_output_dir(), out_name)
    try:
        res = DocumentSanitizer().sanitize(
            src,
            output_path=out_path,
            defuse_formulas=bool(body.get("defuse_formulas", True)),
            strip_metadata=bool(body.get("strip_metadata", True)),
            unhide_sheets=bool(body.get("unhide_sheets", True)),
            deep_cdr=bool(body.get("deep_cdr", True)),
            redact_pii=bool(body.get("redact_pii", False)),
            pii_types=body.get("pii_types"),
        )
        res["download_url"] = download_url_for(out_name)
        res["sanitized_file"] = out_name
        send_json(handler, res)
    except Exception as exc:
        send_json(handler, {"success": False, "error": str(exc)}, status=500)


@router.post("/api/security/clean-before-send")
def handle_security_clean_before_send(handler: Any) -> None:
    """1-click external delivery finalizer (DOCX revisions/comments, XLSX paste values, PDF flatten/PDF-A, PPTX notes)."""
    from core.security.clean_before_send import clean_before_send

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "input_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Target document not found: {raw_src}"}, status=400)
        return

    stem, ext = os.path.splitext(os.path.basename(src))
    out_ext = ".docx" if ext.lower() == ".docm" else (".xlsx" if ext.lower() == ".xlsm" else (".pptx" if ext.lower() == ".pptm" else ext.lower()))
    out_name = f"clean_send_{stem}{out_ext}"
    out_path = os.path.join(get_output_dir(), out_name)
    try:
        res = clean_before_send(
            src,
            output_path=out_path,
            redact_pii=bool(body.get("redact_pii", False)),
            paste_excel_values=bool(body.get("paste_excel_values", False)),
            strip_pptx_notes=bool(body.get("strip_pptx_notes", False)),
            compress_pptx=bool(body.get("compress_pptx", False)),
            convert_pdfa=bool(body.get("convert_pdfa", False)),
        )
        res["filename"] = out_name
        res["sanitized_file"] = out_name
        res["download_url"] = download_url_for(out_name)
        send_json(handler, res)
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi Clean Before Send: {exc}"}, status=500)
