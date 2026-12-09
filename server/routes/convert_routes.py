# -*- coding: utf-8 -*-
"""
server.routes.convert_routes — Universal Document Conversion, Batch Zipping, OCR & Workflow Pipeline Endpoints.
"""

from __future__ import annotations

import os
import shutil
import tempfile
import time
import urllib.parse
import zipfile
from typing import Any, Dict, List, Optional

from .base import (
    ALLOWED_CONVERT_EXTS,
    download_url_for,
    get_output_dir,
    read_json_body,
    resolve_body_file,
    resolve_safe_output_path,
    resolve_workspace_file,
    router,
    sanitize_target_ext,
    send_error,
    send_json,
)


def _record_safe(task_type: str, source_name: str, out_name: str, out_path: str) -> None:
    try:
        from server.db import record_history
        record_history(task_type, source_name, out_name, out_path)
    except Exception:
        pass


@router.post("/api/convert")
def handle_convert(handler: Any) -> None:
    """Universal conversion across PDF, DOCX, Markdown, HTML, XLSX and PPTX."""
    from core.converter.engine import convert_universal

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(
        body,
        ("source_path", "input_path", "filepath", "file_path", "docx_path", "pdf_path", "filename"),
    )
    if not src:
        send_json(handler, {"success": False, "error": f"Source file not found: {raw_src}"}, status=400)
        return

    try:
        dest_ext = sanitize_target_ext(
            body.get("target_ext"),
            default_ext=".docx",
            allowed_exts=ALLOWED_CONVERT_EXTS,
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return
    pages = body.get("page_range")
    conv_theme = body.get("theme")
    conv_page_size = body.get("page_size")
    conv_cover = bool(body.get("cover_page", False))
    conv_deck_scope = body.get("deck_scope")

    base_name = os.path.splitext(os.path.basename(src))[0]
    target_path = os.path.join(get_output_dir(), f"{base_name}_converted{dest_ext}")

    ok, res, elap = convert_universal(
        source_path=src,
        target_path=target_path,
        target_ext=dest_ext,
        page_range=pages,
        theme=conv_theme,
        cover_page=conv_cover,
        page_size=conv_page_size,
        deck_scope=conv_deck_scope,
    )

    if not ok:
        send_json(handler, {"success": False, "error": res, "result_path": res, "elapsed": elap}, status=500)
        return

    out_name = os.path.basename(res)
    quoted_out = urllib.parse.quote(out_name)
    _record_safe("convert", os.path.basename(src), out_name, res)
    send_json(
        handler,
        {
            "success": True,
            "result_path": res,
            "filename": out_name,
            "output_file": out_name,
            "download_url": f"/api/download/{quoted_out}",
            "preview_url": f"/api/preview/{quoted_out}",
            "elapsed": elap,
        },
    )


@router.post("/api/batch/convert")
def handle_batch_convert(handler: Any) -> None:
    """Converts multiple uploaded workspace files to target_ext and packages outputs into a single ZIP."""
    from core.converter.engine import convert_universal

    body = read_json_body(handler)
    raw_inputs = body.get("file_paths") or body.get("files") or body.get("inputs") or []
    if not isinstance(raw_inputs, list) or not raw_inputs:
        send_error(handler, "Cần danh sách 'file_paths' hoặc 'inputs' để chuyển đổi hàng loạt.", status=400)
        return

    resolved_files: List[str] = []
    for item in raw_inputs:
        resolved = resolve_workspace_file(str(item))
        if resolved:
            resolved_files.append(resolved)

    if not resolved_files:
        send_error(handler, "Không tìm thấy tệp hợp lệ nào trong danh sách đầu vào.", status=400)
        return

    out_dir = get_output_dir()
    try:
        dest_ext = sanitize_target_ext(
            body.get("target_ext"),
            default_ext=".docx",
            allowed_exts=ALLOWED_CONVERT_EXTS,
        )
        zip_name, zip_path = resolve_safe_output_path(
            out_dir,
            body.get("output_name"),
            f"batch_converted_{int(time.time())}.zip",
            required_ext=".zip",
        )
    except ValueError as ex:
        send_error(handler, str(ex), status=400)
        return

    t0 = time.time()

    results: List[Dict[str, Any]] = []
    succeeded_paths: List[str] = []

    import concurrent.futures
    max_workers = min(4, max(1, int(os.environ.get("MAX_JOB_WORKERS", "2"))))

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp_dir:
        def _convert_one(idx_src: tuple[int, str]) -> tuple[Dict[str, Any], Optional[str]]:
            idx, src = idx_src
            base_name = os.path.splitext(os.path.basename(src))[0]
            target_path = os.path.join(tmp_dir, f"{base_name}_converted_{idx}{dest_ext}")
            try:
                ok, res, elap = convert_universal(
                    source_path=src,
                    target_path=target_path,
                    target_ext=dest_ext,
                    page_range=body.get("page_range"),
                    theme=body.get("theme"),
                    cover_page=bool(body.get("cover_page", False)),
                    page_size=body.get("page_size"),
                    deck_scope=body.get("deck_scope"),
                )
                if ok and os.path.isfile(res):
                    clean_res = os.path.join(tmp_dir, f"{base_name}_converted{dest_ext}")
                    if os.path.abspath(res) != os.path.abspath(clean_res) and not os.path.exists(clean_res):
                        try:
                            os.replace(res, clean_res)
                            res = clean_res
                        except OSError:
                            pass
                    return (
                        {
                            "source": os.path.basename(src),
                            "success": True,
                            "output_file": os.path.basename(res),
                            "elapsed": elap,
                        },
                        res,
                    )
                return (
                    {"source": os.path.basename(src), "success": False, "error": str(res)},
                    None,
                )
            except Exception as exc:
                return (
                    {"source": os.path.basename(src), "success": False, "error": str(exc)},
                    None,
                )

        if len(resolved_files) > 1 and max_workers > 1:
            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
                for item_res, out_p in pool.map(_convert_one, enumerate(resolved_files, start=1)):
                    results.append(item_res)
                    if out_p:
                        succeeded_paths.append(out_p)
        else:
            for item_res, out_p in map(_convert_one, enumerate(resolved_files, start=1)):
                results.append(item_res)
                if out_p:
                    succeeded_paths.append(out_p)

        if not succeeded_paths:
            send_json(
                handler,
                {
                    "success": False,
                    "error": "Không có tệp nào được chuyển đổi thành công.",
                    "results": results,
                },
                status=500,
            )
            return

        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            used_names: Dict[str, int] = {}
            for fp in succeeded_paths:
                arcname = os.path.basename(fp)
                if arcname in used_names:
                    used_names[arcname] += 1
                    stem, ext = os.path.splitext(arcname)
                    arcname = f"{stem}_{used_names[arcname]}{ext}"
                else:
                    used_names[arcname] = 1
                zf.write(fp, arcname=arcname)

    _record_safe("batch_convert", f"{len(resolved_files)} files", zip_name, zip_path)
    send_json(
        handler,
        {
            "success": True,
            "filename": zip_name,
            "output_file": zip_name,
            "download_url": download_url_for(zip_name),
            "total_files": len(resolved_files),
            "succeeded_count": len(succeeded_paths),
            "failed_count": len(resolved_files) - len(succeeded_paths),
            "results": results,
            "elapsed": round(time.time() - t0, 3),
        },
    )


@router.post("/api/doc/inspect-scanned")
@router.post("/api/ocr/inspect-scanned")
def handle_inspect_scanned_pdf(handler: Any) -> None:
    """Checks whether a PDF contains scanned raster pages requiring OCR."""
    from core.converter.ocr_pipeline import is_scanned_pdf

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"File not found: {raw_src}"}, status=400)
        return
    is_scanned, stats = is_scanned_pdf(src)
    send_json(handler, {"success": True, "is_scanned": is_scanned, "stats": stats})


@router.post("/api/ocr/scan")
@router.post("/api/ocr-scan")
def handle_ocr_scan(handler: Any) -> None:
    """Runs Vietnamese OCR scan recovery with red-stamp filtering and deskewing."""
    from core.converter.ocr_pipeline import VietnameseOcrPipeline

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("file_path", "filepath", "input_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Input file not found: {raw_src}"}, status=400)
        return

    lang = body.get("lang", "vie+eng")
    filter_stamp = bool(body.get("filter_red_stamp", True))
    deskew_flag = bool(body.get("deskew", True))
    out_format = str(body.get("format", "md")).lower()

    base_name = os.path.splitext(os.path.basename(src))[0]
    if out_format == "docx":
        out_ext = ".docx"
    elif out_format == "pdf":
        out_ext = ".pdf"
    else:
        out_ext = ".md"
    out_name = f"{base_name}_ocr{out_ext}"
    out_path = os.path.join(get_output_dir(), out_name)

    pipeline = VietnameseOcrPipeline(lang=lang, filter_red_stamp=filter_stamp, deskew=deskew_flag)
    res = pipeline.process_document(src, output_path=out_path)
    res["download_url"] = download_url_for(out_name)
    res["filename"] = out_name
    _record_safe("ocr_scan", os.path.basename(src), out_name, out_path)
    summary = {k: v for k, v in res.items() if k != "pages"}
    send_json(handler, summary)


@router.post("/api/pipeline/run")
def handle_pipeline_run(handler: Any) -> None:
    """Executes a declarative multi-step workflow pipeline on an input document."""
    from core.pipeline import run_pipeline

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Input file not found: {raw_src}"}, status=400)
        return

    spec = body.get("pipeline_spec") or body.get("spec")
    if not spec:
        send_json(handler, {"success": False, "error": "pipeline_spec is required"}, status=400)
        return

    out_dir = get_output_dir()
    stem = os.path.splitext(os.path.basename(src))[0]
    from core.pipeline.engine import WorkflowPipeline

    pipe = WorkflowPipeline(spec)
    final_ext = os.path.splitext(src)[1].lower()
    for st in pipe.steps:
        final_ext = pipe._determine_step_ext(final_ext, st.get("action", ""), st.get("params", {}))
    out_name = f"{stem}_pipeline_out{final_ext}"
    target_out = os.path.join(out_dir, out_name)

    res = pipe.run(src, output_path=target_out, work_dir=out_dir)
    out_file = res.get("output_file", target_out)
    out_name = os.path.basename(out_file)
    if out_file and os.path.isfile(out_file):
        _record_safe("pipeline_run", os.path.basename(src), out_name, out_file)

    res["output_path"] = out_file
    res["filename"] = out_name
    res["download_url"] = download_url_for(out_name)
    send_json(handler, res)


@router.post("/api/pipeline/run-batch")
def handle_pipeline_run_batch(handler: Any) -> None:
    """Executes a declarative multi-step workflow pipeline over multiple files and bundles a ZIP."""
    from core.pipeline import run_pipeline

    body = read_json_body(handler)
    raw_inputs = body.get("file_paths") or body.get("files") or body.get("inputs") or []
    resolved_files = [rf for item in raw_inputs if (rf := resolve_workspace_file(str(item))) is not None]
    if not resolved_files:
        send_json(handler, {"success": False, "error": "Cần chọn ít nhất 1 tệp hợp lệ để chạy Pipeline hàng loạt."}, status=400)
        return

    spec = body.get("pipeline_spec") or body.get("spec")
    if not spec:
        send_json(handler, {"success": False, "error": "pipeline_spec is required"}, status=400)
        return

    t0 = time.time()
    out_dir = get_output_dir()
    try:
        zip_name, zip_path = resolve_safe_output_path(
            out_dir,
            body.get("output_name"),
            f"pipeline_batch_{int(time.time())}.zip",
            required_ext=".zip",
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return

    results: List[Dict[str, Any]] = []
    produced_files: List[str] = []
    import concurrent.futures
    max_workers = min(4, max(1, int(os.environ.get("MAX_JOB_WORKERS", "2"))))

    with tempfile.TemporaryDirectory(prefix="ag_pipe_batch_") as tmp_dir:
        def _run_one(idx_src: tuple[int, str]) -> tuple[Dict[str, Any], Optional[str]]:
            idx, src = idx_src
            try:
                sub_dir = os.path.join(tmp_dir, f"item_{idx}")
                os.makedirs(sub_dir, exist_ok=True)
                res = run_pipeline(src, spec, work_dir=sub_dir)
                out_f = res.get("output_file", "")
                if out_f and os.path.isfile(out_f):
                    return (
                        {"source": os.path.basename(src), "success": True, "output_file": os.path.basename(out_f)},
                        out_f,
                    )
                return (
                    {"source": os.path.basename(src), "success": False, "error": "Không tạo được tệp đầu ra"},
                    None,
                )
            except Exception as exc:
                return ({"source": os.path.basename(src), "success": False, "error": str(exc)}, None)

        if len(resolved_files) > 1 and max_workers > 1:
            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
                for item_res, out_f in pool.map(_run_one, enumerate(resolved_files, start=1)):
                    results.append(item_res)
                    if out_f:
                        produced_files.append(out_f)
        else:
            for item_res, out_f in map(_run_one, enumerate(resolved_files, start=1)):
                results.append(item_res)
                if out_f:
                    produced_files.append(out_f)

        if not produced_files:
            send_json(handler, {"success": False, "error": "Không có tệp nào hoàn thành Pipeline.", "results": results}, status=500)
            return

        used_names: Dict[str, int] = {}
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for fp in produced_files:
                base = os.path.basename(fp)
                cnt = used_names.get(base, 0)
                used_names[base] = cnt + 1
                arcname = base if cnt == 0 else f"{os.path.splitext(base)[0]}_{cnt}{os.path.splitext(base)[1]}"
                zf.write(fp, arcname=arcname)

    _record_safe("pipeline_batch", f"{len(resolved_files)} files", zip_name, zip_path)
    send_json(
        handler,
        {
            "success": True,
            "filename": zip_name,
            "output_path": zip_path,
            "download_url": download_url_for(zip_name),
            "total_files": len(resolved_files),
            "succeeded_count": len(produced_files),
            "failed_count": len(resolved_files) - len(produced_files),
            "results": results,
            "elapsed": round(time.time() - t0, 3),
        },
    )


@router.post("/api/image/enhance")
def handle_image_enhance(handler: Any) -> None:
    """Flatten perspective, optically deblur (Richardson-Lucy), and upscale photos or scanned documents."""
    from core.converter.image_enhancer import enhance_document_or_photo

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(
        body, ("file_path", "filepath", "input_path", "source_path", "filename")
    )
    if not src:
        send_json(handler, {"success": False, "error": f"Input file not found: {raw_src}"}, status=400)
        return

    mode = str(body.get("mode", "natural")).strip().lower()
    try:
        scale = int(body.get("scale", 2))
    except (TypeError, ValueError):
        send_error(handler, "scale phải là số nguyên (1, 2 hoặc 4).", status=400)
        return

    auto_crop = bool(body.get("auto_crop_perspective", True))
    corners = body.get("corners")
    try:
        deblur_strength = float(body.get("deblur_strength", 0.55))
    except (TypeError, ValueError):
        send_error(handler, "deblur_strength phải là số thực trong khoảng [0.0, 1.0].", status=400)
        return

    add_film_grain = bool(body.get("add_film_grain", True))
    filter_red_stamp = bool(body.get("filter_red_stamp", False))
    out_fmt = str(body.get("output_format", "png")).strip().lower().lstrip(".")
    ext = "jpg" if out_fmt in ("jpg", "jpeg") else "png"

    base_name = os.path.splitext(os.path.basename(src))[0]
    out_name = f"{base_name}_enhanced_{mode}_{scale}x.{ext}"
    out_path = os.path.join(get_output_dir(), out_name)

    try:
        res = enhance_document_or_photo(
            input_path=src,
            output_path=out_path,
            mode=mode,
            scale=scale,
            auto_crop_perspective=auto_crop,
            corners=corners,
            deblur_strength=deblur_strength,
            add_film_grain=add_film_grain,
            filter_red_stamp=filter_red_stamp,
            output_format=ext,
            cloud_api_key=body.get("cloud_api_key"),
            cloud_prompt=body.get("cloud_prompt"),
        )
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
        return
    except Exception as exc:
        send_json(handler, {"success": False, "error": str(exc)}, status=500)
        return

    res["filename"] = out_name
    res["output_file"] = out_name
    res["download_url"] = download_url_for(out_name)
    res["preview_url"] = f"/api/preview/{urllib.parse.quote(out_name)}"
    _record_safe("image_enhance", os.path.basename(src), out_name, out_path)
    send_json(handler, res)


@router.post("/api/email/inspect")
def handle_email_inspect(handler: Any) -> None:
    """Parse `.eml` / `.msg` metadata, body summary, and attachment descriptors."""
    from core.converter.email_handler import parse_email_file

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(
        body, ("file_path", "filepath", "input_path", "source_path", "filename")
    )
    if not src:
        send_error(handler, f"Không tìm thấy tệp Email: {raw_src}", status=400)
        return
    try:
        info = parse_email_file(src)
        send_json(handler, {"success": True, **info})
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi đọc tệp Email: {exc}", status=500)


@router.post("/api/email/extract-attachments")
def handle_email_extract_attachments(handler: Any) -> None:
    """Extract all safe attachments from an `.eml` / `.msg` email into a .ZIP bundle."""
    from .base import build_output_filepath
    from core.converter.email_handler import extract_email_attachments, parse_email_file

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(
        body, ("file_path", "filepath", "input_path", "source_path", "filename")
    )
    if not src:
        send_error(handler, f"Không tìm thấy tệp Email: {raw_src}", status=400)
        return
    try:
        meta = parse_email_file(src)
        if not meta.get("attachment_count"):
            send_error(handler, "Email này không chứa tệp đính kèm nào.", status=400)
            return

        zip_name, zip_path = build_output_filepath(src, "attachments", ext=".zip")
        res = extract_email_attachments(src, output_zip_path=zip_path)
        _record_safe("email_attachments", os.path.basename(src), zip_name, zip_path)
        send_json(
            handler,
            {
                "success": True,
                "filename": zip_name,
                "output_path": zip_path,
                "download_url": download_url_for(zip_name),
                **res,
            },
        )
    except ValueError as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi tách tệp đính kèm Email: {exc}", status=500)
