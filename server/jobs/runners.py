# -*- coding: utf-8 -*-
"""
server.jobs.runners — Background Job Action Dispatcher & Cross-Process Entrypoints (v6.0).

Supports:
- Thread-mode & ProcessPool-mode job execution without pickling `threading.Event` or queues
- Cooperative cancellation via SQLite WAL status polling (`is_job_cancelled(db_path, job_id)`)
- Actions: `convert`, `batch-convert`, `ocr-scan`, `image-enhance`, `mail-merge`,
  `pipeline-run`, `pipeline-batch`, `docx-to-pptx`, `pdf-to-pptx`, `render-diagram`
"""

from __future__ import annotations

import concurrent.futures
import os
import shutil
import sqlite3
import sys
import tempfile
import threading
import time
import urllib.parse
import zipfile
from typing import Any, Callable, Dict, Optional

from core.converter.engine import convert_universal
try:
    from core.pptx.docx_to_pptx import convert_docx_to_pptx, convert_pdf_to_pptx
    HAS_PPTX = True
except (ImportError, ValueError, ModuleNotFoundError):
    HAS_PPTX = False
    convert_docx_to_pptx = None  # type: ignore
    convert_pdf_to_pptx = None  # type: ignore
from server.db import get_db_path, record_history
from server.routes.base import get_output_dir, resolve_workspace_file


class JobCancelledError(RuntimeError):
    """Raised when a running background job is cooperatively cancelled."""


def is_job_cancelled(db_path: Optional[str], job_id: Optional[str]) -> bool:
    """
    Cross-process safe cancellation check backed directly by SQLite WAL.
    Works across both `ThreadPoolExecutor` and `ProcessPoolExecutor` boundaries.
    """
    if not db_path or not job_id or not os.path.isfile(db_path):
        return False
    try:
        with sqlite3.connect(db_path, timeout=2.0) as conn:
            row = conn.execute(
                "SELECT status FROM system_job_queue WHERE job_id = ?", (job_id,)
            ).fetchone()
            return bool(row and row[0] == "cancelled")
    except sqlite3.Error:
        return False


def _export_pptx_slides(pptx_path: str, output_dir: str, slides_arg: Any = "all") -> list[dict[str, Any]]:
    from server.app import export_pptx_slides

    return export_pptx_slides(pptx_path, output_dir, slides_arg=slides_arg)


def _resolve_input(path_val: Any) -> Optional[str]:
    if not path_val:
        return None
    resolved = resolve_workspace_file(str(path_val))
    if resolved:
        return resolved
    # Maintain compatibility with explicit temp-dir inputs from callers/tests
    from server.app import resolve_file_path

    return resolve_file_path(str(path_val))


def execute_job_action(
    action: str,
    payload: Dict[str, Any],
    cb: Callable[[float, str], None],
    *,
    db_path: Optional[str] = None,
    job_id: Optional[str] = None,
) -> Any:
    """Execute one asynchronous studio job action with progress & cancellation guards."""
    output_dir = get_output_dir()

    def _guarded_cb(pct: float, msg: str) -> None:
        if is_job_cancelled(db_path, job_id):
            raise JobCancelledError(f"Job {job_id} was cancelled by user.")
        cb(pct, msg)

    _guarded_cb(5.0, f"Đang khởi chạy tác vụ '{action}'...")
    act = action.lower()

    if act in ("convert", "universal-convert"):
        src_param = (
            payload.get("source_path")
            or payload.get("input_path")
            or payload.get("filepath")
            or payload.get("file_path")
            or payload.get("filename")
        )
        src = _resolve_input(src_param)
        if not src:
            raise FileNotFoundError(f"Source file not found: {src_param}")

        dest_ext = payload.get("target_ext", ".docx")
        pages = payload.get("page_range")
        base_name = os.path.splitext(os.path.basename(src))[0]
        target_path = os.path.join(output_dir, f"{base_name}_converted{dest_ext}")

        ok, res, elap = convert_universal(
            source_path=src,
            target_path=target_path,
            target_ext=dest_ext,
            page_range=pages,
            theme=payload.get("theme"),
            cover_page=bool(payload.get("cover_page", False)),
            page_size=payload.get("page_size"),
            deck_scope=payload.get("deck_scope"),
            progress_callback=_guarded_cb,
        )
        if not ok:
            raise RuntimeError(res)

        out_name = os.path.basename(res)
        file_sz = os.path.getsize(res) if os.path.isfile(res) else 0
        record_history("convert", os.path.basename(src), out_name, res, file_sz)
        return {
            "filename": out_name,
            "download_url": f"/api/download/{urllib.parse.quote(out_name)}",
            "preview_url": f"/api/preview/{urllib.parse.quote(out_name)}",
            "elapsed": elap,
        }

    if act in ("ocr-scan", "ocr_scan"):
        from core.converter.ocr_pipeline import VietnameseOcrPipeline

        src_param = (
            payload.get("file_path")
            or payload.get("filepath")
            or payload.get("input_path")
            or payload.get("filename")
        )
        src = _resolve_input(src_param)
        if not src:
            raise FileNotFoundError(f"Input file not found: {src_param}")

        _guarded_cb(15.0, "Đang khởi tạo pipeline OCR tiếng Việt...")
        lang = payload.get("lang", "vie+eng")
        filter_stamp = bool(payload.get("filter_red_stamp", True))
        deskew_flag = bool(payload.get("deskew", True))
        out_format = str(payload.get("format", "md")).lower()
        out_ext = ".docx" if out_format == "docx" else (".pdf" if out_format == "pdf" else ".md")
        base_name = os.path.splitext(os.path.basename(src))[0]
        out_name = f"{base_name}_ocr{out_ext}"
        out_path = os.path.join(output_dir, out_name)

        _guarded_cb(45.0, "Đang nhận dạng ký tự & lọc dấu đỏ...")
        pipeline = VietnameseOcrPipeline(lang=lang, filter_red_stamp=filter_stamp, deskew=deskew_flag)
        res = pipeline.process_document(src, output_path=out_path)
        file_sz = os.path.getsize(out_path) if os.path.isfile(out_path) else 0
        record_history("ocr_scan", os.path.basename(src), out_name, out_path, file_sz)
        summary = {k: v for k, v in res.items() if k != "pages"}
        summary["filename"] = out_name
        summary["download_url"] = f"/api/download/{urllib.parse.quote(out_name)}"
        return summary

    if act in ("image-enhance", "image_enhance"):
        from core.converter.image_enhancer import enhance_document_or_photo

        src_param = (
            payload.get("file_path")
            or payload.get("filepath")
            or payload.get("input_path")
            or payload.get("filename")
        )
        src = _resolve_input(src_param)
        if not src:
            raise FileNotFoundError(f"Input file not found: {src_param}")

        _guarded_cb(20.0, "Đang nắn phẳng phối cảnh & khử nhiễu ảnh...")
        mode = str(payload.get("mode", "natural")).strip().lower()
        scale = int(payload.get("scale", 2))
        out_fmt = str(payload.get("output_format", "png")).strip().lower().lstrip(".")
        ext = "jpg" if out_fmt in ("jpg", "jpeg") else "png"
        base_name = os.path.splitext(os.path.basename(src))[0]
        out_name = f"{base_name}_enhanced_{mode}_{scale}x.{ext}"
        out_path = os.path.join(output_dir, out_name)

        _guarded_cb(60.0, "Đang khử nhòe quang học Richardson-Lucy & nâng độ phân giải...")
        res = enhance_document_or_photo(
            input_path=src,
            output_path=out_path,
            mode=mode,
            scale=scale,
            auto_crop_perspective=bool(payload.get("auto_crop_perspective", True)),
            corners=payload.get("corners"),
            deblur_strength=float(payload.get("deblur_strength", 0.55)),
            add_film_grain=bool(payload.get("add_film_grain", True)),
            filter_red_stamp=bool(payload.get("filter_red_stamp", False)),
            output_format=ext,
            cloud_api_key=payload.get("cloud_api_key"),
            cloud_prompt=payload.get("cloud_prompt"),
        )
        file_sz = os.path.getsize(out_path) if os.path.isfile(out_path) else 0
        record_history("image_enhance", os.path.basename(src), out_name, out_path, file_sz)
        res["filename"] = out_name
        res["download_url"] = f"/api/download/{urllib.parse.quote(out_name)}"
        res["preview_url"] = f"/api/preview/{urllib.parse.quote(out_name)}"
        return res

    if act in ("mail-merge", "mail_merge"):
        from core.docx.mail_merge import execute_mail_merge

        tpl_param = payload.get("template") or payload.get("template_path")
        tpl = _resolve_input(tpl_param)
        if not tpl:
            raise FileNotFoundError(f"Template file not found: {tpl_param}")

        data_param = payload.get("data") or payload.get("data_source")
        data_source = _resolve_input(data_param) if isinstance(data_param, str) else data_param
        if isinstance(data_param, str) and not data_source:
            data_source = data_param
        if not data_source:
            raise ValueError("data or data_source is required")

        _guarded_cb(30.0, "Đang trộn thư hàng loạt từ khuôn mẫu Word...")
        out_dir = payload.get("output_dir") or os.path.join(output_dir, "generated_mail_merge")
        zip_name = payload.get("zip")
        zip_path = os.path.join(output_dir, zip_name) if zip_name else None
        res = execute_mail_merge(
            template_path=tpl,
            data_source=data_source,
            output_dir=out_dir,
            filename_pattern=payload.get("pattern"),
            zip_output=zip_path,
            field_mapping=payload.get("field_mapping") or payload.get("mapping"),
        )
        if res.get("zip_path"):
            z_name = os.path.basename(res["zip_path"])
            res["download_url"] = f"/api/download/{urllib.parse.quote(z_name)}"
            res["filename"] = z_name
        return res

    if act in ("pipeline-run", "pipeline_run"):
        from core.pipeline.engine import WorkflowPipeline

        input_param = (
            payload.get("input_path")
            or payload.get("file_path")
            or payload.get("filepath")
            or payload.get("filename")
        )
        src = _resolve_input(input_param)
        if not src:
            raise FileNotFoundError(f"Input file not found: {input_param}")
        spec = payload.get("pipeline_spec") or payload.get("spec")
        if not spec:
            raise ValueError("pipeline_spec is required")

        _guarded_cb(25.0, "Đang thực thi chuỗi tác vụ Workflow Pipeline...")
        pipe = WorkflowPipeline(spec)
        final_ext = os.path.splitext(src)[1].lower()
        for st in pipe.steps:
            final_ext = pipe._determine_step_ext(final_ext, st.get("action", ""), st.get("params", {}))
        stem = os.path.splitext(os.path.basename(src))[0]
        target_out = os.path.join(output_dir, f"{stem}_pipeline_out{final_ext}")

        res = pipe.run(src, output_path=target_out, work_dir=output_dir)
        out_file = res.get("output_file", target_out)
        out_name = os.path.basename(out_file)
        if out_file and os.path.isfile(out_file):
            file_sz = os.path.getsize(out_file)
            record_history("pipeline_run", os.path.basename(src), out_name, out_file, file_sz)
        res["output_path"] = out_file
        res["filename"] = out_name
        res["download_url"] = f"/api/download/{urllib.parse.quote(out_name)}"
        return res

    if act in ("pipeline-batch", "pipeline_batch"):
        from core.pipeline import run_pipeline

        raw_inputs = payload.get("file_paths") or payload.get("files") or payload.get("inputs") or []
        resolved_files = [rf for item in raw_inputs if (rf := _resolve_input(str(item))) is not None]
        if not resolved_files:
            raise ValueError("No valid input files found for batch pipeline")
        spec = payload.get("pipeline_spec") or payload.get("spec")
        if not spec:
            raise ValueError("pipeline_spec is required")

        zip_name = str(payload.get("output_name") or f"pipeline_batch_{int(time.time())}.zip")
        if not zip_name.lower().endswith(".zip"):
            zip_name += ".zip"
        zip_path = os.path.join(output_dir, zip_name)
        results = []
        produced_files = []
        total = len(resolved_files)
        max_workers = min(4, max(1, int(os.environ.get("MAX_JOB_WORKERS", "2"))))
        progress_lock = threading.Lock()
        done_count = 0

        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp_dir:
            def _run_pipe_item(idx_src: tuple[int, str]) -> tuple[Dict[str, Any], Optional[str]]:
                nonlocal done_count
                idx, src = idx_src
                if is_job_cancelled(db_path, job_id):
                    raise JobCancelledError(f"Job {job_id} was cancelled.")
                try:
                    sub_dir = os.path.join(tmp_dir, f"item_{idx}")
                    os.makedirs(sub_dir, exist_ok=True)
                    r_one = run_pipeline(src, spec, work_dir=sub_dir)
                    out_f = r_one.get("output_file", "")
                    if out_f and os.path.isfile(out_f):
                        res_item = {"source": os.path.basename(src), "success": True, "output_file": os.path.basename(out_f)}, out_f
                    else:
                        res_item = {"source": os.path.basename(src), "success": False, "error": "Không có tệp kết quả"}, None
                except Exception as exc:
                    res_item = {"source": os.path.basename(src), "success": False, "error": str(exc)}, None
                with progress_lock:
                    done_count += 1
                    _guarded_cb(
                        10.0 + (80.0 * done_count / total),
                        f"Đang chạy Pipeline ({done_count}/{total}): {os.path.basename(src)}",
                    )
                return res_item

            if total > 1 and max_workers > 1:
                with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
                    for item_res, out_f in pool.map(_run_pipe_item, enumerate(resolved_files, start=1)):
                        results.append(item_res)
                        if out_f:
                            produced_files.append(out_f)
            else:
                for item_res, out_f in map(_run_pipe_item, enumerate(resolved_files, start=1)):
                    results.append(item_res)
                    if out_f:
                        produced_files.append(out_f)

            if not produced_files:
                raise RuntimeError("Không có tệp nào hoàn thành Pipeline hàng loạt.")
            used_names: Dict[str, int] = {}
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for fp in produced_files:
                    base = os.path.basename(fp)
                    cnt = used_names.get(base, 0)
                    used_names[base] = cnt + 1
                    arcname = base if cnt == 0 else f"{os.path.splitext(base)[0]}_{cnt}{os.path.splitext(base)[1]}"
                    zf.write(fp, arcname=arcname)

        record_history("pipeline_batch", f"{len(resolved_files)} files", zip_name, zip_path)
        return {
            "success": True,
            "filename": zip_name,
            "output_path": zip_path,
            "download_url": f"/api/download/{urllib.parse.quote(zip_name)}",
            "total_files": len(resolved_files),
            "succeeded_count": len(produced_files),
            "failed_count": len(resolved_files) - len(produced_files),
            "results": results,
        }

    if act in ("batch-convert", "batch_convert"):
        raw_inputs = payload.get("file_paths") or payload.get("files") or payload.get("inputs") or []
        resolved_files = [rf for item in raw_inputs if (rf := _resolve_input(str(item))) is not None]
        if not resolved_files:
            raise ValueError("No valid input files found for batch conversion")

        dest_ext = str(payload.get("target_ext") or ".docx").strip()
        if not dest_ext.startswith("."):
            dest_ext = f".{dest_ext}"

        zip_name = str(payload.get("output_name") or f"batch_converted_{int(time.time())}.zip")
        zip_path = os.path.join(output_dir, zip_name)
        results = []
        succeeded_paths = []
        total = len(resolved_files)
        max_workers = min(4, max(1, int(os.environ.get("MAX_JOB_WORKERS", "2"))))
        progress_lock = threading.Lock()
        done_count = 0

        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp_dir:
            def _run_conv_item(idx_src: tuple[int, str]) -> tuple[Dict[str, Any], Optional[str]]:
                nonlocal done_count
                idx, src = idx_src
                if is_job_cancelled(db_path, job_id):
                    raise JobCancelledError(f"Job {job_id} was cancelled.")
                base_name = os.path.splitext(os.path.basename(src))[0]
                target_path = os.path.join(tmp_dir, f"{base_name}_converted_{idx}{dest_ext}")
                try:
                    ok, res, elap = convert_universal(
                        source_path=src,
                        target_path=target_path,
                        target_ext=dest_ext,
                        page_range=payload.get("page_range"),
                        theme=payload.get("theme"),
                        cover_page=bool(payload.get("cover_page", False)),
                        page_size=payload.get("page_size"),
                        deck_scope=payload.get("deck_scope"),
                    )
                    if ok and os.path.isfile(res):
                        clean_res = os.path.join(tmp_dir, f"{base_name}_converted{dest_ext}")
                        if os.path.abspath(res) != os.path.abspath(clean_res) and not os.path.exists(clean_res):
                            try:
                                os.replace(res, clean_res)
                                res = clean_res
                            except OSError:
                                pass
                        out_tuple = (
                            {"source": os.path.basename(src), "success": True, "output_file": os.path.basename(res), "elapsed": elap},
                            res,
                        )
                    else:
                        out_tuple = ({"source": os.path.basename(src), "success": False, "error": str(res)}, None)
                except Exception as exc:
                    out_tuple = ({"source": os.path.basename(src), "success": False, "error": str(exc)}, None)
                with progress_lock:
                    done_count += 1
                    _guarded_cb(
                        10.0 + (80.0 * done_count / total),
                        f"Đang chuyển đổi ({done_count}/{total}): {os.path.basename(src)}",
                    )
                return out_tuple

            if total > 1 and max_workers > 1:
                with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
                    for item_res, out_p in pool.map(_run_conv_item, enumerate(resolved_files, start=1)):
                        results.append(item_res)
                        if out_p:
                            succeeded_paths.append(out_p)
            else:
                for item_res, out_p in map(_run_conv_item, enumerate(resolved_files, start=1)):
                    results.append(item_res)
                    if out_p:
                        succeeded_paths.append(out_p)

            if not succeeded_paths:
                raise RuntimeError("Không có tệp nào được chuyển đổi thành công trong lô.")
            used_names_conv: Dict[str, int] = {}
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for fp in succeeded_paths:
                    base = os.path.basename(fp)
                    cnt = used_names_conv.get(base, 0)
                    used_names_conv[base] = cnt + 1
                    arcname = base if cnt == 0 else f"{os.path.splitext(base)[0]}_{cnt}{os.path.splitext(base)[1]}"
                    zf.write(fp, arcname=arcname)

        file_sz = os.path.getsize(zip_path) if os.path.isfile(zip_path) else 0
        record_history("batch_convert", f"{total} files", zip_name, zip_path, file_sz)
        return {
            "filename": zip_name,
            "download_url": f"/api/download/{urllib.parse.quote(zip_name)}",
            "total_files": total,
            "succeeded_count": len(succeeded_paths),
            "failed_count": total - len(succeeded_paths),
            "results": results,
        }

    if act in ("docx-to-pptx", "pptx-build"):
        if not HAS_PPTX or convert_docx_to_pptx is None:
            raise RuntimeError("PPTX module is not installed or enabled in this edition.")
        src_param = payload.get("docx_path") or payload.get("source_path") or payload.get("filename")
        src = _resolve_input(src_param)
        if not src:
            raise FileNotFoundError(f"File not found: {src_param}")
        theme = payload.get("theme", "corporate_blue")
        base_name = os.path.splitext(os.path.basename(src))[0]
        target_pptx = os.path.join(output_dir, f"{base_name}_presentation.pptx")
        actual_path, _ = convert_docx_to_pptx(src, target_pptx, theme=theme, progress_callback=_guarded_cb)
        preview_list = _export_pptx_slides(actual_path, os.path.join(output_dir, "previews"))
        out_name = os.path.basename(actual_path)
        file_sz = os.path.getsize(actual_path) if os.path.isfile(actual_path) else 0
        record_history("docx_to_pptx", os.path.basename(src), out_name, actual_path, file_sz)
        return {
            "filename": out_name,
            "download_url": f"/api/download/{out_name}",
            "slides_count": len(preview_list),
            "previews": preview_list,
        }

    if act == "pdf-to-pptx":
        if not HAS_PPTX or convert_pdf_to_pptx is None:
            raise RuntimeError("PPTX module is not installed or enabled in this edition.")
        src_param = payload.get("pdf_path") or payload.get("source_path") or payload.get("filename")
        src = _resolve_input(src_param)
        if not src:
            raise FileNotFoundError(f"File not found: {src_param}")
        theme = payload.get("theme", "corporate_blue")
        pages = payload.get("page_range")
        base_name = os.path.splitext(os.path.basename(src))[0]
        target_pptx = os.path.join(output_dir, f"{base_name}_pdf_presentation.pptx")
        actual_path, _ = convert_pdf_to_pptx(src, target_pptx, theme=theme, page_range=pages, progress_callback=_guarded_cb)
        preview_list = _export_pptx_slides(actual_path, os.path.join(output_dir, "previews"))
        out_name = os.path.basename(actual_path)
        file_sz = os.path.getsize(actual_path) if os.path.isfile(actual_path) else 0
        record_history("pdf_to_pptx", os.path.basename(src), out_name, actual_path, file_sz)
        return {
            "filename": out_name,
            "download_url": f"/api/download/{out_name}",
            "slides_count": len(preview_list),
            "previews": preview_list,
        }

    if act in ("render-diagram", "diagram-render"):
        from core.diagrams.bridge import render_diagram_code_to_png

        code = (
            payload.get("code")
            or payload.get("mermaid_code")
            or payload.get("plantuml_code")
            or payload.get("xml_content")
            or ""
        )
        lang = payload.get("engine") or payload.get("type", "mermaid")
        _guarded_cb(20.0, f"Đang khởi động engine {lang}...")
        diag_res = render_diagram_code_to_png(code, lang, scale=payload.get("scale", 2))
        if not diag_res or not diag_res.get("png_path"):
            raise RuntimeError(f"Lỗi render sơ đồ {lang}")
        png_path = diag_res["png_path"]
        out_name = os.path.basename(png_path)
        dest_path = os.path.join(output_dir, out_name)
        shutil.copy2(png_path, dest_path)
        _guarded_cb(100.0, "Hoàn tất render sơ đồ!")
        file_sz = os.path.getsize(dest_path) if os.path.isfile(dest_path) else 0
        record_history("diagram_render", f"diag_{lang}", out_name, dest_path, file_sz)
        return {
            "filename": out_name,
            "download_url": f"/api/download/{out_name}",
            "preview_url": f"/api/preview/{out_name}",
            "dimensions_px": diag_res["dimensions_px"],
        }

    raise ValueError(f"Hành động không hợp lệ: {action}")


def run_job_action_in_process(
    action: str,
    payload: Dict[str, Any],
    db_path: str,
    job_id: str,
) -> Any:
    """
    Top-level picklable entrypoint executed inside `ProcessPoolExecutor` workers.
    Writes progress updates directly to SQLite WAL and checks `is_job_cancelled`
    between steps without passing `threading.Event` across process boundaries.
    """
    def _proc_progress_cb(pct: float, msg: str) -> None:
        if is_job_cancelled(db_path, job_id):
            raise JobCancelledError(f"Job {job_id} cancelled")
        try:
            with sqlite3.connect(db_path, timeout=5.0) as conn:
                conn.execute("PRAGMA journal_mode = WAL;")
                conn.execute("PRAGMA busy_timeout = 5000;")
                conn.execute(
                    "UPDATE system_job_queue SET progress = ?, message = ?, updated_at = ? "
                    "WHERE job_id = ? AND status != 'cancelled'",
                    (round(float(pct), 1), msg, time.time(), job_id),
                )
                conn.commit()
        except sqlite3.Error:
            pass

    return execute_job_action(
        action,
        payload,
        _proc_progress_cb,
        db_path=db_path,
        job_id=job_id,
    )
