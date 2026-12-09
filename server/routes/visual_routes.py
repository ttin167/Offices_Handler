# -*- coding: utf-8 -*-
"""
server.routes.visual_routes — Presentations, Technical Diagrams, AST Code-to-Diagram, Injection & Math Endpoints.
"""

from __future__ import annotations

import json
import os
import re
import time
import urllib.parse
from typing import Any, Optional

from .base import (
    download_url_for,
    get_output_dir,
    read_json_body,
    resolve_body_file,
    resolve_safe_output_path,
    resolve_workspace_file,
    router,
    send_json,
)


def _record_safe(task_type: str, source_name: str, out_name: str, out_path: str) -> None:
    try:
        from server.db import record_history
        record_history(task_type, source_name, out_name, out_path)
    except Exception:
        pass


def _render_diagram_to_file(engine: str, spec_content: Any, out_png: str, scale: int = 2) -> None:
    if engine == "mermaid":
        from core.diagrams.legacy.mermaid import render_mermaid_to_png

        if isinstance(spec_content, dict):
            m_spec = dict(spec_content)
            m_spec.setdefault("output_path", out_png)
        else:
            m_spec = {"mermaid_code": spec_content, "code": spec_content, "output_path": out_png, "scale": scale}
        render_mermaid_to_png(m_spec)
        return

    if engine == "plantuml":
        from core.diagrams.legacy.plantuml import render_plantuml_to_png

        if isinstance(spec_content, dict):
            p_spec = dict(spec_content)
            p_spec.setdefault("output_path", out_png)
        else:
            p_spec = {"plantuml_code": spec_content, "code": spec_content, "output_path": out_png, "scale": scale}
        render_plantuml_to_png(p_spec)
        return

    if engine == "drawio":
        from core.diagrams.mxgraph import render_diagram, render_mxgraph_to_png

        if isinstance(spec_content, str) and spec_content.strip().startswith("{"):
            try:
                d_spec = json.loads(spec_content)
            except Exception:
                d_spec = {}
            d_spec["output_path"] = out_png
            d_spec["scale"] = scale
            render_diagram(d_spec)
        else:
            xml_code = (spec_content.get("xml_content") or spec_content.get("code") or "") if isinstance(spec_content, dict) else str(spec_content)
            render_mxgraph_to_png(xml_code, out_png, scale=scale)
        return

    if engine in ("canvas", "spec"):
        from core.diagrams.legacy.canvas import PrecisionDiagram

        if isinstance(spec_content, str):
            try:
                c_spec = json.loads(spec_content)
            except Exception:
                c_spec = {"nodes": [], "edges": []}
        else:
            c_spec = dict(spec_content)
        diag = PrecisionDiagram.from_spec(c_spec)
        diag.render_to_png(out_png, scale=scale)
        return

    from core.diagrams.bridge import render_diagram_code_to_png

    res = render_diagram_code_to_png(str(spec_content), engine, output_png=out_png, scale=scale)
    if not res or not res.get("png_path"):
        raise RuntimeError(f"Unsupported or failed diagram engine: {engine}")


@router.post("/api/docx-to-pptx")
def handle_docx_to_pptx(handler: Any) -> None:
    from core.pptx.docx_to_pptx import convert_docx_to_pptx

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("docx_path", "source_path", "input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"Word file not found: {raw_src}"}, status=400)
        return

    theme = body.get("theme", "thesis_blue")
    deck_scope = body.get("deck_scope") or body.get("scope") or "auto"
    tmpl_param = body.get("template_path") or body.get("template_pptx")
    template = resolve_workspace_file(tmpl_param) if tmpl_param else None

    out_dir = get_output_dir()
    base_name = os.path.splitext(os.path.basename(src))[0]
    out_pptx = os.path.join(out_dir, f"{base_name}_presentation.pptx")
    out_spec = os.path.join(out_dir, f"{base_name}_slide_spec.json")

    t0 = time.time()
    final_pptx, final_spec = convert_docx_to_pptx(
        docx_path=src,
        output_pptx=out_pptx,
        spec_out=out_spec,
        theme=theme,
        template_path=template,
        deck_scope=deck_scope,
    )

    spec_data = {}
    if os.path.isfile(final_spec):
        with open(final_spec, "r", encoding="utf-8") as f:
            spec_data = json.load(f)

    out_name = os.path.basename(final_pptx)
    spec_name = os.path.basename(final_spec)
    _record_safe("docx_to_pptx", os.path.basename(src), out_name, final_pptx)

    send_json(handler, {
        "success": True,
        "pptx_path": final_pptx,
        "spec_path": final_spec,
        "filename": out_name,
        "output_file": out_name,
        "pptx_file": out_name,
        "spec_file": spec_name,
        "download_url": download_url_for(out_name),
        "spec": spec_data,
        "slides_count": len(spec_data.get("slides", [])),
        "elapsed": time.time() - t0,
    })


@router.post("/api/pdf-to-pptx")
def handle_pdf_to_pptx(handler: Any) -> None:
    from core.pptx.docx_to_pptx import convert_pdf_to_pptx

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("pdf_path", "source_path", "input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return

    theme = body.get("theme", "thesis_blue")
    deck_scope = body.get("deck_scope") or body.get("scope") or "auto"
    pages = body.get("pages")
    tmpl_param = body.get("template_path") or body.get("template_pptx")
    template = resolve_workspace_file(tmpl_param) if tmpl_param else None

    out_dir = get_output_dir()
    base_name = os.path.splitext(os.path.basename(src))[0]
    out_pptx = os.path.join(out_dir, f"{base_name}_presentation.pptx")
    out_spec = os.path.join(out_dir, f"{base_name}_slide_spec.json")

    t0 = time.time()
    final_pptx, final_spec = convert_pdf_to_pptx(
        pdf_path=src,
        output_pptx=out_pptx,
        spec_out=out_spec,
        theme=theme,
        template_path=template,
        page_range=pages,
        deck_scope=deck_scope,
    )

    spec_data = {}
    if os.path.isfile(final_spec):
        with open(final_spec, "r", encoding="utf-8") as f:
            spec_data = json.load(f)

    out_name = os.path.basename(final_pptx)
    spec_name = os.path.basename(final_spec)
    _record_safe("pdf_to_pptx", os.path.basename(src), out_name, final_pptx)

    send_json(handler, {
        "success": True,
        "pptx_path": final_pptx,
        "spec_path": final_spec,
        "filename": out_name,
        "output_file": out_name,
        "pptx_file": out_name,
        "spec_file": spec_name,
        "download_url": download_url_for(out_name),
        "spec": spec_data,
        "slides_count": len(spec_data.get("slides", [])),
        "elapsed": time.time() - t0,
    })


@router.post("/api/pptx/build")
def handle_pptx_build(handler: Any) -> None:
    from core.pptx.writer import write_pptx_from_spec

    body = read_json_body(handler)
    spec = body.get("spec")
    if not spec:
        send_json(handler, {"success": False, "error": "Missing 'spec' in request body"}, status=400)
        return

    if isinstance(spec, str):
        resolved_spec_path = resolve_workspace_file(spec)
        if resolved_spec_path and os.path.isfile(resolved_spec_path):
            with open(resolved_spec_path, "r", encoding="utf-8") as f:
                spec = json.load(f)
        else:
            try:
                spec = json.loads(spec)
            except Exception:
                send_json(handler, {"success": False, "error": "Invalid JSON spec string"}, status=400)
                return

    theme = body.get("theme") or spec.get("theme", "thesis_blue")
    tmpl_param = body.get("template_path") or body.get("template_pptx") or spec.get("template")
    template = resolve_workspace_file(tmpl_param) if tmpl_param else None

    try:
        out_name, out_path = resolve_safe_output_path(
            get_output_dir(),
            body.get("output_name"),
            f"presentation_{int(time.time() * 1000)}.pptx",
            required_ext=".pptx",
        )
    except ValueError as exc:
        send_json(handler, {"success": False, "error": str(exc)}, status=400)
        return

    t0 = time.time()
    try:
        res_path = write_pptx_from_spec(spec=spec, output_path=out_path, theme_name=theme, template_path=template)
        fname = os.path.basename(res_path)
        send_json(handler, {
            "success": True,
            "pptx_path": res_path,
            "filename": fname,
            "output_file": fname,
            "download_url": download_url_for(fname),
            "slides_count": len(spec.get("slides", [])),
            "elapsed": time.time() - t0,
        })
    except Exception as exc:
        send_json(handler, {"success": False, "error": str(exc)}, status=500)


@router.post("/api/pptx/preview")
def handle_pptx_preview(handler: Any) -> None:
    from server.app import export_pptx_slides

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("pptx_path", "file_path", "filepath", "filename", "output_file"))
    if not src:
        send_json(handler, {"success": False, "error": f"PowerPoint file not found: {raw_src}"}, status=400)
        return

    slides_arg = body.get("slides", "all")
    t0 = time.time()
    try:
        previews = export_pptx_slides(src, get_output_dir(), slides_arg=slides_arg)
        send_json(handler, {
            "success": True,
            "previews": previews,
            "total_previews": len(previews),
            "elapsed": time.time() - t0,
        })
    except Exception as exc:
        send_json(handler, {"success": False, "error": str(exc)}, status=500)


@router.post("/api/render-diagram")
def handle_render_diagram(handler: Any) -> None:
    body = read_json_body(handler)
    engine = str(body.get("engine", "mermaid")).lower().strip()
    spec_content = body.get("spec") or body.get("code") or ""
    out_png = os.path.join(get_output_dir(), f"diagram_{int(time.time() * 1000)}.png")
    scale = int(body.get("scale", 2))

    _render_diagram_to_file(engine, spec_content, out_png, scale=scale)
    out_name = os.path.basename(out_png)
    quoted_name = urllib.parse.quote(out_name)
    _record_safe("diagram_render", f"{engine}_diagram", out_name, out_png)

    send_json(handler, {
        "success": True,
        "image_path": out_png,
        "filename": out_name,
        "output_file": out_name,
        "image_file": out_name,
        "download_url": f"/api/download/{quoted_name}",
        "preview_url": f"/api/preview/{quoted_name}",
    })


def _resolve_code_diagram_source(source_path: str) -> Optional[str]:
    """Resolve a `.py`/`.sql`/`.prisma` file strictly inside `.web_uploads`, `.web_outputs`, or `examples`."""
    from .base import get_base_dir, get_output_dir, get_upload_dir

    cleaned = (source_path or "").strip()
    if not cleaned or "\x00" in cleaned or ".." in [p for p in re.split(r"[\\/]+", cleaned) if p]:
        return None

    base_dir = get_base_dir()
    allowed_roots = [
        get_upload_dir(),
        get_output_dir(),
        os.path.join(base_dir, "examples"),
    ]
    real_roots = [os.path.realpath(r) for r in allowed_roots]

    def _within_allowed(cand: str) -> bool:
        if not os.path.isfile(cand):
            return False
        ext = os.path.splitext(cand)[1].lower()
        if ext not in (".py", ".sql", ".prisma"):
            return False
        real_c = os.path.normcase(os.path.realpath(cand))
        return any(
            os.path.commonpath([os.path.normcase(rr), real_c]) == os.path.normcase(rr)
            for rr in real_roots
        )

    candidates = [cleaned]
    if not os.path.isabs(cleaned):
        candidates.extend(os.path.join(r, cleaned) for r in allowed_roots)
    for cand in candidates:
        if _within_allowed(cand):
            return os.path.abspath(cand)
    return None


@router.post("/api/diagrams/from-code")
def handle_diagram_from_code(handler: Any) -> None:
    from core.diagrams.code_to_diagram import generate_diagram_from_code

    body = read_json_body(handler)
    raw_path = body.get("source_path")
    inline_code = body.get("source_code") or body.get("code")

    if raw_path:
        if not isinstance(raw_path, str):
            send_json(handler, {"success": False, "error": "source_path must be a string"}, status=400)
            return
        resolved = _resolve_code_diagram_source(raw_path)
        if not resolved:
            send_json(
                handler,
                {"success": False, "error": f"Source file not found or outside sandbox: {raw_path}"},
                status=400,
            )
            return
        actual_src = resolved
    elif inline_code:
        if not isinstance(inline_code, str) or not inline_code.strip():
            send_json(handler, {"success": False, "error": "source_code must be a non-empty string"}, status=400)
            return
        stripped = inline_code.strip()
        if os.path.exists(stripped) or (len(stripped) < 260 and os.path.exists(os.path.abspath(stripped))):
            send_json(
                handler,
                {"success": False, "error": "Filesystem paths must be passed via sandboxed source_path."},
                status=400,
            )
            return
        actual_src = inline_code
    else:
        send_json(handler, {"success": False, "error": "source_code or source_path is required"}, status=400)
        return

    ts = int(time.time() * 1000)
    out_dir = get_output_dir()
    png_name = f"code_diag_{ts}.png"
    drawio_name = f"code_diag_{ts}.drawio"
    svg_name = f"code_diag_{ts}.svg"

    res = generate_diagram_from_code(
        source_path=actual_src,
        diagram_type=str(body.get("diagram_type", "auto")),
        output_png_path=os.path.join(out_dir, png_name),
        output_drawio_path=os.path.join(out_dir, drawio_name),
        output_svg_path=os.path.join(out_dir, svg_name),
    )
    res["png_download_url"] = download_url_for(png_name)
    res["drawio_download_url"] = download_url_for(drawio_name)
    res["svg_download_url"] = download_url_for(svg_name)
    res["filename"] = png_name
    send_json(handler, res)


@router.post("/api/diagrams/inject")
def handle_diagram_inject(handler: Any) -> None:
    """Injects a rendered PNG diagram (or inline diagram code) into a DOCX or PPTX document."""
    body = read_json_body(handler)
    raw_doc, target_doc = resolve_body_file(body, ("doc_path", "target_path", "file_path", "filepath", "filename"))
    if not target_doc:
        send_json(handler, {"success": False, "error": f"Target DOCX/PPTX file not found: {raw_doc}"}, status=400)
        return

    out_dir = get_output_dir()
    img_param = body.get("image_path") or body.get("diagram_path") or body.get("png_path")
    img_path = resolve_workspace_file(str(img_param)) if img_param else None

    if not img_path:
        code = body.get("code") or body.get("spec")
        engine = str(body.get("engine") or "mermaid").lower().strip()
        if not code:
            send_json(handler, {"success": False, "error": "Cần cung cấp 'image_path' hoặc cặp 'code'/'spec' + 'engine' để chèn sơ đồ."}, status=400)
            return
        img_path = os.path.join(out_dir, f"diagram_inject_{int(time.time() * 1000)}.png")
        _render_diagram_to_file(engine, code, img_path, scale=int(body.get("scale", 2)))

    ext = os.path.splitext(target_doc)[1].lower()
    stem = os.path.splitext(os.path.basename(target_doc))[0]
    caption = body.get("caption") or None
    heading = body.get("heading") or body.get("section_heading") or None

    if ext == ".docx":
        from core.docx.writer import inject_diagram_into_docx

        try:
            out_name, out_path = resolve_safe_output_path(
                out_dir,
                body.get("output_name"),
                f"{stem}_with_diagram.docx",
                required_ext=".docx",
            )
        except ValueError as exc:
            send_json(handler, {"success": False, "error": str(exc)}, status=400)
            return
        saved = inject_diagram_into_docx(
            source_docx_path=target_doc,
            output_path=out_path,
            png_path=img_path,
            heading=heading,
            placeholder=body.get("placeholder") or None,
            caption=caption,
            width_cm=float(body.get("width_cm") or 14.0),
        )
        final_name = os.path.basename(saved)
        _record_safe("diagram_inject", os.path.basename(target_doc), final_name, saved)
        send_json(handler, {
            "success": True,
            "target_type": "docx",
            "filename": final_name,
            "output_path": saved,
            "download_url": download_url_for(final_name),
            "image_filename": os.path.basename(img_path),
        })
        return

    if ext == ".pptx":
        from core.pptx.engine import insert_diagram_into_pptx

        try:
            out_name, out_path = resolve_safe_output_path(
                out_dir,
                body.get("output_name"),
                f"{stem}_with_diagram.pptx",
                required_ext=".pptx",
            )
        except ValueError as exc:
            send_json(handler, {"success": False, "error": str(exc)}, status=400)
            return
        slide_idx_raw = body.get("slide_index")
        slide_idx = int(slide_idx_raw) if slide_idx_raw not in (None, "", 0, "0") else None
        saved = insert_diagram_into_pptx(
            pptx_path=target_doc,
            image_path=img_path,
            slide_index=slide_idx,
            title=body.get("title") or heading or "System Architecture Diagram",
            caption=caption,
            output_path=out_path,
            theme_name=str(body.get("theme") or "corporate_blue"),
        )
        final_name = os.path.basename(saved)
        _record_safe("diagram_inject", os.path.basename(target_doc), final_name, saved)
        send_json(handler, {
            "success": True,
            "target_type": "pptx",
            "filename": final_name,
            "output_path": saved,
            "download_url": download_url_for(final_name),
            "image_filename": os.path.basename(img_path),
        })
        return

    send_json(handler, {"success": False, "error": f"Chỉ hỗ trợ chèn sơ đồ vào .docx hoặc .pptx (nhận '{ext}')."}, status=400)


@router.post("/api/math/export")
def handle_math_export(handler: Any) -> None:
    from core.docx.writer import write_docx

    body = read_json_body(handler)
    latex_text = str(body.get("latex", "")).strip()
    doc_title = str(body.get("title", "Công Thức Toán Học")).strip()
    if not latex_text:
        send_json(handler, {"success": False, "error": "Thiếu nội dung công thức toán LaTeX (latex field)"}, status=400)
        return

    t0 = time.time()
    out_name = f"Math_Export_{int(time.time())}.docx"
    out_path = os.path.join(get_output_dir(), out_name)

    doc_ast: dict = {
        "title": doc_title,
        "body": [
            {"type": "paragraph", "style_name": "Heading 1", "runs": [{"text": doc_title, "bold": True, "font_size": 16.0}]},
            {"type": "paragraph", "style_name": "Normal", "runs": [{"text": "Biểu thức toán học được trích xuất tự động qua Native OMML & OpenXML Math Engine:"}]},
        ],
    }
    for line in latex_text.splitlines():
        s = line.strip()
        if s:
            doc_ast["body"].append({"type": "paragraph", "text": s})

    write_docx(doc_ast, out_path)
    _record_safe("math_export", doc_title, out_name, out_path)
    send_json(handler, {
        "success": True,
        "filename": out_name,
        "output_file": out_name,
        "download_url": download_url_for(out_name),
        "elapsed": round(time.time() - t0, 3),
    })


@router.post("/api/math/parse")
def handle_math_parse(handler: Any) -> None:
    from core.docx.math import parse_inline_math

    body = read_json_body(handler)
    latex_text = str(body.get("latex", ""))
    tokens = parse_inline_math(latex_text)
    send_json(handler, {
        "success": True,
        "tokens": [
            {
                "text": t.text,
                "is_italic": t.is_italic,
                "is_bold": t.is_bold,
                "is_subscript": t.is_subscript,
                "is_superscript": t.is_superscript,
                "scale_size": t.scale_size,
            }
            for t in tokens
        ],
    })


@router.post("/api/pptx/inspect-tokens")
def handle_pptx_inspect_tokens(handler: Any) -> None:
    """Discover {{KEY}} and {{IMAGE:key}} tokens inside a PowerPoint template."""
    try:
        from core.pptx.toolkit import inspect_pptx_tokens

        body = read_json_body(handler)
        raw_src, src = resolve_body_file(body, ("file_path", "pptx_path", "template", "filepath", "filename"))
        if not src:
            send_json(handler, {"success": False, "error": f"Không tìm thấy tệp PowerPoint: {raw_src}"}, status=400)
            return
        res = inspect_pptx_tokens(src)
        send_json(handler, {"success": True, **res})
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi quét biến PowerPoint: {exc}"}, status=500)


@router.post("/api/pptx/patch")
def handle_pptx_patch(handler: Any) -> None:
    """Fill {{KEY}} / {{IMAGE:key}} placeholders inside a PowerPoint template."""
    try:
        from core.pptx.toolkit import patch_pptx_template

        body = read_json_body(handler)
        raw_src, src = resolve_body_file(body, ("file_path", "pptx_path", "template", "filepath", "filename"))
        if not src:
            send_json(handler, {"success": False, "error": f"Không tìm thấy tệp PowerPoint: {raw_src}"}, status=400)
            return
        replacements = body.get("replacements") or body.get("data") or {}
        raw_imgs = body.get("image_replacements") or body.get("images") or {}
        resolved_imgs = {}
        if isinstance(raw_imgs, dict):
            for k, v in raw_imgs.items():
                rp = resolve_workspace_file(str(v))
                if rp:
                    resolved_imgs[str(k)] = rp

        base_name = os.path.splitext(os.path.basename(src))[0]
        out_name = f"{base_name}_patched.pptx"
        out_path = os.path.join(get_output_dir(), out_name)
        res = patch_pptx_template(src, out_path, replacements=replacements, image_replacements=resolved_imgs or None)
        _record_safe("pptx_patch", os.path.basename(src), out_name, res["output_path"])
        send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), **res})
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi điền mẫu PowerPoint: {exc}"}, status=500)


@router.post("/api/pptx/mail-merge")
def handle_pptx_mail_merge(handler: Any) -> None:
    """Batch mail merge a PowerPoint template against Excel/CSV/JSON data into a ZIP."""
    try:
        from core.pptx.toolkit import batch_mail_merge_pptx

        body = read_json_body(handler)
        raw_tpl, tpl = resolve_body_file(body, ("template", "template_path", "file_path", "pptx_path"))
        if not tpl:
            send_json(handler, {"success": False, "error": f"Không tìm thấy mẫu PowerPoint: {raw_tpl}"}, status=400)
            return

        data_param = body.get("data_source") or body.get("data")
        if isinstance(data_param, str):
            data_source = resolve_workspace_file(data_param)
            if not data_source:
                send_json(handler, {"success": False, "error": f"Không tìm thấy tệp dữ liệu: {data_param}"}, status=400)
                return
        elif isinstance(data_param, list):
            data_source = data_param
        else:
            send_json(handler, {"success": False, "error": "Cần cung cấp nguồn dữ liệu (.xlsx/.csv/.json hoặc danh sách bản ghi)."}, status=400)
            return

        base_name = os.path.splitext(os.path.basename(tpl))[0]
        out_name = f"{base_name}_merged_slides.zip"
        out_path = os.path.join(get_output_dir(), out_name)
        res = batch_mail_merge_pptx(
            tpl,
            data_source,
            out_path,
            filename_pattern=str(body.get("filename_pattern") or body.get("pattern") or "slide_{index}"),
        )
        _record_safe("pptx_mail_merge", os.path.basename(tpl), out_name, out_path)
        send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), **res})
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi trộn hàng loạt PowerPoint: {exc}"}, status=500)


@router.post("/api/pptx/compress")
def handle_pptx_compress(handler: Any) -> None:
    """Compress embedded raster images inside a PowerPoint deck."""
    try:
        from core.pptx.toolkit import compress_pptx_images

        body = read_json_body(handler)
        raw_src, src = resolve_body_file(body, ("file_path", "pptx_path", "filepath", "filename"))
        if not src:
            send_json(handler, {"success": False, "error": f"Không tìm thấy tệp PowerPoint: {raw_src}"}, status=400)
            return

        base_name = os.path.splitext(os.path.basename(src))[0]
        out_name = f"{base_name}_compressed.pptx"
        out_path = os.path.join(get_output_dir(), out_name)
        res = compress_pptx_images(
            src,
            output_path=out_path,
            max_dimension=int(body.get("max_dimension", 1600)),
            jpeg_quality=int(body.get("jpeg_quality", 80)),
        )
        _record_safe("pptx_compress", os.path.basename(src), out_name, out_path)
        send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), **res})
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi nén ảnh PowerPoint: {exc}"}, status=500)


@router.post("/api/pptx/merge")
def handle_pptx_merge(handler: Any) -> None:
    """Merge multiple PowerPoint presentations into one deck."""
    try:
        from core.pptx.toolkit import merge_pptx_files

        body = read_json_body(handler)
        raw_files = body.get("file_paths") or body.get("files") or body.get("inputs") or []
        resolved = [rf for item in raw_files if (rf := resolve_workspace_file(str(item))) is not None]
        if len(resolved) < 2:
            send_json(handler, {"success": False, "error": "Cần chọn ít nhất 2 tệp PowerPoint (.pptx) để gộp."}, status=400)
            return

        try:
            out_name, out_path = resolve_safe_output_path(
                get_output_dir(),
                body.get("output_name"),
                f"merged_slides_{int(time.time())}.pptx",
                required_ext=".pptx",
            )
        except ValueError as exc:
            send_json(handler, {"success": False, "error": str(exc)}, status=400)
            return
        res = merge_pptx_files(resolved, out_path)
        _record_safe("pptx_merge", f"{len(resolved)} decks", out_name, res["output_path"])
        send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), **res})
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi gộp PowerPoint: {exc}"}, status=500)


@router.post("/api/pptx/split")
def handle_pptx_split(handler: Any) -> None:
    """Extract a subset of slides from a PowerPoint deck."""
    try:
        from core.pptx.toolkit import split_pptx_slides

        body = read_json_body(handler)
        raw_src, src = resolve_body_file(body, ("file_path", "pptx_path", "filepath", "filename"))
        if not src:
            send_json(handler, {"success": False, "error": f"Không tìm thấy tệp PowerPoint: {raw_src}"}, status=400)
            return
        ranges_str = str(body.get("slide_ranges") or body.get("ranges") or "").strip()
        if not ranges_str:
            send_json(handler, {"success": False, "error": "Cần nhập khoảng slide cần tách (VD: '1-3, 5')."}, status=400)
            return

        base_name = os.path.splitext(os.path.basename(src))[0]
        out_name = f"{base_name}_slides_subset.pptx"
        out_path = os.path.join(get_output_dir(), out_name)
        res = split_pptx_slides(src, ranges_str, out_path)
        _record_safe("pptx_split", os.path.basename(src), out_name, res["output_path"])
        send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), **res})
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi tách slide PowerPoint: {exc}"}, status=500)


@router.post("/api/pptx/extract-notes")
def handle_pptx_extract_notes(handler: Any) -> None:
    """Extract PowerPoint slide text and Speaker Notes to Markdown or Word DOCX."""
    try:
        from core.pptx.toolkit import extract_pptx_notes_and_text

        body = read_json_body(handler)
        raw_src, src = resolve_body_file(body, ("file_path", "pptx_path", "filepath", "filename"))
        if not src:
            send_json(handler, {"success": False, "error": f"Không tìm thấy tệp PowerPoint: {raw_src}"}, status=400)
            return
        fmt = str(body.get("format") or body.get("target_format") or "md").strip().lower().lstrip(".")
        ext = ".docx" if fmt == "docx" else ".md"
        base_name = os.path.splitext(os.path.basename(src))[0]
        out_name = f"{base_name}_notes{ext}"
        out_path = os.path.join(get_output_dir(), out_name)
        res = extract_pptx_notes_and_text(src, out_path, target_format=fmt)
        _record_safe("pptx_extract_notes", os.path.basename(src), out_name, out_path)
        send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), **res})
    except Exception as exc:
        send_json(handler, {"success": False, "error": f"Lỗi trích xuất kịch bản PowerPoint: {exc}"}, status=500)
