# -*- coding: utf-8 -*-
"""
server.routes.pdf_routes — PDF Pro 17-Tool Suite, Security Signatures, PDF/A & Form Handlers.
"""

from __future__ import annotations

import os
import time
import urllib.parse
import zipfile
from typing import Any, List

from .base import (
    download_url_for,
    get_output_dir,
    read_json_body,
    resolve_allowed_pkcs11_library,
    resolve_body_file,
    resolve_safe_output_path,
    resolve_workspace_file,
    router,
    send_error,
    send_json,
)


def _normalize_signatures(payload: dict) -> List[dict]:
    signatures = payload.get("signatures")
    if not signatures:
        sig_obj: dict = {}
        if "image_base64" in payload:
            sig_obj["image_base64"] = payload["image_base64"]
        elif "image_path" in payload:
            sig_obj["image_path"] = resolve_workspace_file(payload["image_path"])
        sig_obj["page"] = payload.get("page", "last")
        if "pages" in payload:
            sig_obj["pages"] = payload["pages"]
        sig_obj["x_pct"] = float(payload.get("x_pct", 0.65))
        sig_obj["y_pct"] = float(payload.get("y_pct", 0.75))
        sig_obj["w_pct"] = float(payload.get("w_pct", 0.25))
        sig_obj["h_pct"] = float(payload.get("h_pct", 0.15))
        sig_obj["signer_name"] = payload.get("signer_name", "")
        sig_obj["signer_title"] = payload.get("signer_title", "")
        sig_obj["signer_date"] = payload.get("signer_date", "")
        return [sig_obj]

    for item in signatures:
        if "image_path" in item and item["image_path"]:
            item["image_path"] = resolve_workspace_file(item["image_path"])
    return signatures


@router.post("/api/pdf/tools")
def handle_pdf_tools(handler: Any) -> None:
    """Unified multi-action endpoint for 17+ PDF Pro operations."""
    from core.converter.pdf_toolkit import (
        compress_pdf,
        convert_images_to_pdf,
        export_pdf_to_images_zip,
        extract_pdf_tables_to_xlsx,
        fill_pdf_form_fields,
        flatten_and_sanitize_pdf,
        inspect_pdf_form_fields,
        merge_pdfs,
        normalize_and_number_pdf,
        protect_pdf,
        redact_sensitive_pdf,
        render_pdf_thumbnails,
        reorganize_pdf_pages,
        rotate_and_clean_pdf,
        sign_pdf_with_stamp,
        split_pdf,
        stamp_giap_lai_pdf,
        stamp_watermark_pdf,
    )

    body = read_json_body(handler)
    action = str(body.get("action", "")).lower().strip()
    raw_src, src = resolve_body_file(body, ("input_path", "filepath", "file_path", "filename"))
    out_dir = get_output_dir()

    if action == "merge":
        inputs = [rf for p in body.get("inputs", []) if (rf := resolve_workspace_file(p)) is not None]
        if not inputs:
            send_json(handler, {"success": False, "error": "No valid input PDF files specified for merge"}, status=400)
            return
        try:
            _, out_path = resolve_safe_output_path(
                out_dir,
                body.get("output_name"),
                "merged_document.pdf",
                required_ext=".pdf",
            )
        except ValueError as ex:
            send_json(handler, {"success": False, "error": str(ex)}, status=400)
            return
        res_path = merge_pdfs(inputs, out_path)
        out_name = os.path.basename(res_path)
        send_json(handler, {"success": True, "action": "merge", "filename": out_name, "download_url": download_url_for(out_name)})
        return

    if action in ("images_to_pdf", "images-to-pdf", "img2pdf"):
        raw_images = body.get("images") or body.get("inputs") or ([src] if src else [])
        resolved_images = [rf for p in raw_images if (rf := resolve_workspace_file(p)) is not None]
        if not resolved_images:
            send_json(handler, {"success": False, "error": "No valid input image files specified for images_to_pdf"}, status=400)
            return
        try:
            out_name, out_file = resolve_safe_output_path(
                out_dir,
                body.get("output_name"),
                f"images_bundle_{int(time.time())}.pdf",
                required_ext=".pdf",
            )
        except ValueError as ex:
            send_json(handler, {"success": False, "error": str(ex)}, status=400)
            return
        details = convert_images_to_pdf(
            resolved_images,
            out_file,
            page_size=body.get("page_size", "A4"),
            orientation=body.get("orientation", "auto"),
            margin_pt=float(body.get("margin_pt", 36.0)),
        )
        send_json(handler, {
            "success": True,
            "action": "images_to_pdf",
            "filename": out_name,
            "download_url": download_url_for(out_name),
            "details": details,
        })
        return

    if not src:
        send_json(handler, {"success": False, "error": f"Input PDF not found: {raw_src}"}, status=400)
        return

    base_name = os.path.splitext(os.path.basename(src))[0]

    if action == "split":
        split_dir = os.path.join(out_dir, f"{base_name}_split")
        files = split_pdf(src, split_dir, page_ranges=body.get("ranges"))
        zip_name = f"{base_name}_split_{int(time.time())}.zip"
        zip_path = os.path.join(out_dir, zip_name)
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for f in files:
                if os.path.isfile(f):
                    zf.write(f, arcname=os.path.basename(f))
        send_json(handler, {
            "success": True,
            "action": "split",
            "filename": zip_name,
            "download_url": download_url_for(zip_name),
            "generated_files": [os.path.basename(f) for f in files],
            "count": len(files),
            "detail": f"Đã tách thành {len(files)} tệp PDF và đóng gói thành {zip_name}.",
        })
        return

    if action in ("rotate", "clean"):
        angle = int(body.get("angle", 90 if action == "rotate" else 0))
        remove_blanks = bool(body.get("remove_blanks", action == "clean"))
        out_file = os.path.join(out_dir, f"{base_name}_{action}.pdf")
        details = rotate_and_clean_pdf(src, out_file, rotation=angle, remove_blank=remove_blanks)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": action, "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action == "watermark":
        out_file = os.path.join(out_dir, f"{base_name}_watermarked.pdf")
        res_path = stamp_watermark_pdf(
            src,
            out_file,
            watermark_text=body.get("watermark_text", "CONFIDENTIAL"),
            opacity=float(body.get("opacity", 0.25)),
            angle=float(body.get("angle", 45.0)),
        )
        out_name = os.path.basename(res_path)
        send_json(handler, {"success": True, "action": "watermark", "filename": out_name, "download_url": download_url_for(out_name)})
        return

    if action == "compress":
        out_file = os.path.join(out_dir, f"{base_name}_compressed.pdf")
        details = compress_pdf(src, out_file)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "compress", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action == "redact":
        custom_terms = body.get("custom_terms") or body.get("terms")
        if isinstance(custom_terms, str):
            custom_terms = [t.strip() for t in custom_terms.split(",") if t.strip()]
        out_file = os.path.join(out_dir, f"{base_name}_redacted.pdf")
        details = redact_sensitive_pdf(
            src,
            out_file,
            patterns=body.get("patterns"),
            custom_terms=custom_terms,
            rect_list=body.get("rect_list") or body.get("rects"),
        )
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "redact", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action == "protect":
        out_file = os.path.join(out_dir, f"{base_name}_protected.pdf")
        details = protect_pdf(
            src,
            out_file,
            user_password=body.get("user_password") or body.get("user_pwd"),
            owner_password=body.get("owner_password") or body.get("owner_pwd"),
            allow_print=bool(body.get("allow_print", True)),
            allow_copy=bool(body.get("allow_copy", False)),
            allow_modify=bool(body.get("allow_modify", False)),
            allow_annotate=bool(body.get("allow_annotate", False)),
        )
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "protect", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("normalize_a4", "normalize", "bates"):
        out_file = os.path.join(out_dir, f"{base_name}_normalized_a4.pdf")
        details = normalize_and_number_pdf(
            src,
            out_file,
            orientation=body.get("orientation", "auto"),
            margin=float(body.get("margin", 24.0)),
            bates_prefix=body.get("bates_prefix") or body.get("bates"),
            bates_pattern=body.get("bates_pattern", "{prefix} | Trang {page:02d}/{total:02d}"),
            start_number=int(body.get("start_number", 1)),
            position=body.get("position", "bottom-right"),
        )
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "normalize_a4", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("giap_lai", "giap-lai"):
        stamp_param = body.get("stamp_image_path") or body.get("stamp_path") or body.get("stamp_filename") or body.get("stamp_file")
        stamp_src = resolve_workspace_file(stamp_param) if stamp_param else None
        if not stamp_src:
            send_json(handler, {"success": False, "error": f"Stamp image file not found: {stamp_param}"}, status=400)
            return
        out_file = os.path.join(out_dir, f"{base_name}_giap_lai.pdf")
        details = stamp_giap_lai_pdf(
            src,
            out_file,
            stamp_src,
            side=body.get("side", "right"),
            stamp_diameter=float(body.get("stamp_diameter", 120.0)),
            overlap_pct=float(body.get("overlap_pct", 8.0)),
        )
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "giap_lai", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("extract_tables", "table_extract", "tables_to_xlsx"):
        out_file = os.path.join(out_dir, f"{base_name}_tables.xlsx")
        details = extract_pdf_tables_to_xlsx(src, out_file)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "extract_tables", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("reorganize", "reorder"):
        pages_plan = body.get("pages_plan") or body.get("plan") or []
        if not pages_plan:
            send_json(handler, {"success": False, "error": "pages_plan is required for reorganize"}, status=400)
            return
        out_file = os.path.join(out_dir, f"{base_name}_reorganized.pdf")
        details = reorganize_pdf_pages(src, out_file, pages_plan)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "reorganize", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("thumbnails", "preview_pages"):
        thumbs = render_pdf_thumbnails(
            src,
            os.path.join(out_dir, "pdf_previews"),
            max_pages=int(body.get("max_pages", 100)),
            dpi=int(body.get("dpi", 120)),
        )
        send_json(handler, {"success": True, "filename": os.path.basename(src), "total_pages": len(thumbs), "pages": thumbs})
        return

    if action in ("export_images", "export_images_zip", "to_images", "pdf_to_images"):
        out_file = os.path.join(out_dir, f"{base_name}_images.zip")
        details = export_pdf_to_images_zip(src, out_file, dpi=int(body.get("dpi", 300)), img_format=body.get("format", "png"))
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "export_images_zip", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("sign", "sign_pdf", "stamp_sign"):
        signatures = _normalize_signatures(body)
        out_file = os.path.join(out_dir, f"{base_name}_signed.pdf")
        details = sign_pdf_with_stamp(src, out_file, signatures)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "sign_pdf", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("flatten", "sanitize", "flatten_and_sanitize", "flatten_pdf"):
        out_file = os.path.join(out_dir, f"{base_name}_flattened.pdf")
        details = flatten_and_sanitize_pdf(
            src,
            out_file,
            flatten_vector=bool(body.get("flatten_vector", True)),
            strict_raster=bool(body.get("strict_raster", body.get("strict", False))),
            sanitize_metadata=bool(body.get("sanitize_metadata", True)),
        )
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "flatten_and_sanitize", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("inspect-form", "inspect_form", "form-inspect"):
        send_json(handler, inspect_pdf_form_fields(src))
        return

    if action in ("fill-form", "fill_form", "form-fill"):
        form_data = body.get("form_data") or body.get("data") or {}
        flatten = bool(body.get("flatten", False))
        out_file = os.path.join(out_dir, f"{base_name}_filled.pdf")
        details = fill_pdf_form_fields(src, out_file, form_data, flatten=flatten)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "fill_form", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("verify-sign", "verify_sign", "verify-crypto-sign", "verify_signature"):
        from core.converter.pdf_toolkit import verify_pdf_crypto_signature

        send_json(handler, {"success": True, "action": "verify_sign", **verify_pdf_crypto_signature(src)})
        return

    if action in ("split-size", "split_size", "split-mb"):
        from core.converter.pdf_toolkit import split_pdf_by_size

        max_mb = float(body.get("max_mb", 2.0))
        out_file = os.path.join(out_dir, f"{base_name}_split_{str(max_mb).replace('.', '_')}mb.zip")
        details = split_pdf_by_size(src, max_mb=max_mb, output_zip=out_file)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "split_size", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("split-bookmarks", "split_bookmarks", "split-toc"):
        from core.converter.pdf_toolkit import split_pdf_by_bookmarks

        lvl = int(body.get("level", 1))
        out_file = os.path.join(out_dir, f"{base_name}_bookmarks.zip")
        details = split_pdf_by_bookmarks(src, output_zip=out_file, level=lvl)
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "split_bookmarks", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    if action in ("dynamic-stamp", "dynamic_stamp", "business-stamp", "badge-stamp"):
        from core.converter.pdf_toolkit import stamp_business_badge_pdf

        raw_x = body.get("x_pct")
        raw_y = body.get("y_pct")
        x_pct = float(raw_x) if raw_x is not None and str(raw_x).strip() != "" else None
        y_pct = float(raw_y) if raw_y is not None and str(raw_y).strip() != "" else None

        out_file = os.path.join(out_dir, f"{base_name}_stamped.pdf")
        details = stamp_business_badge_pdf(
            src,
            out_file,
            preset=str(body.get("preset", "DA_THANH_TOAN")),
            custom_text=body.get("custom_text") or None,
            subtitle=body.get("subtitle") or None,
            include_date=bool(body.get("include_date", True)),
            position=str(body.get("position", "top_right")),
            color=body.get("color") or None,
            angle=float(body.get("angle", -12.0)),
            pages=body.get("pages", "all"),
            opacity=float(body.get("opacity", 0.88)),
            x_pct=x_pct,
            y_pct=y_pct,
        )
        out_name = os.path.basename(out_file)
        send_json(handler, {"success": True, "action": "dynamic_stamp", "filename": out_name, "download_url": download_url_for(out_name), "details": details})
        return

    send_json(handler, {"success": False, "error": f"Unknown pdf-tools action: '{action}'"}, status=400)


@router.post("/api/pdf/pages/preview")
def handle_pdf_pages_preview(handler: Any) -> None:
    from core.converter.pdf_toolkit import render_pdf_thumbnails

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    thumbs_dir = os.path.join(get_output_dir(), "pdf_previews")
    thumbs = render_pdf_thumbnails(src, thumbs_dir, max_pages=int(body.get("max_pages", 100)), dpi=int(body.get("dpi", 120)))
    send_json(handler, {"success": True, "filename": os.path.basename(src), "total_pages": len(thumbs), "pages": thumbs})


@router.post("/api/pdf/images-to-pdf")
def handle_pdf_images_to_pdf(handler: Any) -> None:
    from core.converter.pdf_toolkit import convert_images_to_pdf

    body = read_json_body(handler)
    raw_images = body.get("images") or body.get("inputs") or []
    resolved_images = [rf for p in raw_images if (rf := resolve_workspace_file(p)) is not None]
    if not resolved_images:
        send_json(handler, {"success": False, "error": "No valid input images found"}, status=400)
        return
    try:
        out_name, out_file = resolve_safe_output_path(
            get_output_dir(),
            body.get("output_name"),
            f"images_bundle_{int(time.time())}.pdf",
            required_ext=".pdf",
        )
    except ValueError as ex:
        send_json(handler, {"success": False, "error": str(ex)}, status=400)
        return
    details = convert_images_to_pdf(
        resolved_images,
        out_file,
        page_size=body.get("page_size", "A4"),
        orientation=body.get("orientation", "auto"),
        margin_pt=float(body.get("margin_pt", 36.0)),
    )
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})


@router.post("/api/pdf/export-images-zip")
def handle_pdf_export_images_zip(handler: Any) -> None:
    from core.converter.pdf_toolkit import export_pdf_to_images_zip

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    base_name = os.path.splitext(os.path.basename(src))[0]
    out_name = f"{base_name}_images.zip"
    out_file = os.path.join(get_output_dir(), out_name)
    details = export_pdf_to_images_zip(src, out_file, dpi=int(body.get("dpi", 300)), img_format=body.get("format", "png"))
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})


@router.post("/api/pdf/sign")
def handle_pdf_sign(handler: Any) -> None:
    from core.converter.pdf_toolkit import sign_pdf_with_stamp

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    base_name = os.path.splitext(os.path.basename(src))[0]
    signatures = _normalize_signatures(body)
    out_name = f"{base_name}_signed.pdf"
    out_file = os.path.join(get_output_dir(), out_name)
    details = sign_pdf_with_stamp(src, out_file, signatures)
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})


@router.post("/api/pdf/sanitize")
def handle_pdf_sanitize(handler: Any) -> None:
    from core.converter.pdf_toolkit import flatten_and_sanitize_pdf

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "filepath", "file_path", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    base_name = os.path.splitext(os.path.basename(src))[0]
    out_name = f"{base_name}_flattened.pdf"
    out_file = os.path.join(get_output_dir(), out_name)
    details = flatten_and_sanitize_pdf(
        src,
        out_file,
        flatten_vector=bool(body.get("flatten_vector", True)),
        strict_raster=bool(body.get("strict_raster", body.get("strict", False))),
        sanitize_metadata=bool(body.get("sanitize_metadata", True)),
    )
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})


@router.get("/api/pdf/certs")
def handle_pdf_list_certs(handler: Any) -> None:
    """List personal X.509 certificates / USB Tokens from Windows Certificate Store (MY)."""
    from core.security.win_cert_signer import list_windows_personal_certs

    try:
        certs = list_windows_personal_certs(require_private_key=True)
        send_json(handler, {"success": True, "certs": certs, "count": len(certs)})
    except Exception as exc:
        send_error(handler, f"Không thể liệt kê chứng thư số Windows: {exc}", status=500)


@router.post("/api/pdf/crypto-sign")
def handle_pdf_crypto_sign(handler: Any) -> None:
    from core.converter.pdf_toolkit import crypto_sign_pdf

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    base_name = os.path.splitext(os.path.basename(src))[0]
    out_name = f"{base_name}_crypto_signed.pdf"
    out_path = os.path.join(get_output_dir(), out_name)
    try:
        validated_pkcs11 = (
            resolve_allowed_pkcs11_library(body.get("pkcs11_library"))
            if body.get("pkcs11_library")
            else None
        )
        details = crypto_sign_pdf(
            src,
            out_path,
            signer_name=body.get("signer_name", "Antigravity Authority"),
            reason=body.get("reason", "Phê duyệt & Xác thực tài liệu (PAdES/PKCS#7)"),
            location=body.get("location", "Việt Nam"),
            contact_info=body.get("contact_info", ""),
            pfx_path=resolve_workspace_file(body.get("pfx_path")) if body.get("pfx_path") else None,
            pfx_password=body.get("pfx_password"),
            cert_thumbprint=body.get("cert_thumbprint") or None,
            pkcs11_library=validated_pkcs11,
            pkcs11_pin=body.get("pkcs11_pin") or None,
            stamp_image=resolve_workspace_file(body.get("stamp_image")) if body.get("stamp_image") else None,
            page=body.get("page", "last"),
        )
        send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})
    except (FileNotFoundError, ValueError, RuntimeError) as exc:
        send_error(handler, str(exc), status=400)
    except Exception as exc:
        send_error(handler, f"Lỗi ký số PDF: {exc}", status=500)


@router.post("/api/pdf/pdfa")
@router.post("/api/pdf/to-pdfa")
def handle_pdf_to_pdfa(handler: Any) -> None:
    from core.converter.pdf_toolkit import convert_to_pdfa

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    base_name = os.path.splitext(os.path.basename(src))[0]
    part_num = int(body.get("part", 2))
    conf_lvl = str(body.get("conformance", "B")).upper()
    out_name = f"{base_name}_pdfa{part_num}{conf_lvl.lower()}.pdf"
    out_path = os.path.join(get_output_dir(), out_name)
    details = convert_to_pdfa(src, out_path, part=part_num, conformance=conf_lvl)
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})


@router.post("/api/pdf/inspect-form")
@router.post("/api/pdf/form/inspect")
def handle_pdf_inspect_form(handler: Any) -> None:
    from core.converter.pdf_toolkit import inspect_pdf_form_fields

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("pdf_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    send_json(handler, inspect_pdf_form_fields(src))


@router.post("/api/pdf/fill-form")
@router.post("/api/pdf/form/fill")
def handle_pdf_fill_form(handler: Any) -> None:
    from core.converter.pdf_toolkit import fill_pdf_form_fields

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("pdf_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    form_data = body.get("form_data") or body.get("data") or {}
    flatten = bool(body.get("flatten", False))
    base_name = os.path.splitext(os.path.basename(src))[0]
    out_name = f"{base_name}_filled.pdf"
    out_path = os.path.join(get_output_dir(), out_name)
    res = fill_pdf_form_fields(src, out_path, form_data, flatten=flatten)
    res["filename"] = out_name
    res["download_url"] = download_url_for(out_name)
    send_json(handler, res)


@router.post("/api/pdf/verify-sign")
def handle_pdf_verify_sign(handler: Any) -> None:
    """Verify embedded PKCS#7 / PAdES cryptographic signature and SHA-256 ByteRange integrity."""
    from core.converter.pdf_toolkit import verify_pdf_crypto_signature

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    report = verify_pdf_crypto_signature(src)
    send_json(handler, {"success": True, **report})


@router.post("/api/pdf/dynamic-stamp")
def handle_pdf_dynamic_stamp(handler: Any) -> None:
    """Stamp a dynamic Vietnamese business badge (ĐÃ THANH TOÁN, SAO Y BẢN CHÍNH, etc.)."""
    from core.converter.pdf_toolkit import stamp_business_badge_pdf

    body = read_json_body(handler)
    raw_src, src = resolve_body_file(body, ("input_path", "file_path", "filepath", "filename"))
    if not src:
        send_json(handler, {"success": False, "error": f"PDF file not found: {raw_src}"}, status=400)
        return
    raw_x = body.get("x_pct")
    raw_y = body.get("y_pct")
    x_pct = float(raw_x) if raw_x is not None and str(raw_x).strip() != "" else None
    y_pct = float(raw_y) if raw_y is not None and str(raw_y).strip() != "" else None

    base_name = os.path.splitext(os.path.basename(src))[0]
    out_name = f"{base_name}_stamped.pdf"
    out_path = os.path.join(get_output_dir(), out_name)
    details = stamp_business_badge_pdf(
        src,
        out_path,
        preset=str(body.get("preset", "DA_THANH_TOAN")),
        custom_text=body.get("custom_text") or None,
        subtitle=body.get("subtitle") or None,
        include_date=bool(body.get("include_date", True)),
        position=str(body.get("position", "top_right")),
        color=body.get("color") or None,
        angle=float(body.get("angle", -12.0)),
        pages=body.get("pages", "all"),
        opacity=float(body.get("opacity", 0.88)),
        x_pct=x_pct,
        y_pct=y_pct,
    )
    send_json(handler, {"success": True, "filename": out_name, "download_url": download_url_for(out_name), "details": details})
