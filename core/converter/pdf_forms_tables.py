# -*- coding: utf-8 -*-
"""core.converter.pdf_forms_tables — Visual Stamps, AcroForms & Table Extraction."""

import base64
import datetime
import html
import io
import math
import os
import re
import shutil
import sys
import tempfile
import zipfile
from typing import Any, Dict, List, Optional, Set, Tuple, Union

from PIL import Image, ImageCms, ImageOps

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None  # type: ignore

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore

try:
    from core.xlsx.writer import apply_worksheet_print_setup
except ImportError:
    apply_worksheet_print_setup = None  # type: ignore

from .pdf_ops_basic import (
    _find_system_font,
    _insert_textbox_autofit,
    _measure_text_width,
    _parse_page_ranges,
)

def _resolve_signature_pages(page_spec: Any, total_pages: int) -> List[int]:
    """
    Resolves diverse page specifications into valid 0-based page indices.
    Accepts: 'last' (default), 'first', 'all', int, list of ints, or range strings '1, 3, 5'.
    """
    if total_pages <= 0:
        return []
    if page_spec is None or page_spec == "" or page_spec == "last" or page_spec == -1:
        return [total_pages - 1]
    if page_spec == "first":
        return [0]
    if page_spec == "all":
        return list(range(total_pages))
    if isinstance(page_spec, int):
        idx = page_spec - 1 if page_spec > 0 else total_pages + page_spec
        return [idx] if 0 <= idx < total_pages else []
    if isinstance(page_spec, (list, tuple)):
        res = []
        for p in page_spec:
            res.extend(_resolve_signature_pages(p, total_pages))
        return sorted(list(set(res)))

    s = str(page_spec).strip().lower()
    if s == "last":
        return [total_pages - 1]
    if s == "all":
        return list(range(total_pages))
    if s == "first":
        return [0]

    res = []
    for part in re.split(r"[,;]+", s):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            subparts = part.split("-", 1)
            try:
                start_p = int(subparts[0].strip())
                end_p = int(subparts[1].strip())
                for p in range(start_p, end_p + 1):
                    if 1 <= p <= total_pages:
                        res.append(p - 1)
            except ValueError:
                pass
        else:
            try:
                p = int(part)
                if 1 <= p <= total_pages:
                    res.append(p - 1)
            except ValueError:
                pass
    return sorted(list(set(res))) if res else [total_pages - 1]


def sign_pdf_with_stamp(
    pdf_path: str,
    output_path: str,
    signatures: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Overlays electronic signatures and company seals onto specified PDF pages at exact coordinates.
    - Handles rotation compensation (page.rotation != 0) via derotation_matrix.
    - Accepts 'image_path' or 'image_base64' (data URL or raw base64).
    - Coordinates can be passed as:
      - x_pct, y_pct, w_pct, h_pct (0.0 to 1.0 of visual page dimensions)
      - rect: [x0, y0, x1, y1] in points.
    - Flexible page selection: 'last' (default), 'first', 'all', int, or custom page list '1, 3, 5'.
    - Optional signer metadata text annotations ('signer_name', 'signer_title', 'signer_date').
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    if not signatures:
        raise ValueError("Danh sách chữ ký / con dấu không được để trống")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    total_pages = len(doc)
    applied_count = 0
    ttf_font = _find_system_font()

    for sig in signatures:
        page_spec = sig.get("pages") if sig.get("pages") is not None else sig.get("page", "last")
        target_pnos = _resolve_signature_pages(page_spec, total_pages)

        # Retrieve image content once per signature spec
        img_bytes = None
        img_file = None

        if sig.get("image_base64"):
            b64_str = sig["image_base64"]
            if "," in b64_str:
                b64_str = b64_str.split(",", 1)[1]
            try:
                img_bytes = base64.b64decode(b64_str)
            except Exception as e:
                print(f"[WARN] Failed to decode base64 signature: {e}")
        elif sig.get("image_path") or sig.get("image") or sig.get("path"):
            cand = sig.get("image_path") or sig.get("image") or sig.get("path")
            cand_p = os.path.abspath(cand)
            if os.path.isfile(cand_p):
                img_file = cand_p

        if not img_bytes and not img_file:
            continue

        # Extract text annotations if requested
        meta_lines = []
        signer_title = str(sig.get("signer_title") or sig.get("title") or "").strip()
        signer_name = str(sig.get("signer_name") or sig.get("name") or "").strip()
        signer_date = str(sig.get("signer_date") or sig.get("date") or "").strip()
        if signer_title:
            meta_lines.append(signer_title)
        if signer_name:
            meta_lines.append(signer_name)
        if signer_date:
            meta_lines.append(signer_date)

        for pno in target_pnos:
            if not (0 <= pno < total_pages):
                continue

            page = doc[pno]
            vw = page.rect.width
            vh = page.rect.height

            # Determine visual rectangle
            if "x_pct" in sig and "y_pct" in sig:
                x_pct = float(sig.get("x_pct", 0.65))
                y_pct = float(sig.get("y_pct", 0.75))
                w_pct = float(sig.get("w_pct", 0.25))
                h_pct = float(sig.get("h_pct", 0.15))
                v_rect = fitz.Rect(x_pct * vw, y_pct * vh, (x_pct + w_pct) * vw, (y_pct + h_pct) * vh)
            elif "rect" in sig and isinstance(sig["rect"], (list, tuple)) and len(sig["rect"]) == 4:
                r = sig["rect"]
                v_rect = fitz.Rect(float(r[0]), float(r[1]), float(r[2]), float(r[3]))
            else:
                v_rect = fitz.Rect(vw * 0.65, vh * 0.75, vw * 0.95, vh * 0.90)

            # Coordinate transformation for page.rotation
            rot = page.rotation
            if rot != 0:
                target_rect = v_rect * page.derotation_matrix
                insert_rot = rot
            else:
                target_rect = v_rect
                insert_rot = 0

            if img_bytes:
                page.insert_image(target_rect, stream=img_bytes, rotate=insert_rot, keep_proportion=True, overlay=True)
            else:
                page.insert_image(target_rect, filename=img_file, rotate=insert_rot, keep_proportion=True, overlay=True)

            # Insert signer metadata if specified
            if meta_lines:
                text_top = v_rect.y1 + 4
                text_bottom = min(vh - 8, text_top + len(meta_lines) * 14 + 6)
                text_left = max(8.0, v_rect.x0 - 20.0)
                text_right = min(vw - 8.0, v_rect.x1 + 20.0)
                v_text_rect = fitz.Rect(text_left, text_top, text_right, text_bottom)

                target_text_rect = v_text_rect * page.derotation_matrix if rot != 0 else v_text_rect
                fontname = "helv"
                used_ff: Optional[str] = None
                if ttf_font:
                    try:
                        page.insert_font(fontname="sig_meta_font", fontfile=ttf_font)
                        fontname = "sig_meta_font"
                        used_ff = ttf_font
                    except Exception:
                        pass
                _insert_textbox_autofit(
                    page,
                    target_text_rect,
                    "\n".join(meta_lines),
                    fontname=fontname,
                    fontfile=used_ff,
                    initial_size=9.0,
                    min_size=5.5,
                    color=(0.12, 0.16, 0.22),
                    align=fitz.TEXT_ALIGN_CENTER,
                    rotate=insert_rot,
                )

            applied_count += 1

    doc.save(dest, garbage=3, deflate=True)
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "total_signatures_applied": applied_count,
        "signatures_applied": applied_count,
    }


def extract_pdf_tables_to_xlsx(
    pdf_path: str,
    output_path: str,
) -> Dict[str, Any]:
    """
    Convenience wrapper around core.converter.table_extractor.extract_pdf_tables_to_xlsx.
    Extracts tabular data from PDF into an enterprise-grade Excel workbook with
    multi-page stitching, ghost column pruning, and 2-tier header reconstruction.
    """
    from core.converter.table_extractor import extract_pdf_tables_to_xlsx as _extract_tables

    ok, res, count = _extract_tables(pdf_path, output_path)
    if not ok:
        return {
            "success": False,
            "error": res,
            "output_path": "",
            "tables_extracted": 0,
        }

    return {
        "success": True,
        "output_path": res,
        "filename": os.path.basename(res),
        "tables_extracted": count,
    }


def inspect_pdf_form_fields(pdf_path: str) -> Dict[str, Any]:
    """
    Scans a PDF file for interactive form fields (AcroForm widgets).
    Returns list of discovered field definitions: name, type, value, page, rect.
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")

    doc = fitz.open(pdf_path)
    fields: List[Dict[str, Any]] = []
    try:
        for page_idx in range(len(doc)):
            page = doc[page_idx]
            for widget in page.widgets():
                w_info = {
                    "field_name": widget.field_name or "",
                    "field_type": getattr(widget, "field_type_string", "unknown"),
                    "field_type_id": getattr(widget, "field_type", None),
                    "field_value": widget.field_value,
                    "field_flags": getattr(widget, "field_flags", 0),
                    "page": page_idx + 1,
                    "rect": [round(coord, 2) for coord in list(widget.rect)],
                }
                fields.append(w_info)
    finally:
        doc.close()

    return {
        "success": True,
        "pdf_path": os.path.abspath(pdf_path),
        "total_fields": len(fields),
        "fields": fields,
    }


def fill_pdf_form_fields(
    pdf_path: str,
    output_path: str,
    form_data: Dict[str, Any],
    flatten: bool = False,
) -> Dict[str, Any]:
    """
    Fills interactive AcroForm fields in a PDF with provided form_data mapping.
    Matches field_name case-insensitively or exact match.
    Optionally flattens widgets into static page content.
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(pdf_path)
    filled_count = 0
    updated_fields: List[Dict[str, Any]] = []

    lookup = {str(k).strip().lower(): v for k, v in form_data.items()}

    staged_out: Optional[str] = None
    try:
        for page_idx in range(len(doc)):
            page = doc[page_idx]
            for widget in page.widgets():
                w_name = (widget.field_name or "").strip()
                match_val = None
                if w_name in form_data:
                    match_val = form_data[w_name]
                elif w_name.lower() in lookup:
                    match_val = lookup[w_name.lower()]

                if match_val is not None:
                    # Checkbox handling
                    if getattr(widget, "field_type", None) == getattr(fitz, "PDF_WIDGET_TYPE_CHECKBOX", 2) or getattr(widget, "field_type_string", "") == "CheckBox":
                        if isinstance(match_val, bool):
                            widget.field_value = match_val
                        elif str(match_val).strip().lower() in ("true", "1", "yes", "on", "x", "check"):
                            widget.field_value = True
                        else:
                            widget.field_value = False
                    else:
                        widget.field_value = str(match_val)

                    widget.update()
                    filled_count += 1
                    updated_fields.append({"name": w_name, "value": match_val, "page": page_idx + 1})

        fd_st, staged_out = tempfile.mkstemp(prefix=".fill_form_", suffix=".pdf", dir=out_dir or ".")
        os.close(fd_st)
        doc.save(staged_out, garbage=3, deflate=True)
    finally:
        doc.close()

    try:
        if staged_out and os.path.isfile(staged_out):
            os.replace(staged_out, dest)
            staged_out = None
    finally:
        if staged_out and os.path.exists(staged_out):
            try:
                os.remove(staged_out)
            except OSError:
                pass

    if flatten:
        from core.converter.pdf_security import flatten_and_sanitize_pdf

        flatten_and_sanitize_pdf(
            dest,
            dest,
            flatten_vector=True,
            strict_raster=False,
            sanitize_metadata=False,
        )

    return {
        "success": True,
        "output_path": dest,
        "total_filled": filled_count,
        "updated_fields": updated_fields,
        "flattened": flatten,
    }


DYNAMIC_STAMP_PRESETS: Dict[str, Dict[str, Any]] = {
    "DA_THANH_TOAN": {"label": "ĐÃ THANH TOÁN", "color": "red"},
    "BAN_SAO_Y": {"label": "SAO Y BẢN CHÍNH", "color": "red"},
    "DA_KIEM_TRA": {"label": "ĐÃ KIỂM TRA", "color": "blue"},
    "DA_DUYET": {"label": "ĐÃ PHÊ DUYỆT", "color": "green"},
    "MAT": {"label": "TÀI LIỆU MẬT", "color": "red"},
    "KHAN": {"label": "HỎA TỐC / KHẨN", "color": "red"},
    "NHAP": {"label": "BẢN NHÁP / DRAFT", "color": "slate"},
}


_STAMP_COLORS: Dict[str, Tuple[float, float, float]] = {
    "red": (0.80, 0.08, 0.12),
    "blue": (0.09, 0.30, 0.68),
    "green": (0.06, 0.50, 0.25),
    "slate": (0.30, 0.35, 0.42),
}


def stamp_business_badge_pdf(
    pdf_path: str,
    output_path: str,
    preset: str = "DA_THANH_TOAN",
    custom_text: Optional[str] = None,
    subtitle: Optional[str] = None,
    include_date: bool = True,
    position: str = "top_right",
    color: Optional[str] = None,
    angle: float = -12.0,
    pages: Any = "all",
    opacity: float = 0.88,
    x_pct: Optional[float] = None,
    y_pct: Optional[float] = None,
) -> Dict[str, Any]:
    """
    Stamp a crisp vector double-bordered Vietnamese office business badge
    (e.g., `ĐÃ THANH TOÁN`, `SAO Y BẢN CHÍNH`, `ĐÃ KIỂM TRA`, `TÀI LIỆU MẬT`)
    with dynamic date and optional approver subtitle onto selected PDF pages.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"PDF file not found: {src}")

    dest = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(dest), exist_ok=True)

    preset_key = (preset or "DA_THANH_TOAN").strip().upper()
    preset_cfg = DYNAMIC_STAMP_PRESETS.get(preset_key, DYNAMIC_STAMP_PRESETS["DA_THANH_TOAN"])
    main_label = (custom_text or "").strip() or preset_cfg["label"]
    color_key = (color or preset_cfg["color"] or "red").strip().lower()
    rgb = _STAMP_COLORS.get(color_key, _STAMP_COLORS["red"])

    sub_lines: List[str] = []
    if include_date:
        sub_lines.append(f"Ngày {datetime.datetime.now().strftime('%d/%m/%Y')}")
    if subtitle and subtitle.strip():
        sub_lines.append(subtitle.strip())

    doc = fitz.open(src)
    total_pages = len(doc)
    ttf_font = _find_system_font(prefer_serif=False)

    if str(pages).strip().lower() in ("", "all", "*"):
        target_indices = list(range(total_pages))
    else:
        target_indices = _resolve_signature_pages(pages, total_pages)

    stamped_pages: List[int] = []
    pos_norm = (position or "top_right").strip().lower()

    try:
        for p_idx in target_indices:
            if p_idx < 0 or p_idx >= total_pages:
                continue
            page = doc[p_idx]
            fontname = "helv"
            used_fontfile: Optional[str] = None
            if ttf_font:
                try:
                    page.insert_font(fontname="stamp_vn", fontfile=ttf_font)
                    fontname = "stamp_vn"
                    used_fontfile = ttf_font
                except Exception:
                    pass

            rect = page.rect
            main_fs = 13.5
            sub_fs = 9.0
            main_w = _measure_text_width(main_label, main_fs, fontfile=used_fontfile)
            sub_w = max(
                (_measure_text_width(ln, sub_fs, fontfile=used_fontfile) for ln in sub_lines),
                default=0.0,
            )
            box_w = max(135.0, min(rect.width * 0.45, max(main_w, sub_w) + 28.0))
            box_h = 34.0 + (len(sub_lines) * 13.0)
            margin = 34.0

            if x_pct is not None and y_pct is not None:
                cx = max(0.0, min(1.0, float(x_pct))) * rect.width
                cy = max(0.0, min(1.0, float(y_pct))) * rect.height
                x0 = max(12.0, min(rect.width - box_w - 12.0, cx - box_w / 2.0))
                y0 = max(12.0, min(rect.height - box_h - 12.0, cy - box_h / 2.0))
            elif pos_norm == "top_left":
                x0, y0 = margin, margin
            elif pos_norm == "bottom_left":
                x0, y0 = margin, rect.height - box_h - margin
            elif pos_norm == "bottom_right":
                x0, y0 = rect.width - box_w - margin, rect.height - box_h - margin
            elif pos_norm == "center":
                x0, y0 = (rect.width - box_w) / 2.0, (rect.height - box_h) / 2.0
            else:  # top_right default
                x0, y0 = rect.width - box_w - margin, margin

            outer = fitz.Rect(x0, y0, x0 + box_w, y0 + box_h)
            inner = fitz.Rect(x0 + 3.0, y0 + 3.0, x0 + box_w - 3.0, y0 + box_h - 3.0)
            center_pt = fitz.Point((outer.x0 + outer.x1) / 2.0, (outer.y0 + outer.y1) / 2.0)
            morph = (center_pt, fitz.Matrix(angle))

            shape = page.new_shape()
            shape.draw_rect(outer)
            shape.finish(color=rgb, width=1.8, stroke_opacity=opacity, morph=morph)
            shape.draw_rect(inner)
            shape.finish(color=rgb, width=0.7, stroke_opacity=opacity, morph=morph)

            # Main badge label
            eff_main_fs = main_fs
            if main_w > box_w - 16.0 and main_w > 0:
                eff_main_fs = max(8.5, main_fs * ((box_w - 16.0) / main_w))
                main_w = _measure_text_width(main_label, eff_main_fs, fontfile=used_fontfile)
            main_x = outer.x0 + (box_w - main_w) / 2.0
            main_y = outer.y0 + 19.0
            shape.insert_text(
                fitz.Point(main_x, main_y),
                main_label,
                fontname=fontname,
                fontsize=eff_main_fs,
                color=rgb,
                fill_opacity=opacity,
                morph=morph,
            )

            # Date & subtitle lines
            cur_y = main_y + 13.0
            for ln in sub_lines:
                lw = _measure_text_width(ln, sub_fs, fontfile=used_fontfile)
                eff_sub_fs = sub_fs
                if lw > box_w - 16.0 and lw > 0:
                    eff_sub_fs = max(7.0, sub_fs * ((box_w - 16.0) / lw))
                    lw = _measure_text_width(ln, eff_sub_fs, fontfile=used_fontfile)
                lx = outer.x0 + (box_w - lw) / 2.0
                shape.insert_text(
                    fitz.Point(lx, cur_y),
                    ln,
                    fontname=fontname,
                    fontsize=eff_sub_fs,
                    color=rgb,
                    fill_opacity=opacity,
                    morph=morph,
                )
                cur_y += 12.5

            shape.commit()
            stamped_pages.append(p_idx + 1)

        doc.save(dest, garbage=3, deflate=True)
    finally:
        doc.close()

    return {
        "success": True,
        "output_path": dest,
        "preset": preset_key,
        "label": main_label,
        "sub_lines": sub_lines,
        "position": "custom" if (x_pct is not None and y_pct is not None) else pos_norm,
        "x_pct": float(x_pct) if x_pct is not None else None,
        "y_pct": float(y_pct) if y_pct is not None else None,
        "stamped_pages": stamped_pages,
    }
