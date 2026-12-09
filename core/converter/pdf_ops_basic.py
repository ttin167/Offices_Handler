# -*- coding: utf-8 -*-
"""core.converter.pdf_ops_basic — Core Page Geometry, Merge/Split, Watermark & Giap Lai."""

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

def merge_pdfs(pdf_paths: List[str], output_path: str) -> str:
    """
    Concatenates multiple PDF documents in sequence into a single PDF file.
    """
    if not pdf_paths:
        raise ValueError("pdf_paths list cannot be empty")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    merged_doc = fitz.open()

    for p in pdf_paths:
        abs_p = os.path.abspath(p)
        if not os.path.isfile(abs_p):
            merged_doc.close()
            raise FileNotFoundError(f"Source PDF not found: {abs_p}")
        sub_doc = fitz.open(abs_p)
        merged_doc.insert_pdf(sub_doc)
        sub_doc.close()

    merged_doc.save(dest, garbage=3, deflate=True)
    merged_doc.close()
    return dest


def _parse_page_ranges(ranges_str: str, total_pages: int) -> List[List[int]]:
    """
    Parses string like '1-3, 5, 7-9' into 0-based page index lists.
    Validates range endpoints and raises ValueError on malformed tokens.
    """
    if total_pages <= 0:
        return []
    groups: List[List[int]] = []
    for part in str(ranges_str or "").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            s_str, e_str = part.split("-", 1)
            s_clean, e_clean = s_str.strip(), e_str.strip()
            if not (s_clean.isdigit() and e_clean.isdigit()):
                raise ValueError(f"Định dạng dải trang không hợp lệ: '{part}'")
            start_p = max(1, int(s_clean))
            end_p = min(total_pages, int(e_clean))
            if start_p <= end_p:
                groups.append([p - 1 for p in range(start_p, end_p + 1)])
        elif part.isdigit():
            p_num = int(part)
            if 1 <= p_num <= total_pages:
                groups.append([p_num - 1])
        else:
            raise ValueError(f"Định dạng trang không hợp lệ: '{part}'")
    return groups


def split_pdf(
    pdf_path: str,
    output_dir: str,
    page_ranges: Optional[Union[List[str], str]] = None,
) -> List[str]:
    """
    Splits a PDF into separate files.
    - If page_ranges is None or 'all': each page becomes a separate PDF.
    - If page_ranges is '1-3, 4-5': generates range-based files.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest_dir = os.path.abspath(output_dir)
    os.makedirs(dest_dir, exist_ok=True)

    doc = fitz.open(src)
    total_pages = len(doc)
    base_name = os.path.splitext(os.path.basename(src))[0]
    generated_files: List[str] = []

    if not page_ranges or page_ranges == "all":
        # Split every page individually
        for pno in range(total_pages):
            out_file = os.path.join(dest_dir, f"{base_name}_page_{pno + 1}.pdf")
            sub_doc = fitz.open()
            sub_doc.insert_pdf(doc, from_page=pno, to_page=pno)
            sub_doc.save(out_file, garbage=3, deflate=True)
            sub_doc.close()
            generated_files.append(out_file)
    else:
        # Range-based split
        range_str = ",".join(page_ranges) if isinstance(page_ranges, list) else str(page_ranges)
        groups = _parse_page_ranges(range_str, total_pages)

        for idx, page_indices in enumerate(groups, start=1):
            if not page_indices:
                continue
            out_file = os.path.join(dest_dir, f"{base_name}_part_{idx}.pdf")
            sub_doc = fitz.open()
            for pno in page_indices:
                sub_doc.insert_pdf(doc, from_page=pno, to_page=pno)
            sub_doc.save(out_file, garbage=3, deflate=True)
            sub_doc.close()
            generated_files.append(out_file)

    doc.close()
    return generated_files


def rotate_and_clean_pdf(
    pdf_path: str,
    output_path: str,
    rotation: int = 0,
    remove_blank: bool = True,
) -> Dict[str, Any]:
    """
    Applies clockwise rotation (90, 180, 270) and optionally removes blank pages.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    initial_pages = len(doc)
    blank_indices: List[int] = []

    # 1. Rotate pages if requested
    if rotation % 360 != 0:
        for page in doc:
            page.set_rotation((page.rotation + rotation) % 360)

    # 2. Identify blank pages
    if remove_blank:
        for pno in range(len(doc)):
            page = doc[pno]
            text = page.get_text().strip()
            images = page.get_images()
            drawings = page.get_drawings()
            # If no text, no raster images, and fewer than 2 trivial rect drawings
            if len(text) == 0 and len(images) == 0 and len(drawings) < 2:
                blank_indices.append(pno)

        # Delete blank pages in reverse order to preserve indices
        for pno in reversed(blank_indices):
            doc.delete_page(pno)

    doc.save(dest, garbage=3, deflate=True)
    final_pages = len(doc)
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "initial_pages": initial_pages,
        "final_pages": final_pages,
        "removed_blanks_count": len(blank_indices),
        "removed_blank_pages": [p + 1 for p in blank_indices],
        "rotation_applied": rotation % 360,
    }


def _find_system_font(prefer_serif: bool = False) -> Optional[str]:
    """Finds a Unicode TrueType font (Full Vietnamese diacritics) on Windows, Linux, or macOS."""
    if prefer_serif:
        candidates = [
            r"C:\Windows\Fonts\times.ttf",
            r"C:\Windows\Fonts\georgia.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
            r"C:\Windows\Fonts\segoeui.ttf",
            r"C:\Windows\Fonts\arial.ttf",
        ]
    else:
        candidates = [
            r"C:\Windows\Fonts\calibri.ttf",
            r"C:\Windows\Fonts\segoeui.ttf",
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\times.ttf",
            "/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/dejavu/DejaVuSans.ttf",
            "/System/Library/Fonts/Helvetica.ttc",
            "/Library/Fonts/Arial.ttf",
        ]
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None


def _measure_text_width(text: str, fontsize: float, fontfile: Optional[str] = None) -> float:
    """Measure exact advance width of text using embedded TrueType metrics when available."""
    if fontfile:
        try:
            return float(fitz.Font(fontfile=fontfile).text_length(text, fontsize=fontsize))
        except Exception:
            pass
    try:
        return float(fitz.get_text_length(text, fontname="helv", fontsize=fontsize))
    except Exception:
        return len(text) * (fontsize * 0.5)


def _insert_textbox_autofit(
    page: "fitz.Page",
    rect: "fitz.Rect",
    text: str,
    *,
    fontname: str = "helv",
    fontfile: Optional[str] = None,
    initial_size: float = 9.0,
    min_size: float = 5.5,
    color: Tuple[float, float, float] = (0.12, 0.16, 0.22),
    align: int = 1,
    rotate: int = 0,
) -> float:
    """
    Determine a non-overflowing font size on a scratch canvas first (preventing double-draw)
    then render `insert_textbox` cleanly onto `page`. Returns the chosen font size.
    """
    chosen_size = initial_size
    try:
        scratch = fitz.open()
        sp = scratch.new_page(width=max(100.0, page.rect.width), height=max(100.0, page.rect.height))
        s_fn = fontname
        if fontfile:
            try:
                sp.insert_font(fontname="fit_probe_font", fontfile=fontfile)
                s_fn = "fit_probe_font"
            except Exception:
                s_fn = "helv"
        sz = float(initial_size)
        while sz >= min_size:
            rc = sp.insert_textbox(rect, text, fontname=s_fn, fontsize=sz, align=align, rotate=rotate)
            if rc >= 0:
                chosen_size = sz
                break
            sz -= 0.5
        else:
            chosen_size = min_size
        scratch.close()
    except Exception:
        chosen_size = initial_size

    page.insert_textbox(
        rect,
        text,
        fontname=fontname,
        fontsize=chosen_size,
        color=color,
        align=align,
        rotate=rotate,
    )
    return chosen_size


def stamp_watermark_pdf(
    pdf_path: str,
    output_path: str,
    watermark_text: str = "BẢN QUYỀN",
    opacity: float = 0.25,
    angle: float = 45.0,
    font_size: int = 40,
    color: Tuple[float, float, float] = (0.5, 0.5, 0.5),
    font_path: Optional[str] = None,
) -> str:
    """
    Injects a diagonal semi-transparent Unicode watermark text onto all pages of a PDF.
    Preserves all original vector text and image layers and applies true rotational matrix.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    ttf_font = font_path or _find_system_font()

    for page in doc:
        fontname = "helv"
        used_fontfile: Optional[str] = None
        if ttf_font:
            try:
                page.insert_font(fontname="watermark_font", fontfile=ttf_font)
                fontname = "watermark_font"
                used_fontfile = ttf_font
            except Exception:
                pass

        rect = page.rect
        center_x = rect.width / 2.0
        center_y = rect.height / 2.0
        center_pt = fitz.Point(center_x, center_y)

        # Auto-fit watermark width safely inside page diagonal
        diag_limit = max(120.0, min(rect.width, rect.height) * 0.88)
        eff_size = float(font_size)
        text_w = _measure_text_width(watermark_text, eff_size, fontfile=used_fontfile)
        if text_w > diag_limit and text_w > 0:
            eff_size = max(16.0, eff_size * (diag_limit / text_w))
            text_w = _measure_text_width(watermark_text, eff_size, fontfile=used_fontfile)

        pt = fitz.Point(center_x - text_w / 2.0, center_y + eff_size * 0.3)

        shape = page.new_shape()
        shape.insert_text(
            pt,
            watermark_text,
            fontname=fontname,
            fontsize=eff_size,
            color=color,
            fill_opacity=opacity,
            stroke_opacity=opacity,
            morph=(center_pt, fitz.Matrix(angle)),
        )
        shape.commit()

    doc.save(dest, garbage=3, deflate=True)
    doc.close()
    return dest


def compress_pdf(
    pdf_path: str,
    output_path: str,
    quality: str = "medium",
) -> Dict[str, Any]:
    """
    Compresses PDF by garbage-collecting unreferenced objects, deflating streams,
    and reorganizing xref tables.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    orig_size = os.path.getsize(src)

    doc = fitz.open(src)
    # garbage=4: removes unused objects, compacts streams, merges duplicate objects
    doc.save(dest, garbage=4, deflate=True, clean=True)
    doc.close()

    comp_size = os.path.getsize(dest)
    ratio_pct = round(((orig_size - comp_size) / orig_size) * 100.0, 1) if orig_size > 0 else 0.0

    return {
        "success": True,
        "output_path": dest,
        "original_bytes": orig_size,
        "compressed_bytes": comp_size,
        "saved_bytes": max(0, orig_size - comp_size),
        "reduction_pct": max(0.0, ratio_pct),
    }


def normalize_and_number_pdf(
    pdf_path: str,
    output_path: str,
    target_size: str = "A4",
    orientation: str = "auto",
    margin: float = 24.0,
    bates_prefix: Optional[str] = None,
    bates_pattern: str = "{prefix} | Trang {page:02d}/{total:02d}",
    start_number: int = 1,
    position: str = "bottom-right",
    font_size: int = 9,
    font_path: Optional[str] = None,
    number_pages: bool = True,
) -> Dict[str, Any]:
    """
    Normalizes all pages of a PDF to standard A4 (595.28 x 841.89 pt) using vector
    embedding (zero raster blur) while preserving aspect ratio, and stamps
    Vietnamese Bates / Page Numbers (e.g. 'HD-2026-001 | Trang 01/25' or 'Trang 01/18').
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    src_doc = fitz.open(src)
    total_pages = len(src_doc)
    new_doc = fitz.open()

    A4_W, A4_H = 595.28, 841.89
    ttf_font = font_path or _find_system_font()

    for pno in range(total_pages):
        src_page = src_doc[pno]
        sw = src_page.rect.width
        sh = src_page.rect.height

        # Determine target A4 orientation
        if orientation == "portrait":
            tw, th = A4_W, A4_H
        elif orientation == "landscape":
            tw, th = A4_H, A4_W
        else:  # auto
            if sw > sh:
                tw, th = A4_H, A4_W
            else:
                tw, th = A4_W, A4_H

        # Calculate bounding box with margins
        avail_w = max(100.0, tw - 2 * margin)
        avail_h = max(100.0, th - 2 * margin)

        scale = min(avail_w / max(1.0, sw), avail_h / max(1.0, sh))
        dw = sw * scale
        dh = sh * scale

        x0 = margin + (avail_w - dw) / 2.0
        y0 = margin + (avail_h - dh) / 2.0
        target_rect = fitz.Rect(x0, y0, x0 + dw, y0 + dh)

        # Create new vector page and embed source page
        new_page = new_doc.new_page(width=tw, height=th)
        new_page.show_pdf_page(target_rect, src_doc, pno)

        # Apply Bates / Page Numbering
        if bates_prefix or number_pages:
            curr_p = pno + start_number
            clean_prefix = (bates_prefix or "").strip()
            bottom_strip = src_page.get_text("text", clip=fitz.Rect(0, sh * 0.90, sw, sh)).strip().replace("\xa0", " ")
            already_has_page_num = bool(re.search(r"Trang\s+\d+\s*/\s*\d+", bottom_strip, re.IGNORECASE))
            if clean_prefix:
                bates_text = bates_pattern.format(prefix=clean_prefix, page=curr_p, total=total_pages)
            elif not already_has_page_num:
                bates_text = f"Trang {curr_p:02d}/{total_pages:02d}"
            else:
                bates_text = ""

            if bates_text:
                fontname = "helv"
                used_ff: Optional[str] = None
                if ttf_font:
                    try:
                        new_page.insert_font(fontname="bates_vn_font", fontfile=ttf_font)
                        fontname = "bates_vn_font"
                        used_ff = ttf_font
                    except Exception:
                        pass

                text_w = _measure_text_width(bates_text, float(font_size), fontfile=used_ff)

                if position == "bottom-right":
                    pt = fitz.Point(tw - margin - text_w, th - (margin * 0.45))
                elif position == "bottom-center":
                    pt = fitz.Point((tw - text_w) / 2.0, th - (margin * 0.45))
                elif position == "top-right":
                    pt = fitz.Point(tw - margin - text_w, margin * 0.75)
                elif position == "top-left":
                    pt = fitz.Point(margin, margin * 0.75)
                else:
                    pt = fitz.Point(tw - margin - text_w, th - (margin * 0.45))

                shape = new_page.new_shape()
                shape.insert_text(
                    pt,
                    bates_text,
                    fontname=fontname,
                    fontsize=font_size,
                    color=(0.2, 0.25, 0.3),
                )
                shape.commit()

    src_doc.close()
    new_doc.save(dest, garbage=3, deflate=True)
    new_doc.close()

    return {
        "success": True,
        "output_path": dest,
        "total_pages": total_pages,
        "target_size": target_size,
        "bates_stamped": bool(bates_prefix or number_pages),
    }


def stamp_giap_lai_pdf(
    pdf_path: str,
    output_path: str,
    stamp_image_path: str,
    side: str = "right",
    stamp_diameter: float = 120.0,
    overlap_pct: float = 8.0,
) -> Dict[str, Any]:
    """
    Applies a traditional Vietnamese 'Dấu Giáp Lai' by slicing a company stamp image
    into N vertical strips and stamping them across consecutive pages at the outer margin.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    stamp_src = os.path.abspath(stamp_image_path)
    if not os.path.isfile(stamp_src):
        raise FileNotFoundError(f"Stamp image not found: {stamp_src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    total_pages = len(doc)
    if total_pages == 0:
        doc.close()
        raise ValueError("Cannot apply Giáp Lai stamp on an empty document")

    stamp_img = Image.open(stamp_src).convert("RGBA")
    img_w, img_h = stamp_img.size

    if total_pages == 1:
        # Single page: place stamp at edge
        buf = io.BytesIO()
        stamp_img.save(buf, format="PNG")
        page = doc[0]
        slice_w = stamp_diameter
        slice_h = stamp_diameter * (float(img_h) / float(img_w))
        y0 = (page.rect.height - slice_h) / 2.0
        x0 = page.rect.width - slice_w if side == "right" else 0.0
        rect = fitz.Rect(x0, y0, x0 + slice_w, y0 + slice_h)
        page.insert_image(rect, stream=buf.getvalue())
    else:
        # Multi-page slicing across N pages
        base_slice_w = img_w / float(total_pages)
        overlap_px = base_slice_w * (overlap_pct / 100.0)

        for i in range(total_pages):
            page = doc[i]
            x_start = max(0, int(i * base_slice_w - (overlap_px if i > 0 else 0)))
            x_end = min(img_w, int((i + 1) * base_slice_w + (overlap_px if i < total_pages - 1 else 0)))
            if x_end <= x_start:
                continue

            slice_box = (x_start, 0, x_end, img_h)
            slice_crop = stamp_img.crop(slice_box)

            buf = io.BytesIO()
            slice_crop.save(buf, format="PNG")
            slice_bytes = buf.getvalue()

            slice_disp_w = stamp_diameter * ((x_end - x_start) / float(img_w))
            slice_disp_h = stamp_diameter * (float(img_h) / float(img_w))

            page_h = page.rect.height
            page_w = page.rect.width
            y0 = (page_h - slice_disp_h) / 2.0
            y1 = y0 + slice_disp_h

            if side == "right":
                x1 = page_w
                x0 = page_w - slice_disp_w
            else:
                x0 = 0.0
                x1 = slice_disp_w

            rect = fitz.Rect(x0, y0, x1, y1)
            page.insert_image(rect, stream=slice_bytes)

    doc.save(dest, garbage=3, deflate=True)
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "total_pages": total_pages,
        "side": side,
        "stamp_slices": total_pages,
        "slices_created": total_pages,
    }


def render_pdf_thumbnails(
    pdf_path: str,
    output_dir: str,
    max_pages: int = 100,
    dpi: int = 120,
) -> List[Dict[str, Any]]:
    """
    Renders high-speed thumbnail PNGs for pages of a PDF to power the Visual Page Organizer.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest_dir = os.path.abspath(output_dir)
    os.makedirs(dest_dir, exist_ok=True)

    base_name = os.path.splitext(os.path.basename(src))[0]
    doc = fitz.open(src)
    thumbnails: List[Dict[str, Any]] = []

    matrix = fitz.Matrix(dpi / 72.0, dpi / 72.0)
    pages_to_render = min(len(doc), max_pages)

    for pno in range(pages_to_render):
        page = doc[pno]
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        fname = f"pdf_thumb_{base_name}_p{pno + 1}.png"
        out_file = os.path.join(dest_dir, fname)
        pix.save(out_file)

        thumbnails.append({
            "page_num": pno + 1,
            "page": pno + 1,
            "width": round(page.rect.width, 1),
            "height": round(page.rect.height, 1),
            "rotation": page.rotation,
            "filename": fname,
            "preview_url": f"/api/preview/{fname}",
            "thumbnail_url": f"/api/preview/{fname}",
            "file_path": out_file,
        })

    doc.close()
    return thumbnails


def reorganize_pdf_pages(
    pdf_path: str,
    output_path: str,
    pages_plan: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Executes a visual page reorganization plan:
    - pages_plan: List of dicts e.g. [{"page": 1, "rotation": 90}, {"is_blank": True}]
    - Pages not in the plan are omitted (deleted).
    - Rotations are applied per-page.
    - Order in pages_plan dictates output page sequence.
    - Supports inserting standard blank A4 pages when is_blank is True.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    if not pages_plan:
        raise ValueError("pages_plan cannot be empty")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    src_doc = fitz.open(src)
    total_src_pages = len(src_doc)
    new_doc = fitz.open()

    for item in pages_plan:
        if item.get("is_blank"):
            w = float(item.get("width", 595.28))
            h = float(item.get("height", 841.89))
            new_doc.new_page(width=w, height=h)
            continue

        pno = int(item.get("page") if item.get("page") is not None else item.get("page_num", 1)) - 1
        if 0 <= pno < total_src_pages:
            new_doc.insert_pdf(src_doc, from_page=pno, to_page=pno)
            last_pno = len(new_doc) - 1
            new_page = new_doc[last_pno]
            rot = int(item.get("rotation") if item.get("rotation") is not None else item.get("rotate", 0))
            if rot % 360 != 0:
                new_page.set_rotation((new_page.rotation + rot) % 360)

    src_doc.close()
    new_doc.save(dest, garbage=3, deflate=True)
    out_pages = len(new_doc)
    new_doc.close()

    return {
        "success": True,
        "output_path": dest,
        "input_pages": total_src_pages,
        "output_pages": out_pages,
        "pages_count": out_pages,
    }


def convert_images_to_pdf(
    image_paths: List[str],
    output_path: str,
    page_size: str = "A4",
    orientation: str = "auto",
    margin_pt: float = 36.0,
) -> Dict[str, Any]:
    """
    Assembles multiple raster images (.jpg, .jpeg, .png, .webp) into a single publication-grade PDF.
    - Handles EXIF rotation automatically via ImageOps.exif_transpose.
    - page_size: "A4" (595.28 x 841.89 pt), "Letter", or "fit_image"
    - orientation: "auto" (picks landscape/portrait per image ratio), "portrait", or "landscape"
    - margin_pt: padding around the image (default 36pt = 0.5 inch).
    """
    if not image_paths:
        raise ValueError("Danh sách ảnh không được để trống")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open()
    A4_W, A4_H = 595.28, 841.89
    processed_count = 0

    for img_p in image_paths:
        img_abs = os.path.abspath(img_p)
        if not os.path.isfile(img_abs):
            continue

        # Open with PIL to read dimensions and fix EXIF orientation
        with Image.open(img_abs) as pil_img:
            pil_img = ImageOps.exif_transpose(pil_img)
            img_w, img_h = pil_img.size

            buf = io.BytesIO()
            fmt = "PNG" if pil_img.mode in ("RGBA", "LA", "P") else "JPEG"
            if fmt == "JPEG" and pil_img.mode not in ("RGB", "L"):
                pil_img = pil_img.convert("RGB")
            pil_img.save(buf, format=fmt, quality=95)
            img_bytes = buf.getvalue()

        # Determine page dimension
        if page_size.upper() == "FIT_IMAGE":
            pw, ph = float(img_w), float(img_h)
            target_rect = fitz.Rect(0, 0, pw, ph)
        else:
            is_landscape = False
            if orientation == "landscape":
                is_landscape = True
            elif orientation == "portrait":
                is_landscape = False
            else:  # "auto"
                is_landscape = img_w > img_h

            pw = A4_H if is_landscape else A4_W
            ph = A4_W if is_landscape else A4_H

            # Calculate contained bounding box with margin
            avail_w = max(10.0, pw - 2 * margin_pt)
            avail_h = max(10.0, ph - 2 * margin_pt)

            scale = min(avail_w / img_w, avail_h / img_h)
            box_w = img_w * scale
            box_h = img_h * scale

            # Center on page
            box_x = margin_pt + (avail_w - box_w) / 2.0
            box_y = margin_pt + (avail_h - box_h) / 2.0
            target_rect = fitz.Rect(box_x, box_y, box_x + box_w, box_y + box_h)

        page = doc.new_page(width=pw, height=ph)
        page.insert_image(target_rect, stream=img_bytes, keep_proportion=True)
        processed_count += 1

    if processed_count == 0:
        doc.close()
        raise FileNotFoundError("Không có tệp ảnh hợp lệ nào được tìm thấy")

    doc.save(dest, garbage=3, deflate=True)
    total_pages = len(doc)
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "total_images": processed_count,
        "total_pages": total_pages,
    }


def export_pdf_to_images_zip(
    pdf_path: str,
    output_zip_path: str,
    dpi: int = 300,
    img_format: str = "png",
) -> Dict[str, Any]:
    """
    Renders all pages of a PDF to high-resolution images and packages them into a clean ZIP archive.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_zip_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    total_pages = len(doc)
    base_name = os.path.splitext(os.path.basename(src))[0]

    matrix = fitz.Matrix(dpi / 72.0, dpi / 72.0)
    fmt = img_format.lower()
    if fmt not in ("png", "jpg", "jpeg"):
        fmt = "png"

    with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for pno in range(total_pages):
            page = doc[pno]
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            img_bytes = pix.tobytes(fmt)
            arcname = f"{base_name}_trang_{pno+1:02d}.{fmt}"
            zf.writestr(arcname, img_bytes)

    doc.close()
    return {
        "success": True,
        "output_zip": dest,
        "filename": os.path.basename(dest),
        "total_pages": total_pages,
        "dpi": dpi,
    }


def split_pdf_by_size(
    pdf_path: str,
    max_mb: float,
    output_zip: str,
) -> Dict[str, Any]:
    """
    Split a PDF into consecutive multi-page PDF chunks such that each chunk stays
    at or below `max_mb` megabytes (ideal for e-tax, banking, and public-portal limits),
    then bundle all chunks into `output_zip`.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"PDF file not found: {src}")
    if max_mb < 0.05:
        raise ValueError("max_mb phải >= 0.05 MB.")

    dest_zip = os.path.abspath(output_zip)
    os.makedirs(os.path.dirname(dest_zip), exist_ok=True)
    max_bytes = int(max_mb * 1024 * 1024)

    src_doc = fitz.open(src)
    total_pages = len(src_doc)
    if total_pages == 0:
        src_doc.close()
        raise ValueError("PDF nguồn không có trang nào.")

    staging = tempfile.mkdtemp(prefix="ag_pdf_split_mb_")
    parts_meta: List[Dict[str, Any]] = []
    oversized_pages: List[int] = []

    try:
        part_idx = 1
        cur_start = 0
        cur_doc = fitz.open()

        def _flush_part(doc_obj: "fitz.Document", start_p: int, end_p: int, idx: int) -> None:
            fname = f"part_{idx:02d}_p{start_p + 1}-{end_p + 1}.pdf"
            fpath = os.path.join(staging, fname)
            doc_obj.save(fpath, garbage=3, deflate=True)
            fsize = os.path.getsize(fpath)
            parts_meta.append(
                {
                    "filename": fname,
                    "pages": f"{start_p + 1}-{end_p + 1}",
                    "page_count": end_p - start_p + 1,
                    "size_bytes": fsize,
                    "size_mb": round(fsize / (1024 * 1024), 3),
                }
            )

        for p_idx in range(total_pages):
            if len(cur_doc) == 0:
                cur_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
                cur_start = p_idx
                single_size = len(cur_doc.tobytes(garbage=3, deflate=True))
                if single_size > max_bytes:
                    oversized_pages.append(p_idx + 1)
                    _flush_part(cur_doc, cur_start, p_idx, part_idx)
                    cur_doc.close()
                    cur_doc = fitz.open()
                    part_idx += 1
                continue

            # Probe candidate size with next page appended
            probe = fitz.open()
            probe.insert_pdf(cur_doc)
            probe.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
            est_bytes = len(probe.tobytes(garbage=3, deflate=True))
            probe.close()

            if est_bytes > max_bytes:
                _flush_part(cur_doc, cur_start, p_idx - 1, part_idx)
                cur_doc.close()
                cur_doc = fitz.open()
                part_idx += 1
                cur_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
                cur_start = p_idx
                single_size = len(cur_doc.tobytes(garbage=3, deflate=True))
                if single_size > max_bytes:
                    oversized_pages.append(p_idx + 1)
            else:
                cur_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)

        if len(cur_doc) > 0:
            _flush_part(cur_doc, cur_start, total_pages - 1, part_idx)
        cur_doc.close()

        with zipfile.ZipFile(dest_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for item in parts_meta:
                zf.write(os.path.join(staging, item["filename"]), arcname=item["filename"])
    finally:
        src_doc.close()
        shutil.rmtree(staging, ignore_errors=True)

    return {
        "success": True,
        "output_zip": dest_zip,
        "max_mb": max_mb,
        "total_pages": total_pages,
        "parts_count": len(parts_meta),
        "parts": parts_meta,
        "oversized_single_pages": oversized_pages,
    }


def split_pdf_by_bookmarks(
    pdf_path: str,
    output_zip: str,
    level: int = 1,
) -> Dict[str, Any]:
    """
    Split a PDF into chapter/section PDF files according to its embedded TOC / Bookmarks
    at heading depth `level`, then bundle everything into `output_zip`.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"PDF file not found: {src}")

    dest_zip = os.path.abspath(output_zip)
    os.makedirs(os.path.dirname(dest_zip), exist_ok=True)

    src_doc = fitz.open(src)
    staging = tempfile.mkdtemp(prefix="ag_pdf_split_toc_")
    parts_meta: List[Dict[str, Any]] = []
    try:
        total_pages = len(src_doc)
        if total_pages == 0:
            raise ValueError("PDF nguồn không có trang nào.")
        toc = src_doc.get_toc(simple=True) or []
        if not toc:
            raise ValueError("Tệp PDF này không có Mục lục (Bookmarks/TOC) để tách tự động.")

        target_entries = [entry for entry in toc if entry[0] <= max(1, int(level))]
        if not target_entries:
            min_lvl = min(entry[0] for entry in toc)
            target_entries = [entry for entry in toc if entry[0] == min_lvl]

        # Normalize, sort monotonically by start page, and deduplicate overlapping start pages
        raw_starts: List[Tuple[int, int, str]] = []
        for orig_idx, (_, title, page_1b) in enumerate(target_entries):
            p0 = max(0, min(total_pages - 1, int(page_1b) - 1))
            raw_starts.append((p0, orig_idx, str(title or "Section").strip()))
        raw_starts.sort(key=lambda item: (item[0], item[1]))

        cleaned_starts: List[Tuple[str, int]] = []
        seen_pages: set[int] = set()
        for p0, _orig_idx, title in raw_starts:
            if p0 in seen_pages:
                continue
            seen_pages.add(p0)
            cleaned_starts.append((title, p0))

        spans: List[Tuple[str, int, int]] = []
        for idx, (title, start_p) in enumerate(cleaned_starts):
            end_p = (cleaned_starts[idx + 1][1] - 1) if idx + 1 < len(cleaned_starts) else (total_pages - 1)
            if end_p < start_p:
                end_p = start_p
            spans.append((title, start_p, end_p))

        for idx, (title, start_p, end_p) in enumerate(spans, start=1):
            safe_title = re.sub(r'[\\/*?:"<>|\x00-\x1f]+', "_", title).strip(". ")[:60] or f"Chuong_{idx}"
            fname = f"{idx:02d}_{safe_title}.pdf"
            fpath = os.path.join(staging, fname)
            sub = fitz.open()
            try:
                sub.insert_pdf(src_doc, from_page=start_p, to_page=end_p)
                sub.save(fpath, garbage=3, deflate=True)
            finally:
                sub.close()
            parts_meta.append(
                {
                    "filename": fname,
                    "title": title,
                    "pages": f"{start_p + 1}-{end_p + 1}",
                    "page_count": end_p - start_p + 1,
                }
            )

        with zipfile.ZipFile(dest_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for item in parts_meta:
                zf.write(os.path.join(staging, item["filename"]), arcname=item["filename"])
    finally:
        src_doc.close()
        shutil.rmtree(staging, ignore_errors=True)

    return {
        "success": True,
        "output_zip": dest_zip,
        "level": level,
        "total_pages": total_pages,
        "parts_count": len(parts_meta),
        "parts": parts_meta,
    }
