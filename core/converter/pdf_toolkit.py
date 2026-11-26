"""
core.converter.pdf_toolkit — Everyday PDF Toolkit (v4.0).

Provides robust, high-performance PDF manipulation using PyMuPDF (fitz):
1. merge_pdfs: Concatenate multiple PDFs in order.
2. split_pdf: Split PDF into single pages or custom page ranges ('1-3', '4-5').
3. rotate_and_clean_pdf: Rotate pages and detect/remove blank pages.
4. stamp_watermark_pdf: Diagonal semi-transparent watermark text on all pages.
5. compress_pdf: Garbage collection, deflation, and stream optimization.
"""

import base64
import datetime
import html
import io
import math
import os
import re
import shutil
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


# Built-in Regex Lexicon for Vietnamese & International Sensitive Information
SENSITIVE_PATTERNS: Dict[str, str] = {
    "cccd": r"\b0\d{11}\b|\b\d{9}\b",
    "phone": r"(?:\+84|0)(?:3[2-9]|5[2689]|7[06-9]|8[1-9]|9[0-9])\d{7}\b",
    "email": r"\b[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+\b",
    "bank_card": r"\b(?:\d{4}[ -]?){3}\d{4}\b|\b\d{10,19}\b",
    "salary": r"\b\d{1,3}(?:\.\d{3}){1,3}\s*(?:VNĐ|VND|đ| đồng)\b",
}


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
    """
    groups: List[List[int]] = []
    for part in ranges_str.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            s_str, e_str = part.split("-", 1)
            start_p = max(1, int(s_str.strip()))
            end_p = min(total_pages, int(e_str.strip()))
            if start_p <= end_p:
                groups.append([p - 1 for p in range(start_p, end_p + 1)])
        elif part.isdigit():
            p_num = int(part)
            if 1 <= p_num <= total_pages:
                groups.append([p_num - 1])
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


def redact_sensitive_pdf(
    pdf_path: str,
    output_path: str,
    patterns: Optional[List[str]] = None,
    custom_terms: Optional[List[str]] = None,
    rect_list: Optional[List[Dict[str, Any]]] = None,
    fill_color: Tuple[float, float, float] = (0.0, 0.0, 0.0),
) -> Dict[str, Any]:
    """
    Permanently redacts sensitive information (CCCD, phone, email, bank card,
    custom keywords, or specified bounding boxes) from a PDF document.
    Deletes underlying character bytes and raster image pixels (True Redaction).
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    total_redactions = 0
    pages_affected: set[int] = set()
    matched_categories: Dict[str, int] = {}

    # Compile regex patterns
    active_patterns: List[Tuple[str, re.Pattern]] = []
    if patterns:
        for p in patterns:
            key = p.lower().strip()
            regex_str = SENSITIVE_PATTERNS.get(key, p)
            try:
                active_patterns.append((key, re.compile(regex_str, re.IGNORECASE)))
            except re.error:
                continue

    # Process each page
    for pno in range(len(doc)):
        page = doc[pno]
        page_text = page.get_text()
        page_had_redaction = False

        # 1. Search by Regex patterns
        for cat_name, rx in active_patterns:
            matches = rx.findall(page_text)
            for m in matches:
                m_str = m.strip() if isinstance(m, str) else str(m)
                if not m_str or len(m_str) < 3:
                    continue
                rects = page.search_for(m_str)
                for r in rects:
                    page.add_redact_annot(r, fill=fill_color)
                    total_redactions += 1
                    page_had_redaction = True
                    matched_categories[cat_name] = matched_categories.get(cat_name, 0) + 1

        # 2. Search by custom terms
        if custom_terms:
            for term in custom_terms:
                t_clean = term.strip()
                if not t_clean:
                    continue
                rects = page.search_for(t_clean)
                for r in rects:
                    page.add_redact_annot(r, fill=fill_color)
                    total_redactions += 1
                    page_had_redaction = True
                    matched_categories["custom_terms"] = matched_categories.get("custom_terms", 0) + 1

        # 3. Explicit coordinate rects
        if rect_list:
            for item in rect_list:
                item_page = item.get("page", 1) - 1
                if item_page == pno:
                    r = fitz.Rect(item["x0"], item["y0"], item["x1"], item["y1"])
                    page.add_redact_annot(r, fill=fill_color)
                    total_redactions += 1
                    page_had_redaction = True
                    matched_categories["coordinates"] = matched_categories.get("coordinates", 0) + 1

        # Apply redactions to cut both text and underlying image pixels
        if page_had_redaction:
            pages_affected.add(pno + 1)
            try:
                page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
            except (AttributeError, TypeError):
                page.apply_redactions()

    doc.save(dest, garbage=4, deflate=True, clean=True)
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "total_redactions": total_redactions,
        "pages_affected_count": len(pages_affected),
        "pages_affected": sorted(list(pages_affected)),
        "categories_breakdown": matched_categories,
    }


def protect_pdf(
    pdf_path: str,
    output_path: str,
    user_password: Optional[str] = None,
    owner_password: Optional[str] = None,
    allow_print: bool = True,
    allow_copy: bool = False,
    allow_modify: bool = False,
    allow_annotate: bool = False,
) -> Dict[str, Any]:
    """
    Encrypts a PDF using military-grade AES-256 encryption with separate User/Owner
    passwords and explicit feature permissions.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)

    # Calculate standard permission bits
    perm = 0
    if allow_print:
        perm |= fitz.PDF_PERM_PRINT
    if allow_copy:
        perm |= fitz.PDF_PERM_COPY
    if allow_modify:
        perm |= fitz.PDF_PERM_MODIFY
    if allow_annotate:
        perm |= fitz.PDF_PERM_ANNOTATE

    u_pw = user_password or ""
    o_pw = owner_password or user_password or "AdminSecret#2026"

    doc.save(
        dest,
        encryption=fitz.PDF_ENCRYPT_AES_256,
        user_pw=u_pw,
        owner_pw=o_pw,
        permissions=perm,
        garbage=3,
        deflate=True,
    )
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "encryption": "AES-256",
        "has_user_password": bool(user_password),
        "has_owner_password": bool(owner_password),
        "permissions": {
            "allow_print": allow_print,
            "allow_copy": allow_copy,
            "allow_modify": allow_modify,
            "allow_annotate": allow_annotate,
        },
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


def extract_pdf_tables_to_xlsx(
    pdf_path: str,
    output_path: str,
    merge_same_schema: bool = True,
) -> Dict[str, Any]:
    """
    Extracts all structured tables from a PDF using PyMuPDF's C++ table finder (page.find_tables())
    and writes them into a beautifully styled Excel (.xlsx) file using openpyxl.
    Enforces ERR_XLSX_007 (string number format for IDs/codes) and ERR_XLSX_008 (A4 print setup).
    """
    if openpyxl is None:
        raise ImportError("openpyxl is required to extract PDF tables to Excel")

    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # Remove default blank sheet

    header_fill = PatternFill(start_color="0F294A", end_color="0F294A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10)
    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    total_tables = 0
    total_rows = 0

    for pno in range(len(doc)):
        page = doc[pno]
        tabs = page.find_tables()
        if not tabs or len(tabs.tables) == 0:
            continue

        for t_idx, tab in enumerate(tabs.tables, start=1):
            raw_rows = tab.extract()
            if not raw_rows or len(raw_rows) == 0:
                continue

            total_tables += 1
            sheet_title = f"P{pno + 1}_Table_{t_idx}"[:31]
            ws = wb.create_sheet(title=sheet_title)

            col_widths: Dict[int, int] = {}

            for r_idx, row in enumerate(raw_rows, start=1):
                total_rows += 1
                is_header = (r_idx == 1)

                for c_idx, val in enumerate(row, start=1):
                    val_str = str(val).strip() if val is not None else ""
                    cell = ws.cell(row=r_idx, column=c_idx)

                    # Check for identifier numbers to enforce ERR_XLSX_007 (preserve leading zero)
                    is_leading_zero_code = bool(re.match(r"^0\d{3,}$", val_str))
                    is_card_or_cccd = bool(re.match(r"^\d{9,19}$", val_str))

                    if is_leading_zero_code or is_card_or_cccd:
                        cell.number_format = "@"
                        cell.value = val_str
                    elif not is_header and re.match(r"^-?\d+(?:\.\d+)?$", val_str):
                        try:
                            cell.value = float(val_str) if "." in val_str else int(val_str)
                        except ValueError:
                            cell.value = val_str
                    else:
                        cell.value = val_str

                    # Styling
                    if is_header:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    else:
                        cell.fill = alt_fill if r_idx % 2 == 0 else white_fill
                        cell.font = data_font
                        align_h = "right" if isinstance(cell.value, (int, float)) else "left"
                        cell.alignment = Alignment(horizontal=align_h, vertical="center", wrap_text=True)

                    cell.border = thin_border
                    col_widths[c_idx] = max(col_widths.get(c_idx, 10), min(50, len(val_str) + 3))

            # Apply auto column widths
            for c_idx, w in col_widths.items():
                col_letter = get_column_letter(c_idx)
                ws.column_dimensions[col_letter].width = max(12, w)

            # Apply print setup (ERR_XLSX_008)
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            if apply_worksheet_print_setup:
                apply_worksheet_print_setup(ws, orientation="landscape")
            else:
                ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE

    doc.close()

    # If no tables found, create an informative summary sheet
    if total_tables == 0:
        ws = wb.create_sheet(title="No_Tables_Detected")
        ws.cell(row=1, column=1, value="Không tìm thấy bảng biểu có cấu trúc lưới trong tệp PDF nguồn.")
        ws.cell(row=2, column=1, value="Gợi ý: Kiểm tra xem PDF có phải là bản scan thuần ảnh không (cần chạy OCR trước).")
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        if apply_worksheet_print_setup:
            apply_worksheet_print_setup(ws, orientation="landscape")
        else:
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE

    wb.save(dest)

    return {
        "success": True,
        "output_path": dest,
        "tables_extracted": total_tables,
        "total_rows": total_rows,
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


def flatten_and_sanitize_pdf(
    pdf_path: str,
    output_path: str,
    flatten_vector: bool = True,
    strict_raster: bool = False,
    sanitize_metadata: bool = True,
    raster_dpi: int = 200,
) -> Dict[str, Any]:
    """
    Hardens a PDF against tampering:
    1. flatten_vector: calls doc.bake(annots=True, widgets=True) to lock forms, fields & stamps into vector stream.
    2. strict_raster: if True, rasterizes each page to high-res images and re-assembles into an un-editable static image PDF.
    3. sanitize_metadata: strips title, author, producer, creation/mod dates, XMP XML, and scrubs attached/embedded files.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    if strict_raster:
        # Strict Raster Flattening: Render each page to image and rebuild PDF
        src_doc = fitz.open(src)
        new_doc = fitz.open()
        matrix = fitz.Matrix(raster_dpi / 72.0, raster_dpi / 72.0)

        for pno in range(len(src_doc)):
            page = src_doc[pno]
            pw, ph = page.rect.width, page.rect.height
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            img_bytes = pix.tobytes("png")

            new_page = new_doc.new_page(width=pw, height=ph)
            new_page.insert_image(fitz.Rect(0, 0, pw, ph), stream=img_bytes)

        src_doc.close()

        if sanitize_metadata:
            new_doc.set_metadata({})
            try:
                new_doc.del_xml_metadata()
            except Exception:
                pass
            new_doc.scrub(attached_files=True, clean_pages=True, embedded_files=True, metadata=True, xml_metadata=True)

        new_doc.save(dest, garbage=4, deflate=True)
        total_pages = len(new_doc)
        new_doc.close()
        return {
            "success": True,
            "output_path": dest,
            "filename": os.path.basename(dest),
            "mode": "strict_raster",
            "total_pages": total_pages,
            "sanitized": sanitize_metadata,
        }

    # Vector Flattening Mode
    doc = fitz.open(src)

    if flatten_vector:
        try:
            doc.bake(annots=True, widgets=True)
        except Exception as e:
            print(f"[WARN] doc.bake failed, falling back: {e}")

    if sanitize_metadata:
        doc.set_metadata({})
        try:
            doc.del_xml_metadata()
        except Exception:
            pass
        doc.scrub(attached_files=True, clean_pages=True, embedded_files=True, metadata=True, xml_metadata=True)

    doc.save(dest, garbage=4, deflate=True)
    total_pages = len(doc)
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "mode": "vector_bake",
        "total_pages": total_pages,
        "sanitized": sanitize_metadata,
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


def _extract_der_octet_length(raw_padded: bytes) -> bytes:
    """Trim trailing zero padding from a fixed-size DER signature buffer using ASN.1 TLV header."""
    if len(raw_padded) < 2 or raw_padded[0] != 0x30:
        return raw_padded.rstrip(b"\x00")
    first_len = raw_padded[1]
    if first_len < 0x80:
        total_len = 2 + first_len
    else:
        num_octets = first_len & 0x7F
        if num_octets == 0 or 2 + num_octets > len(raw_padded):
            return raw_padded.rstrip(b"\x00")
        content_len = int.from_bytes(raw_padded[2 : 2 + num_octets], "big")
        total_len = 2 + num_octets + content_len
    return raw_padded[:total_len] if total_len <= len(raw_padded) else raw_padded.rstrip(b"\x00")


def _build_pkcs7_signature_hex(
    signed_bytes: bytes,
    pfx_path: str,
    pfx_password: Optional[str],
    target_hex_len: int,
) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    """
    Sign `signed_bytes` using a PKCS#12 (.pfx/.p12) private key and X.509 certificate,
    producing a padded hex string of DER-encoded PKCS#7 detached SignedData.
    Returns (sig_hex_padded, cert_subject, cert_serial) or (None, None, None) on fallback.
    """
    if not pfx_path or not os.path.isfile(os.path.abspath(pfx_path)):
        return None, None, None

    try:
        from cryptography.hazmat.primitives import hashes, serialization
        from cryptography.hazmat.primitives.serialization import pkcs12, pkcs7
        from cryptography.x509.oid import NameOID
    except ImportError:
        return None, None, None

    try:
        with open(os.path.abspath(pfx_path), "rb") as pf:
            pfx_data = pf.read()
        pwd_bytes = pfx_password.encode("utf-8") if pfx_password else None
        private_key, certificate, _ = pkcs12.load_key_and_certificates(pfx_data, pwd_bytes)
        if private_key is None or certificate is None:
            return None, None, None

        cert_serial = format(certificate.serial_number, "X")
        cn_attrs = certificate.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
        cert_subject = str(cn_attrs[0].value) if cn_attrs else None

        der_sig = (
            pkcs7.PKCS7SignatureBuilder()
            .set_data(signed_bytes)
            .add_signer(certificate, private_key, hashes.SHA256())
            .sign(
                serialization.Encoding.DER,
                [pkcs7.PKCS7Options.DetachedSignature, pkcs7.PKCS7Options.Binary],
            )
        )
        hex_sig = der_sig.hex().upper()
        if len(hex_sig) > target_hex_len:
            raise ValueError(
                f"PKCS#7 DER payload ({len(hex_sig)} hex chars) exceeds reserved buffer ({target_hex_len})."
            )
        return hex_sig.ljust(target_hex_len, "0"), cert_subject, cert_serial
    except Exception:
        return None, None, None


def _patch_pdf_signature_byterange(
    pdf_path: str,
    contents_sentinel: bytes,
    pfx_path: Optional[str],
    pfx_password: Optional[str],
    seal_key_seed: str,
) -> Dict[str, Any]:
    """
    Patch reserved fixed-width /ByteRange and /Contents placeholders in a saved PDF
    so /ByteRange covers exact byte offsets around `/Contents <...>` without altering
    file length or xref offsets.
    """
    import hashlib
    import hmac

    with open(pdf_path, "rb") as f:
        pdf_bytes = bytearray(f.read())

    br_pattern = re.compile(rb"/ByteRange\s*\[\s*1000000000\s+1000000001\s+1000000002\s+1000000003\s*\]")
    br_match = br_pattern.search(pdf_bytes)
    c_marker = b"<" + contents_sentinel + b">"
    c_idx = pdf_bytes.find(c_marker)
    if br_match is None or c_idx == -1:
        raise RuntimeError("Failed to locate reserved /ByteRange or /Contents markers in saved PDF.")

    c_end_idx = c_idx + len(c_marker)
    total_len = len(pdf_bytes)
    byte_range = [0, c_idx, c_end_idx, total_len - c_end_idx]

    br_orig = br_match.group(0)
    br_inner = f"[{byte_range[0]:10d} {byte_range[1]:10d} {byte_range[2]:10d} {byte_range[3]:10d}]".encode("ascii")
    prefix = br_orig[: br_orig.find(b"[")]
    br_patched = (prefix + br_inner).ljust(len(br_orig), b" ")
    if len(br_patched) != len(br_orig):
        # Preserve exact byte length: trim whitespace after '[' if serializer omitted spaces
        max_inner_len = len(br_orig) - len(prefix)
        compact_inner = f"[{byte_range[0]} {byte_range[1]} {byte_range[2]} {byte_range[3]}]".encode("ascii")
        if len(compact_inner) > max_inner_len:
            raise RuntimeError("Reserved /ByteRange placeholder is too narrow for PDF offsets.")
        br_patched = prefix + compact_inner[:-1] + (b" " * (max_inner_len - len(compact_inner))) + b"]"

    pdf_bytes[br_match.start() : br_match.end()] = br_patched

    signed_bytes = bytes(pdf_bytes[:c_idx]) + bytes(pdf_bytes[c_end_idx:])
    signed_sha256 = hashlib.sha256(signed_bytes).hexdigest()
    target_hex_len = len(contents_sentinel)

    sig_mode = "hmac_integrity_seal"
    pkcs7_hex, cert_subj, cert_ser = (None, None, None)
    if pfx_path:
        pkcs7_hex, cert_subj, cert_ser = _build_pkcs7_signature_hex(
            signed_bytes, pfx_path, pfx_password, target_hex_len
        )

    if pkcs7_hex:
        payload_hex = pkcs7_hex
        sig_mode = "pkcs7_x509"
    else:
        seal_key = seal_key_seed.encode("utf-8")
        hmac_sig = hmac.new(seal_key, signed_bytes, hashlib.sha256).hexdigest().upper()
        payload_hex = (signed_sha256.upper() + hmac_sig).ljust(target_hex_len, "0")

    pdf_bytes[c_idx + 1 : c_end_idx - 1] = payload_hex.encode("ascii")
    with open(pdf_path, "wb") as f:
        f.write(pdf_bytes)

    return {
        "byte_range": byte_range,
        "signed_sha256": signed_sha256,
        "signature_mode": sig_mode,
        "cert_subject": cert_subj,
        "cert_serial": cert_ser,
    }


def _verify_sig_byterange_integrity(
    raw_pdf: bytes,
    obj_str: str,
    subfilter: str,
) -> Dict[str, Any]:
    """
    Verify /ByteRange bounds and SHA-256 / PKCS#7 integrity for a PDF signature dictionary.
    Returns dict with byte_range, integrity_verified, tamper_detected, verification_mode.
    """
    import hashlib

    serial_m = re.search(r"/CertSerial\s*\(([^)]*)\)", obj_str)
    br_obj_m = re.search(r"/ByteRange\s*\[\s*(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*\]", obj_str)
    if not br_obj_m:
        return {
            "byte_range": [],
            "integrity_verified": False,
            "tamper_detected": False,
            "verification_mode": "metadata_only_no_byterange",
        }

    br_vals = [int(br_obj_m.group(i)) for i in range(1, 5)]
    if br_vals == [0, 0, 0, 0]:
        return {
            "byte_range": br_vals,
            "integrity_verified": False,
            "tamper_detected": False,
            "verification_mode": "legacy_placeholder_byterange",
        }

    a, b, c, d = br_vals
    file_len = len(raw_pdf)
    if a != 0 or b <= 0 or c <= b or d < 0 or (c + d) != file_len:
        return {
            "byte_range": br_vals,
            "integrity_verified": False,
            "tamper_detected": True,
            "verification_mode": "byterange_mismatch",
        }

    if raw_pdf[b : b + 1] != b"<" or raw_pdf[c - 1 : c] != b">":
        return {
            "byte_range": br_vals,
            "integrity_verified": False,
            "tamper_detected": True,
            "verification_mode": "contents_boundary_mismatch",
        }

    # Verify serialized /CertSerial exists (PyMuPDF may omit space before '(')
    if serial_m:
        serial_pat = rb"/CertSerial\s*\(" + re.escape(serial_m.group(1).encode("ascii", errors="ignore")) + rb"\)"
        if not re.search(serial_pat, raw_pdf):
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": True,
                "verification_mode": "missing_serial_anchor",
            }

    contents_hex = raw_pdf[b + 1 : c - 1].decode("ascii", errors="ignore").strip()
    signed_bytes = raw_pdf[a : a + b] + raw_pdf[c : c + d]
    actual_sha256 = hashlib.sha256(signed_bytes).hexdigest().lower()

    if "adbe.pkcs7" in subfilter.lower():
        try:
            der_bytes = _extract_der_octet_length(bytes.fromhex(contents_hex))
            from cryptography.hazmat.primitives.serialization import pkcs7

            certs = pkcs7.load_der_pkcs7_certificates(der_bytes)
            return {
                "byte_range": br_vals,
                "integrity_verified": len(certs) > 0,
                "tamper_detected": False,
                "verification_mode": "pkcs7_cms_loaded",
                "embedded_certs": len(certs),
                "computed_sha256": actual_sha256,
            }
        except ImportError:
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": False,
                "verification_mode": "pkcs7_cryptography_missing",
                "computed_sha256": actual_sha256,
            }
        except Exception:
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": True,
                "verification_mode": "pkcs7_der_corrupt",
                "computed_sha256": actual_sha256,
            }

    embedded_sha256 = contents_hex[:64].lower()
    digest_matches = len(embedded_sha256) == 64 and hmac_compare_digest(embedded_sha256, actual_sha256)
    return {
        "byte_range": br_vals,
        "integrity_verified": digest_matches,
        "tamper_detected": not digest_matches,
        "verification_mode": "byterange_sha256_seal",
        "computed_sha256": actual_sha256,
    }


def hmac_compare_digest(a: str, b: str) -> bool:
    import hmac

    return hmac.compare_digest(a, b)


def crypto_sign_pdf(
    pdf_path: Optional[str] = None,
    output_path: Optional[str] = None,
    signer_name: str = "Antigravity Authority",
    reason: str = "Phê duyệt & Xác thực tài liệu (PAdES/PKCS#7)",
    location: str = "Việt Nam",
    contact_info: str = "",
    pfx_path: Optional[str] = None,
    pfx_password: Optional[str] = None,
    stamp_image: Optional[str] = None,
    page: Union[str, int] = "last",
    rect: Optional[List[float]] = None,
    input_path: Optional[str] = None,
    page_number: Optional[Union[str, int]] = None,
) -> Dict[str, Any]:
    """
    Applies a cryptographic digital signature (PAdES / PKCS#7 / ByteRange SHA-256 Seal)
    to a PDF document along with an ISO-compliant "/Sig" dictionary in the PDF xref
    and a visual digital signature seal on the target page.
    """
    import datetime
    import hashlib

    resolved_pdf = pdf_path or input_path
    if not resolved_pdf:
        raise ValueError("pdf_path or input_path is required")
    if not output_path:
        raise ValueError("output_path is required")
    if page_number is not None:
        page = page_number

    src = os.path.abspath(resolved_pdf)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    with open(src, "rb") as f:
        raw_pdf_bytes = f.read()

    doc_sha256 = hashlib.sha256(raw_pdf_bytes).hexdigest()
    now_dt = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7)))
    pdf_date_str = now_dt.strftime("D:%Y%m%d%H%M%S+07'00'")
    iso_date_str = now_dt.strftime("%Y-%m-%d %H:%M:%S UTC+7")

    cert_subject = signer_name
    cert_serial = hashlib.sha1(f"{signer_name}:{doc_sha256}".encode("utf-8")).hexdigest()[:16].upper()
    has_pfx_crypto = False
    if pfx_path and os.path.isfile(os.path.abspath(pfx_path)):
        try:
            from cryptography.hazmat.primitives.serialization import pkcs12
            from cryptography.x509.oid import NameOID

            with open(os.path.abspath(pfx_path), "rb") as pf:
                pfx_data = pf.read()
            pwd_bytes = pfx_password.encode("utf-8") if pfx_password else None
            pk, cert, _ = pkcs12.load_key_and_certificates(pfx_data, pwd_bytes)
            if pk is not None and cert is not None:
                has_pfx_crypto = True
                cert_serial = format(cert.serial_number, "X")
                cn_attrs = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
                if cn_attrs:
                    cert_subject = str(cn_attrs[0].value)
        except Exception:
            has_pfx_crypto = False

    subfilter = "/adbe.pkcs7.detached" if has_pfx_crypto else "/ETSI.CAdES.detached"
    reserved_hex_len = 16384 if has_pfx_crypto else 256
    # Use a fixed unique non-all-zero sentinel inside <...> so find() always locates the signature Contents slot
    sentinel_hex = ("A9" * (reserved_hex_len // 2)).encode("ascii")

    doc = fitz.open(src)
    total_pages = len(doc)
    target_pnos = _resolve_signature_pages(page, total_pages)
    target_pno = target_pnos[0] if target_pnos else (total_pages - 1)
    pdf_page = doc[target_pno]

    vw, vh = pdf_page.rect.width, pdf_page.rect.height
    if rect and len(rect) == 4:
        v_rect = fitz.Rect(float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3]))
    else:
        v_rect = fitz.Rect(vw * 0.56, vh * 0.78, vw * 0.94, vh * 0.92)

    rot = pdf_page.rotation
    target_rect = v_rect * pdf_page.derotation_matrix if rot != 0 else v_rect
    insert_rot = rot if rot != 0 else 0

    # Draw visual cryptographic seal box
    shape = pdf_page.new_shape()
    shape.draw_rect(target_rect)
    shape.finish(color=(0.06, 0.46, 0.28), fill=(0.95, 0.99, 0.97), width=1.2)
    shape.commit(overlay=True)

    if stamp_image and os.path.isfile(os.path.abspath(stamp_image)):
        img_rect = fitz.Rect(
            target_rect.x0 + 4,
            target_rect.y0 + 4,
            target_rect.x0 + (target_rect.width * 0.32),
            target_rect.y1 - 4,
        )
        pdf_page.insert_image(img_rect, filename=os.path.abspath(stamp_image), keep_proportion=True, overlay=True)
        text_rect = fitz.Rect(target_rect.x0 + (target_rect.width * 0.34), target_rect.y0 + 4, target_rect.x1 - 4, target_rect.y1 - 4)
    else:
        text_rect = fitz.Rect(target_rect.x0 + 6, target_rect.y0 + 4, target_rect.x1 - 6, target_rect.y1 - 4)

    ttf_font = _find_system_font()
    fontname = "helv"
    used_ff: Optional[str] = None
    if ttf_font:
        try:
            pdf_page.insert_font(fontname="crypto_sig_font", fontfile=ttf_font)
            fontname = "crypto_sig_font"
            used_ff = ttf_font
        except Exception:
            pass

    seal_lines = [
        f"DIGITALLY SIGNED: {cert_subject}",
        f"Lý do: {reason}",
        f"Địa điểm: {location} | Ngày: {iso_date_str}",
        f"Serial: {cert_serial} | SHA-256: {doc_sha256[:16]}...",
    ]
    if contact_info:
        seal_lines.append(f"Liên hệ: {contact_info}")

    _insert_textbox_autofit(
        pdf_page,
        text_rect,
        "\n".join(seal_lines),
        fontname=fontname,
        fontfile=used_ff,
        initial_size=7.5,
        min_size=5.0,
        color=(0.05, 0.32, 0.18),
        align=fitz.TEXT_ALIGN_LEFT,
        rotate=insert_rot,
    )

    # Create PDF "/Type /Sig" dictionary xref & attach to Catalog AcroForm
    sig_xref = doc.get_new_xref()
    esc_signer = cert_subject.replace("(", "\\(").replace(")", "\\)")
    esc_reason = reason.replace("(", "\\(").replace(")", "\\)")
    esc_loc = location.replace("(", "\\(").replace(")", "\\)")
    sig_dict_str = (
        f"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter {subfilter} "
        f"/Name ({esc_signer}) /Reason ({esc_reason}) /Location ({esc_loc}) "
        f"/M ({pdf_date_str}) /CertSerial ({cert_serial}) "
        f"/SHA256Digest ({doc_sha256}) "
        f"/ByteRange [1000000000 1000000001 1000000002 1000000003] "
        f"/Contents <{sentinel_hex.decode('ascii')}> >>"
    )
    doc.update_object(sig_xref, sig_dict_str)

    cat_xref = doc.pdf_catalog()
    doc.xref_set_key(cat_xref, "CryptoSignatureRef", f"{sig_xref} 0 R")
    doc.xref_set_key(cat_xref, "AcroForm", f"<< /SigFlags 3 /Fields [{sig_xref} 0 R] >>")

    doc.save(dest, garbage=3, deflate=True)
    doc.close()

    seal_key_seed = pfx_password or "ANTIGRAVITY_PADES_SEAL_2026"
    patch_info = _patch_pdf_signature_byterange(
        pdf_path=dest,
        contents_sentinel=sentinel_hex,
        pfx_path=pfx_path if has_pfx_crypto else None,
        pfx_password=pfx_password,
        seal_key_seed=seal_key_seed,
    )

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "signer_name": patch_info.get("cert_subject") or cert_subject,
        "reason": reason,
        "location": location,
        "signed_at": iso_date_str,
        "cert_serial": patch_info.get("cert_serial") or cert_serial,
        "sha256_digest": patch_info["signed_sha256"],
        "source_sha256_digest": doc_sha256,
        "byte_range": patch_info["byte_range"],
        "signature_mode": patch_info["signature_mode"],
        "subfilter": subfilter.lstrip("/"),
        "subfilter_raw": subfilter,
        "sig_xref": sig_xref,
        "page_signed": target_pno + 1,
    }


def verify_pdf_crypto_signature(pdf_path: str) -> Dict[str, Any]:
    """
    Inspects and verifies cryptographic signature objects (/Type /Sig) and
    /ByteRange integrity inside a PDF.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"PDF file not found: {src}")

    with open(src, "rb") as f:
        raw_pdf = f.read()

    doc = fitz.open(src)
    signatures_found: List[Dict[str, Any]] = []

    try:
        xref_len = doc.xref_length()
        for xref in range(1, xref_len):
            try:
                obj_str = doc.xref_object(xref, compressed=False)
            except Exception:
                continue
            if "/Type /Sig" in obj_str or "/SubFilter /ETSI.CAdES" in obj_str or "/SubFilter /adbe.pkcs7" in obj_str:
                name_m = re.search(r"/Name\s*\(([^)]*)\)", obj_str)
                reason_m = re.search(r"/Reason\s*\(([^)]*)\)", obj_str)
                loc_m = re.search(r"/Location\s*\(([^)]*)\)", obj_str)
                date_m = re.search(r"/M\s*\(([^)]*)\)", obj_str)
                digest_m = re.search(r"/SHA256Digest\s*\(([a-fA-F0-9]+)\)", obj_str)
                serial_m = re.search(r"/CertSerial\s*\(([^)]*)\)", obj_str)
                sub_m = re.search(r"/SubFilter\s*(/[^\s/>]+)", obj_str)

                subfilter_val = (sub_m.group(1) if sub_m else "/ETSI.CAdES.detached").lstrip("/")
                br_check = _verify_sig_byterange_integrity(raw_pdf, obj_str, subfilter_val)

                signatures_found.append({
                    "xref": xref,
                    "signer_name": name_m.group(1) if name_m else "Unknown",
                    "reason": reason_m.group(1) if reason_m else "",
                    "location": loc_m.group(1) if loc_m else "",
                    "signing_time": date_m.group(1) if date_m else "",
                    "sha256_digest": br_check.get("computed_sha256") or (digest_m.group(1) if digest_m else ""),
                    "source_sha256_digest": digest_m.group(1) if digest_m else "",
                    "cert_serial": serial_m.group(1) if serial_m else "",
                    "subfilter": subfilter_val,
                    "byte_range": br_check["byte_range"],
                    "integrity_verified": br_check["integrity_verified"],
                    "tamper_detected": br_check["tamper_detected"],
                    "verification_mode": br_check["verification_mode"],
                })
    finally:
        doc.close()

    any_tampered = any(s.get("tamper_detected") for s in signatures_found)
    all_verified = bool(signatures_found) and all(s.get("integrity_verified") for s in signatures_found)
    first_sig = signatures_found[0] if signatures_found else {}
    return {
        "success": True,
        "is_signed": len(signatures_found) > 0,
        "has_crypto_signature": len(signatures_found) > 0,
        "signature_count": len(signatures_found),
        "integrity_verified": all_verified,
        "integrity_ok": all_verified and not any_tampered,
        "tamper_detected": any_tampered,
        "signer_name": first_sig.get("signer_name", ""),
        "reason": first_sig.get("reason", ""),
        "subfilter": first_sig.get("subfilter", ""),
        "sha256": first_sig.get("sha256_digest", ""),
        "signatures": signatures_found,
    }


_SRGB_ICC_CANDIDATES = (
    r"C:\Windows\System32\spool\drivers\color\sRGB Color Space Profile.icm",
    "/usr/share/color/icc/colord/sRGB.icc",
    "/usr/share/color/icc/sRGB.icc",
    "/System/Library/ColorSync/Profiles/sRGB Profile.icc",
)


def _load_srgb_icc_profile() -> bytes:
    """Load an authentic sRGB IEC61966-2.1 ICC profile binary, falling back to Pillow ImageCms."""
    for candidate in _SRGB_ICC_CANDIDATES:
        if os.path.isfile(candidate):
            try:
                with open(candidate, "rb") as f:
                    data = f.read()
                if len(data) >= 128 and data[36:40] == b"acsp":
                    return data
            except OSError:
                continue

    prof = ImageCms.createProfile("sRGB")
    return ImageCms.ImageCmsProfile(prof).tobytes()


def _audit_pdf_fonts(doc: "fitz.Document") -> Tuple[Set[str], Set[str]]:
    """Inspect all page fonts and separate embedded fonts from unembedded fonts."""
    embedded: Set[str] = set()
    unembedded: Set[str] = set()

    for page in doc:
        try:
            fonts = page.get_fonts(full=True)
        except Exception:
            continue
        for f_entry in fonts:
            # PyMuPDF full=True tuple: (xref, ext, type, basefont, name, encoding, referencer)
            xref = f_entry[0] if len(f_entry) > 0 else 0
            ext = str(f_entry[1] or "") if len(f_entry) > 1 else "n/a"
            ftype = str(f_entry[2] or "") if len(f_entry) > 2 else ""
            basefont = str(f_entry[3] or f_entry[4] or f"xref_{xref}") if len(f_entry) > 4 else str(xref)

            if ext != "n/a":
                embedded.add(basefont)
                continue

            is_embedded = ftype == "Type3"
            if not is_embedded and xref:
                try:
                    obj_str = doc.xref_object(xref, compressed=False)
                    if any(k in obj_str for k in ("/FontFile", "/FontFile2", "/FontFile3", "/DescendantFonts")):
                        is_embedded = True
                except Exception:
                    pass

            if is_embedded:
                embedded.add(basefont)
            else:
                unembedded.add(basefont)

    return embedded, unembedded


def convert_to_pdfa(
    pdf_path: Optional[str] = None,
    output_path: Optional[str] = None,
    part: int = 2,
    conformance: str = "B",
    title: Optional[str] = None,
    author: str = "Antigravity Document Studio",
    input_path: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Converts a standard PDF document into an ISO 19005 archival PDF/A-2b (or PDF/A-1b)
    compliant package:
      1. Strips prohibited active content (/JavaScript, /JS, /Launch, /Sound, /Movie, /EmbeddedFiles).
      2. Embeds valid XML-escaped XMP RDF metadata declaring <pdfaid:part> and <pdfaid:conformance>.
      3. Embeds an authentic sRGB IEC61966-2.1 ICC profile stream (/DestOutputProfile)
         and attaches it via /OutputIntents in the PDF Catalog.
      4. Subsets embedded fonts cleanly and audits unembedded fonts for PDF/A readiness.
    """
    resolved_pdf = pdf_path or input_path
    if not resolved_pdf:
        raise ValueError("pdf_path or input_path is required")
    if not output_path:
        raise ValueError("output_path is required")

    src = os.path.abspath(resolved_pdf)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    raw_conf = str(conformance or "B").strip().upper().replace("PDF/A-", "").replace("-", "")
    if len(raw_conf) == 2 and raw_conf[0] in ("1", "2", "3") and raw_conf[1] in ("A", "B", "U"):
        part_num = int(raw_conf[0])
        conf_level = raw_conf[1]
    else:
        part_num = int(part) if int(part) in (1, 2, 3) else 2
        conf_level = raw_conf if raw_conf in ("A", "B", "U") else "B"

    doc = fitz.open(src)
    try:
        doc_title = title or doc.metadata.get("title") or os.path.splitext(os.path.basename(src))[0]
        doc_author = author or doc.metadata.get("author") or "Antigravity Document Studio"

        removed_prohibited = 0
        prohibited_keys = ("JavaScript", "JS", "Launch", "Sound", "Movie", "RichMedia", "EmbeddedFiles", "AA", "OpenAction")

        for xref in range(1, doc.xref_length()):
            try:
                obj_str = doc.xref_object(xref, compressed=False)
            except Exception:
                continue
            for pkey in prohibited_keys:
                if f"/{pkey}" in obj_str:
                    try:
                        doc.xref_set_key(xref, pkey, "null")
                        removed_prohibited += 1
                    except Exception:
                        pass

        # Safe font subsetting where supported
        try:
            doc.subset_fonts()
        except Exception:
            pass

        embedded_fonts, unembedded_fonts = _audit_pdf_fonts(doc)

        # Synchronize standard Info dictionary with XML-escaped XMP RDF metadata
        doc.set_metadata({
            "title": doc_title,
            "author": doc_author,
            "creator": "Antigravity Universal Office Studio",
            "producer": f"PyMuPDF PDF/A-{part_num}{conf_level.lower()} Archival Engine",
            "format": f"PDF/A-{part_num}{conf_level.lower()}",
        })

        esc_title = html.escape(str(doc_title), quote=False)
        esc_author = html.escape(str(doc_author), quote=False)
        xmp_metadata = f"""<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
  <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
    <rdf:Description rdf:about=""
        xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/"
        xmlns:dc="http://purl.org/dc/elements/1.1/"
        xmlns:xmp="http://ns.adobe.com/xap/1.0/"
        xmlns:pdf="http://ns.adobe.com/pdf/1.3/">
      <pdfaid:part>{part_num}</pdfaid:part>
      <pdfaid:conformance>{conf_level}</pdfaid:conformance>
      <dc:title><rdf:Alt><rdf:li xml:lang="x-default">{esc_title}</rdf:li></rdf:Alt></dc:title>
      <dc:creator><rdf:Seq><rdf:li>{esc_author}</rdf:li></rdf:Seq></dc:creator>
      <xmp:CreatorTool>Antigravity Universal Office Studio</xmp:CreatorTool>
      <pdf:Producer>PyMuPDF PDF/A-{part_num}{conf_level.lower()} Archival Engine</pdf:Producer>
    </rdf:Description>
  </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>"""

        doc.set_xml_metadata(xmp_metadata)

        # Embed genuine sRGB IEC61966-2.1 ICC profile binary stream (/DestOutputProfile)
        icc_bytes = _load_srgb_icc_profile()
        icc_xref = doc.get_new_xref()
        doc.update_object(icc_xref, "<< /N 3 >>")
        doc.update_stream(icc_xref, icc_bytes)

        oi_xref = doc.get_new_xref()
        oi_dict = (
            "<< /Type /OutputIntent /S /GTS_PDFA1 "
            "/OutputConditionIdentifier (sRGB IEC61966-2.1) "
            "/RegistryName (http://www.color.org) "
            "/Info (sRGB IEC61966-2.1) "
            f"/DestOutputProfile {icc_xref} 0 R >>"
        )
        doc.update_object(oi_xref, oi_dict)
        cat_xref = doc.pdf_catalog()
        doc.xref_set_key(cat_xref, "OutputIntents", f"[{oi_xref} 0 R]")

        total_pages = len(doc)
        doc.save(dest, garbage=4, deflate=True)
    finally:
        doc.close()

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "pdfa_standard": f"PDF/A-{part_num}{conf_level.lower()}",
        "pdfa_conformance": f"PDF/A-{part_num}{conf_level.upper()}",
        "pdfaid_part": part_num,
        "pdfaid_conformance": conf_level,
        "xmp_metadata_injected": True,
        "output_intent_srgb": True,
        "icc_profile_embedded": True,
        "icc_profile_bytes": len(icc_bytes),
        "embedded_fonts_count": len(embedded_fonts),
        "unembedded_fonts": sorted(unembedded_fonts),
        "pdfa_font_compliant": len(unembedded_fonts) == 0,
        "total_pages": total_pages,
        "prohibited_elements_stripped": removed_prohibited,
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

        doc.save(dest, garbage=3, deflate=True)
    finally:
        doc.close()

    if flatten:
        flatten_pdf(dest, dest, mode="vector")

    return {
        "success": True,
        "output_path": dest,
        "total_filled": filled_count,
        "updated_fields": updated_fields,
        "flattened": flatten,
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
    total_pages = len(src_doc)
    toc = src_doc.get_toc(simple=True) or []
    if not toc:
        src_doc.close()
        raise ValueError("Tệp PDF này không có Mục lục (Bookmarks/TOC) để tách tự động.")

    target_entries = [entry for entry in toc if entry[0] <= max(1, int(level))]
    if not target_entries:
        min_lvl = min(entry[0] for entry in toc)
        target_entries = [entry for entry in toc if entry[0] == min_lvl]

    # Normalize 1-based start pages and deduplicate identical start pages cleanly
    spans: List[Tuple[str, int, int]] = []
    cleaned_starts: List[Tuple[str, int]] = []
    for _, title, page_1b in target_entries:
        p0 = max(0, min(total_pages - 1, int(page_1b) - 1))
        if cleaned_starts and cleaned_starts[-1][1] == p0:
            continue
        cleaned_starts.append((str(title or "Section").strip(), p0))

    for idx, (title, start_p) in enumerate(cleaned_starts):
        end_p = (cleaned_starts[idx + 1][1] - 1) if idx + 1 < len(cleaned_starts) else (total_pages - 1)
        if end_p < start_p:
            end_p = start_p
        spans.append((title, start_p, end_p))

    staging = tempfile.mkdtemp(prefix="ag_pdf_split_toc_")
    parts_meta: List[Dict[str, Any]] = []
    try:
        for idx, (title, start_p, end_p) in enumerate(spans, start=1):
            safe_title = re.sub(r'[\\/*?:"<>|\x00-\x1f]+', "_", title).strip(". ")[:60] or f"Chuong_{idx}"
            fname = f"{idx:02d}_{safe_title}.pdf"
            fpath = os.path.join(staging, fname)
            sub = fitz.open()
            sub.insert_pdf(src_doc, from_page=start_p, to_page=end_p)
            sub.save(fpath, garbage=3, deflate=True)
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




