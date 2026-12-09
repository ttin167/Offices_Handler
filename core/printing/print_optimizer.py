"""
core.printing.print_optimizer — Enterprise Pre-Print Document Optimizer.

Features:
1. Grayscale Conversion (Ink & Toner Saver):
   Converts document raster layers & pages to monochrome/grayscale, saving up to 70% color toner.
2. N-Up Page Layout (2-Up / 4-Up):
   Merges 2 or 4 pages onto single sheets with automatic aspect ratio scaling and borders.
3. Booklet Duplex Imposition (Saddle-Stitch):
   Pads pages to multiples of 4 and rearranges them into foldable booklet sheet pairs.
4. Margin Safety Guard (ERR_PRINT_001):
   Guarantees minimum 5mm printable margins to prevent text clipping by mechanical printer rollers.
5. Security Watermarking:
   Embeds crisp vector watermarks (e.g. CONFIDENTIAL, BẢN LƯU HÀNH NỘI BỘ, DRAFT) across pages.
"""

from __future__ import annotations

import math
import os
import re
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore


class PrintOptimizer:
    """Pre-processes PDF documents before physical or virtual spooling."""

    # Standard Paper Dimensions in points (72 points = 1 inch, 25.4mm = 1 inch)
    A4_WIDTH = 595.276   # 210mm
    A4_HEIGHT = 841.890  # 297mm
    MM_TO_POINTS = 72.0 / 25.4  # ~2.83465 pt/mm

    PAGE_SIZES: Dict[str, Tuple[float, float]] = {
        "a4": (595.276, 841.890),       # 210 x 297 mm
        "letter": (612.000, 792.000),   # 8.5 x 11.0 in (215.9 x 279.4 mm)
        "a3": (841.890, 1190.551),      # 297 x 420 mm
    }

    @staticmethod
    def parse_page_ranges(range_str: Union[str, List[int]], max_pages: int) -> List[int]:
        """
        Parses page range expression (e.g. '1-5, 8, 11-20', 'all') into 0-indexed page list.
        Validates boundaries and removes duplicates while preserving sequential order.
        """
        if max_pages <= 0:
            raise ValueError(f"Tài liệu không có trang hợp lệ (max_pages={max_pages}).")

        if isinstance(range_str, list):
            valid = [p for p in range_str if isinstance(p, int) and 0 <= p < max_pages]
            if not valid:
                raise ValueError(f"Dải trang chỉ định không hợp lệ trong tài liệu {max_pages} trang.")
            return sorted(list(dict.fromkeys(valid)))

        if not range_str or range_str.strip().lower() in ("all", "tat_ca", "*", ""):
            return list(range(max_pages))

        pages: List[int] = []
        parts = [p.strip() for p in range_str.split(",") if p.strip()]
        for part in parts:
            if "-" in part:
                sub_parts = [s.strip() for s in part.split("-", 1)]
                if not (sub_parts[0].isdigit() and sub_parts[1].isdigit()):
                    raise ValueError(f"Định dạng dải trang không hợp lệ: '{part}'")
                start = int(sub_parts[0])
                end = int(sub_parts[1])
                # Clamp range endpoints to [1, max_pages] before iterating to avoid unbounded loops
                if start <= end:
                    lo = max(1, start)
                    hi = min(max_pages, end)
                    if lo <= hi:
                        pages.extend(p - 1 for p in range(lo, hi + 1))
                else:
                    hi = min(max_pages, start)
                    lo = max(1, end)
                    if hi >= lo:
                        pages.extend(p - 1 for p in range(hi, lo - 1, -1))
            elif part.isdigit():
                p = int(part)
                if 1 <= p <= max_pages:
                    pages.append(p - 1)
            else:
                raise ValueError(f"Ký tự dải trang không hợp lệ: '{part}'")

        if not pages:
            raise ValueError(f"Dải trang '{range_str}' không chứa trang nào hợp lệ trong tài liệu (1-{max_pages}).")

        # Deduplicate preserving order
        return list(dict.fromkeys(pages))

    @classmethod
    def _page_content_exceeds_margin(cls, page: fitz.Page, margin_pt: float) -> bool:
        """Return True if any extracted text, drawing, or image bbox enters the outer margin guard band."""
        if margin_pt <= 0:
            return False
        w, h = page.rect.width, page.rect.height
        x_min_ok = margin_pt - 0.5
        y_min_ok = margin_pt - 0.5
        x_max_ok = w - margin_pt + 0.5
        y_max_ok = h - margin_pt + 0.5
        try:
            for blk in page.get_text("blocks"):
                if str(blk[4] or "").strip():
                    bx0, by0, bx1, by1 = float(blk[0]), float(blk[1]), float(blk[2]), float(blk[3])
                    if bx0 < x_min_ok or by0 < y_min_ok or bx1 > x_max_ok or by1 > y_max_ok:
                        return True
            for drw in page.get_drawings():
                r = drw.get("rect")
                if r and not r.is_empty:
                    if r.x0 < x_min_ok or r.y0 < y_min_ok or r.x1 > x_max_ok or r.y1 > y_max_ok:
                        return True
            for img in page.get_images(full=True):
                try:
                    ir = page.get_image_bbox(img)
                    if ir and not ir.is_empty:
                        if ir.x0 < x_min_ok or ir.y0 < y_min_ok or ir.x1 > x_max_ok or ir.y1 > y_max_ok:
                            return True
                except Exception:
                    pass
        except Exception:
            return True
        return False

    @classmethod
    def _resolve_sheet_base_size(
        cls,
        doc: fitz.Document,
        page_size: Optional[str] = None,
    ) -> Tuple[float, float]:
        """Resolve portrait (width, height) sheet dimensions from page_size or page 0."""
        if page_size:
            key = str(page_size).strip().lower()
            if key in cls.PAGE_SIZES:
                w, h = cls.PAGE_SIZES[key]
                return min(w, h), max(w, h)
        if len(doc) > 0:
            r = doc[0].rect
            if r.width > 0 and r.height > 0:
                return min(float(r.width), float(r.height)), max(float(r.width), float(r.height))
        return cls.A4_WIDTH, cls.A4_HEIGHT

    @classmethod
    def _apply_page_scaling(
        cls,
        doc: fitz.Document,
        page_size: Optional[str] = None,
        scaling: str = "fit",
        margin_guard_mm: float = 5.0,
    ) -> fitz.Document:
        """
        Scales or re-centers pages onto target paper size (A4, Letter, A3) or preserves
        original dimensions when page_size is None.
        'fit': Keeps 100% original scale when page size already matches target and content safely sits
               inside printable margins; otherwise scales proportionally inside margin_guard_mm.
        'actual': Keeps 100% original dimensions (clamping to margin guard only if content clips).
        """
        explicit_dim: Optional[Tuple[float, float]] = None
        if page_size:
            target_size_key = str(page_size).strip().lower()
            explicit_dim = cls.PAGE_SIZES.get(target_size_key, (cls.A4_WIDTH, cls.A4_HEIGHT))

        margin_pt = max(0.0, float(margin_guard_mm)) * cls.MM_TO_POINTS
        out_doc = fitz.open()
        try:
            for page in doc:
                orig_rect = page.rect
                orig_w, orig_h = float(orig_rect.width), float(orig_rect.height)
                if orig_w <= 0 or orig_h <= 0:
                    continue
                is_landscape = orig_w > orig_h

                if explicit_dim is not None:
                    if is_landscape:
                        sheet_w = max(explicit_dim)
                        sheet_h = min(explicit_dim)
                    else:
                        sheet_w = min(explicit_dim)
                        sheet_h = max(explicit_dim)
                else:
                    sheet_w = orig_w
                    sheet_h = orig_h

                new_page = out_doc.new_page(width=sheet_w, height=sheet_h)
                size_matches = abs(orig_w - sheet_w) <= 2.5 and abs(orig_h - sheet_h) <= 2.5

                if scaling == "actual":
                    off_x = max(0.0, (sheet_w - orig_w) / 2.0)
                    off_y = max(0.0, (sheet_h - orig_h) / 2.0)
                    exceeds_actual = margin_pt > 0 and (
                        off_x < margin_pt - 0.5
                        or off_y < margin_pt - 0.5
                        or (off_x + orig_w) > (sheet_w - margin_pt + 0.5)
                        or (off_y + orig_h) > (sheet_h - margin_pt + 0.5)
                    ) and cls._page_content_exceeds_margin(page, margin_pt)
                    if not exceeds_actual:
                        dest_rect = fitz.Rect(off_x, off_y, off_x + orig_w, off_y + orig_h)
                    else:
                        avail_w = max(10.0, sheet_w - (2 * margin_pt))
                        avail_h = max(10.0, sheet_h - (2 * margin_pt))
                        scale = min(avail_w / orig_w, avail_h / orig_h)
                        fit_w = orig_w * scale
                        fit_h = orig_h * scale
                        dest_rect = fitz.Rect(
                            margin_pt + (avail_w - fit_w) / 2.0,
                            margin_pt + (avail_h - fit_h) / 2.0,
                            margin_pt + (avail_w - fit_w) / 2.0 + fit_w,
                            margin_pt + (avail_h - fit_h) / 2.0 + fit_h,
                        )
                elif size_matches and (margin_pt <= 0 or not cls._page_content_exceeds_margin(page, margin_pt)):
                    dest_rect = fitz.Rect(0.0, 0.0, sheet_w, sheet_h)
                else:
                    avail_w = max(10.0, sheet_w - (2 * margin_pt))
                    avail_h = max(10.0, sheet_h - (2 * margin_pt))
                    scale = min(avail_w / orig_w, avail_h / orig_h)
                    fit_w = orig_w * scale
                    fit_h = orig_h * scale
                    off_x = margin_pt + (avail_w - fit_w) / 2.0
                    off_y = margin_pt + (avail_h - fit_h) / 2.0
                    dest_rect = fitz.Rect(off_x, off_y, off_x + fit_w, off_y + fit_h)

                new_page.show_pdf_page(dest_rect, doc, page.number)
        except Exception:
            out_doc.close()
            raise

        doc.close()
        return out_doc

    @classmethod
    def optimize_pdf(
        cls,
        input_pdf_path: str,
        output_pdf_path: str,
        grayscale: bool = False,
        n_up: int = 1,
        booklet: bool = False,
        watermark_text: Optional[str] = None,
        margin_guard_mm: float = 5.0,
        vector_grayscale: bool = True,
        dpi: int = 300,
        creep_compensation: bool = True,
        paper_thickness_pt: float = 0.28,
        page_range: Optional[Union[str, List[int]]] = None,
        page_size: Optional[str] = None,
        scaling: Optional[str] = "fit",
    ) -> Dict[str, Any]:
        """
        Executes complete pre-print optimization chain on a PDF file.
        Returns detailed optimization statistics.
        """
        if not os.path.isfile(input_pdf_path):
            raise FileNotFoundError(f"Tệp PDF nguồn không tồn tại: {input_pdf_path}")

        current_doc: Optional[fitz.Document] = fitz.open(input_pdf_path)
        staged_tmp: Optional[str] = None
        try:
            orig_page_count = len(current_doc)
            if orig_page_count == 0:
                raise ValueError("Tệp PDF rỗng, không có trang nào.")

            # Step 0: Page Range Extraction (1-based to 0-based)
            extracted_pages = orig_page_count
            if page_range and str(page_range).strip().lower() not in ("all", "tat_ca", "*"):
                selected_indices = cls.parse_page_ranges(page_range, orig_page_count)
                current_doc.select(selected_indices)
                extracted_pages = len(current_doc)

            # Step 1: Page Sizing & Scaling (preserve explicit None/'none' for _apply_margin_guard)
            if scaling is None:
                applied_scaling = "none"
            else:
                applied_scaling = str(scaling).strip().lower() or "none"

            if page_size or applied_scaling in ("fit", "actual"):
                current_doc = cls._apply_page_scaling(
                    current_doc,
                    page_size=page_size,
                    scaling=applied_scaling if applied_scaling in ("fit", "actual") else "fit",
                    margin_guard_mm=margin_guard_mm,
                )
            elif margin_guard_mm > 0:
                # Fallback Margin Guard (ERR_PRINT_001) when scaling is None / 'none'
                current_doc = cls._apply_margin_guard(current_doc, margin_guard_mm)

            # Step 2: Booklet or N-Up imposition (respecting requested page_size)
            if booklet:
                current_doc = cls._apply_booklet_imposition(
                    current_doc,
                    creep_compensation=creep_compensation,
                    paper_thickness_pt=paper_thickness_pt,
                    page_size=page_size,
                )
            elif n_up in (2, 4):
                current_doc = cls._apply_n_up(current_doc, n_up, page_size=page_size)

            # Step 3: Security Watermark
            if watermark_text and watermark_text.strip():
                current_doc = cls._apply_watermark(current_doc, watermark_text.strip())

            # Step 4: Grayscale Conversion (Vector /DeviceGray or High-Res Raster)
            if grayscale:
                if vector_grayscale:
                    current_doc = cls._apply_vector_grayscale(current_doc)
                else:
                    current_doc = cls._apply_raster_grayscale(current_doc, dpi=dpi)

            abs_out = os.path.abspath(output_pdf_path)
            out_dir = os.path.dirname(abs_out)
            os.makedirs(out_dir, exist_ok=True)
            final_page_count = len(current_doc)

            fd, staged_tmp = tempfile.mkstemp(prefix=".opt_print_", suffix=".pdf", dir=out_dir)
            os.close(fd)
            current_doc.save(staged_tmp, garbage=3, deflate=True)
            current_doc.close()
            current_doc = None
            os.replace(staged_tmp, abs_out)
            staged_tmp = None
        finally:
            if current_doc is not None:
                try:
                    current_doc.close()
                except Exception:
                    pass
            if staged_tmp and os.path.exists(staged_tmp):
                try:
                    os.remove(staged_tmp)
                except OSError:
                    pass

        file_size_kb = os.path.getsize(output_pdf_path) / 1024.0

        return {
            "success": True,
            "original_pages": orig_page_count,
            "extracted_pages": extracted_pages,
            "optimized_pages": final_page_count,
            "page_range": str(page_range) if page_range else "all",
            "page_size": page_size or "original",
            "scaling": applied_scaling,
            "grayscale": grayscale,
            "vector_grayscale": vector_grayscale if grayscale else False,
            "n_up": n_up,
            "booklet": booklet,
            "creep_compensation": creep_compensation if booklet else False,
            "watermark": watermark_text,
            "margin_guard_mm": margin_guard_mm,
            "output_pdf": output_pdf_path,
            "file_size_kb": round(file_size_kb, 1),
        }

    @classmethod
    def _apply_margin_guard(cls, doc: fitz.Document, margin_mm: float) -> fitz.Document:
        """Ensures all content stays inside minimum printable margins."""
        margin_pt = margin_mm * cls.MM_TO_POINTS
        out_doc = fitz.open()

        for page in doc:
            rect = page.rect
            w, h = rect.width, rect.height

            # Target rectangle inside safety margins
            target_rect = fitz.Rect(margin_pt, margin_pt, w - margin_pt, h - margin_pt)
            new_page = out_doc.new_page(width=w, height=h)
            new_page.show_pdf_page(target_rect, doc, page.number)

        doc.close()
        return out_doc

    @classmethod
    def _apply_n_up(cls, doc: fitz.Document, n: int, page_size: Optional[str] = None) -> fitz.Document:
        """Places 2 or 4 pages per sheet matching page_size (or source size)."""
        out_doc = fitz.open()
        total = len(doc)
        base_w, base_h = cls._resolve_sheet_base_size(doc, page_size)

        try:
            if n == 2:
                # 2 portrait pages placed onto 1 landscape sheet
                sheet_w = max(base_w, base_h)
                sheet_h = min(base_w, base_h)
                col_w = sheet_w / 2.0
                row_h = sheet_h

                for i in range(0, total, 2):
                    new_page = out_doc.new_page(width=sheet_w, height=sheet_h)
                    rect_left = fitz.Rect(10, 10, col_w - 5, row_h - 10)
                    new_page.show_pdf_page(rect_left, doc, i)

                    if i + 1 < total:
                        rect_right = fitz.Rect(col_w + 5, 10, sheet_w - 10, row_h - 10)
                        new_page.show_pdf_page(rect_right, doc, i + 1)

            elif n == 4:
                # 4 portrait pages in 2x2 grid onto 1 portrait sheet
                sheet_w = min(base_w, base_h)
                sheet_h = max(base_w, base_h)
                w2 = sheet_w / 2.0
                h2 = sheet_h / 2.0

                slots = [
                    fitz.Rect(10, 10, w2 - 5, h2 - 5),
                    fitz.Rect(w2 + 5, 10, sheet_w - 10, h2 - 5),
                    fitz.Rect(10, h2 + 5, w2 - 5, sheet_h - 10),
                    fitz.Rect(w2 + 5, h2 + 5, sheet_w - 10, sheet_h - 10),
                ]

                for i in range(0, total, 4):
                    new_page = out_doc.new_page(width=sheet_w, height=sheet_h)
                    for s_idx in range(4):
                        if i + s_idx < total:
                            new_page.show_pdf_page(slots[s_idx], doc, i + s_idx)
        except Exception:
            out_doc.close()
            raise

        doc.close()
        return out_doc

    @classmethod
    def _apply_booklet_imposition(
        cls,
        doc: fitz.Document,
        creep_compensation: bool = True,
        paper_thickness_pt: float = 0.28,
        page_size: Optional[str] = None,
    ) -> fitz.Document:
        """
        Rearranges pages for 2-sided saddle-stitch booklet printing.
        Pads page count to a multiple of 4, then pairs pages with optional
        creep / shingling compensation clamped at the spine gutter.
        """
        out_doc = fitz.open()
        total = len(doc)
        rem = total % 4
        needed = (4 - rem) % 4
        padded_total = total + needed

        booklet_pairs: List[Tuple[int, int]] = []
        left = 1
        right = padded_total

        while left < right:
            booklet_pairs.append((right - 1, left - 1))
            booklet_pairs.append((left, right - 2))
            left += 2
            right -= 2

        base_w, base_h = cls._resolve_sheet_base_size(doc, page_size)
        sheet_w = max(base_w, base_h)  # Landscape
        sheet_h = min(base_w, base_h)
        col_w = sheet_w / 2.0
        inner_gutter = 5.0

        try:
            for pair_idx, (p_left, p_right) in enumerate(booklet_pairs):
                sheet_idx = pair_idx // 2
                raw_creep = (sheet_idx * max(0.0, float(paper_thickness_pt))) if creep_compensation else 0.0
                # Cap creep at inner_gutter so left and right pages never cross the spine col_w
                creep = min(raw_creep, inner_gutter)

                new_page = out_doc.new_page(width=sheet_w, height=sheet_h)
                rect_left = fitz.Rect(10 + creep, 10, col_w - inner_gutter + creep, sheet_h - 10)
                rect_right = fitz.Rect(col_w + inner_gutter - creep, 10, sheet_w - 10 - creep, sheet_h - 10)

                if p_left < total:
                    new_page.show_pdf_page(rect_left, doc, p_left)
                if p_right < total:
                    new_page.show_pdf_page(rect_right, doc, p_right)
        except Exception:
            out_doc.close()
            raise

        doc.close()
        return out_doc

    @classmethod
    def _apply_watermark(cls, doc: fitz.Document, text: str) -> fitz.Document:
        """Renders semi-transparent Unicode diagonal watermark across each page."""
        ttf_font: Optional[str] = None
        try:
            from core.converter.pdf_toolkit import _find_system_font
            ttf_font = _find_system_font()
        except Exception:
            ttf_font = None

        for page in doc:
            rect = page.rect
            cx, cy = rect.width / 2.0, rect.height / 2.0
            center_pt = fitz.Point(cx, cy)

            fontname = "helv"
            used_ff: Optional[str] = None
            if ttf_font:
                try:
                    page.insert_font(fontname="print_wm_font", fontfile=ttf_font)
                    fontname = "print_wm_font"
                    used_ff = ttf_font
                except Exception:
                    pass

            font_size = max(24.0, float(min(rect.width, rect.height) / 10.0))
            if used_ff:
                try:
                    text_w = float(fitz.Font(fontfile=used_ff).text_length(text, fontsize=font_size))
                except Exception:
                    text_w = len(text) * (font_size * 0.5)
            else:
                text_w = float(fitz.get_text_length(text, fontname="helv", fontsize=font_size))

            diag_limit = max(120.0, min(rect.width, rect.height) * 0.88)
            if text_w > diag_limit and text_w > 0:
                font_size = max(14.0, font_size * (diag_limit / text_w))
                text_w = diag_limit

            pt = fitz.Point(cx - text_w / 2.0, cy + font_size * 0.3)
            shape = page.new_shape()
            shape.insert_text(
                pt,
                text,
                fontsize=font_size,
                fontname=fontname,
                color=(0.45, 0.50, 0.58),
                fill_opacity=0.22,
                stroke_opacity=0.22,
                morph=(center_pt, fitz.Matrix(45)),
            )
            shape.commit(overlay=True)
        return doc

    @classmethod
    def _convert_stream_colors_to_gray(cls, raw_bytes: bytes) -> Optional[bytes]:
        """Rewrite RGB (rg/RG) and CMYK (k/K) color operators in a PDF content stream to DeviceGray."""
        if not raw_bytes:
            return None
        stream_text = raw_bytes.decode("latin1", errors="replace")
        pat_rgb = re.compile(
            r"(?<![\w.\-])([+-]?(?:\d+\.?\d*|\.\d+))\s+"
            r"([+-]?(?:\d+\.?\d*|\.\d+))\s+"
            r"([+-]?(?:\d+\.?\d*|\.\d+))\s+(rg|RG)(?=\s|$|[^A-Za-z0-9_])"
        )
        pat_cmyk = re.compile(
            r"(?<![\w.\-])([+-]?(?:\d+\.?\d*|\.\d+))\s+"
            r"([+-]?(?:\d+\.?\d*|\.\d+))\s+"
            r"([+-]?(?:\d+\.?\d*|\.\d+))\s+"
            r"([+-]?(?:\d+\.?\d*|\.\d+))\s+(k|K)(?=\s|$|[^A-Za-z0-9_])"
        )

        def _rgb2gray(m: re.Match) -> str:
            r, g, b = float(m.group(1)), float(m.group(2)), float(m.group(3))
            gray = min(1.0, max(0.0, 0.299 * r + 0.587 * g + 0.114 * b))
            op = "g" if m.group(4) == "rg" else "G"
            return f"{round(gray, 4)} {op}"

        def _cmyk2gray(m: re.Match) -> str:
            c, mag, y, blk = float(m.group(1)), float(m.group(2)), float(m.group(3)), float(m.group(4))
            r = (1.0 - c) * (1.0 - blk)
            g = (1.0 - mag) * (1.0 - blk)
            b = (1.0 - y) * (1.0 - blk)
            gray = min(1.0, max(0.0, 0.299 * r + 0.587 * g + 0.114 * b))
            op = "g" if m.group(5) == "k" else "G"
            return f"{round(gray, 4)} {op}"

        mod_text = pat_rgb.sub(_rgb2gray, stream_text)
        mod_text = pat_cmyk.sub(_cmyk2gray, mod_text)
        if mod_text == stream_text:
            return None
        return mod_text.encode("latin1")

    @classmethod
    def _collect_nested_form_xobjects(cls, doc: fitz.Document, root_xref: int, seen_forms: set[int]) -> None:
        """Recursively walk /Resources/XObject of a page or Form XObject to collect nested Form XObjects."""
        if not root_xref or root_xref in seen_forms:
            return
        try:
            res_type, res_val = doc.xref_get_key(root_xref, "Resources/XObject")
        except Exception:
            return
        if res_type == "xref":
            m_ref = re.match(r"(\d+)\s+0\s+R", res_val.strip())
            if m_ref:
                try:
                    xobj_str = doc.xref_object(int(m_ref.group(1)), compressed=False)
                except Exception:
                    return
            else:
                return
        elif res_type == "dict":
            xobj_str = res_val
        else:
            return

        for m_child in re.finditer(r"(\d+)\s+0\s+R", xobj_str):
            child_xref = int(m_child.group(1))
            if child_xref in seen_forms:
                continue
            try:
                sub_type, sub_val = doc.xref_get_key(child_xref, "Subtype")
            except Exception:
                continue
            if sub_type == "name" and sub_val == "/Form":
                seen_forms.add(child_xref)
                cls._collect_nested_form_xobjects(doc, child_xref, seen_forms)

    @classmethod
    def _apply_vector_grayscale(cls, doc: fitz.Document) -> fitz.Document:
        """
        Converts document to DeviceGray while strictly preserving vector text,
        fonts, drawing paths, Form XObjects, and embedded images.
        """
        processed_streams: set[int] = set()
        processed_images: set[int] = set()

        for pno in range(len(doc)):
            page = doc[pno]

            # 1. Vector content stream + nested Form XObject conversion
            target_stream_xrefs: List[int] = list(page.get_contents())
            try:
                for xo in page.get_xobjects():
                    if xo and isinstance(xo[0], int) and xo[0] > 0:
                        target_stream_xrefs.append(xo[0])
            except Exception:
                pass

            nested_forms: set[int] = set()
            cls._collect_nested_form_xobjects(doc, page.xref, nested_forms)
            for fx in list(target_stream_xrefs):
                if fx not in nested_forms:
                    cls._collect_nested_form_xobjects(doc, fx, nested_forms)
            target_stream_xrefs.extend(nested_forms)

            for xref in target_stream_xrefs:
                if xref in processed_streams or xref <= 0:
                    continue
                processed_streams.add(xref)
                try:
                    raw_bytes = doc.xref_stream(xref)
                except Exception:
                    continue
                if raw_bytes:
                    updated_bytes = cls._convert_stream_colors_to_gray(raw_bytes)
                    if updated_bytes is not None:
                        doc.update_stream(xref, updated_bytes)

            # 2. Embedded raster images conversion to grayscale (including images in Form XObjects)
            try:
                images = page.get_images(full=True)
            except Exception:
                images = page.get_images()

            for img_info in images:
                img_xref = img_info[0]
                smask_xref = img_info[1] if len(img_info) > 1 else 0
                if not img_xref or img_xref in processed_images:
                    continue
                processed_images.add(img_xref)
                pix = None
                mask_pix = None
                combined_pix = None
                gray_pix = None
                try:
                    pix = fitz.Pixmap(doc, img_xref)
                    if (pix.n - pix.alpha) == 1:
                        continue
                    src_pix = pix
                    if smask_xref and smask_xref > 0 and pix.alpha == 0:
                        mask_pix = fitz.Pixmap(doc, smask_xref)
                        combined_pix = fitz.Pixmap(pix, mask_pix)
                        src_pix = combined_pix
                    gray_pix = fitz.Pixmap(fitz.csGRAY, src_pix)
                    page.replace_image(img_xref, pixmap=gray_pix)
                except Exception:
                    pass
                finally:
                    pix = None
                    mask_pix = None
                    combined_pix = None
                    gray_pix = None

        return doc

    @classmethod
    def _apply_raster_grayscale(cls, doc: fitz.Document, dpi: int = 300) -> fitz.Document:
        """Converts document pages to high-resolution grayscale raster."""
        out_doc = fitz.open()

        for page in doc:
            pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
            img_bytes = pix.tobytes("png")

            new_page = out_doc.new_page(width=page.rect.width, height=page.rect.height)
            new_page.insert_image(page.rect, stream=img_bytes)

        doc.close()
        return out_doc

    @classmethod
    def _apply_grayscale(cls, doc: fitz.Document, vector_mode: bool = True, dpi: int = 300) -> fitz.Document:
        """Grayscale dispatcher supporting both vector and raster modes."""
        if vector_mode:
            return cls._apply_vector_grayscale(doc)
        return cls._apply_raster_grayscale(doc, dpi=dpi)


def optimize_pdf_for_printing(
    input_pdf_path: str,
    output_pdf_path: str,
    grayscale: bool = False,
    n_up: int = 1,
    booklet: bool = False,
    watermark_text: Optional[str] = None,
    margin_guard_mm: float = 5.0,
    vector_grayscale: bool = True,
    dpi: int = 300,
    creep_compensation: bool = True,
    paper_thickness_pt: float = 0.28,
    page_range: Optional[Union[str, List[int]]] = None,
    page_size: Optional[str] = None,
    scaling: Optional[str] = "fit",
) -> Dict[str, Any]:
    return PrintOptimizer.optimize_pdf(
        input_pdf_path=input_pdf_path,
        output_pdf_path=output_pdf_path,
        grayscale=grayscale,
        n_up=n_up,
        booklet=booklet,
        watermark_text=watermark_text,
        margin_guard_mm=margin_guard_mm,
        vector_grayscale=vector_grayscale,
        dpi=dpi,
        creep_compensation=creep_compensation,
        paper_thickness_pt=paper_thickness_pt,
        page_range=page_range,
        page_size=page_size,
        scaling=scaling,
    )
