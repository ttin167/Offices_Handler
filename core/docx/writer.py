"""
docx_writer.py — Universal Enterprise DOCX Generation & Template Patching Engine.

Dual-Mode Architecture:
1. Generative Mode (JSON Snapshot / AST → DOCX):
   - High-fidelity paragraph & text run styling (font, size, color, spacing, indentation).
   - Real image embedding from local path, assets directory, or Base64 data with printable
     margin constraint check (ERR_DOCX_005) and graceful visual fallback cards.
   - Complex table generation supporting merged cells (colspan & rowspan) via native OpenXML
     grid mapping, vertical centering (w:vAlign="center"), cantSplit, tblHeader, and
     the Last Paragraph Rule (ERR_DOCX_001).
   - Multi-section layout with dynamic orientation switching (Portrait ↔ Landscape),
     custom margins, header/footer configuration, and dynamic page numbering.
2. In-Place Template Patching Mode (patch_docx_template):
   - Preserves 100% of existing document layout, Cover Page, shapes, and DrawingML.
   - Deep text placeholder replacement ({{KEY}}) across body, tables, headers, and footers
     with run-merging to prevent split-run token breakage.
   - Block anchor replacement ({{BLOCK:id}}) replacing placeholder paragraphs with
     dynamically constructed tables, images, or formatted paragraph sequences.
3. Surgical Content Injection (inject_content_into_docx, inject_diagram_into_docx):
   - Keeps backward compatibility for inserting diagrams and content after specific headings.
"""

from __future__ import annotations

import base64
import copy
import io
import json
import os
import re
import shutil
import sys
from typing import Any, Dict, List, Optional, Tuple, Union

from docx import Document
from docx.document import Document as DocumentType
from docx.shared import Pt, RGBColor, Cm, Inches, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import OxmlElement, parse_xml

NS_W = nsdecls("w")
SYMBOL_FALLBACK_REGEX = re.compile(
    r"([\u2190-\u21FF\u25A0-\u25FF\u2600-\u27BF]|\U0001F300-\U0001FAFF)"
)

from PIL import Image as PILImage

try:
    from .post_processor import calculate_heuristic_column_widths, safe_save_docx
    from .math import add_math_to_paragraph
    from .lists import ListContextTracker, apply_list_formatting, ensure_numbering_definitions
    from .design_system import (
        CODE_FONT_NAMES,
        SYMBOL_FONT_NAMES,
        DocxTheme,
        THEME_EXECUTIVE_CLASSIC,
        THEME_MODERN_TECH,
        THEME_NGHIDINH30,
        apply_document_typography,
        apply_run_font,
        format_token_value,
        format_table_modern_clean,
        get_theme,
        render_inline_markdown_runs,
        resolve_document_font,
        set_cell_properties_clean,
        set_element_rfonts,
    )
except (ImportError, ValueError):
    try:
        from core.docx.post_processor import calculate_heuristic_column_widths, safe_save_docx
        from core.docx.math import add_math_to_paragraph
        from core.docx.lists import ListContextTracker, apply_list_formatting, ensure_numbering_definitions
        from core.docx.design_system import (
            CODE_FONT_NAMES,
            SYMBOL_FONT_NAMES,
            DocxTheme,
            THEME_EXECUTIVE_CLASSIC,
            THEME_MODERN_TECH,
            THEME_NGHIDINH30,
            apply_document_typography,
            apply_run_font,
            format_token_value,
            format_table_modern_clean,
            get_theme,
            render_inline_markdown_runs,
            resolve_document_font,
            set_cell_properties_clean,
            set_element_rfonts,
        )
    except (ImportError, ValueError):
        from core.docx.post_processor import calculate_heuristic_column_widths, safe_save_docx  # type: ignore
        from core.docx.math import add_math_to_paragraph  # type: ignore
        from core.docx.lists import ListContextTracker, apply_list_formatting, ensure_numbering_definitions  # type: ignore
        from core.docx.design_system import (  # type: ignore
            CODE_FONT_NAMES,
            SYMBOL_FONT_NAMES,
            DocxTheme,
            THEME_EXECUTIVE_CLASSIC,
            THEME_MODERN_TECH,
            THEME_NGHIDINH30,
            apply_document_typography,
            apply_run_font,
            format_token_value,
            format_table_modern_clean,
            get_theme,
            render_inline_markdown_runs,
            resolve_document_font,
            set_cell_properties_clean,
            set_element_rfonts,
        )

__all__ = [
    "write_docx",
    "write_docx_from_json_file",
    "patch_docx_template",
    "inject_content_into_docx",
    "inject_diagram_into_docx",
    "insert_paragraph_at_anchor",
    "insert_table_at_anchor",
]

# Maximum sane Pt value Word accepts (≈ 1584pt = 22 inches)
_MAX_PT = 1584.0


def _safe_pt(value: float | None) -> Pt | None:
    """Return Pt(value) only if value is within Word's legal range."""
    if value is None:
        return None
    try:
        val_float = float(value)
    except (ValueError, TypeError):
        return None
    if abs(val_float) > _MAX_PT:
        return None
    return Pt(val_float)


# ---------------------------------------------------------------------------
# Formatting Helpers
# ---------------------------------------------------------------------------

_ALIGN_MAP: dict[str, WD_ALIGN_PARAGRAPH] = {
    "LEFT":       WD_ALIGN_PARAGRAPH.LEFT,
    "CENTER":     WD_ALIGN_PARAGRAPH.CENTER,
    "RIGHT":      WD_ALIGN_PARAGRAPH.RIGHT,
    "JUSTIFY":    WD_ALIGN_PARAGRAPH.JUSTIFY,
    "DISTRIBUTE": WD_ALIGN_PARAGRAPH.DISTRIBUTE,
}


def _hex_to_rgb(hex_color: str | None) -> RGBColor | None:
    if not hex_color:
        return None
    h = hex_color.lstrip("#").strip()
    if len(h) == 8:
        h = h[2:8]  # Strip ARGB leading alpha if present
    if len(h) != 6:
        return None
    try:
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except ValueError:
        return None


def _apply_run_format(run, run_data: dict[str, Any], default_font: Optional[str] = None) -> None:
    """Apply formatting attributes from a run dict onto a python-docx Run cleanly."""
    if run_data.get("bold") is not None:
        run.bold = bool(run_data["bold"])
    if run_data.get("italic") is not None:
        run.italic = bool(run_data["italic"])
    if run_data.get("underline") is not None:
        run.underline = bool(run_data["underline"])
    if run_data.get("strike"):
        run.font.strike = True

    req_font = str(run_data["font_name"]).strip() if run_data.get("font_name") else default_font
    if req_font:
        apply_run_font(run, req_font)

    if run.text and SYMBOL_FALLBACK_REGEX.search(run.text):
        is_win = sys.platform == "win32"
        has_arrows = any(c in run.text for c in "↔→←↑↓↻⇄⇒⇌")
        target_font = "Segoe UI Symbol" if (has_arrows and is_win) else ("Segoe UI Emoji" if is_win else ("DejaVu Sans" if has_arrows else "Noto Color Emoji"))
        try:
            apply_run_font(run, target_font)
        except Exception:
            pass

    size_pt = _safe_pt(run_data.get("font_size"))
    if size_pt is not None:
        run.font.size = size_pt
    color = _hex_to_rgb(run_data.get("font_color"))
    if color:
        run.font.color.rgb = color


def _set_keep_next(para) -> None:
    """Ensure paragraph has <w:keepNext/> so Word does not break page after it."""
    pPr = para._element.get_or_add_pPr()
    if pPr.find(qn("w:keepNext")) is None:
        pPr.append(OxmlElement("w:keepNext"))


def _apply_paragraph_format(para, para_data: dict[str, Any]) -> None:
    """Apply paragraph-level spacing/indent/alignment from a para dict."""
    fmt = para.paragraph_format
    alignment = _ALIGN_MAP.get(str(para_data.get("alignment", "LEFT")).upper(), WD_ALIGN_PARAGRAPH.LEFT)
    para.alignment = alignment

    sb = _safe_pt(para_data.get("space_before_pt"))
    if sb is not None:
        fmt.space_before = sb
    sa = _safe_pt(para_data.get("space_after_pt"))
    if sa is not None:
        fmt.space_after = sa
    li = _safe_pt(para_data.get("left_indent_pt"))
    if li is not None:
        fmt.left_indent = li
    fli = _safe_pt(para_data.get("first_line_indent_pt"))
    if fli is not None:
        fmt.first_line_indent = fli
    if para_data.get("line_spacing") is not None:
        ls = para_data["line_spacing"]
        if isinstance(ls, (int, float)) and ls > 4:
            safe = _safe_pt(ls)
            if safe is not None:
                fmt.line_spacing = safe
        else:
            fmt.line_spacing = ls

    if para_data.get("keep_next"):
        _set_keep_next(para)


def _resolve_style(doc: DocumentType, style_name: str):
    """
    Return the style object from doc matching style_name.
    Falls back to 'Normal' if not found.
    """
    try:
        return doc.styles[style_name]
    except KeyError:
        lower = style_name.lower()
        for s in doc.styles:
            if s.name.lower() == lower:
                return s
        return doc.styles["Normal"]


# ---------------------------------------------------------------------------
# OpenXML Table Formatting Helpers
# ---------------------------------------------------------------------------

def _set_cell_shading(tc_elem, hex_color: str | None) -> None:
    """Apply XML shading <w:shd> to a table cell."""
    if not hex_color:
        return
    h = hex_color.lstrip("#").upper()
    if len(h) == 8:
        h = h[2:8]
    if len(h) != 6:
        return
    tcPr = tc_elem.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:shd")):
        tcPr.remove(existing)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), h)
    tcPr.append(shd)


def _set_cell_margins(tc_elem, top: int = 120, bottom: int = 120, left: int = 150, right: int = 150) -> None:
    """Set cell padding/margins via <w:tcMar> in dxa (1 pt = 20 dxa)."""
    tcPr = tc_elem.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(existing)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_borders(tc_elem, color_hex: str = "CBD5E1", sz: str = "4") -> None:
    """Set subtle cell borders via <w:tcBorders>."""
    tcPr = tc_elem.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(existing)
    tcBorders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        b_elem = OxmlElement(f"w:{side}")
        b_elem.set(qn("w:val"), "single")
        b_elem.set(qn("w:sz"), sz)
        b_elem.set(qn("w:space"), "0")
        b_elem.set(qn("w:color"), color_hex.lstrip("#"))
        tcBorders.append(b_elem)
    tcPr.append(tcBorders)


def _set_cell_valign(tc_elem, valign: str = "center") -> None:
    """Ensure vertical centering via <w:vAlign w:val="center"/>."""
    tcPr = tc_elem.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:vAlign")):
        tcPr.remove(existing)
    v_elem = OxmlElement("w:vAlign")
    v_elem.set(qn("w:val"), valign)
    tcPr.append(v_elem)


def _ensure_cell_has_paragraph(tc_elem) -> None:
    """
    The Last Paragraph Rule (ERR_DOCX_001):
    OpenXML standard requires that every cell (<w:tc>) must terminate with at least one paragraph (<w:p>).
    """
    from .oxml_helpers import ensure_cell_trailing_paragraph

    ensure_cell_trailing_paragraph(tc_elem)


def _set_row_flags(tr_elem, is_header: bool = False, cant_split: bool = True) -> None:
    """Set <w:tblHeader> and <w:cantSplit> in <w:trPr>."""
    from .oxml_helpers import apply_row_pagination_flags

    apply_row_pagination_flags(tr_elem, is_header=is_header, cant_split=cant_split)


# ---------------------------------------------------------------------------
# Element Writers (Paragraph, Image, Table, Section)
# ---------------------------------------------------------------------------

def _write_paragraph(
    doc: DocumentType,
    para_data: dict[str, Any],
    anchor_para=None,
    list_tracker: Optional[ListContextTracker] = None,
    base_font: Optional[str] = None,
) -> Any:
    """Writes a styled paragraph with run-level formatting, LaTeX math expressions, and OpenXML lists."""
    eff_base = base_font or resolve_document_font(doc, fallback="Calibri")
    style_name = para_data.get("style_name", "Normal")
    style = _resolve_style(doc, style_name)
    if anchor_para is not None:
        para = anchor_para.insert_paragraph_before(style=style)
    else:
        para = doc.add_paragraph(style=style)

    _apply_paragraph_format(para, para_data)

    # Determine list properties
    list_type = para_data.get("list_type")
    if not list_type:
        if style_name == "List Number":
            list_type = "ordered"
        elif style_name == "List Bullet":
            list_type = "bullet"

    if list_type:
        level = int(para_data.get("list_level") or para_data.get("level") or 0)
        is_checked = bool(para_data.get("is_checked", False))
        if list_tracker is None:
            list_tracker = ListContextTracker(doc)

        if para_data.get("list_restart", False):
            list_tracker.reset_ordered_list()

        num_id = para_data.get("num_id")
        if num_id is None:
            if list_type == "ordered":
                if list_tracker.active_ordered_num_id is None or para_data.get("list_restart", False):
                    num_id = list_tracker.allocate_ordered_num_id()
                    list_tracker.active_ordered_num_id = num_id
                else:
                    num_id = list_tracker.active_ordered_num_id
            elif list_type == "bullet":
                num_id = list_tracker.get_bullet_num_id()

        apply_list_formatting(para, list_type, level, num_id, is_checked)
    elif list_tracker is not None and not para_data.get("is_empty", False):
        list_tracker.reset_all_lists()

    runs = para_data.get("runs", [])
    if runs:
        for run_data in runs:
            text = str(run_data.get("text", ""))
            clean_text = re.sub(r"`(.*?)`", r"\1", text).replace("`", "")
            if "$" in clean_text:
                add_math_to_paragraph(
                    para,
                    clean_text,
                    base_font_size_pt=float(run_data.get("font_size_pt") or 11.0),
                    font_name=str(run_data.get("font_name") or eff_base),
                    color_rgb=_hex_to_rgb(run_data.get("font_color")),
                    bold=bool(run_data.get("bold", False))
                )
            else:
                run = para.add_run(clean_text)
                _apply_run_format(run, run_data, default_font=eff_base)
    elif para_data.get("text"):
        raw_text = str(para_data["text"])
        clean_text = re.sub(r"`(.*?)`", r"\1", raw_text).replace("`", "")
        if "$" in clean_text:
            add_math_to_paragraph(para, clean_text, font_name=eff_base)
        else:
            run = para.add_run(clean_text)
            _apply_run_format(run, {}, default_font=eff_base)

    return para


def _resolve_image_stream(img_data: dict[str, Any]) -> Tuple[Optional[io.BytesIO | str], Optional[str]]:
    """
    Resolves image binary from Base64 or local file path.
    Returns (stream_or_path, error_message).
    """
    # 1. Base64 data source (accepts base64, data, and reader's data_uri)
    raw_b64 = img_data.get("base64") or img_data.get("data") or img_data.get("data_uri")
    if raw_b64:
        try:
            if "," in raw_b64:
                raw_b64 = raw_b64.split(",", 1)[1]
            binary_data = base64.b64decode(raw_b64)
            return io.BytesIO(binary_data), None
        except Exception as e:
            return None, f"Invalid Base64 image payload: {e}"

    # 2. Local path source
    img_path = img_data.get("path") or img_data.get("src")
    if img_path:
        # Check absolute or relative paths
        candidate_paths = [
            img_path,
            os.path.abspath(img_path),
            os.path.join(os.getcwd(), img_path),
            os.path.join(os.path.dirname(os.path.abspath(__file__)), img_path),
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "diagram_assets", os.path.basename(img_path)),
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "specs", os.path.basename(img_path)),
        ]
        for p in candidate_paths:
            if os.path.isfile(p):
                return p, None

        return None, f"Image file not found: {img_path}"

    return None, "No path or Base64 data provided in image spec"


def _write_fallback_card(
    doc: DocumentType,
    title: str,
    error_msg: str,
    width_cm: float = 14.0,
    font_name: Optional[str] = None,
) -> None:
    """Renders an elegant gray placeholder card when an image cannot be loaded."""
    eff_font = font_name or resolve_document_font(doc, fallback="Calibri")
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    tc = cell._tc
    set_cell_properties_clean(
        tc,
        border_color="94A3B8",
        border_sz="6",
        fill_hex="F8FAFC",
        margins_dxa=(200, 200, 240, 240),
        valign="center",
    )

    for p in cell.paragraphs:
        tc.remove(p._p)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    r1 = p.add_run(f"[Image Placeholder: {title}]\n")
    apply_run_font(r1, eff_font, 10.0, bold=True, color_rgb=RGBColor(0x47, 0x55, 0x69))

    r2 = p.add_run(f"Status: {error_msg}")
    apply_run_font(r2, eff_font, 8.5, italic=True, color_rgb=RGBColor(0x94, 0xA3, 0xB8))
    _ensure_cell_has_paragraph(tc)


def _embed_image_element(
    doc: DocumentType,
    img_data: dict[str, Any],
    anchor_para=None,
    font_name: Optional[str] = None,
) -> None:
    """
    Embeds a real image into the DOCX with printable margin constraint enforcement (ERR_DOCX_005)
    across both width and height, plus graceful fallback placeholder card.
    """
    eff_font = font_name or resolve_document_font(doc, fallback="Calibri")
    stream_or_path, err = _resolve_image_stream(img_data)
    alt = img_data.get("alt") or img_data.get("alt_text") or img_data.get("caption") or img_data.get("image_name") or "Image"

    if err or not stream_or_path:
        _write_fallback_card(doc, alt, err or "Unknown image loading error", font_name=eff_font)
        return

    # Calculate dimensions and enforce ERR_DOCX_005 (printable margin width + height limit)
    current_sec = doc.sections[-1]
    pw = current_sec.page_width or Mm(210)
    ph = current_sec.page_height or Mm(297)
    lm = current_sec.left_margin or Cm(2.5)
    rm = current_sec.right_margin or Cm(2.0)
    tm = current_sec.top_margin or Cm(2.0)
    bm = current_sec.bottom_margin or Cm(2.0)
    usable_width_cm = pw.cm - lm.cm - rm.cm
    usable_height_cm = ph.cm - tm.cm - bm.cm - 2.0
    if usable_width_cm <= 0:
        usable_width_cm = 15.0
    if usable_height_cm <= 5.0:
        usable_height_cm = 20.0

    raw_w = img_data.get("width_cm")
    raw_h = img_data.get("height_cm")
    target_w_cm: Optional[float] = float(raw_w) if raw_w is not None else None
    target_h_cm: Optional[float] = float(raw_h) if raw_h is not None else None

    try:
        with PILImage.open(stream_or_path) as pil_img:
            img_w_px, img_h_px = pil_img.size
            aspect = img_w_px / max(1, img_h_px)

        if stream_or_path and isinstance(stream_or_path, io.BytesIO):
            stream_or_path.seek(0)

        if target_w_cm is None and target_h_cm is None:
            final_w_cm = min(usable_width_cm, 14.5)
            final_h_cm = final_w_cm / aspect
        elif target_w_cm is not None and target_h_cm is None:
            final_w_cm = min(target_w_cm, usable_width_cm)
            final_h_cm = final_w_cm / aspect
        elif target_w_cm is None and target_h_cm is not None:
            final_h_cm = min(target_h_cm, usable_height_cm)
            final_w_cm = final_h_cm * aspect
        else:
            box_w_cm = min(target_w_cm, usable_width_cm)
            box_h_cm = min(target_h_cm, usable_height_cm)
            if (box_w_cm / aspect) <= box_h_cm:
                final_w_cm = box_w_cm
                final_h_cm = box_w_cm / aspect
            else:
                final_h_cm = box_h_cm
                final_w_cm = box_h_cm * aspect

        if final_h_cm > usable_height_cm:
            final_h_cm = usable_height_cm
            final_w_cm = final_h_cm * aspect
        if final_w_cm > usable_width_cm:
            final_w_cm = usable_width_cm
            final_h_cm = final_w_cm / aspect

        # Add image paragraph
        align_str = str(img_data.get("alignment", "CENTER")).upper()
        alignment = _ALIGN_MAP.get(align_str, WD_ALIGN_PARAGRAPH.CENTER)

        if anchor_para is not None:
            p = anchor_para.insert_paragraph_before()
        else:
            p = doc.add_paragraph()

        p.alignment = alignment
        p.paragraph_format.space_before = Pt(img_data.get("space_before_pt", 6.0))
        p.paragraph_format.space_after = Pt(img_data.get("space_after_pt", 4.0))
        p.paragraph_format.first_line_indent = Pt(0)

        has_caption = bool(img_data.get("caption"))
        if has_caption or img_data.get("keep_next"):
            _set_keep_next(p)

        run = p.add_run()
        run.add_picture(stream_or_path, width=Cm(final_w_cm), height=Cm(final_h_cm))

        # Add caption if specified
        if has_caption:
            if anchor_para is not None:
                cp = anchor_para.insert_paragraph_before()
            else:
                cp = doc.add_paragraph()

            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp.paragraph_format.space_before = Pt(4.0)
            cp.paragraph_format.space_after = Pt(12.0)
            cp.paragraph_format.first_line_indent = Pt(0)
            c_run = cp.add_run(img_data["caption"])
            apply_run_font(c_run, eff_font, 10.0, italic=True, color_rgb=RGBColor(0x47, 0x55, 0x69))

    except Exception as ex:
        _write_fallback_card(doc, alt, f"Failed to render image binary: {ex}", font_name=eff_font)


def _is_dark_fill(color_hex: Optional[str]) -> bool:
    if not color_hex:
        return False
    clean = color_hex.lstrip("#").strip()
    if len(clean) != 6:
        return False
    try:
        r, g, b = int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16)
        return (0.2126 * r + 0.7152 * g + 0.0722 * b) < 140
    except Exception:
        return False


def _write_table(
    doc: DocumentType,
    table_data: dict[str, Any],
    anchor_para=None,
    base_font: Optional[str] = None,
    remove_anchor: bool = True,
) -> Any:
    """
    Constructs a production-grade OpenXML table supporting:
    - Merged cells with colspan & rowspan via automated grid mapping.
    - Table OpenXML Invariants: cantSplit, tblHeader, vAlign="center".
    - Last Paragraph Rule (ERR_DOCX_001).
    - Customizable header fills, zebra striping, cell padding, and inherited typography.
    """
    eff_font = base_font or resolve_document_font(doc, fallback="Calibri")
    raw_rows = table_data.get("rows")
    cells_flat = table_data.get("cells", [])
    if isinstance(raw_rows, list):
        cells_flat = []
        for r_item in raw_rows:
            if isinstance(r_item, dict) and "cells" in r_item:
                cells_flat.append(r_item["cells"])
            elif isinstance(r_item, list):
                cells_flat.append(r_item)
            else:
                cells_flat.append([r_item])

    # Normalize each row and cell entry to dicts cleanly before inspecting spans/attributes
    normalized_cells: list[list[dict[str, Any]]] = []
    for r_cells in (cells_flat or []):
        row_seq = r_cells if isinstance(r_cells, list) else [r_cells]
        norm_row: list[dict[str, Any]] = []
        for c_item in row_seq:
            if isinstance(c_item, dict):
                norm_row.append(c_item)
            else:
                norm_row.append({"text": str(c_item if c_item is not None else "")})
        normalized_cells.append(norm_row)
    cells_flat = normalized_cells

    if isinstance(raw_rows, list):
        num_rows = len(cells_flat)
    elif isinstance(raw_rows, int):
        num_rows = raw_rows
    else:
        num_rows = len(cells_flat)

    num_cols = table_data.get("cols")
    if not isinstance(num_cols, int) or num_cols <= 0:
        max_col_found = 0
        for r_cells in cells_flat:
            row_span_sum = sum(c.get("colspan", 1) if isinstance(c, dict) else 1 for c in r_cells)
            max_col_found = max(max_col_found, row_span_sum, len(r_cells))
        num_cols = max(1, max_col_found)

    num_rows = max(1, num_rows)
    num_cols = max(1, num_cols)

    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.style = "Table Grid"

    # Virtual occupancy matrix to track merged cells
    occupied: list[list[bool]] = [[False for _ in range(num_cols)] for _ in range(num_rows)]

    # Iterate and build cells
    for r_idx, row_cells in enumerate(cells_flat):
        if r_idx >= num_rows:
            break

        row = table.rows[r_idx]
        is_header_row = (r_idx == 0) or any(c.get("is_header") for c in row_cells)
        _set_row_flags(row._tr, is_header=is_header_row, cant_split=True)

        col_cursor = 0
        for cell_data in row_cells:
            raw_rowspan = int(cell_data.get("rowspan", 1))
            if raw_rowspan == 0:
                continue
            # Advance cursor to next unoccupied slot in this row
            while col_cursor < num_cols and occupied[r_idx][col_cursor]:
                col_cursor += 1
            if col_cursor >= num_cols:
                break

            c_idx = col_cursor
            colspan = max(1, int(cell_data.get("colspan", 1)))
            rowspan = max(1, raw_rowspan)

            # Clamp span to table boundaries
            end_r = min(num_rows - 1, r_idx + rowspan - 1)
            end_c = min(num_cols - 1, c_idx + colspan - 1)

            # Mark occupancy
            for rr in range(r_idx, end_r + 1):
                for cc in range(c_idx, end_c + 1):
                    occupied[rr][cc] = True

            # Merge if multi-cell span
            start_cell = table.cell(r_idx, c_idx)
            if end_r > r_idx or end_c > c_idx:
                end_cell = table.cell(end_r, end_c)
                target_cell = start_cell.merge(end_cell)
            else:
                target_cell = start_cell

            tc = target_cell._tc

            # Fill / shading (applied before vAlign via schema order)
            fill_color = cell_data.get("fill_color")
            if not fill_color and is_header_row:
                fill_color = "#0F172A"  # Slate Dark Header Fill
            if fill_color:
                _set_cell_shading(tc, fill_color)

            # Apply cell styling invariants
            pad_top = int(cell_data.get("padding_top_pt", 6.0) * 20)
            pad_bottom = int(cell_data.get("padding_bottom_pt", 6.0) * 20)
            pad_left = int(cell_data.get("padding_left_pt", 7.5) * 20)
            pad_right = int(cell_data.get("padding_right_pt", 7.5) * 20)
            _set_cell_margins(tc, top=pad_top, bottom=pad_bottom, left=pad_left, right=pad_right)
            _set_cell_borders(tc, color_hex=cell_data.get("border_color", "CBD5E1"), sz="4")
            _set_cell_valign(tc, valign=cell_data.get("valign", "center"))

            # Clear default paragraphs
            for p_elem in tc.findall(qn("w:p")):
                tc.remove(p_elem)

            # Populate cell content
            paragraphs_data = cell_data.get("paragraphs", [])
            if paragraphs_data:
                cell_tracker = ListContextTracker(doc)
                for para_data in paragraphs_data:
                    style_name = para_data.get("style_name", "Normal")
                    style = _resolve_style(doc, style_name)
                    p = target_cell.add_paragraph(style=style)
                    _apply_paragraph_format(p, para_data)
                    p.paragraph_format.first_line_indent = Pt(0)

                    # List formatting for cell paragraphs
                    list_type = para_data.get("list_type")
                    if not list_type:
                        if style_name == "List Number":
                            list_type = "ordered"
                        elif style_name == "List Bullet":
                            list_type = "bullet"

                    if list_type:
                        level = int(para_data.get("list_level") or para_data.get("level") or 0)
                        is_checked = bool(para_data.get("is_checked", False))
                        if para_data.get("list_restart", False):
                            cell_tracker.reset_ordered_list()
                        num_id = para_data.get("num_id")
                        if num_id is None:
                            if list_type == "ordered":
                                if cell_tracker.active_ordered_num_id is None or para_data.get("list_restart", False):
                                    num_id = cell_tracker.allocate_ordered_num_id()
                                    cell_tracker.active_ordered_num_id = num_id
                                else:
                                    num_id = cell_tracker.active_ordered_num_id
                            elif list_type == "bullet":
                                num_id = cell_tracker.get_bullet_num_id()
                        apply_list_formatting(p, list_type, level, num_id, is_checked)
                    elif not para_data.get("is_empty", False):
                        cell_tracker.reset_all_lists()

                    for run_data in para_data.get("runs", []):
                        text = str(run_data.get("text", ""))
                        if "$" in text:
                            add_math_to_paragraph(
                                p,
                                text,
                                base_font_size_pt=float(run_data.get("font_size_pt") or 10.0),
                                font_name=str(run_data.get("font_name") or eff_font),
                                color_rgb=RGBColor(0xFF, 0xFF, 0xFF) if (is_header_row and _is_dark_fill(fill_color) and not run_data.get("font_color")) else _hex_to_rgb(run_data.get("font_color")),
                                bold=True if (is_header_row and _is_dark_fill(fill_color)) else bool(run_data.get("bold", False))
                            )
                        else:
                            run = p.add_run(text)
                            _apply_run_format(run, run_data, default_font=eff_font)
                            if is_header_row and _is_dark_fill(fill_color):
                                if not run_data.get("font_color"):
                                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                                    run.bold = True

                    if not para_data.get("runs") and para_data.get("text"):
                        raw_text = str(para_data["text"])
                        if "$" in raw_text:
                            add_math_to_paragraph(
                                p,
                                raw_text,
                                base_font_size_pt=10.0,
                                font_name=eff_font,
                                color_rgb=RGBColor(0xFF, 0xFF, 0xFF) if (is_header_row and _is_dark_fill(fill_color)) else None,
                                bold=True if (is_header_row and _is_dark_fill(fill_color)) else False
                            )
                        else:
                            run = p.add_run(raw_text)
                            hdr_rgb = RGBColor(0xFF, 0xFF, 0xFF) if (is_header_row and _is_dark_fill(fill_color)) else None
                            apply_run_font(
                                run,
                                eff_font,
                                10.0,
                                bold=(is_header_row and _is_dark_fill(fill_color)),
                                color_rgb=hdr_rgb,
                            )
            elif cell_data.get("text") is not None:
                raw_cell_txt = str(cell_data["text"])
                cell_lines = re.split(r"<br\s*/?>|\n", raw_cell_txt)
                cell_lines = [cl for cl in cell_lines if cl.strip()]
                if not cell_lines:
                    p = target_cell.add_paragraph()
                    p.paragraph_format.first_line_indent = Pt(0)
                else:
                    cell_tracker = ListContextTracker(doc)
                    for l_idx, c_line in enumerate(cell_lines):
                        p = target_cell.add_paragraph()
                        p.alignment = _ALIGN_MAP.get(str(cell_data.get("alignment", "LEFT")).upper(), WD_ALIGN_PARAGRAPH.LEFT)
                        p.paragraph_format.first_line_indent = Pt(0)
                        p.paragraph_format.space_before = Pt(2.0)
                        p.paragraph_format.space_after = Pt(2.0)
                        p.paragraph_format.line_spacing = 1.15
                        c_item = cell_tracker.parse_markdown_line(c_line)
                        if c_item:
                            num_id = cell_tracker.get_num_id_for_item(c_item)
                            apply_list_formatting(p, c_item.item_type, c_item.level, num_id, c_item.is_checked)
                            c_line = c_item.text
                        else:
                            cell_tracker.reset_all_lists()

                        if "$" in c_line:
                            add_math_to_paragraph(
                                p,
                                c_line,
                                base_font_size_pt=10.0,
                                font_name=eff_font,
                                color_rgb=RGBColor(0xFF, 0xFF, 0xFF) if (is_header_row and _is_dark_fill(fill_color)) else None,
                                bold=True if (is_header_row and _is_dark_fill(fill_color)) else bool(cell_data.get("font_bold"))
                            )
                        else:
                            run = p.add_run(c_line)
                            hdr_rgb = RGBColor(0xFF, 0xFF, 0xFF) if (is_header_row and _is_dark_fill(fill_color)) else None
                            apply_run_font(
                                run,
                                eff_font,
                                10.0,
                                bold=((is_header_row and _is_dark_fill(fill_color)) or bool(cell_data.get("font_bold"))),
                                color_rgb=hdr_rgb,
                            )

            # Ensure ERR_DOCX_001
            _ensure_cell_has_paragraph(tc)

            col_cursor = end_c + 1

    # Apply Column Widths (Explicit or Heuristic Auto-Sizing)
    explicit_widths = table_data.get("col_widths_cm") or table_data.get("col_widths")
    if explicit_widths and isinstance(explicit_widths, list):
        col_widths_twips = [int(float(w) * 567.0) for w in explicit_widths]
    else:
        text_matrix = []
        for r_cells in cells_flat:
            row_txt = []
            for c in r_cells:
                txt = c.get("text", "")
                if not txt and c.get("paragraphs"):
                    txt = " ".join(p.get("text", "") for p in c["paragraphs"])
                row_txt.append(str(txt or ""))
            text_matrix.append(row_txt)

        try:
            sec = doc.sections[-1]
            pw = sec.page_width or Mm(210)
            lm = sec.left_margin or Cm(2.5)
            rm = sec.right_margin or Cm(2.0)
            avail_w = int((int(pw) - int(lm) - int(rm)) / 635)
        except Exception:
            avail_w = 9355

        col_widths_twips = calculate_heuristic_column_widths(text_matrix, total_width_twips=avail_w)

    if col_widths_twips:
        table.autofit = False
        tblGrid = table._tbl.tblGrid
        if tblGrid is not None:
            for cg in list(tblGrid):
                tblGrid.remove(cg)
            for w_tw in col_widths_twips:
                tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{w_tw}"/>'))

        for row in table.rows:
            for c_idx, cell in enumerate(row.cells):
                if c_idx < len(col_widths_twips):
                    cell.width = Inches(col_widths_twips[c_idx] / 1440.0)

    # If anchor_para is provided, move table XML before anchor and optionally remove anchor
    if anchor_para is not None:
        anchor_para._p.addprevious(table._tbl)
        if remove_anchor:
            parent = anchor_para._p.getparent()
            if parent is not None:
                parent.remove(anchor_para._p)

    return table


def _apply_section_break(
    doc: DocumentType,
    sec_data: dict[str, Any],
    base_font: Optional[str] = None,
) -> Any:
    """
    Inserts a new section break and configures orientation, margins, and header/footer.
    """
    eff_font = sec_data.get("font_name") or base_font or resolve_document_font(doc, fallback="Calibri")
    new_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    orient_str = str(sec_data.get("orientation", "portrait")).strip().lower()

    if orient_str == "landscape":
        new_sec.orientation = WD_ORIENT.LANDSCAPE
        w, h = new_sec.page_width, new_sec.page_height
        if w < h:
            new_sec.page_width = h
            new_sec.page_height = w
    else:
        new_sec.orientation = WD_ORIENT.PORTRAIT
        w, h = new_sec.page_width, new_sec.page_height
        if w > h:
            new_sec.page_width = h
            new_sec.page_height = w

    # Margins
    if sec_data.get("margin_top_cm") is not None:
        new_sec.top_margin = Cm(sec_data["margin_top_cm"])
    if sec_data.get("margin_bottom_cm") is not None:
        new_sec.bottom_margin = Cm(sec_data["margin_bottom_cm"])
    if sec_data.get("margin_left_cm") is not None:
        new_sec.left_margin = Cm(sec_data["margin_left_cm"])
    if sec_data.get("margin_right_cm") is not None:
        new_sec.right_margin = Cm(sec_data["margin_right_cm"])

    # Header configuration
    header_text = sec_data.get("header_text")
    if header_text:
        header_p = new_sec.header.paragraphs[0] if new_sec.header.paragraphs else new_sec.header.add_paragraph()
        header_p.text = str(header_text)
        header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        header_p.paragraph_format.first_line_indent = Pt(0)
        if header_p.runs:
            apply_run_font(header_p.runs[0], eff_font, 8.5, color_rgb=RGBColor(0x94, 0xA3, 0xB8))

    # Dynamic page number in footer
    if sec_data.get("footer_page_number", False):
        footer = new_sec.footer
        footer_p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        footer_p.text = ""
        footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        footer_p.paragraph_format.first_line_indent = Pt(0)

        fldSimple = OxmlElement("w:fldSimple")
        fldSimple.set(qn("w:instr"), "PAGE")
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        set_element_rfonts(rPr, eff_font)
        for sz_tag in ("w:sz", "w:szCs"):
            sz = OxmlElement(sz_tag)
            sz.set(qn("w:val"), "20")  # 10pt
            rPr.append(sz)
        t = OxmlElement("w:t")
        t.text = "1"
        r.append(rPr)
        r.append(t)
        fldSimple.append(r)
        footer_p._p.append(fldSimple)

    return new_sec


# ---------------------------------------------------------------------------
# In-Place Template Patching Engine (Run-Merging Token Replacement)
# ---------------------------------------------------------------------------

def _set_run_text_with_breaks(run, text: str) -> None:
    """Sets text on a run, replacing '\n' with proper OpenXML <w:br/> line breaks."""
    if "\n" not in text:
        run.text = text
        return
    parts = text.split("\n")
    run.text = parts[0]
    for p in parts[1:]:
        run.add_break()
        if p:
            run.add_text(p)


def _paragraph_printable_bounds_in(paragraph) -> Tuple[float, float]:
    """Compute printable (usable_width_in, usable_height_in) for `paragraph`, defaulting to A4 margins."""
    try:
        sects = paragraph._p.xpath("ancestor::w:body/w:sectPr")
        if sects:
            sectPr = sects[-1]
            pgSz = sectPr.find(qn("w:pgSz"))
            pgMar = sectPr.find(qn("w:pgMar"))
            pw_tw = int(pgSz.get(qn("w:w"), 11906)) if pgSz is not None else 11906
            ph_tw = int(pgSz.get(qn("w:h"), 16838)) if pgSz is not None else 16838
            lm_tw = int(pgMar.get(qn("w:left"), 1418)) if pgMar is not None else 1418
            rm_tw = int(pgMar.get(qn("w:right"), 1134)) if pgMar is not None else 1134
            tm_tw = int(pgMar.get(qn("w:top"), 1134)) if pgMar is not None else 1134
            bm_tw = int(pgMar.get(qn("w:bottom"), 1134)) if pgMar is not None else 1134
            return max(1.0, (pw_tw - lm_tw - rm_tw) / 1440.0), max(1.0, (ph_tw - tm_tw - bm_tw - 1134) / 1440.0)
    except Exception:
        pass
    return 6.496, 9.3


def _load_raster_stream_for_docx(img_path: str) -> Union[str, io.BytesIO]:
    """Convert .webp/.svg/exotic formats into an in-memory PNG stream compatible with python-docx."""
    ext = os.path.splitext(img_path)[1].lower()
    if ext == ".svg":
        try:
            import fitz  # PyMuPDF
            doc_svg = fitz.open(img_path)
            pix = doc_svg[0].get_pixmap(dpi=200)
            return io.BytesIO(pix.tobytes("png"))
        except Exception as e:
            raise ValueError(f"Unsupported SVG image without PyMuPDF: {img_path}") from e
    if ext in {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}:
        return img_path
    buf = io.BytesIO()
    with PILImage.open(img_path) as im:
        im.convert("RGBA" if im.mode in ("P", "LA", "RGBA") else "RGB").save(buf, format="PNG")
    buf.seek(0)
    return buf


def _replace_image_in_paragraph(paragraph, img_key: str, img_spec: Union[str, Dict[str, Any]]) -> bool:
    """
    Replaces an image placeholder {{IMAGE:key}} or {{key}} inside paragraph with an inline picture.
    Preserves sibling runs, handles split-run tokens, converts .webp/.svg cleanly, and enforces ERR_DOCX_005.
    """
    full_text = paragraph.text or ""
    if img_key not in full_text:
        return False

    img_path = ""
    width_in = None
    if isinstance(img_spec, str):
        img_path = img_spec
    elif isinstance(img_spec, dict):
        img_path = img_spec.get("path", "")
        width_in = img_spec.get("width_in") or img_spec.get("width")

    if not img_path or not os.path.isfile(img_path):
        return False

    try:
        pic_source = _load_raster_stream_for_docx(img_path)
    except Exception:
        return False

    # Enforce ERR_DOCX_005 printable bounds and preserve image aspect ratio
    usable_w_in, usable_h_in = _paragraph_printable_bounds_in(paragraph)
    req_w_in = float(width_in) if isinstance(width_in, (int, float)) and float(width_in) > 0 else 3.5
    final_w_in = min(req_w_in, usable_w_in)
    final_h_in: Optional[float] = None
    try:
        with PILImage.open(pic_source) as pim:
            iw, ih = pim.size
        if isinstance(pic_source, io.BytesIO):
            pic_source.seek(0)
        if iw > 0 and ih > 0:
            aspect = iw / float(ih)
            final_h_in = final_w_in / aspect
            if final_h_in > usable_h_in:
                final_h_in = usable_h_in
                final_w_in = final_h_in * aspect
    except Exception:
        if isinstance(pic_source, io.BytesIO):
            pic_source.seek(0)

    # Remove the placeholder text across runs without destroying unrelated runs
    removed_single = False
    for r in paragraph.runs:
        if img_key in r.text:
            r.text = r.text.replace(img_key, "")
            removed_single = True
    if not removed_single:
        k_idx = full_text.find(img_key)
        if k_idx != -1:
            k_end = k_idx + len(img_key)
            cur = 0
            for r in paragraph.runs:
                s_start, s_end = cur, cur + len(r.text)
                cur = s_end
                if s_start < k_end and s_end > k_idx:
                    prefix = r.text[: max(0, k_idx - s_start)]
                    suffix = r.text[max(0, k_end - s_start) :] if s_end > k_end else ""
                    r.text = prefix + suffix

    run = paragraph.add_run()
    if final_h_in is not None:
        run.add_picture(pic_source, width=Inches(final_w_in), height=Inches(final_h_in))
    else:
        run.add_picture(pic_source, width=Inches(final_w_in))
    return True


def _replace_text_in_paragraph(paragraph, replacements: dict[str, str]) -> int:
    """
    Replaces {{KEY}} placeholders in a paragraph.
    Handles split runs by merging text into the first run of the match to preserve formatting.
    Also supports dynamic token formatters: {{KEY:DATE}}, {{KEY:VND}}, {{KEY:NUM}}.
    """
    total_replaced = 0
    full_text = paragraph.text
    if not full_text:
        return 0

    # Expand formatted tokens: e.g. {{SALARY:VND}} or {{START_DATE:DATE}}
    active_rep = {}
    fmt_matches = re.findall(r"\{\{([A-Za-z0-9_]+):([A-Za-z0-9_#.,/]+)\}\}", full_text)
    for base_key, fmt_spec in fmt_matches:
        full_tok = f"{{{{{base_key}:{fmt_spec}}}}}"
        raw_val = None
        if base_key in replacements:
            raw_val = replacements[base_key]
        elif f"{{{{{base_key}}}}}" in replacements:
            raw_val = replacements[f"{{{{{base_key}}}}}"]
        if raw_val is not None:
            active_rep[full_tok] = format_token_value(raw_val, fmt_spec)

    for k, v in replacements.items():
        if k not in active_rep:
            active_rep[k] = v

    # Sort keys by descending length so formatted and longer tokens are prioritized
    sorted_keys = sorted(active_rep.keys(), key=len, reverse=True)

    for key in sorted_keys:
        if not key:
            continue
        val = active_rep[key]
        if key not in full_text:
            continue

        runs = paragraph.runs
        if not runs:
            continue

        # Simple single-run optimization
        replaced_in_single_run = False
        for r in runs:
            if key in r.text:
                new_text = r.text.replace(key, val)
                _set_run_text_with_breaks(r, new_text)
                replaced_in_single_run = True
                total_replaced += 1

        if replaced_in_single_run:
            full_text = paragraph.text
            continue

        # Multi-run split resolution: rebuild spans each iteration & advance search cursor
        search_from = 0
        k_idx = full_text.find(key, search_from)
        while k_idx != -1:
            runs = paragraph.runs
            spans = []
            cur_idx = 0
            for r in runs:
                start = cur_idx
                end = cur_idx + len(r.text)
                spans.append((start, end, r))
                cur_idx = end

            k_end = k_idx + len(key)
            matching_runs = [
                (s_start, s_end, r_obj)
                for s_start, s_end, r_obj in spans
                if s_start < k_end and s_end > k_idx
            ]
            if not matching_runs:
                break

            first_start, _first_end, first_run = matching_runs[0]
            prefix = first_run.text[: max(0, k_idx - first_start)]
            suffix = ""
            if len(matching_runs) == 1 and _first_end > k_end:
                suffix = first_run.text[max(0, k_end - first_start) :]
            _set_run_text_with_breaks(first_run, prefix + val + suffix)

            for other_start, other_end, other_run in matching_runs[1:]:
                if other_end <= k_end:
                    other_run.text = ""
                else:
                    suffix_offset = max(0, k_end - other_start)
                    other_run.text = other_run.text[suffix_offset:]

            total_replaced += 1
            full_text = paragraph.text
            search_from = k_idx + len(val)
            k_idx = full_text.find(key, search_from)

    return total_replaced


def patch_docx_template(
    template_path: str,
    output_path: str,
    text_replacements: dict[str, str] | None = None,
    block_replacements: dict[str, Any] | None = None,
    replacements: dict[str, Any] | None = None,
) -> str:
    """
    In-Place Template Patching:
    Updates an existing Word template document without clearing its body,
    preserving 100% of the Cover Page, shapes, styles, and DrawingML objects.

    Args:
        template_path:      Path to the source .docx template.
        output_path:        Destination path for the patched .docx.
        text_replacements:  Dict of {"{{KEY}}": "Value"} to replace across body, tables, and headers/footers.
        block_replacements: Dict of {"{{BLOCK:ID}}": element_spec} where element_spec can be:
                            - {"type": "table", "rows": ..., "cols": ..., "cells": ...}
                            - {"type": "image", "path": ..., "caption": ...}
                            - {"type": "paragraph", "text": ..., "runs": ...}
                            - list of element specs
        replacements:       Optional unified dict supporting both text and block replacements.

    Returns:
        Absolute path to the saved output file.
    """
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"Template DOCX not found: {template_path}")

    doc = Document(template_path)
    text_rep = dict(text_replacements or {})
    block_rep = dict(block_replacements or {})
    image_rep: Dict[str, Any] = {}
    IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".svg", ".webp", ".gif", ".bmp"}

    def _check_and_register_image(k: str, v: Any) -> bool:
        if isinstance(v, dict) and v.get("type") == "image":
            image_rep[k] = v
            return True
        if isinstance(v, str):
            clean_v = v.strip()
            _, ext = os.path.splitext(clean_v.lower())
            if ext in IMAGE_EXTS and os.path.isfile(clean_v):
                image_rep[k] = {"type": "image", "path": clean_v}
                return True
        k_upper = k.upper()
        if ("IMAGE:" in k_upper or "IMG:" in k_upper) and isinstance(v, str) and os.path.isfile(v.strip()):
            image_rep[k] = {"type": "image", "path": v.strip()}
            return True
        return False

    # Filter incoming replacements
    for k, v in list(text_rep.items()):
        if _check_and_register_image(k, v):
            del text_rep[k]

    if replacements:
        for k, v in replacements.items():
            if _check_and_register_image(k, v):
                continue
            if isinstance(v, (dict, list)):
                block_rep[k] = v
            else:
                text_rep[k] = str(v)

    # 1. Text Replacements in Paragraphs
    if text_rep:
        for p in doc.paragraphs:
            _replace_text_in_paragraph(p, text_rep)

        # In Tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        _replace_text_in_paragraph(p, text_rep)

        # In Headers & Footers
        for sec in doc.sections:
            for p in sec.header.paragraphs:
                _replace_text_in_paragraph(p, text_rep)
            for table in sec.header.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            _replace_text_in_paragraph(p, text_rep)

            for p in sec.footer.paragraphs:
                _replace_text_in_paragraph(p, text_rep)
            for table in sec.footer.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            _replace_text_in_paragraph(p, text_rep)

    # 1.5. Rich-Media Image Replacements
    if image_rep:
        for p in doc.paragraphs:
            for ik, iv in image_rep.items():
                _replace_image_in_paragraph(p, ik, iv)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for ik, iv in image_rep.items():
                            _replace_image_in_paragraph(p, ik, iv)
        for sec in doc.sections:
            for p in sec.header.paragraphs:
                for ik, iv in image_rep.items():
                    _replace_image_in_paragraph(p, ik, iv)
            for table in sec.header.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            for ik, iv in image_rep.items():
                                _replace_image_in_paragraph(p, ik, iv)
            for p in sec.footer.paragraphs:
                for ik, iv in image_rep.items():
                    _replace_image_in_paragraph(p, ik, iv)
            for table in sec.footer.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            for ik, iv in image_rep.items():
                                _replace_image_in_paragraph(p, ik, iv)

    # 2. Block Replacements (Anchors in Document Body)
    if block_rep:
        for block_key, block_spec in block_rep.items():
            # Search for anchor paragraph
            for p in list(doc.paragraphs):
                if block_key in p.text:
                    if isinstance(block_spec, list):
                        for el in block_spec:
                            el_type = el.get("type", "paragraph")
                            if el_type == "paragraph":
                                _write_paragraph(doc, el, anchor_para=p)
                            elif el_type == "image":
                                _embed_image_element(doc, el, anchor_para=p)
                            elif el_type == "table":
                                _write_table(doc, el, anchor_para=p, remove_anchor=False)
                        # Remove anchor paragraph
                        parent = p._p.getparent()
                        if parent is not None:
                            parent.remove(p._p)
                    elif isinstance(block_spec, dict):
                        el_type = block_spec.get("type", "paragraph")
                        if el_type == "table":
                            _write_table(doc, block_spec, anchor_para=p)
                        elif el_type == "image":
                            _embed_image_element(doc, block_spec, anchor_para=p)
                            parent = p._p.getparent()
                            if parent is not None:
                                parent.remove(p._p)
                        elif el_type == "paragraph":
                            _write_paragraph(doc, block_spec, anchor_para=p)
                            parent = p._p.getparent()
                            if parent is not None:
                                parent.remove(p._p)
                    break

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    saved_path = safe_save_docx(doc, output_path)
    return os.path.abspath(saved_path)


# ---------------------------------------------------------------------------
# Public API: Generative Mode (Snapshot → DOCX)
# ---------------------------------------------------------------------------

def write_docx(
    snapshot: dict[str, Any],
    output_path: str,
    template_path: str | None = None,
    theme: str | None = None,
    cover_page: bool = False,
) -> str:
    """
    Write a DOCX file from a JSON snapshot.

    Args:
        snapshot:      Dict produced by docx_reader.read_docx() or declarative generator.
        output_path:   Destination .docx path.
        template_path: Optional path to original DOCX used as style anchor.
        theme:         Optional theme name ('modern_tech', 'executive_classic', 'nghidinh30').
        cover_page:    Whether to inject an executive cover page.

    Returns:
        Absolute path of the written file.
    """
    th = get_theme(theme)
    has_template = bool(template_path and os.path.isfile(template_path))
    if has_template:
        doc = Document(template_path)
        body = doc.element.body
        for child in list(body):
            tag = child.tag
            if tag not in (qn("w:sectPr"),):
                body.remove(child)
        active_font = resolve_document_font(doc, fallback=th.font_primary)
    else:
        doc = Document()
        apply_document_typography(doc, theme=th, configure_page=True, page_size="A4")
        active_font = th.font_primary

    ensure_numbering_definitions(doc, font_name=active_font)

    if cover_page:
        try:
            from .design_system import build_cover_page
            meta = snapshot.get("metadata", {})
            title_meta = meta.get("title") or "TÀI LIỆU KỸ THUẬT"
            sub_meta = meta.get("subtitle", "")
            auth_meta = meta.get("author", "Lead Solution Architect")
            build_cover_page(doc, title=title_meta, subtitle=sub_meta, author=auth_meta, theme=th)
        except Exception:
            pass

    # Initial section layout
    sections_data = snapshot.get("sections", [])
    if sections_data:
        sec = doc.sections[0]
        sd = sections_data[0]
        if sd.get("orientation", "").lower() == "landscape":
            sec.orientation = WD_ORIENT.LANDSCAPE
            w = sec.page_width or Mm(210)
            h = sec.page_height or Mm(297)
            if int(w) < int(h):
                sec.page_width = h
                sec.page_height = w
        if sd.get("page_width_cm"):
            sec.page_width = Cm(sd["page_width_cm"])
        if sd.get("page_height_cm"):
            sec.page_height = Cm(sd["page_height_cm"])
        if sd.get("margin_top_cm") is not None:
            sec.top_margin = Cm(sd["margin_top_cm"])
        if sd.get("margin_bottom_cm") is not None:
            sec.bottom_margin = Cm(sd["margin_bottom_cm"])
        if sd.get("margin_left_cm") is not None:
            sec.left_margin = Cm(sd["margin_left_cm"])
        if sd.get("margin_right_cm") is not None:
            sec.right_margin = Cm(sd["margin_right_cm"])

        # Header configuration
        header_text = sd.get("header_text")
        if header_text:
            header_p = sec.header.paragraphs[0] if sec.header.paragraphs else sec.header.add_paragraph()
            header_p.text = str(header_text)
            header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            header_p.paragraph_format.first_line_indent = Pt(0)
            if header_p.runs:
                apply_run_font(header_p.runs[0], active_font, 8.5, color_rgb=RGBColor(0x94, 0xA3, 0xB8))

        # Dynamic page number in footer
        if sd.get("footer_page_number", False):
            footer = sec.footer
            footer_p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
            footer_p.text = ""
            footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            footer_p.paragraph_format.first_line_indent = Pt(0)
            fldSimple = OxmlElement("w:fldSimple")
            fldSimple.set(qn("w:instr"), "PAGE")
            r = OxmlElement("w:r")
            rPr = OxmlElement("w:rPr")
            set_element_rfonts(rPr, active_font)
            for sz_tag in ("w:sz", "w:szCs"):
                sz = OxmlElement(sz_tag)
                sz.set(qn("w:val"), "20")
                rPr.append(sz)
            t = OxmlElement("w:t")
            t.text = "1"
            r.append(rPr)
            r.append(t)
            fldSimple.append(r)
            footer_p._p.append(fldSimple)

    # Write body elements in sequential stream
    list_tracker = ListContextTracker(doc)
    for element in snapshot.get("body", []):
        elem_type = element.get("type")
        if elem_type == "paragraph":
            _write_paragraph(doc, element, list_tracker=list_tracker, base_font=active_font)
        elif elem_type == "table":
            list_tracker.reset_all_lists()
            _write_table(doc, element, base_font=active_font)
        elif elem_type == "image":
            list_tracker.reset_all_lists()
            _embed_image_element(doc, element, font_name=active_font)
        elif elem_type == "section_break":
            list_tracker.reset_all_lists()
            _apply_section_break(doc, element, base_font=active_font)

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    saved_path = safe_save_docx(doc, output_path)
    return os.path.abspath(saved_path)


def write_docx_from_json_file(
    json_path: str,
    output_path: str,
    template_path: str | None = None,
    theme: str | None = None,
    cover_page: bool = False,
) -> str:
    """Load a JSON snapshot from file and write it to a DOCX."""
    if not os.path.isfile(json_path):
        raise FileNotFoundError(f"JSON snapshot not found: {json_path}")

    with open(json_path, "r", encoding="utf-8") as f:
        snapshot = json.load(f)

    return write_docx(snapshot, output_path, template_path, theme=theme, cover_page=cover_page)


# ---------------------------------------------------------------------------
# Surgical Heading & Diagram Injection API (Backward Compatible)
# ---------------------------------------------------------------------------

def inject_content_into_docx(
    source_docx_path: str,
    spec: dict[str, Any],
    output_path: str | None = None,
) -> str:
    """
    Surgically inject paragraphs, runs, formatting, tables, and images into an existing DOCX
    at a targeted location (e.g. after a heading or placeholder).
    """
    if not os.path.isfile(source_docx_path):
        raise FileNotFoundError(f"Source DOCX not found: {source_docx_path}")

    doc = Document(source_docx_path)

    target_idx: int | None = None
    is_placeholder_mode = False
    placeholder = spec.get("placeholder")
    target_heading = spec.get("target_heading")

    if placeholder:
        for i, p in enumerate(doc.paragraphs):
            if placeholder in p.text:
                target_idx = i
                is_placeholder_mode = True
                break

    if target_idx is None and target_heading:
        for i, p in enumerate(doc.paragraphs):
            if target_heading in p.text:
                target_idx = i
                break
    elif target_idx is None and spec.get("target_element_index") is not None:
        target_idx = int(spec["target_element_index"])

    if target_idx is None:
        target_desc = f"placeholder '{placeholder}'" if placeholder else f"heading '{target_heading}'"
        raise ValueError(f"Target {target_desc} not found in document")

    paragraphs_to_remove = []

    if is_placeholder_mode:
        anchor_para = doc.paragraphs[target_idx]
        paragraphs_to_remove.append(anchor_para)
    else:
        replace_empty = spec.get("replace_empty_after", False)
        curr_idx = target_idx + 1

        if replace_empty:
            while curr_idx < len(doc.paragraphs):
                p_next = doc.paragraphs[curr_idx]
                drawings = p_next._element.findall(".//" + qn("w:drawing"))
                if not p_next.text.strip() and not drawings:
                    paragraphs_to_remove.append(p_next)
                    curr_idx += 1
                else:
                    break

        anchor_para = doc.paragraphs[curr_idx] if curr_idx < len(doc.paragraphs) else None

    # Inject elements
    for el in spec.get("elements", []):
        elem_type = el.get("type", "paragraph")
        if elem_type == "paragraph":
            style_name = el.get("style_name", "Normal")
            style = _resolve_style(doc, style_name)
            if anchor_para is not None:
                p = anchor_para.insert_paragraph_before(style=style)
            else:
                p = doc.add_paragraph(style=style)

            _apply_paragraph_format(p, el)

            # Add images if specified
            for img_info in el.get("images", []):
                _embed_image_element(doc, img_info, anchor_para=p)
                if img_info.get("gap", True):
                    p.add_run("   ")

            # Add runs
            for run_data in el.get("runs", []):
                r = p.add_run(run_data.get("text", ""))
                _apply_run_format(r, run_data)

            if not el.get("runs") and not el.get("images") and el.get("text"):
                p.add_run(el["text"])

        elif elem_type == "table":
            _write_table(doc, el, anchor_para=anchor_para, remove_anchor=False)
        elif elem_type == "image":
            _embed_image_element(doc, el, anchor_para=anchor_para)

    # Remove placeholder or empty paragraphs
    for p_rem in paragraphs_to_remove:
        parent = p_rem._element.getparent()
        if parent is not None:
            parent.remove(p_rem._element)

    dest = os.path.abspath(output_path or source_docx_path)
    if dest == os.path.abspath(source_docx_path):
        bak_path = source_docx_path + ".bak"
        shutil.copy2(source_docx_path, bak_path)

    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    saved_dest = safe_save_docx(doc, dest)
    return saved_dest


def insert_paragraph_at_anchor(
    doc_path: str,
    text: str,
    *,
    after_heading: Optional[str] = None,
    style: str = "Normal",
    bold: bool = False,
    italic: bool = False,
    font_size: Optional[float] = None,
    color: Optional[str] = None,
    font_name: Optional[str] = None,
    output_path: Optional[str] = None,
) -> str:
    """
    Insert a paragraph cleanly after a matched heading (or at document end) while
    inheriting the document's active 4-channel OpenXML font binding.
    """
    if not os.path.isfile(doc_path):
        raise FileNotFoundError(f"Word document not found: {doc_path}")

    doc = Document(doc_path)
    eff_font = font_name or resolve_document_font(doc, fallback="Calibri")

    target_idx: Optional[int] = None
    if after_heading:
        h_clean = after_heading.strip().lower()
        for idx, p in enumerate(doc.paragraphs):
            if p.text and h_clean in p.text.strip().lower():
                target_idx = idx
                break

    resolved_style = _resolve_style(doc, style)
    if target_idx is not None and target_idx < len(doc.paragraphs) - 1:
        anchor_para = doc.paragraphs[target_idx + 1]
        new_p = anchor_para.insert_paragraph_before(style=resolved_style)
    else:
        new_p = doc.add_paragraph(style=resolved_style)

    run = new_p.add_run(str(text))
    apply_run_font(
        run,
        eff_font,
        size_pt=float(font_size) if font_size else None,
        bold=bold if bold else None,
        italic=italic if italic else None,
        color_rgb=_hex_to_rgb(color),
    )

    dest = os.path.abspath(output_path or doc_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    saved_path = safe_save_docx(doc, dest)
    return os.path.abspath(saved_path)


def insert_table_at_anchor(
    doc_path: str,
    headers: List[str],
    rows: List[List[Any]],
    *,
    after_heading: Optional[str] = None,
    theme: Optional[str] = None,
    output_path: Optional[str] = None,
) -> str:
    """
    Insert a clean, styled OpenXML table (with cantSplit, tblHeader, borders, padding,
    heuristic widths, and inherited document typography) after a matched heading.
    """
    if not os.path.isfile(doc_path):
        raise FileNotFoundError(f"Word document not found: {doc_path}")
    if not isinstance(headers, list) or not isinstance(rows, list):
        raise ValueError("'headers' and 'rows' must be lists")

    doc = Document(doc_path)
    doc_font = resolve_document_font(doc, fallback="Calibri")
    if theme:
        th = get_theme(theme)
    else:
        base_th = THEME_NGHIDINH30 if "times" in doc_font.lower() else THEME_MODERN_TECH
        th = DocxTheme(
            name=base_th.name,
            font_primary=doc_font,
            font_heading=doc_font,
            font_code=base_th.font_code,
            body_size_pt=base_th.body_size_pt,
            color_primary=base_th.color_primary,
            color_accent=base_th.color_accent,
            color_body=base_th.color_body,
            color_muted=base_th.color_muted,
            table_header_fill=base_th.table_header_fill,
            table_header_text=base_th.table_header_text,
            table_zebra_fill=base_th.table_zebra_fill,
            table_border_color=base_th.table_border_color,
        )

    num_cols = max(1, len(headers), max((len(r) for r in rows), default=1))
    table = doc.add_table(rows=len(rows) + 1, cols=num_cols)
    table.autofit = False

    matrix_for_widths: List[List[str]] = [[str(h) for h in headers]]
    for c_idx, h in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        p = cell.paragraphs[0]
        for old_r in list(p.runs):
            p._p.remove(old_r._r)
        p.add_run(str(h))

    for r_idx, data_row in enumerate(rows, start=1):
        row_strs: List[str] = []
        for c_idx in range(num_cols):
            val = data_row[c_idx] if c_idx < len(data_row) else ""
            s_val = str(val)
            row_strs.append(s_val)
            cell = table.rows[r_idx].cells[c_idx]
            p = cell.paragraphs[0]
            for old_r in list(p.runs):
                p._p.remove(old_r._r)
            render_inline_markdown_runs(
                p,
                s_val,
                font_name=th.font_primary,
                font_size_pt=9.0,
                color_rgb=th.hex_to_rgb(th.color_body),
                font_code=th.font_code,
            )
        matrix_for_widths.append(row_strs)

    format_table_modern_clean(table, theme=th)

    try:
        sec = doc.sections[-1]
        pw = sec.page_width or Mm(210)
        lm = sec.left_margin or Cm(2.5)
        rm = sec.right_margin or Cm(2.0)
        avail_w = max(4000, int((int(pw) - int(lm) - int(rm)) / 635))
    except Exception:
        avail_w = 9355

    col_widths_twips = calculate_heuristic_column_widths(matrix_for_widths, total_width_twips=avail_w)
    if col_widths_twips:
        tblGrid = table._tbl.tblGrid
        if tblGrid is not None:
            for cg in list(tblGrid):
                tblGrid.remove(cg)
            for w_tw in col_widths_twips:
                tblGrid.append(parse_xml(f'<w:gridCol {NS_W} w:w="{w_tw}"/>'))
        for row in table.rows:
            for c_idx, cell in enumerate(row.cells):
                if c_idx < len(col_widths_twips):
                    cell.width = Inches(col_widths_twips[c_idx] / 1440.0)

    if after_heading:
        h_clean = after_heading.strip().lower()
        for p in doc.paragraphs:
            if p.text and h_clean in p.text.strip().lower():
                p._p.addnext(table._tbl)
                break

    dest = os.path.abspath(output_path or doc_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    saved_path = safe_save_docx(doc, dest)
    return os.path.abspath(saved_path)


def inject_diagram_into_docx(
    source_docx_path: str | None = None,
    diagram_spec: dict[str, Any] | None = None,
    output_path: str | None = None,
    *,
    docx_path: str | None = None,
    png_path: str | None = None,
    heading: str | None = None,
    placeholder: str | None = None,
    caption: str | dict[str, Any] | None = None,
    width_cm: float | None = None,
    height_cm: float | None = None,
    max_height_cm: float | None = None,
) -> str:
    """
    Convenience wrapper to inject a diagram into a DOCX at a target location with keepNext chaining.
    """
    doc_target = source_docx_path or docx_path
    if not doc_target:
        raise ValueError("Missing required DOCX path (source_docx_path or docx_path)")

    try:
        doc_font = resolve_document_font(Document(doc_target), fallback="Calibri")
    except Exception:
        doc_font = "Calibri"

    if diagram_spec is None:
        diagram_spec = {}
    else:
        diagram_spec = dict(diagram_spec)

    if png_path:
        diagram_spec.setdefault("image_path", png_path)
    if heading:
        diagram_spec.setdefault("target_heading", heading)
    if placeholder:
        diagram_spec.setdefault("placeholder", placeholder)
    if caption:
        diagram_spec.setdefault("caption_template", caption)
    if width_cm is not None:
        diagram_spec.setdefault("width_cm", width_cm)
    if height_cm is not None:
        diagram_spec.setdefault("height_cm", height_cm)
    elif max_height_cm is not None:
        diagram_spec.setdefault("height_cm", max_height_cm)

    image_path = diagram_spec.get("image_path")
    if not image_path or not os.path.isfile(image_path):
        raise FileNotFoundError(f"Diagram image not found: {image_path}")

    width_cm_val = diagram_spec.get("width_cm", 14.0)
    height_cm_val = diagram_spec.get("height_cm")

    cap_template = diagram_spec.get("caption_template")
    caption_text = ""
    description_text = ""
    cap_style: dict[str, Any] = {}
    desc_style: dict[str, Any] = {}

    if isinstance(cap_template, str):
        caption_text = cap_template
    elif isinstance(cap_template, dict):
        caption_text = cap_template.get("caption", "")
        description_text = cap_template.get("description", "")
        cap_style = cap_template.get("style", {})
        desc_style = cap_template.get("description_style", {})

    has_caption = bool(caption_text.strip())
    has_description = bool(description_text)

    elements: list[dict[str, Any]] = []

    # 1. Image paragraph
    elements.append({
        "type": "paragraph",
        "alignment": "CENTER",
        "space_before_pt": 6,
        "space_after_pt": 4,
        "keep_next": has_caption or has_description,
        "images": [{
            "path": image_path,
            "width_cm": width_cm_val,
            "height_cm": height_cm_val,
            "keep_next": has_caption or has_description,
        }],
    })

    # 2. Caption paragraph
    if has_caption:
        elements.append({
            "type": "paragraph",
            "alignment": cap_style.get("caption_alignment", "CENTER"),
            "space_before_pt": cap_style.get("space_before_pt", 4),
            "space_after_pt": cap_style.get("space_after_pt", 6 if has_description else 12),
            "keep_next": has_description,
            "runs": [{
                "text": caption_text,
                "bold": cap_style.get("caption_bold", False),
                "italic": cap_style.get("caption_italic", True),
                "font_name": cap_style.get("font_name", doc_font),
                "font_size": cap_style.get("caption_font_size", 10.0),
                "font_color": cap_style.get("caption_color", "#595959"),
            }],
        })

    # 3. Description paragraph(s)
    if has_description:
        desc_paragraphs = [description_text] if isinstance(description_text, str) else list(description_text)
        for d_idx, d_text in enumerate(desc_paragraphs):
            is_last = (d_idx == len(desc_paragraphs) - 1)
            elements.append({
                "type": "paragraph",
                "alignment": desc_style.get("alignment", "JUSTIFY"),
                "space_before_pt": desc_style.get("space_before_pt", 3),
                "space_after_pt": desc_style.get("space_after_pt", 12 if is_last else 4),
                "left_indent_pt": desc_style.get("left_indent_pt", 0),
                "keep_next": not is_last,
                "runs": [{
                    "text": d_text,
                    "bold": False,
                    "italic": False,
                    "font_name": desc_style.get("font_name", doc_font),
                    "font_size": desc_style.get("font_size", 10.5),
                    "font_color": desc_style.get("font_color", "#262626"),
                }],
            })

    injection_spec = {
        "placeholder": diagram_spec.get("placeholder"),
        "target_heading": diagram_spec.get("target_heading"),
        "target_element_index": diagram_spec.get("target_element_index"),
        "replace_empty_after": diagram_spec.get("replace_empty_after", False),
        "elements": elements,
    }

    return inject_content_into_docx(doc_target, injection_spec, output_path)
