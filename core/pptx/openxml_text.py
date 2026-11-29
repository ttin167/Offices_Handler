"""core.pptx.openxml_text — OpenXML Run-Level Formatting, Sanitization & Slide Setup."""

# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import sys
import time
from typing import Any, Dict, List, Optional, Tuple, Union

try:
    from PIL import Image
except ImportError:
    Image = None  # type: ignore

from lxml import etree
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

import pptx
from pptx import Presentation
from pptx.presentation import Presentation as PresentationType
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from .themes import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def set_paragraph_text_clean(
    paragraph: Any,
    text: str,
    font_size_pt: float = 14.0,
    is_bold: bool = False,
    is_italic: bool = False,
    color: Optional[Union[RGBColor, str]] = None,
    font_name: str = "Arial"
) -> Any:
    """
    Populates a paragraph with text runs conforming strictly to PPTX_INV_09 (Run-Level Formatting
    Supremacy) and PPTX_INV_10 (Default Pure Black Typography).
    Supports inline LaTeX math ($...$) via pptx_math.
    """
    # 1. Clean existing runs in paragraph to prevent ghost runs
    for r in list(paragraph._p.findall(f'.//{{{A_NS}}}r')):
        paragraph._p.remove(r)

    # 2. Strip defRPr bold/color locks from paragraph
    pPr = paragraph._p.find(f'{{{A_NS}}}pPr')
    if pPr is not None:
        defRPr = pPr.find(f'{{{A_NS}}}defRPr')
        if defRPr is not None:
            if 'b' in defRPr.attrib:
                del defRPr.attrib['b']
            if 'i' in defRPr.attrib:
                del defRPr.attrib['i']
            for sf in defRPr.findall(f'{{{A_NS}}}solidFill'):
                defRPr.remove(sf)

    hex_clr = "000000"
    if isinstance(color, RGBColor):
        hex_clr = f"{color[0]:02X}{color[1]:02X}{color[2]:02X}"
    elif isinstance(color, str):
        hex_clr = color.lstrip("#")

    if "$" in text:
        try:
            from .math import add_math_text_to_paragraph
        except (ImportError, ValueError):
            try:
                from core.pptx.math import add_math_text_to_paragraph
            except (ImportError, ValueError):
                from core.pptx.math import add_math_text_to_paragraph  # type: ignore
        add_math_text_to_paragraph(
            paragraph,
            text,
            base_sz=round(font_size_pt * 100),
            is_bold=is_bold,
            color=hex_clr,
            typeface=font_name
        )
        return paragraph
    else:
        run = paragraph.add_run()
        run.text = text
        run.font.name = font_name
        run.font.size = Pt(font_size_pt)
        run.font.bold = is_bold
        run.font.italic = is_italic
        if isinstance(color, RGBColor):
            run.font.color.rgb = color
        elif isinstance(color, str):
            h = color.lstrip("#")
            run.font.color.rgb = RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
        else:
            run.font.color.rgb = RGBColor(0, 0, 0)
        return run


def sanitize_openxml_presentation(prs: Any) -> int:
    """
    Sanitizes an entire PowerPoint presentation against DrawingML / OpenXML defects.
    Conforms to:
    - PPTX_INV_09: Run-Level Formatting Supremacy (strips b="1", b="0", solidFill from defRPr)
    - PPTX_INV_10: Default Pure Black Typography (replaces legacy palette #0F294A, #475569 with #000000)
    - PPTX_INV_11: Slide Numbering Freedom (sets clean run-level black 12pt Arial formatting)
    - PPTX_INV_13: AlternateContent Ghost Shape Pruning (removes orphan AlternateContent blocks)
    """
    sanitized_count = 0
    for slide in prs.slides:
        # 1. Prune ghost AlternateContent in spTree (PPTX_INV_13)
        sp_tree = slide._element.spTree
        for child in list(sp_tree):
            if child.tag.endswith('AlternateContent'):
                xml_str = etree.tostring(child).decode('utf-8', errors='ignore')
                if '0F294A' in xml_str.upper() or '475569' in xml_str.upper() or 'PTC' in xml_str:
                    sp_tree.remove(child)
                    sanitized_count += 1

        # 2. Inspect all shapes for slide numbers (PPTX_INV_11)
        for shape in slide.shapes:
            if 'slide number' in shape.name.lower() or 'date placeholder' in shape.name.lower() or (
                shape.has_text_frame and shape.text.strip().isdigit() and len(shape.text.strip()) <= 3 and shape.name.startswith('Slide Number')
            ) or (shape.is_placeholder and hasattr(shape, 'placeholder_format') and shape.placeholder_format.type == 12):
                for p in shape._element.findall(f'.//{{{A_NS}}}p'):
                    pPr = p.find(f'{{{A_NS}}}pPr')
                    if pPr is not None:
                        defRPr = pPr.find(f'{{{A_NS}}}defRPr')
                        if defRPr is not None:
                            for sf in defRPr.findall(f'{{{A_NS}}}solidFill'):
                                defRPr.remove(sf)
                                sanitized_count += 1
                            if 'b' in defRPr.attrib:
                                del defRPr.attrib['b']
                                sanitized_count += 1
                            if 'i' in defRPr.attrib:
                                del defRPr.attrib['i']
                    for r in p.findall(f'{{{A_NS}}}r'):
                        rPr = r.find(f'{{{A_NS}}}rPr')
                        if rPr is None:
                            rPr = parse_xml(f'<a:rPr {nsdecls("a")}/>')
                            r.insert(0, rPr)
                        rPr.set('sz', '1200')
                        rPr.set('b', '0')
                        rPr.set('i', '0')
                        for sf in rPr.findall(f'{{{A_NS}}}solidFill'):
                            rPr.remove(sf)
                        rPr.append(parse_xml(f'<a:solidFill {nsdecls("a")}><a:srgbClr val="000000"/></a:solidFill>'))
                        for lat in rPr.findall(f'{{{A_NS}}}latin'):
                            rPr.remove(lat)
                        rPr.append(parse_xml(f'<a:latin {nsdecls("a")} typeface="Arial"/>'))
                        sanitized_count += 1

        # 3. Universal Slide Paragraph Sanitization (PPTX_INV_09 & PPTX_INV_10)
        for p in slide._element.findall(f'.//{{{A_NS}}}p'):
            pPr = p.find(f'{{{A_NS}}}pPr')
            if pPr is not None:
                defRPr = pPr.find(f'{{{A_NS}}}defRPr')
                if defRPr is not None:
                    if 'b' in defRPr.attrib:
                        del defRPr.attrib['b']
                        sanitized_count += 1
                    if 'i' in defRPr.attrib:
                        del defRPr.attrib['i']
                    for sf in defRPr.findall(f'{{{A_NS}}}solidFill'):
                        for clr in sf.findall(f'.//{{{A_NS}}}srgbClr'):
                            if clr.attrib.get('val', '').upper() in ['0F294A', '475569', '64748B']:
                                defRPr.remove(sf)
                                sanitized_count += 1
                                break

            # Clean runs: replace legacy hardcoded navy/slate colors in rPr with pure black
            for r in p.findall(f'{{{A_NS}}}r'):
                rPr = r.find(f'{{{A_NS}}}rPr')
                if rPr is not None:
                    for clr in rPr.findall(f'.//{{{A_NS}}}srgbClr'):
                        if clr.attrib.get('val', '').upper() in ['0F294A', '475569']:
                            clr.attrib['val'] = '000000'
                            sanitized_count += 1

    return sanitized_count


# ---------------------------------------------------------------------------
# Resilience & File Lock Management
# ---------------------------------------------------------------------------

def safe_save_pptx(prs: PresentationType, target_path: str) -> str:
    """
    Saves a PowerPoint presentation. If the target file is locked by MS PowerPoint,
    gracefully saves to a timestamped or fallback path to prevent crash (PPTX_INV_07).
    Automatically runs OpenXML pre-save sanitization to enforce PPTX_INV_09, 10, 11, 13.
    """
    # Enforce OpenXML Invariants before saving
    sanitize_openxml_presentation(prs)

    target_path = os.path.abspath(target_path)
    os.makedirs(os.path.dirname(target_path), exist_ok=True)

    try:
        prs.save(target_path)
        return target_path
    except PermissionError:
        base, ext = os.path.splitext(target_path)
        ts = int(time.time())
        fallback_path = f"{base}_updated_{ts}{ext}"
        print(f"[WARN] File is locked by PowerPoint: {target_path}", file=sys.stderr)
        print(f"[INFO] Saving safely to fallback: {fallback_path}", file=sys.stderr)
        prs.save(fallback_path)
        return fallback_path


# ---------------------------------------------------------------------------
# Presentation Initialization
# ---------------------------------------------------------------------------

def init_presentation(template_path: Optional[str] = None) -> PresentationType:
    """
    Initializes a PowerPoint presentation. Enforces 16:9 widescreen format (PPTX_INV_01).
    Inherits Slide Master if template_path is provided (PPTX_INV_03).
    """
    if template_path and os.path.isfile(template_path):
        prs = Presentation(template_path)
    else:
        prs = Presentation()

    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    return prs


def _apply_slide_background(slide: Any, color: RGBColor) -> None:
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _calculate_image_fit(
    image_path: str,
    box_left: float,
    box_top: float,
    box_width: float,
    box_height: float,
) -> Tuple[float, float, float, float]:
    """Calculates aspect-ratio locked (x, y, w, h) in inches mathematically centered inside bounding box."""
    orig_w, orig_h = 1000, 600
    if Image is not None and os.path.isfile(image_path):
        try:
            with Image.open(image_path) as im:
                orig_w, orig_h = im.size
        except Exception:
            pass

    if orig_h <= 0:
        orig_h = 600

    aspect = orig_w / float(orig_h)
    box_aspect = box_width / max(0.1, box_height)

    if aspect >= box_aspect:
        final_w = box_width
        final_h = box_width / aspect
    else:
        final_h = box_height
        final_w = box_height * aspect

    final_x = box_left + (box_width - final_w) / 2.0
    final_y = box_top + (box_height - final_h) / 2.0
    return final_x, final_y, final_w, final_h


def _format_bullet_paragraph(
    p: Any,
    item: Union[str, Tuple[Any, ...], Dict[str, Any]],
    theme: Dict[str, Any],
    font_size_pt: float = 15.5,
    prefix_color: Optional[RGBColor] = None,
    bullet_color: Optional[RGBColor] = None,
    body_color: Optional[RGBColor] = None,
) -> None:
    """Formats bullet paragraph with high-contrast prefix runs, inline math support, and zero text overflow."""
    p.space_after = Pt(max(3.0, font_size_pt * 0.35))
    p.line_spacing = 1.15
    p.alignment = PP_ALIGN.LEFT

    # Strip any defRPr locks
    pPr = p._p.find(f'{{{A_NS}}}pPr')
    if pPr is not None:
        defRPr = pPr.find(f'{{{A_NS}}}defRPr')
        if defRPr is not None:
            if 'b' in defRPr.attrib:
                del defRPr.attrib['b']
            if 'i' in defRPr.attrib:
                del defRPr.attrib['i']
            for sf in defRPr.findall(f'{{{A_NS}}}solidFill'):
                defRPr.remove(sf)

    prefix = ""
    body = ""
    level = 0

    if isinstance(item, (tuple, list)):
        if len(item) == 2:
            if isinstance(item[1], int):
                body, level = str(item[0]), item[1]
            else:
                prefix, body = str(item[0]), str(item[1])
        elif len(item) >= 3:
            prefix, body, level = str(item[0]), str(item[1]), int(item[2])
    elif isinstance(item, dict):
        prefix = str(item.get("prefix", item.get("title", "")))
        body = str(item.get("text", item.get("body", item.get("desc", ""))))
        level = int(item.get("level", 0))
    elif isinstance(item, str):
        # Match markdown bold prefix like "**Prefix:** Body" or "**Prefix**: Body"
        m_bold = re.match(r'^\*\*(.*?)\*\*[:\s]*(.*)$', item.strip())
        if m_bold:
            prefix = m_bold.group(1).strip()
            body = m_bold.group(2).strip()
        else:
            # Chỉ tách tại dấu ':' có khoảng trắng phía sau (:\s+), bỏ qua '16:9', ':8000', '<w:num>', 'w:id'
            # Đồng thời xử lý đúng câu có 2 dấu hai chấm:
            # Chuẩn Widescreen 16:9 (PPTX_INV_01): Kích thước slide mặc định...
            m_colon = re.match(r"^([^<>]{2,45}?):\s+(.+)$", item.strip())
            if m_colon and not any(m_colon.group(1).lower().startswith(p) for p in ("http", "https")):
                prefix = m_colon.group(1).strip()
                body = m_colon.group(2).strip()
            else:
                body = item.strip()

    p.level = min(level, 2)
    eff_size = font_size_pt if p.level == 0 else max(11.0, font_size_pt - 2.0)

    # Bullet dot run
    r_dot = p.add_run()
    r_dot.text = "•  " if p.level == 0 else "   –  "
    r_dot.font.name = theme.get("font_body", "Calibri")
    r_dot.font.size = Pt(eff_size)
    r_dot.font.bold = True
    r_dot.font.color.rgb = bullet_color or theme.get("accent_color", RGBColor(37, 99, 235))

    # Prefix run (bold)
    if prefix:
        clean_pre = prefix.rstrip(":") + ": "
        if "$" in clean_pre:
            try:
                from .math import add_math_text_to_paragraph
            except (ImportError, ValueError):
                try:
                    from core.pptx.math import add_math_text_to_paragraph
                except (ImportError, ValueError):
                    from core.pptx.math import add_math_text_to_paragraph  # type: ignore
            add_math_text_to_paragraph(
                p,
                clean_pre,
                base_sz=round(eff_size * 100),
                is_bold=True,
                color="000000" if prefix_color is None else (
                    f"{prefix_color[0]:02X}{prefix_color[1]:02X}{prefix_color[2]:02X}"
                    if isinstance(prefix_color, RGBColor) else str(prefix_color).lstrip("#")
                ),
                typeface=theme.get("font_body", "Calibri")
            )
        else:
            r_pre = p.add_run()
            r_pre.text = clean_pre
            r_pre.font.name = theme.get("font_body", "Calibri")
            r_pre.font.size = Pt(eff_size)
            r_pre.font.bold = True
            r_pre.font.color.rgb = prefix_color or theme.get("title_color", RGBColor(0, 0, 0))

    # Body run (regular, with math parsing if $ present)
    if "$" in body:
        try:
            from .math import add_math_text_to_paragraph
        except (ImportError, ValueError):
            try:
                from core.pptx.math import add_math_text_to_paragraph
            except (ImportError, ValueError):
                from core.pptx.math import add_math_text_to_paragraph  # type: ignore
        add_math_text_to_paragraph(
            p,
            body,
            base_sz=round(eff_size * 100),
            is_bold=False,
            color="000000" if body_color is None else (
                f"{body_color[0]:02X}{body_color[1]:02X}{body_color[2]:02X}"
                if isinstance(body_color, RGBColor) else str(body_color).lstrip("#")
            ),
            typeface=theme.get("font_body", "Calibri")
        )
    else:
        r_body = p.add_run()
        r_body.text = body
        r_body.font.name = theme.get("font_body", "Calibri")
        r_body.font.size = Pt(eff_size)
        r_body.font.bold = False
        r_body.font.color.rgb = body_color or theme.get("text_color", RGBColor(0, 0, 0))


def _clean_slide_content(slide: Any) -> None:
    """Removes existing content shapes from a template slide while preserving master branding and placeholders."""
    to_delete = []
    for sh in slide.shapes:
        if sh.name == 'Rectangle 1' and sh.top < 100000:
            continue
        if sh.name == 'Picture 2' and sh.left == 0:
            continue
        if sh.is_placeholder and hasattr(sh, 'placeholder_format') and sh.placeholder_format.type == 12:
            continue
        if 'Slide Number' in sh.name:
            continue
        to_delete.append(sh)
    for sh in to_delete:
        sp = sh._element
        parent = sp.getparent()
        if parent is not None:
            parent.remove(sp)


def _update_slide_number(slide: Any, num: int, theme: Dict[str, Any]) -> None:
    """Updates slide number placeholder conforming strictly to PPTX_INV_11 (Slide Numbering Freedom)."""
    for sh in slide.shapes:
        if 'Slide Number' in sh.name or (sh.is_placeholder and hasattr(sh, 'placeholder_format') and sh.placeholder_format.type == 12):
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            # Strip defRPr lock
            pPr = p._p.find(f'{{{A_NS}}}pPr')
            if pPr is not None:
                defRPr = pPr.find(f'{{{A_NS}}}defRPr')
                if defRPr is not None:
                    pPr.remove(defRPr)
            run = p.add_run()
            run.text = str(num)
            run.font.name = "Arial"
            run.font.size = Pt(12)
            run.font.bold = False
            run.font.italic = False
            run.font.color.rgb = RGBColor(0, 0, 0)


def _prepare_slide(
    prs: PresentationType,
    theme: Dict[str, Any],
    target_slide: Optional[Any] = None,
) -> Any:
    """Prepares a slide either by cleaning an existing target_slide or adding a new blank slide."""
    if target_slide is not None:
        _clean_slide_content(target_slide)
        return target_slide
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    _apply_slide_background(slide, theme["bg_color"])
    return slide


def _add_slide_header(
    slide: Any,
    title: str,
    subtitle: Optional[str],
    theme: Dict[str, Any],
    banner: Optional[str] = None,
) -> float:
    """Adds a standard or 2-tier top banner/title block to a slide. Returns top_y in inches for body content."""
    # Detect if slide has template header branding (logo or top bar)
    has_branding = any(
        (sh.name == 'Rectangle 1' and sh.top < 100000) or (sh.name == 'Picture 2' and sh.left == 0)
        for sh in slide.shapes
    )

    if banner:
        # Deduplicate banner if descriptive part is identical to title
        if title:
            clean_b = re.sub(r"^(?:PHẦN|CHƯƠNG|PART|CHAPTER)\s+\d+\s*[:\.]?\s*", "", banner, flags=re.IGNORECASE).strip()
            clean_t = re.sub(r"^(?:(?:[0-9]+|[IVXLCDM]+)\.\s*)", "", title).strip()
            if clean_b and clean_t and (clean_b.lower() == clean_t.lower() or clean_t.lower() in clean_b.lower() or clean_b.lower() in clean_t.lower()):
                tag_match = re.match(r"^((?:PHẦN|CHƯƠNG|PART|CHAPTER)\s+\d+)", banner, flags=re.IGNORECASE)
                banner = tag_match.group(1).upper() if tag_match else None

    title_len = len((title or "").strip())
    if title_len > 85:
        title_pt = 21
        extra_y = 0.22
    elif title_len > 55:
        title_pt = 24
        extra_y = 0.12
    else:
        title_pt = 28
        extra_y = 0.0

    if banner:
        if has_branding:
            # Banner positioned cleanly to the right of logo
            tb_banner = slide.shapes.add_textbox(Inches(2.0), Inches(0.12), Inches(9.5), Inches(0.6))
            tf_b = tb_banner.text_frame
            tf_b.word_wrap = True
            tf_b.margin_left = Inches(0)
            tf_b.margin_top = Inches(0)
            p_b = tf_b.paragraphs[0]
            set_paragraph_text_clean(
                p_b, banner, font_size_pt=24, is_bold=True,
                color=theme.get("accent_color", RGBColor(0, 81, 226)),
                font_name=theme.get("font_heading", "Tahoma")
            )

            # Title positioned below banner with adaptive size for long headings
            tb_title = slide.shapes.add_textbox(Inches(0.8), Inches(0.89), Inches(11.85), Inches(0.65 + extra_y))
            tf_t = tb_title.text_frame
            tf_t.word_wrap = True
            tf_t.margin_left = Inches(0)
            tf_t.margin_top = Inches(0)
            p_t = tf_t.paragraphs[0]
            set_paragraph_text_clean(
                p_t, title, font_size_pt=title_pt, is_bold=True,
                color=theme.get("title_color", RGBColor(0, 0, 0)),
                font_name=theme.get("font_heading", "Tahoma")
            )

            if subtitle:
                p_sub = tf_t.add_paragraph()
                set_paragraph_text_clean(
                    p_sub, subtitle, font_size_pt=13, is_bold=False,
                    color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
                    font_name=theme.get("font_body", "Calibri")
                )
                return round(1.85 + extra_y, 2)
            return round(1.66 + extra_y, 2)
        else:
            # Standard canvas 2-tier banner
            tb_banner = slide.shapes.add_textbox(Inches(0.8), Inches(0.2), Inches(11.733), Inches(0.55))
            tf_b = tb_banner.text_frame
            tf_b.word_wrap = True
            tf_b.margin_left = Inches(0)
            tf_b.margin_top = Inches(0)
            p_b = tf_b.paragraphs[0]
            p_b.alignment = PP_ALIGN.CENTER
            set_paragraph_text_clean(
                p_b, banner, font_size_pt=20, is_bold=True,
                color=theme.get("accent_color", RGBColor(0, 81, 226)),
                font_name=theme.get("font_heading", "Tahoma")
            )

            tb_sub = slide.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(11.733), Inches(0.7 + extra_y))
            tf_s = tb_sub.text_frame
            tf_s.word_wrap = True
            tf_s.margin_left = Inches(0)
            tf_s.margin_top = Inches(0)
            p_s = tf_s.paragraphs[0]
            set_paragraph_text_clean(
                p_s, title, font_size_pt=title_pt, is_bold=True,
                color=theme.get("title_color", RGBColor(0, 0, 0)),
                font_name=theme.get("font_heading", "Tahoma")
            )

            if subtitle:
                p2 = tf_s.add_paragraph()
                p2.space_before = Pt(3)
                set_paragraph_text_clean(
                    p2, subtitle, font_size_pt=13, is_bold=False,
                    color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
                    font_name=theme.get("font_body", "Calibri")
                )
                return round(1.85 + extra_y, 2)
            return round(1.66 + extra_y, 2)
    else:
        tx_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.7), Inches(1.2 + extra_y))
        tf = tx_box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0)
        tf.margin_top = Inches(0)

        p = tf.paragraphs[0]
        set_paragraph_text_clean(
            p, title, font_size_pt=title_pt, is_bold=True,
            color=theme.get("title_color", RGBColor(0, 0, 0)),
            font_name=theme.get("font_heading", "Tahoma")
        )

        if subtitle:
            p2 = tf.add_paragraph()
            p2.space_before = Pt(4)
            set_paragraph_text_clean(
                p2, subtitle, font_size_pt=13, is_bold=False,
                color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
                font_name=theme.get("font_body", "Calibri")
            )
            return round(1.9 + extra_y, 2)
        return round(1.7 + extra_y, 2)
