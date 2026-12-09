"""core.pptx.slide_builders — Standard & Device-Mockup Slide Builders (16:9)."""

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

from .themes import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN, _resolve_asset_path, get_theme
from .openxml_text import (
    A_NS,
    _add_slide_header,
    _apply_slide_background,
    _calculate_image_fit,
    _clean_slide_content,
    _format_bullet_paragraph,
    _prepare_slide,
    _update_slide_number,
    set_paragraph_text_clean,
)

def add_title_slide(
    prs: PresentationType,
    title: str,
    subtitle: Optional[str] = None,
    presenter: Optional[str] = None,
    date_str: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a premium Widescreen Title Slide."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)

    # Decorative Accent Bar
    accent_bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(1.0), Inches(2.2), Inches(0.15), Inches(3.0)
    )
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = theme["accent_color"]
    accent_bar.line.color.rgb = theme["accent_color"]

    # Main text container
    tx_box = slide.shapes.add_textbox(Inches(1.4), Inches(2.0), Inches(10.5), Inches(3.5))
    tf = tx_box.text_frame
    tf.word_wrap = True

    # Title
    p_title = tf.paragraphs[0]
    set_paragraph_text_clean(
        p_title, title, font_size_pt=40, is_bold=True,
        color=theme.get("title_color", RGBColor(0, 0, 0)),
        font_name=theme["font_heading"]
    )

    # Subtitle
    if subtitle:
        p_sub = tf.add_paragraph()
        p_sub.space_before = Pt(14)
        set_paragraph_text_clean(
            p_sub, subtitle, font_size_pt=20, is_bold=False,
            color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    # Presenter & Meta info
    meta_parts = []
    if presenter:
        meta_parts.append(presenter)
    if date_str:
        meta_parts.append(date_str)

    if meta_parts:
        p_meta = tf.add_paragraph()
        p_meta.space_before = Pt(28)
        set_paragraph_text_clean(
            p_meta, "  |  ".join(meta_parts), font_size_pt=14, is_bold=True,
            color=theme.get("accent_color", RGBColor(0, 81, 226)),
            font_name=theme["font_body"]
        )

    return slide


def add_chapter_slide(
    prs: PresentationType,
    chapter_num: str,
    title: str,
    subtitle: Optional[str] = None,
    theme_name: str = "thesis_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a prominent Chapter Transition / Divider slide."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)

    # Decorative Accent Bar
    accent_bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(1.2), Inches(2.2), Inches(0.18), Inches(2.8)
    )
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = theme["accent_color"]
    accent_bar.line.color.rgb = theme["accent_color"]

    # Main text box
    tx_box = slide.shapes.add_textbox(Inches(1.7), Inches(2.0), Inches(10.2), Inches(3.2))
    tf = tx_box.text_frame
    tf.word_wrap = True

    # Chapter Number / Category
    p_num = tf.paragraphs[0]
    set_paragraph_text_clean(
        p_num, chapter_num.upper(), font_size_pt=18, is_bold=True,
        color=theme.get("accent_color", RGBColor(0, 81, 226)),
        font_name=theme["font_heading"]
    )

    # Chapter Title
    p_title = tf.add_paragraph()
    p_title.space_before = Pt(10)
    set_paragraph_text_clean(
        p_title, title, font_size_pt=36, is_bold=True,
        color=theme.get("title_color", RGBColor(0, 0, 0)),
        font_name=theme["font_heading"]
    )

    # Subtitle
    if subtitle:
        p_sub = tf.add_paragraph()
        p_sub.space_before = Pt(12)
        set_paragraph_text_clean(
            p_sub, subtitle, font_size_pt=16, is_bold=False,
            color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    return slide


def add_content_slide(
    prs: PresentationType,
    title: str,
    bullets: List[Any],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    bullet_font_size: float = 17.0,
    use_card: bool = True,
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a Content Slide with hierarchical multi-level bullets in an adaptively sized, centered card."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    content_top = top_y + 0.08
    max_available_h = max(3.5, 7.0 - content_top)

    b_count = len(bullets)
    total_chars = 0
    estimated_lines = 0
    for b in bullets:
        b_text = str(b.get("text", b) if isinstance(b, dict) else (b[1] if isinstance(b, (tuple, list)) and len(b) > 1 else b))
        total_chars += len(b_text)
        # 11.7in card width holds ~80-90 characters per line at 16-19pt
        lines_for_bullet = max(1, (len(b_text) + 75) // 80)
        estimated_lines += lines_for_bullet

    # Dynamic 2-Tier font sizing & vertical spacing calculation
    effective_font_size = bullet_font_size
    space_after_pt = 8.0
    if bullet_font_size in (16.5, 17.0) and bullets:
        if b_count <= 2 and total_chars < 220:
            effective_font_size = 19.5
            space_after_pt = 18.0
        elif b_count <= 3 and total_chars < 350:
            effective_font_size = 18.0
            space_after_pt = 14.0
        elif b_count <= 5 and total_chars < 500:
            effective_font_size = 16.5
            space_after_pt = 10.0
        elif b_count <= 7:
            effective_font_size = 15.0
            space_after_pt = 6.0
        else:
            effective_font_size = 13.5
            space_after_pt = 4.0

    # Calculate proportional card height and center it symmetrically!
    line_h_in = (effective_font_size * 1.35) / 72.0
    space_after_in = (space_after_pt * max(0, b_count - 1)) / 72.0
    card_padding_in = 0.8
    needed_content_h = (estimated_lines * line_h_in) + space_after_in + card_padding_in

    if use_card:
        # Adaptive Card Height: if content needs less height, shrink card and center vertically for perfect symmetry
        if b_count <= 4 and needed_content_h < (max_available_h * 0.78):
            card_h = max(2.3, min(max_available_h, needed_content_h + 0.4))
            card_top = content_top + (max_available_h - card_h) / 2.0
            v_anchor = MSO_ANCHOR.MIDDLE
        else:
            card_h = max_available_h
            card_top = content_top
            v_anchor = MSO_ANCHOR.TOP

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(0.8), Inches(card_top), Inches(11.733), Inches(card_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme["card_bg"]
        card.line.color.rgb = theme["card_border"]
        card.line.width = Pt(1.2)

        tf = card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = v_anchor
        tf.margin_left = Inches(0.4)
        tf.margin_right = Inches(0.4)
        tf.margin_top = Inches(0.25)
        tf.margin_bottom = Inches(0.25)
        tf.clear()
    else:
        tx_box = slide.shapes.add_textbox(Inches(0.8), Inches(content_top), Inches(11.733), Inches(max_available_h))
        tf = tx_box.text_frame
        tf.word_wrap = True

    first = True
    for item in bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        _format_bullet_paragraph(p, item, theme, font_size_pt=effective_font_size)
        p.space_after = Pt(space_after_pt)

    return slide


def add_two_column_slide(
    prs: PresentationType,
    title: str,
    left_bullets: List[Any],
    right_bullets: List[Any],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a Two-Column Content Slide with separated card panels."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    max_items = max(len(left_bullets), len(right_bullets))
    avail_h = max(3.5, 7.0 - top_y - 0.2)
    if max_items <= 3:
        needed_h = max(2.5, min(avail_h, max_items * 0.85 + 1.0))
        card_y = top_y + (avail_h - needed_h) / 2.0
        final_h = Inches(needed_h)
        v_anchor = MSO_ANCHOR.MIDDLE
    else:
        card_y = top_y
        final_h = Inches(avail_h)
        v_anchor = MSO_ANCHOR.TOP

    # Left & Right Columns
    col_w = Inches(5.7)
    for idx, (col_x, items) in enumerate([
        (Inches(0.8), left_bullets),
        (Inches(6.8), right_bullets),
    ]):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, col_x, Inches(card_y), col_w, final_h)
        card.fill.solid()
        card.fill.fore_color.rgb = theme["card_bg"]
        card.line.color.rgb = theme["card_border"]
        card.line.width = Pt(1)

        tf = card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = v_anchor
        tf.margin_left = Inches(0.4)
        tf.margin_right = Inches(0.4)
        tf.margin_top = Inches(0.3)
        tf.margin_bottom = Inches(0.3)

        first = True
        for itm in items:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            _format_bullet_paragraph(p, itm, theme, font_size_pt=15.0)

    return slide


def _render_device_mockup(
    slide: Any,
    image_path: str,
    box_left: float,
    box_top: float,
    box_width: float,
    box_height: float,
    mockup_type: str = "browser",
    url: Optional[str] = None,
    theme: Optional[Dict[str, Any]] = None,
) -> Any:
    """
    Renders an OpenXML Native DrawingML Device Mockup Frame:
    - 'browser' (desktop): macOS style browser window with traffic lights, URL bar, and fitted viewport.
    - 'mobile' (smartphone): Smartphone chassis with dynamic island, screen bezel, and home indicator.
    Conforms to PPTX_INV_02 (Aspect-ratio locking within viewport).
    """
    if theme is None:
        theme = get_theme("corporate_blue")

    resolved_img = _resolve_asset_path(image_path)
    is_img_valid = bool(resolved_img and os.path.isfile(resolved_img))
    m_type = mockup_type.lower().strip() if mockup_type else "browser"

    if m_type in ("mobile", "phone", "smartphone", "iphone", "android"):
        # 1. Smartphone chassis layout (~1:2.05 aspect ratio)
        phone_w = min(box_width * 0.75, box_height * 0.49, 3.2)
        phone_h = phone_w * 2.05
        if phone_h > box_height:
            phone_h = box_height
            phone_w = phone_h / 2.05

        phone_x = box_left + (box_width - phone_w) / 2.0
        phone_y = box_top + (box_height - phone_h) / 2.0

        # Outer Chassis
        chassis = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(phone_x), Inches(phone_y), Inches(phone_w), Inches(phone_h)
        )
        chassis.fill.solid()
        chassis.fill.fore_color.rgb = RGBColor(15, 23, 42)
        chassis.line.color.rgb = RGBColor(71, 85, 105)
        chassis.line.width = Pt(2.0)

        # Inner Screen Area
        bezel_margin = 0.08
        screen_x = phone_x + bezel_margin
        screen_y = phone_y + bezel_margin
        screen_w = phone_w - (bezel_margin * 2)
        screen_h = phone_h - (bezel_margin * 2)

        screen_bg = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(screen_x), Inches(screen_y), Inches(screen_w), Inches(screen_h)
        )
        screen_bg.fill.solid()
        is_dark = theme.get("bg_color") in (RGBColor(15, 23, 42), RGBColor(8, 12, 20))
        screen_bg.fill.fore_color.rgb = RGBColor(15, 23, 42) if is_dark else RGBColor(255, 255, 255)
        screen_bg.line.color.rgb = RGBColor(51, 65, 85) if is_dark else RGBColor(226, 232, 240)
        screen_bg.line.width = Pt(0.8)

        # Screen Content Viewport (below island, above home bar)
        vp_top = screen_y + 0.28
        vp_bottom = screen_y + screen_h - 0.22
        vp_h = max(0.5, vp_bottom - vp_top)
        vp_w = screen_w - 0.08
        vp_x = screen_x + 0.04

        if is_img_valid:
            ix, iy, iw, ih = _calculate_image_fit(resolved_img, vp_x, vp_top, vp_w, vp_h)
            slide.shapes.add_picture(resolved_img, Inches(ix), Inches(iy), width=Inches(iw), height=Inches(ih))

        # Dynamic Island pill on top
        island_w = min(screen_w * 0.40, 0.85)
        island_h = 0.16
        island_x = phone_x + (phone_w - island_w) / 2.0
        island_y = screen_y + 0.07
        island = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(island_x), Inches(island_y), Inches(island_w), Inches(island_h)
        )
        island.fill.solid()
        island.fill.fore_color.rgb = RGBColor(0, 0, 0)
        island.line.color.rgb = RGBColor(0, 0, 0)

        # Home Indicator at bottom
        home_w = min(screen_w * 0.45, 1.05)
        home_h = 0.04
        home_x = phone_x + (phone_w - home_w) / 2.0
        home_y = screen_y + screen_h - 0.10
        home_bar = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(home_x), Inches(home_y), Inches(home_w), Inches(home_h)
        )
        home_bar.fill.solid()
        home_bar.fill.fore_color.rgb = RGBColor(148, 163, 184)
        home_bar.line.color.rgb = RGBColor(148, 163, 184)

        return chassis

    else:
        # 2. Desktop macOS Browser Window Mockup
        frame_x = box_left
        frame_y = box_top
        frame_w = box_width
        frame_h = box_height

        header_h = 0.40
        is_dark = theme.get("bg_color") in (RGBColor(15, 23, 42), RGBColor(8, 12, 20))

        # Outer Frame
        outer = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(frame_x), Inches(frame_y), Inches(frame_w), Inches(frame_h)
        )
        outer.fill.solid()
        outer_bg = RGBColor(30, 41, 59) if is_dark else RGBColor(241, 245, 249)
        outer_border = RGBColor(51, 65, 85) if is_dark else RGBColor(203, 213, 225)
        outer.fill.fore_color.rgb = outer_bg
        outer.line.color.rgb = outer_border
        outer.line.width = Pt(1.2)

        # Traffic Lights (Close, Min, Max)
        dot_y = frame_y + 0.14
        dot_r = 0.11
        dot_gap = 0.07
        start_x = frame_x + 0.18

        colors = [
            RGBColor(239, 68, 68),   # Red
            RGBColor(245, 158, 11),  # Yellow
            RGBColor(16, 185, 129),  # Green
        ]
        for idx, clr in enumerate(colors):
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Inches(start_x + idx * (dot_r + dot_gap)), Inches(dot_y), Inches(dot_r), Inches(dot_r)
            )
            dot.fill.solid()
            dot.fill.fore_color.rgb = clr
            dot.line.color.rgb = clr

        # URL Address Bar
        url_text = url or "https://antigravity.studio"
        addr_w = min(frame_w * 0.52, 6.0)
        addr_h = 0.22
        addr_x = frame_x + (frame_w - addr_w) / 2.0
        addr_y = frame_y + 0.09

        addr_box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(addr_x), Inches(addr_y), Inches(addr_w), Inches(addr_h)
        )
        addr_box.fill.solid()
        addr_bg = RGBColor(15, 23, 42) if is_dark else RGBColor(255, 255, 255)
        addr_border = RGBColor(51, 65, 85) if is_dark else RGBColor(226, 232, 240)
        addr_box.fill.fore_color.rgb = addr_bg
        addr_box.line.color.rgb = addr_border
        addr_box.line.width = Pt(0.8)

        tf_addr = addr_box.text_frame
        tf_addr.word_wrap = False
        tf_addr.margin_left = Inches(0.12)
        tf_addr.margin_right = Inches(0.12)
        tf_addr.margin_top = Inches(0.01)
        tf_addr.margin_bottom = Inches(0.01)
        p_addr = tf_addr.paragraphs[0]
        p_addr.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p_addr, url_text, font_size_pt=9.5, is_bold=False,
            color=RGBColor(148, 163, 184) if is_dark else RGBColor(100, 116, 139),
            font_name=theme.get("font_body", "Calibri")
        )

        # Viewport for content image
        vp_top = frame_y + header_h
        vp_h = frame_h - header_h - 0.06
        vp_w = frame_w - 0.12
        vp_x = frame_x + 0.06

        vp_bg = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(vp_x), Inches(vp_top), Inches(vp_w), Inches(vp_h)
        )
        vp_bg.fill.solid()
        vp_bg_color = RGBColor(15, 23, 42) if is_dark else RGBColor(255, 255, 255)
        vp_bg.fill.fore_color.rgb = vp_bg_color
        vp_bg.line.color.rgb = vp_bg_color

        if is_img_valid:
            ix, iy, iw, ih = _calculate_image_fit(resolved_img, vp_x + 0.04, vp_top + 0.04, vp_w - 0.08, vp_h - 0.08)
            slide.shapes.add_picture(resolved_img, Inches(ix), Inches(iy), width=Inches(iw), height=Inches(ih))

        return outer


def add_mockup_slide(
    prs: PresentationType,
    title: str,
    image_path: str,
    mockup_type: str = "browser",
    url: Optional[str] = None,
    caption: Optional[str] = None,
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a presentation slide showcasing an application in a native vector device mockup."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    resolved_path = _resolve_asset_path(image_path)
    if not os.path.isfile(resolved_path):
        err_box = slide.shapes.add_textbox(Inches(1.0), Inches(top_y + 0.5), Inches(11.3), Inches(3.0))
        tf_err = err_box.text_frame
        tf_err.word_wrap = True
        p = tf_err.paragraphs[0]
        set_paragraph_text_clean(
            p,
            f"[Mockup Image Not Found: {image_path}]",
            font_size_pt=12.0,
            is_bold=True,
            color=RGBColor(220, 38, 38),
            font_name=theme.get("font_body", "Calibri"),
        )
        return slide

    box_left = 1.0
    box_top = top_y + 0.12
    box_width = 11.333
    box_height = 4.8 if caption else 5.1
    box_height = min(box_height, 7.1 - box_top)

    _render_device_mockup(
        slide, resolved_path, box_left, box_top, box_width, box_height,
        mockup_type=mockup_type, url=url, theme=theme
    )

    if caption:
        cap_box = slide.shapes.add_textbox(
            Inches(0.8),
            Inches(min(6.92, box_top + box_height + 0.06)),
            Inches(11.733),
            Inches(0.35),
        )
        tf = cap_box.text_frame
        tf.word_wrap = True
        p_cap = tf.paragraphs[0]
        p_cap.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p_cap, caption, font_size_pt=11.5, is_italic=True,
            color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    return slide


def add_split_mockup_slide(
    prs: PresentationType,
    title: str,
    bullets: List[Any],
    image_path: str,
    mockup_type: str = "browser",
    url: Optional[str] = None,
    caption: Optional[str] = None,
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    card_width_ratio: float = 0.45,
    bullet_font_size: float = 15.5,
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a Split-Screen slide with feature bullets on the left and a device mockup on the right."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    # Geometry Layout
    left_x = 0.8
    content_top = top_y + 0.08
    available_w = 11.733
    available_h = max(3.5, 7.0 - content_top)
    gap_x = 0.35

    ratio = max(0.3, min(card_width_ratio, 0.7))
    card_w = (available_w - gap_x) * ratio
    panel_w = available_w - gap_x - card_w
    panel_x = left_x + card_w + gap_x

    # 1. Left Card Container
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_x), Inches(content_top), Inches(card_w), Inches(available_h)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = theme["card_bg"]
    card.line.color.rgb = theme["card_border"]
    card.line.width = Pt(1.2)

    tf = card.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.28)
    tf.margin_right = Inches(0.28)
    tf.margin_top = Inches(0.28)
    tf.margin_bottom = Inches(0.20)
    tf.clear()

    first = True
    for itm in bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        _format_bullet_paragraph(p, itm, theme, font_size_pt=bullet_font_size)

    # 2. Right Mockup Panel
    resolved_path = _resolve_asset_path(image_path)
    if not os.path.isfile(resolved_path):
        err_box = slide.shapes.add_textbox(Inches(panel_x), Inches(content_top + 0.5), Inches(panel_w), Inches(2.0))
        tf_err = err_box.text_frame
        tf_err.word_wrap = True
        p = tf_err.paragraphs[0]
        set_paragraph_text_clean(
            p,
            f"[Mockup Not Found: {image_path}]",
            font_size_pt=12.0,
            is_bold=True,
            color=RGBColor(220, 38, 38),
            font_name=theme.get("font_body", "Calibri"),
        )
        return slide

    cap_h = 0.35 if caption else 0.0
    mockup_h = max(1.0, available_h - cap_h)

    _render_device_mockup(
        slide, resolved_path, panel_x, content_top, panel_w, mockup_h,
        mockup_type=mockup_type, url=url, theme=theme
    )

    if caption:
        cap_box = slide.shapes.add_textbox(
            Inches(panel_x), Inches(content_top + mockup_h + 0.04), Inches(panel_w), Inches(0.35)
        )
        tf_c = cap_box.text_frame
        tf_c.word_wrap = True
        p_c = tf_c.paragraphs[0]
        p_c.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p_c, caption, font_size_pt=11.5, is_italic=True,
            color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    return slide


def add_diagram_slide(
    prs: PresentationType,
    title: str,
    image_path: str,
    caption: Optional[str] = None,
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    mockup: Optional[str] = None,
    url: Optional[str] = None,
    target_slide: Optional[Any] = None,
) -> Any:
    """
    Creates a Technical Diagram presentation slide.
    Enforces Aspect-Ratio Locking and Mathematical Centering (PPTX_INV_02, PPTX_INV_05).
    Supports optional vector mockup framing via `mockup="browser"` or `mockup="mobile"`.
    """
    if mockup:
        return add_mockup_slide(
            prs=prs,
            title=title,
            image_path=image_path,
            mockup_type=mockup,
            url=url,
            caption=caption,
            subtitle=subtitle,
            banner=banner,
            theme_name=theme_name,
            target_slide=target_slide,
        )

    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    resolved_path = _resolve_asset_path(image_path)
    if not os.path.isfile(resolved_path):
        err_box = slide.shapes.add_textbox(Inches(1.0), Inches(top_y + 0.5), Inches(11.3), Inches(3.0))
        tf_err = err_box.text_frame
        tf_err.word_wrap = True
        p = tf_err.paragraphs[0]
        set_paragraph_text_clean(
            p,
            f"[Diagram Image Not Found: {image_path}]",
            font_size_pt=12.0,
            is_bold=True,
            color=RGBColor(220, 38, 38),
            font_name=theme.get("font_body", "Calibri"),
        )
        return slide

    # Bounding Box Limits (Inches)
    box_left = 0.8
    box_top = top_y + 0.1
    box_width = 11.733
    box_height = 4.8 if caption else 5.1
    box_height = min(box_height, 7.1 - box_top)

    # Aspect Ratio Calculation
    orig_w, orig_h = 1000, 600
    if Image is not None:
        try:
            with Image.open(resolved_path) as im:
                orig_w, orig_h = im.size
        except Exception:
            pass

    aspect = orig_w / float(orig_h)
    box_aspect = box_width / box_height

    if aspect >= box_aspect:
        final_w = box_width
        final_h = box_width / aspect
    else:
        final_h = box_height
        final_w = box_height * aspect

    final_x = box_left + (box_width - final_w) / 2.0
    final_y = box_top + (box_height - final_h) / 2.0

    slide.shapes.add_picture(
        resolved_path,
        Inches(final_x),
        Inches(final_y),
        width=Inches(final_w),
        height=Inches(final_h),
    )

    if caption:
        cap_box = slide.shapes.add_textbox(
            Inches(0.8),
            Inches(min(6.9, final_y + final_h + 0.08)),
            Inches(11.733),
            Inches(0.4),
        )
        tf = cap_box.text_frame
        tf.word_wrap = True
        p_cap = tf.paragraphs[0]
        p_cap.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p_cap, caption, font_size_pt=11.5, is_italic=True,
            color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    return slide


def add_split_diagram_slide(
    prs: PresentationType,
    title: str,
    bullets: List[Any],
    image_path: str,
    caption: Optional[str] = None,
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    card_width_ratio: float = 0.50,
    bullet_font_size: float = 15.5,
    mockup: Optional[str] = None,
    url: Optional[str] = None,
    target_slide: Optional[Any] = None,
) -> Any:
    """
    Creates a Split-Screen Technical Slide:
    - Left side: High-contrast Card with bold semantic prefix bullets.
    - Right side: Aspect-ratio locked Technical Diagram with centered caption underneath.
    Supports optional vector mockup framing via `mockup="browser"` or `mockup="mobile"`.
    """
    if mockup:
        return add_split_mockup_slide(
            prs=prs,
            title=title,
            bullets=bullets,
            image_path=image_path,
            mockup_type=mockup,
            url=url,
            caption=caption,
            subtitle=subtitle,
            banner=banner,
            theme_name=theme_name,
            card_width_ratio=card_width_ratio,
            bullet_font_size=bullet_font_size,
            target_slide=target_slide,
        )

    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    # Geometry Layout
    left_x = 0.8
    content_top = top_y + 0.08
    available_w = 11.733
    available_h = max(3.5, 7.0 - content_top)
    gap_x = 0.35

    ratio = max(0.3, min(card_width_ratio, 0.7))
    card_w = (available_w - gap_x) * ratio
    panel_w = available_w - gap_x - card_w
    panel_x = left_x + card_w + gap_x

    # 1. Left Card Container
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_x), Inches(content_top), Inches(card_w), Inches(available_h)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = theme["card_bg"]
    card.line.color.rgb = theme["card_border"]
    card.line.width = Pt(1.2)

    tf = card.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.28)
    tf.margin_right = Inches(0.28)
    tf.margin_top = Inches(0.28)
    tf.margin_bottom = Inches(0.20)
    tf.clear()

    first = True
    for itm in bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        _format_bullet_paragraph(p, itm, theme, font_size_pt=bullet_font_size)

    # 2. Right Diagram Panel
    resolved_path = _resolve_asset_path(image_path)
    if not os.path.isfile(resolved_path):
        err_box = slide.shapes.add_textbox(Inches(panel_x), Inches(content_top + 0.5), Inches(panel_w), Inches(2.0))
        tf_err = err_box.text_frame
        tf_err.word_wrap = True
        p = tf_err.paragraphs[0]
        set_paragraph_text_clean(
            p,
            f"[Image Not Found: {os.path.basename(image_path)}]",
            font_size_pt=12.0,
            is_bold=True,
            color=RGBColor(220, 38, 38),
            font_name=theme.get("font_body", "Calibri"),
        )
        return slide

    cap_h = 0.38 if caption else 0.0
    img_box_h = max(1.0, available_h - cap_h)

    ix, iy, iw, ih = _calculate_image_fit(resolved_path, panel_x, content_top, panel_w, img_box_h)
    slide.shapes.add_picture(resolved_path, Inches(ix), Inches(iy), width=Inches(iw), height=Inches(ih))

    if caption:
        cap_box = slide.shapes.add_textbox(
            Inches(panel_x), Inches(iy + ih + 0.05), Inches(panel_w), Inches(0.35)
        )
        tf_c = cap_box.text_frame
        tf_c.word_wrap = True
        p_c = tf_c.paragraphs[0]
        p_c.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p_c, caption, font_size_pt=11.5, is_italic=True,
            color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    return slide


def add_dual_diagram_slide(
    prs: PresentationType,
    title: str,
    bullets: List[Any],
    img1_path: str,
    cap1: str,
    img2_path: str,
    cap2: str,
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    orientation: str = "vertical",
    theme_name: str = "corporate_blue",
    card_width_ratio: float = 0.50,
    bullet_font_size: float = 15.5,
    target_slide: Optional[Any] = None,
) -> Any:
    """
    Creates a Dual-Diagram Comparative Technical Slide:
    - Left side: High-contrast Card with bullets.
    - Right side: Two diagrams (stacked vertically or side-by-side) with individual aspect locks and captions.
    """
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    # Geometry Layout
    left_x = 0.8
    content_top = top_y + 0.08
    available_w = 11.733
    available_h = max(3.5, 7.0 - content_top)
    gap_x = 0.35

    ratio = max(0.3, min(card_width_ratio, 0.7))
    card_w = (available_w - gap_x) * ratio
    panel_w = available_w - gap_x - card_w
    panel_x = left_x + card_w + gap_x

    # 1. Left Card Container
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_x), Inches(content_top), Inches(card_w), Inches(available_h)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = theme["card_bg"]
    card.line.color.rgb = theme["card_border"]
    card.line.width = Pt(1.2)

    tf = card.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.28)
    tf.margin_right = Inches(0.28)
    tf.margin_top = Inches(0.28)
    tf.margin_bottom = Inches(0.20)
    tf.clear()

    first = True
    for itm in bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        _format_bullet_paragraph(p, itm, theme, font_size_pt=bullet_font_size)

    # 2. Right Dual-Diagram Panel
    items = [(_resolve_asset_path(img1_path), cap1), (_resolve_asset_path(img2_path), cap2)]

    if orientation == "horizontal":
        sub_gap = 0.20
        sub_w = (panel_w - sub_gap) / 2.0
        for i, (path, cap) in enumerate(items):
            sub_x = panel_x + i * (sub_w + sub_gap)
            cap_h = 0.38 if cap else 0.0
            avail_h = max(1.0, available_h - cap_h)
            if os.path.isfile(path):
                ix, iy, iw, ih = _calculate_image_fit(path, sub_x, content_top, sub_w, avail_h)
                slide.shapes.add_picture(path, Inches(ix), Inches(iy), width=Inches(iw), height=Inches(ih))
                if cap:
                    cb = slide.shapes.add_textbox(Inches(sub_x), Inches(iy + ih + 0.04), Inches(sub_w), Inches(0.35))
                    tf_c = cb.text_frame
                    tf_c.word_wrap = True
                    p_c = tf_c.paragraphs[0]
                    p_c.alignment = PP_ALIGN.CENTER
                    set_paragraph_text_clean(
                        p_c, cap, font_size_pt=11.0, is_italic=True,
                        color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
                        font_name=theme["font_body"]
                    )
    else:
        # Vertical stacking
        sub_gap = 0.30
        sub_h = (available_h - sub_gap) / 2.0
        for i, (path, cap) in enumerate(items):
            sub_y = content_top + i * (sub_h + sub_gap)
            cap_h = 0.32 if cap else 0.0
            avail_img_h = max(0.8, sub_h - cap_h - 0.05)
            if os.path.isfile(path):
                ix, iy, iw, ih = _calculate_image_fit(path, panel_x, sub_y, panel_w, avail_img_h)
                slide.shapes.add_picture(path, Inches(ix), Inches(iy), width=Inches(iw), height=Inches(ih))
                if cap:
                    cb = slide.shapes.add_textbox(Inches(panel_x), Inches(iy + ih + 0.02), Inches(panel_w), Inches(0.3))
                    tf_c = cb.text_frame
                    tf_c.word_wrap = True
                    tf_c.margin_left = 0
                    tf_c.margin_right = 0
                    tf_c.margin_top = 0
                    tf_c.margin_bottom = 0
                    p_c = tf_c.paragraphs[0]
                    p_c.alignment = PP_ALIGN.CENTER
                    set_paragraph_text_clean(
                        p_c, cap, font_size_pt=11.0, is_italic=True,
                        color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
                        font_name=theme["font_body"]
                    )

    return slide


def add_metrics_summary_slide(
    prs: PresentationType,
    title: str,
    cards: List[Dict[str, Any]],
    summary_bullets: Optional[List[Any]] = None,
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    card_font_size: float = 13.5,
    summary_font_size: float = 13.5,
    target_slide: Optional[Any] = None,
) -> Any:
    """
    Creates a Multi-Column Technical Metrics / Parameters Slide:
    - 2, 3, or 4 side-by-side parameter cards with bold metric rows.
    - Optional full-width bottom summary banner for system-level guarantees.
    """
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    total_w = 11.733
    start_x = 0.8
    content_top = top_y + 0.08
    total_h = max(3.5, 7.0 - content_top)

    has_summary = bool(summary_bullets)
    cards_h = total_h * 0.70 if has_summary else total_h
    summary_h = total_h * 0.25 if has_summary else 0.0
    summary_top = content_top + cards_h + (total_h * 0.05)

    # Column Cards
    count = max(1, min(len(cards), 4))
    gap = 0.20
    card_w = (total_w - (count - 1) * gap) / count

    for i, cdata in enumerate(cards[:count]):
        cx = start_x + i * (card_w + gap)
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cx), Inches(content_top), Inches(card_w), Inches(cards_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme["card_bg"]
        card.line.color.rgb = theme["card_border"]
        card.line.width = Pt(1.2)

        tf = card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.18)
        tf.margin_top = Inches(0.18)
        tf.margin_bottom = Inches(0.12)
        tf.clear()

        # Card Title
        p0 = tf.paragraphs[0]
        p0.space_after = Pt(8)
        set_paragraph_text_clean(
            p0, cdata.get("title", f"Module {i+1}"),
            font_size_pt=(17 if count <= 3 else 15),
            is_bold=True,
            color=theme.get("accent_color", RGBColor(0, 81, 226)),
            font_name=theme["font_heading"]
        )

        # Metrics / rows
        metrics = cdata.get("metrics", cdata.get("bullets", []))
        for m in metrics:
            p = tf.add_paragraph()
            _format_bullet_paragraph(p, m, theme, font_size_pt=card_font_size)

    # Bottom Summary Banner (if specified)
    if has_summary:
        b_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(start_x), Inches(summary_top), Inches(total_w), Inches(summary_h)
        )
        b_card.fill.solid()
        b_card.fill.fore_color.rgb = theme["accent_light"]
        b_card.line.color.rgb = theme["accent_color"]
        b_card.line.width = Pt(1.2)

        b_tf = b_card.text_frame
        b_tf.word_wrap = True
        b_tf.vertical_anchor = MSO_ANCHOR.TOP
        b_tf.margin_left = Inches(0.24)
        b_tf.margin_right = Inches(0.24)
        b_tf.margin_top = Inches(0.12)
        b_tf.margin_bottom = Inches(0.10)
        b_tf.clear()

        first = True
        for b_item in summary_bullets:
            p = b_tf.paragraphs[0] if first else b_tf.add_paragraph()
            first = False
            _format_bullet_paragraph(p, b_item, theme, font_size_pt=summary_font_size)

    return slide


def add_thank_you_slide(
    prs: PresentationType,
    title: str = "THANK YOU FOR LISTENING!",
    subtitle: Optional[str] = None,
    presenter: Optional[str] = None,
    advisor: Optional[str] = None,
    qa_text: Optional[str] = "Questions & Answers Session",
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a polished closing slide (Thank You & Q&A)."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)

    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1.64), Inches(1.64), Inches(10.05), Inches(4.60)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = theme["card_bg"]
    card.line.color.rgb = theme["card_border"]
    card.line.width = Pt(1.5)

    tf = card.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_top = Inches(0.4)
    tf.clear()

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    p1.space_after = Pt(16)
    set_paragraph_text_clean(
        p1, title, font_size_pt=36, is_bold=True,
        color=theme.get("accent_color", RGBColor(0, 81, 226)),
        font_name=theme["font_heading"]
    )

    if subtitle:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        p2.space_after = Pt(20)
        set_paragraph_text_clean(
            p2, subtitle, font_size_pt=22, is_bold=True,
            color=theme.get("title_color", RGBColor(0, 0, 0)),
            font_name=theme["font_heading"]
        )

    if presenter:
        p3 = tf.add_paragraph()
        p3.alignment = PP_ALIGN.CENTER
        p3.space_after = Pt(8)
        set_paragraph_text_clean(
            p3, presenter, font_size_pt=21, is_bold=False,
            color=theme.get("text_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    if advisor:
        p4 = tf.add_paragraph()
        p4.alignment = PP_ALIGN.CENTER
        p4.space_after = Pt(20)
        set_paragraph_text_clean(
            p4, advisor, font_size_pt=21, is_bold=False,
            color=theme.get("text_color", RGBColor(0, 0, 0)),
            font_name=theme["font_body"]
        )

    if qa_text:
        p5 = tf.add_paragraph()
        p5.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p5, qa_text, font_size_pt=25, is_bold=True, is_italic=True,
            color=theme.get("accent_color", RGBColor(0, 81, 226)),
            font_name=theme["font_heading"]
        )

    return slide


def add_kpi_cards_slide(
    prs: PresentationType,
    title: str,
    cards: List[Dict[str, str]],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a KPI / Feature Grid slide with 2, 3, or 4 visual metric cards."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    count = max(1, min(len(cards), 4))
    total_w = 11.733
    gap = 0.3
    card_w = (total_w - (count - 1) * gap) / count
    card_top = top_y + 0.2
    card_h = min(4.4, 7.0 - card_top)

    for i, cdata in enumerate(cards[:4]):
        card_x = 0.8 + i * (card_w + gap)

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(card_x), Inches(card_top), Inches(card_w), Inches(card_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme["card_bg"]
        card.line.color.rgb = theme["card_border"]
        card.line.width = Pt(1.5)

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.3)
        tf.margin_right = Inches(0.3)
        tf.margin_top = Inches(0.4)

        p_title = tf.paragraphs[0]
        p_title.space_after = Pt(12)
        set_paragraph_text_clean(
            p_title, cdata.get("title", f"Metric {i+1}").upper(),
            font_size_pt=12, is_bold=True,
            color=theme.get("subtitle_color", RGBColor(0, 0, 0)),
            font_name=theme["font_heading"]
        )

        val_str = cdata.get("value", "0")
        p_val = tf.add_paragraph()
        p_val.space_after = Pt(10)
        set_paragraph_text_clean(
            p_val, val_str, font_size_pt=36, is_bold=True,
            color=theme.get("accent_color", RGBColor(0, 81, 226)),
            font_name=theme["font_heading"]
        )

        desc_str = cdata.get("description", cdata.get("desc", ""))
        if desc_str:
            p_desc = tf.add_paragraph()
            set_paragraph_text_clean(
                p_desc, desc_str, font_size_pt=13, is_bold=False,
                color=theme.get("text_color", RGBColor(0, 0, 0)),
                font_name=theme["font_body"]
            )

    return slide


def add_grid_cards_slide(
    prs: PresentationType,
    title: str,
    cards: List[Dict[str, str]],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "thesis_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a clean Grid Cards slide (e.g. 4x2 grid or 2x2 grid), paginating batches > 12 cards."""
    theme = get_theme(theme_name)
    cards_list = list(cards or [])
    if not cards_list:
        slide = _prepare_slide(prs, theme, target_slide=target_slide)
        _add_slide_header(slide, title, subtitle, theme, banner=banner)
        return slide

    if len(cards_list) > 12 and target_slide is None:
        first_slide = None
        for start_i in range(0, len(cards_list), 12):
            s_out = add_grid_cards_slide(
                prs,
                title=title,
                cards=cards_list[start_i : start_i + 12],
                subtitle=subtitle,
                banner=banner,
                theme_name=theme_name,
                target_slide=None,
            )
            if first_slide is None:
                first_slide = s_out
        return first_slide

    cards = cards_list[:12]
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    content_top = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    n = len(cards)
    if 6 <= n <= 12:
        # 2-Column Balanced Agenda Grid (Left: 1..ceil(n/2), Right: ceil(n/2)+1..n)
        cols = 2
        rows_col0 = (n + 1) // 2
        max_rows = rows_col0
        total_w = 11.733
        gap_x = 0.533
        card_w = (total_w - gap_x) / 2  # 5.60 inches
        total_h = min(5.0, 7.0 - content_top - 0.2)
        gap_y = max(0.08, min(0.18, (total_h - max_rows * 0.55) / max(1, max_rows - 1)))
        card_h = (total_h - (max_rows - 1) * gap_y) / max_rows

        for idx, cdata in enumerate(cards):
            if idx < rows_col0:
                c = 0
                r = idx
            else:
                c = 1
                r = idx - rows_col0
            cx = 0.8 + c * (card_w + gap_x)
            cy = content_top + 0.10 + r * (card_h + gap_y)

            card = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(cx), Inches(cy), Inches(card_w), Inches(card_h)
            )
            card.fill.solid()
            card.fill.fore_color.rgb = theme["card_bg"]
            card.line.color.rgb = theme["card_border"]
            card.line.width = Pt(1.2)

            tf = card.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.14)
            tf.margin_right = Inches(0.14)
            tf.margin_top = Inches(0.06)
            tf.margin_bottom = Inches(0.06)

            p_t = tf.paragraphs[0]
            set_paragraph_text_clean(
                p_t, cdata.get("title", f"Phần {idx+1}"),
                font_size_pt=12.0, is_bold=True,
                color=theme.get("title_color", RGBColor(0, 0, 0)),
                font_name=theme["font_heading"]
            )

            desc = cdata.get("description", cdata.get("desc", ""))
            if desc:
                p_d = tf.add_paragraph()
                p_d.space_before = Pt(2)
                set_paragraph_text_clean(
                    p_d, desc,
                    font_size_pt=9.5, is_bold=False,
                    color=theme.get("text_color", RGBColor(100, 116, 139)),
                    font_name=theme["font_body"]
                )

        return slide

    cols = 2 if n <= 4 else (3 if n <= 6 else 4)
    rows = (n + cols - 1) // cols

    total_w = 11.733
    total_h = min(5.0, 7.0 - content_top - 0.2)
    gap_x = 0.25
    gap_y = 0.22
    card_w = (total_w - (cols - 1) * gap_x) / cols
    card_h = (total_h - (rows - 1) * gap_y) / rows

    for idx, cdata in enumerate(cards):
        r = idx // cols
        c = idx % cols
        cx = 0.8 + c * (card_w + gap_x)
        cy = content_top + 0.12 + r * (card_h + gap_y)

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(cx), Inches(cy), Inches(card_w), Inches(card_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme["card_bg"]
        card.line.color.rgb = theme["card_border"]
        card.line.width = Pt(1.2)

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.18)
        tf.margin_top = Inches(0.14)
        tf.margin_bottom = Inches(0.14)

        p_t = tf.paragraphs[0]
        set_paragraph_text_clean(
            p_t, cdata.get("title", f"Item {idx+1}"),
            font_size_pt=(13 if cols >= 4 else 15), is_bold=True,
            color=theme.get("title_color", RGBColor(0, 0, 0)),
            font_name=theme["font_heading"]
        )

        desc = cdata.get("description", cdata.get("desc", ""))
        if desc:
            p_d = tf.add_paragraph()
            p_d.space_before = Pt(3)
            set_paragraph_text_clean(
                p_d, desc,
                font_size_pt=(10 if cols >= 4 else 12), is_bold=False,
                color=theme.get("text_color", RGBColor(0, 0, 0)),
                font_name=theme["font_body"]
            )

    return slide


def add_table_slide(
    prs: PresentationType,
    title: str,
    headers: List[str],
    rows: List[List[Any]],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a native OpenXML Table slide with styled headers (PPTX_INV_06)."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    safe_headers = list(headers or [])
    safe_rows = list(rows or [])
    if not safe_headers and safe_rows:
        inferred_cols = max((len(r) for r in safe_rows), default=0)
        safe_headers = [f"Col {i + 1}" for i in range(inferred_cols)]

    num_cols = len(safe_headers)
    if num_cols == 0:
        return slide

    num_rows = len(safe_rows) + 1
    table_shape = slide.shapes.add_table(
        num_rows, num_cols,
        Inches(0.8), Inches(top_y + 0.1), Inches(11.733), Inches(min(5.0, 0.45 * num_rows))
    )
    tbl = table_shape.table

    # Format Header Row
    for col_idx, h_text in enumerate(safe_headers):
        cell = tbl.cell(0, col_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = theme["title_color"]
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p, str(h_text if h_text is not None else ""), font_size_pt=14, is_bold=True,
            color=RGBColor(255, 255, 255),
            font_name=theme["font_heading"]
        )

    # Format Data Rows
    for row_idx, r_data in enumerate(safe_rows):
        is_even = (row_idx % 2 == 0)
        row_bg = theme["card_bg"] if is_even else theme["accent_light"]

        for col_idx in range(num_cols):
            cell = tbl.cell(row_idx + 1, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_bg
            val = r_data[col_idx] if col_idx < len(r_data) else ""
            p = cell.text_frame.paragraphs[0]
            if col_idx > 0 and str(val).replace('.', '', 1).isdigit():
                p.alignment = PP_ALIGN.RIGHT
            set_paragraph_text_clean(
                p, str(val if val is not None else ""), font_size_pt=12, is_bold=False,
                color=theme.get("text_color", RGBColor(0, 0, 0)),
                font_name=theme["font_body"]
            )
    return slide


def add_code_slide(
    prs: PresentationType,
    title: str,
    code: str,
    language: str = "text",
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a slide displaying an ASCII diagram or monospaced code block cleanly."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    box_h = max(2.0, 6.95 - top_y)
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.8),
        Inches(top_y + 0.08),
        Inches(11.733),
        Inches(box_h),
    )
    card.fill.solid()
    card.fill.fore_color.rgb = theme.get("card_bg", RGBColor(248, 250, 252))
    card.line.color.rgb = theme.get("card_border", RGBColor(203, 213, 225))
    card.line.width = Pt(1.2)

    tf = card.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.24)
    tf.margin_right = Inches(0.24)
    tf.margin_top = Inches(0.18)
    tf.margin_bottom = Inches(0.18)

    code_lines = str(code or "").replace("\r\n", "\n").splitlines() or [""]
    font_sz = 11.5 if len(code_lines) <= 14 else (9.5 if len(code_lines) <= 22 else 8.0)
    code_font = theme.get("font_code", "Consolas")
    txt_color = theme.get("text_color", RGBColor(0, 0, 0))

    for idx, raw_ln in enumerate(code_lines[:32]):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        set_paragraph_text_clean(
            p,
            raw_ln,
            font_size_pt=font_sz,
            is_bold=False,
            color=txt_color,
            font_name=code_font,
        )
    return slide


def paginate_slide_specs(
    slides_data: List[Dict[str, Any]],
    max_bullets_threshold: int = 7,
    max_chars_threshold: int = 550,
) -> List[Dict[str, Any]]:
    """
    Auto-paginates content slides that exceed safe presentation density.
    If a content slide has > 7 bullets or high text volume (> 550 chars / > 9 estimated lines),
    it is automatically split into consecutive slides with the EXACT SAME title (no suffix).
    """
    paginated: List[Dict[str, Any]] = []
    for s in slides_data:
        stype = s.get("type", "content")
        # Only paginate generative content slides (not in-place targeted slides unless explicitly requested)
        if stype == "content" and s.get("auto_paginate", True) and s.get("slide_index") is None:
            bullets = s.get("bullets", [])
            if isinstance(bullets, list) and len(bullets) > 0:
                total_chars = sum(
                    len(str(b.get("text", b) if isinstance(b, dict) else (b[1] if isinstance(b, (tuple, list)) and len(b) > 1 else b)))
                    for b in bullets
                )

                # Check overflow condition: > 7 bullets OR (>= 5 bullets and high char count)
                if len(bullets) > max_bullets_threshold or (len(bullets) >= 5 and total_chars > max_chars_threshold):
                    # Balance bullets across chunks (e.g. 10 -> [5, 5]; 8 -> [4, 4]; 12 -> [6, 6])
                    num_splits = max(2, (len(bullets) + max_bullets_threshold - 1) // max_bullets_threshold)
                    chunk_size = (len(bullets) + num_splits - 1) // num_splits
                    chunk_size = max(3, min(chunk_size, 6))

                    chunks = [bullets[i:i + chunk_size] for i in range(0, len(bullets), chunk_size)]
                    for chunk in chunks:
                        new_s = dict(s)
                        new_s["bullets"] = chunk
                        # Exact same title (no suffix per user requirement)
                        paginated.append(new_s)
                    continue

        paginated.append(s)
    return paginated
