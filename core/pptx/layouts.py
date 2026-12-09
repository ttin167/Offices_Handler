"""core.pptx.layouts — Executive Business Layouts & Declarative Spec Compiler."""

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
    init_presentation,
    safe_save_pptx,
    sanitize_openxml_presentation,
    set_paragraph_text_clean,
)
from .slide_builders import (
    add_title_slide,
    add_chapter_slide,
    add_content_slide,
    add_two_column_slide,
    _render_device_mockup,
    add_mockup_slide,
    add_split_mockup_slide,
    add_diagram_slide,
    add_split_diagram_slide,
    add_dual_diagram_slide,
    add_metrics_summary_slide,
    add_thank_you_slide,
    add_kpi_cards_slide,
    add_grid_cards_slide,
    add_table_slide,
    add_code_slide,
    paginate_slide_specs,
)

def add_kpi_summary_slide(
    prs: PresentationType,
    title: str,
    metrics: List[Dict[str, Any]],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a rich KPI Executive Summary slide with up to 4 metric cards and trend badges."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    count = max(1, min(len(metrics), 4))
    total_w = 11.733
    gap = 0.28
    card_w = (total_w - (count - 1) * gap) / count
    card_top = top_y + 0.25
    card_h = min(4.5, 7.0 - card_top)

    for i, m in enumerate(metrics[:4]):
        card_x = 0.8 + i * (card_w + gap)

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(card_x), Inches(card_top), Inches(card_w), Inches(card_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme.get("card_bg", RGBColor(255, 255, 255))
        card.line.color.rgb = theme.get("card_border", RGBColor(226, 232, 240))
        card.line.width = Pt(1.5)

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.25)
        tf.margin_right = Inches(0.25)
        tf.margin_top = Inches(0.35)

        # 1. Label
        lbl = str(m.get("label", m.get("title", f"Chỉ số {i+1}"))).upper()
        p_lbl = tf.paragraphs[0]
        p_lbl.space_after = Pt(8)
        set_paragraph_text_clean(
            p_lbl, lbl, font_size_pt=11, is_bold=True,
            color=theme.get("subtitle_color", RGBColor(100, 116, 139)),
            font_name=theme["font_heading"]
        )

        # 2. Big Numerical Value
        val_str = str(m.get("value", "0"))
        p_val = tf.add_paragraph()
        p_val.space_after = Pt(8)
        set_paragraph_text_clean(
            p_val, val_str, font_size_pt=36, is_bold=True,
            color=theme.get("accent_color", RGBColor(0, 81, 226)),
            font_name=theme["font_heading"]
        )

        # 3. Delta Trend Badge
        delta = str(m.get("change", m.get("delta", "")))
        if delta:
            p_delta = tf.add_paragraph()
            p_delta.space_after = Pt(10)
            if "+" in delta or "▲" in delta or "up" in delta.lower():
                badge_text = delta if "▲" in delta else f"▲ {delta}"
                badge_clr = RGBColor(16, 185, 129)  # Emerald
            elif "-" in delta or "▼" in delta or "down" in delta.lower():
                badge_text = delta if "▼" in delta else f"▼ {delta}"
                badge_clr = RGBColor(239, 68, 68)  # Crimson
            else:
                badge_text = f"• {delta}"
                badge_clr = theme.get("subtitle_color", RGBColor(100, 116, 139))

            set_paragraph_text_clean(
                p_delta, badge_text, font_size_pt=12, is_bold=True,
                color=badge_clr, font_name=theme["font_heading"]
            )

        # 4. Contextual Description
        desc_str = str(m.get("desc", m.get("description", m.get("subtitle", ""))))
        if desc_str:
            p_desc = tf.add_paragraph()
            set_paragraph_text_clean(
                p_desc, desc_str, font_size_pt=11.5, is_bold=False,
                color=theme.get("text_color", RGBColor(0, 0, 0)),
                font_name=theme["font_body"]
            )

    return slide


def add_timeline_roadmap_slide(
    prs: PresentationType,
    title: str,
    milestones: List[Dict[str, Any]],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a clean Horizontal Timeline / Roadmap slide with milestone nodes and deliverables."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    items = milestones[:5] if len(milestones) > 5 else milestones
    count = max(1, len(items))
    total_w = 11.733
    start_x = 0.8
    axis_y = top_y + 0.85

    # Continuous axis line
    axis_line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(start_x), Inches(axis_y), Inches(total_w), Inches(0.04)
    )
    axis_line.fill.solid()
    axis_line.fill.fore_color.rgb = theme.get("accent_color", RGBColor(37, 99, 235))
    axis_line.line.fill.background()

    gap = 0.25
    col_w = (total_w - (count - 1) * gap) / count

    for i, item in enumerate(items):
        node_center_x = start_x + i * (col_w + gap) + col_w / 2

        # 1. Phase tag above axis
        phase_str = str(item.get("phase", item.get("date", item.get("quarter", f"Phase {i+1}"))))
        tb_phase = slide.shapes.add_textbox(
            Inches(node_center_x - col_w / 2), Inches(axis_y - 0.55), Inches(col_w), Inches(0.4)
        )
        tf_p = tb_phase.text_frame
        tf_p.word_wrap = True
        p_p = tf_p.paragraphs[0]
        p_p.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p_p, phase_str.upper(), font_size_pt=11, is_bold=True,
            color=theme.get("accent_color", RGBColor(37, 99, 235)),
            font_name=theme["font_heading"]
        )

        # 2. Circular node badge on the axis line
        node_d = 0.40
        circle = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(node_center_x - node_d / 2), Inches(axis_y - node_d / 2 + 0.02),
            Inches(node_d), Inches(node_d)
        )
        circle.fill.solid()
        circle.fill.fore_color.rgb = theme.get("accent_color", RGBColor(37, 99, 235))
        circle.line.color.rgb = RGBColor(255, 255, 255)
        circle.line.width = Pt(2.0)
        p_c = circle.text_frame.paragraphs[0]
        p_c.alignment = PP_ALIGN.CENTER
        set_paragraph_text_clean(
            p_c, f"{i+1:02d}", font_size_pt=10, is_bold=True,
            color=RGBColor(255, 255, 255), font_name=theme["font_heading"]
        )

        # 3. Content card below axis line
        card_y = axis_y + 0.45
        card_h = min(3.8, 7.0 - card_y)
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(start_x + i * (col_w + gap)), Inches(card_y),
            Inches(col_w), Inches(card_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme.get("card_bg", RGBColor(255, 255, 255))
        card.line.color.rgb = theme.get("card_border", RGBColor(226, 232, 240))
        card.line.width = Pt(1.5)

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.2)
        tf.margin_right = Inches(0.2)
        tf.margin_top = Inches(0.25)

        m_title = str(item.get("title", item.get("name", f"Cột mốc {i+1}")))
        p_title = tf.paragraphs[0]
        p_title.space_after = Pt(8)
        set_paragraph_text_clean(
            p_title, m_title, font_size_pt=12.5, is_bold=True,
            color=theme.get("title_color", RGBColor(0, 0, 0)),
            font_name=theme["font_heading"]
        )

        tasks = item.get("tasks", item.get("bullets", item.get("items", [])))
        if isinstance(tasks, str):
            tasks = [tasks]
        for t_text in tasks[:4]:
            p_t = tf.add_paragraph()
            p_t.space_after = Pt(4)
            set_paragraph_text_clean(
                p_t, f"• {t_text}", font_size_pt=10.5, is_bold=False,
                color=theme.get("text_color", RGBColor(0, 0, 0)),
                font_name=theme["font_body"]
            )

    return slide


def add_swot_matrix_slide(
    prs: PresentationType,
    title: str,
    swot_data: Union[Dict[str, Any], List[Dict[str, Any]]],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a balanced 2x2 SWOT Matrix slide (Strengths, Weaknesses, Opportunities, Threats)."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    # Standardize swot input
    quadrants = [
        {
            "key": "S",
            "title": "STRENGTHS (ĐIỂM MẠNH)",
            "color": RGBColor(37, 99, 235),      # Blue
            "border": RGBColor(191, 219, 254),
            "bg": RGBColor(248, 250, 252),
            "items": []
        },
        {
            "key": "W",
            "title": "WEAKNESSES (ĐIỂM YẾU)",
            "color": RGBColor(220, 38, 38),      # Red
            "border": RGBColor(254, 202, 202),
            "bg": RGBColor(254, 242, 242),
            "items": []
        },
        {
            "key": "O",
            "title": "OPPORTUNITIES (CƠ HỘI)",
            "color": RGBColor(16, 185, 129),     # Green
            "border": RGBColor(167, 243, 208),
            "bg": RGBColor(240, 253, 244),
            "items": []
        },
        {
            "key": "T",
            "title": "THREATS (THÁCH THỨC)",
            "color": RGBColor(217, 119, 6),      # Amber
            "border": RGBColor(253, 230, 138),
            "bg": RGBColor(255, 251, 235),
            "items": []
        },
    ]

    if isinstance(swot_data, dict):
        quadrants[0]["items"] = swot_data.get("strengths", swot_data.get("diem_manh", swot_data.get("S", [])))
        quadrants[1]["items"] = swot_data.get("weaknesses", swot_data.get("diem_yeu", swot_data.get("W", [])))
        quadrants[2]["items"] = swot_data.get("opportunities", swot_data.get("co_hoi", swot_data.get("O", [])))
        quadrants[3]["items"] = swot_data.get("threats", swot_data.get("thach_thuc", swot_data.get("T", [])))
    elif isinstance(swot_data, list):
        for idx, item in enumerate(swot_data[:4]):
            if isinstance(item, dict):
                quadrants[idx]["items"] = item.get("items", item.get("bullets", []))
                if item.get("title"):
                    quadrants[idx]["title"] = item["title"]

    total_w = 11.733
    total_h = min(5.0, 7.0 - top_y - 0.2)
    gap_x = 0.30
    gap_y = 0.25
    card_w = (total_w - gap_x) / 2
    card_h = (total_h - gap_y) / 2

    for idx, quad in enumerate(quadrants):
        r = idx // 2
        c = idx % 2
        x = 0.8 + c * (card_w + gap_x)
        y = top_y + 0.15 + r * (card_h + gap_y)

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x), Inches(y), Inches(card_w), Inches(card_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = quad["bg"]
        card.line.color.rgb = quad["border"]
        card.line.width = Pt(1.5)

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.25)
        tf.margin_right = Inches(0.25)
        tf.margin_top = Inches(0.25)

        p_header = tf.paragraphs[0]
        p_header.space_after = Pt(8)
        header_color = quad["color"] if isinstance(quad["color"], (RGBColor, str)) else None
        set_paragraph_text_clean(
            p_header, f"[{quad['key']}]  {quad['title']}", font_size_pt=13, is_bold=True,
            color=header_color, font_name=theme["font_heading"]
        )

        items = quad["items"]
        if isinstance(items, str):
            items = [items]
        for itm in (items or [])[:4]:
            p_itm = tf.add_paragraph()
            p_itm.space_after = Pt(3)
            set_paragraph_text_clean(
                p_itm, f"• {itm}", font_size_pt=11, is_bold=False,
                color=theme.get("text_color", RGBColor(0, 0, 0)),
                font_name=theme["font_body"]
            )

    return slide


def add_process_chevron_slide(
    prs: PresentationType,
    title: str,
    steps: List[Dict[str, Any]],
    subtitle: Optional[str] = None,
    banner: Optional[str] = None,
    theme_name: str = "corporate_blue",
    target_slide: Optional[Any] = None,
) -> Any:
    """Creates a Horizontal Sequential Process Workflow slide with 3 to 6 steps and step connectors."""
    theme = get_theme(theme_name)
    slide = _prepare_slide(prs, theme, target_slide=target_slide)
    top_y = _add_slide_header(slide, title, subtitle, theme, banner=banner)

    step_items = steps[:6] if len(steps) > 6 else steps
    count = max(1, len(step_items))
    total_w = 11.733
    gap = 0.22
    card_w = (total_w - (count - 1) * gap) / count
    card_top = top_y + 0.35
    card_h = min(4.3, 7.0 - card_top)

    for i, step in enumerate(step_items):
        card_x = 0.8 + i * (card_w + gap)

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(card_x), Inches(card_top), Inches(card_w), Inches(card_h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme.get("card_bg", RGBColor(255, 255, 255))
        card.line.color.rgb = theme.get("accent_color", RGBColor(37, 99, 235)) if i == 0 else theme.get("card_border", RGBColor(226, 232, 240))
        card.line.width = Pt(2.0 if i == 0 else 1.2)

        # Arrow connector to next step
        if i < count - 1:
            arrow_x = card_x + card_w + (gap - 0.16) / 2
            arrow = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW,
                Inches(arrow_x), Inches(card_top + card_h / 2 - 0.1),
                Inches(0.16), Inches(0.2)
            )
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = theme.get("accent_color", RGBColor(37, 99, 235))
            arrow.line.fill.background()

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.2)
        tf.margin_right = Inches(0.2)
        tf.margin_top = Inches(0.25)

        # Step badge (e.g. STEP 01)
        p_badge = tf.paragraphs[0]
        p_badge.space_after = Pt(6)
        set_paragraph_text_clean(
            p_badge, f"BƯỚC {i+1:02d}", font_size_pt=10, is_bold=True,
            color=theme.get("accent_color", RGBColor(37, 99, 235)),
            font_name=theme["font_heading"]
        )

        # Step title
        s_title = str(step.get("title", step.get("name", f"Giai đoạn {i+1}")))
        p_title = tf.add_paragraph()
        p_title.space_after = Pt(6)
        set_paragraph_text_clean(
            p_title, s_title, font_size_pt=12.5, is_bold=True,
            color=theme.get("title_color", RGBColor(0, 0, 0)),
            font_name=theme["font_heading"]
        )

        # Duration/Time tag if provided
        time_tag = step.get("duration", step.get("time", step.get("timeline", "")))
        if time_tag:
            p_time = tf.add_paragraph()
            p_time.space_after = Pt(6)
            set_paragraph_text_clean(
                p_time, str(time_tag), font_size_pt=10, is_bold=False, is_italic=True,
                color=theme.get("subtitle_color", RGBColor(100, 116, 139)),
                font_name=theme["font_body"]
            )

        # Actions / details
        actions = step.get("actions", step.get("bullets", step.get("desc", [])))
        if isinstance(actions, str):
            actions = [actions]
        for act in (actions or [])[:3]:
            p_act = tf.add_paragraph()
            p_act.space_after = Pt(3)
            set_paragraph_text_clean(
                p_act, f"• {act}", font_size_pt=10.5, is_bold=False,
                color=theme.get("text_color", RGBColor(0, 0, 0)),
                font_name=theme["font_body"]
            )

    return slide


# ---------------------------------------------------------------------------
# High-Level Spec Dispatcher
# ---------------------------------------------------------------------------

def write_pptx_from_spec(
    spec: Dict[str, Any],
    output_path: str,
    theme_name: str = "corporate_blue",
    template_path: Optional[str] = None,
) -> str:
    """
    Compiles a structured JSON Slide Spec dictionary into a finished .pptx file.
    Supports in_place_template mode for mutating existing slides in-place.
    """
    applied_theme = spec.get("theme", theme_name)
    theme = get_theme(applied_theme)
    tpl = template_path or spec.get("template")
    prs = init_presentation(template_path=tpl)

    is_in_place = spec.get("mode") == "in_place_template" or bool(tpl and spec.get("in_place", False))
    raw_slides_data = spec.get("slides", [])
    slides_data = paginate_slide_specs(raw_slides_data) if not is_in_place else raw_slides_data

    for s_idx, s in enumerate(slides_data):
        stype = s.get("type", "content")
        title = s.get("title", "Untitled Slide")
        subtitle = s.get("subtitle")
        banner = s.get("banner")
        slide_num = s.get("slide_number", s.get("number", s_idx + 1))

        # Check for skip/keep
        if stype in ("keep", "skip", "pass"):
            continue

        target_slide = None
        if is_in_place:
            target_idx = s.get("slide_index")
            if target_idx is not None:
                # 1-indexed slide_index
                actual_idx = target_idx - 1
            else:
                actual_idx = s_idx
            if 0 <= actual_idx < len(prs.slides):
                target_slide = prs.slides[actual_idx]

        # Dispatch to slide builders
        slide_obj = None
        if stype == "title":
            slide_obj = add_title_slide(
                prs,
                title=title,
                subtitle=subtitle,
                presenter=s.get("presenter"),
                date_str=s.get("date"),
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("chapter", "chapter_divider"):
            slide_obj = add_chapter_slide(
                prs,
                chapter_num=s.get("chapter_num", s.get("number", "CHAPTER")),
                title=title,
                subtitle=subtitle,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype == "content":
            slide_obj = add_content_slide(
                prs,
                title=title,
                bullets=s.get("bullets", []),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                bullet_font_size=float(s.get("bullet_font_size", 16.5)),
                target_slide=target_slide,
            )
        elif stype == "two_column":
            slide_obj = add_two_column_slide(
                prs,
                title=title,
                left_bullets=s.get("left_bullets", []),
                right_bullets=s.get("right_bullets", []),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("diagram", "illustration"):
            slide_obj = add_diagram_slide(
                prs,
                title=title,
                image_path=s.get("image_path") or s.get("illustration") or s.get("path", ""),
                caption=s.get("caption"),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                mockup=s.get("mockup"),
                url=s.get("url"),
                target_slide=target_slide,
            )
        elif stype in ("mockup", "mockup_browser", "mockup_mobile", "browser_mockup", "mobile_mockup"):
            mtype = s.get("mockup", "mobile" if ("mobile" in stype or "phone" in stype) else "browser")
            slide_obj = add_mockup_slide(
                prs,
                title=title,
                image_path=s.get("image_path") or s.get("illustration") or s.get("path", ""),
                mockup_type=mtype,
                url=s.get("url"),
                caption=s.get("caption"),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("split_diagram", "split_card_diagram"):
            slide_obj = add_split_diagram_slide(
                prs,
                title=title,
                bullets=s.get("bullets", []),
                image_path=s.get("image_path") or s.get("illustration") or s.get("path", ""),
                caption=s.get("caption"),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                card_width_ratio=float(s.get("card_width_ratio", 0.50)),
                bullet_font_size=float(s.get("bullet_font_size", 16.0)),
                mockup=s.get("mockup"),
                url=s.get("url"),
                target_slide=target_slide,
            )
        elif stype in ("split_mockup", "split_card_mockup"):
            mtype = s.get("mockup", "mobile" if ("mobile" in stype or "phone" in stype) else "browser")
            slide_obj = add_split_mockup_slide(
                prs,
                title=title,
                bullets=s.get("bullets", []),
                image_path=s.get("image_path") or s.get("illustration") or s.get("path", ""),
                mockup_type=mtype,
                url=s.get("url"),
                caption=s.get("caption"),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                card_width_ratio=float(s.get("card_width_ratio", 0.45)),
                bullet_font_size=float(s.get("bullet_font_size", 16.0)),
                target_slide=target_slide,
            )
        elif stype in ("dual_diagram", "split_card_dual_diagram"):
            images = s.get("images", [])
            img1 = s.get("img1_path", s.get("image_path_1", images[0].get("path") if len(images) > 0 else ""))
            cap1 = s.get("cap1", s.get("caption_1", images[0].get("caption") if len(images) > 0 else ""))
            img2 = s.get("img2_path", s.get("image_path_2", images[1].get("path") if len(images) > 1 else ""))
            cap2 = s.get("cap2", s.get("caption_2", images[1].get("caption") if len(images) > 1 else ""))
            slide_obj = add_dual_diagram_slide(
                prs,
                title=title,
                bullets=s.get("bullets", []),
                img1_path=img1,
                cap1=cap1,
                img2_path=img2,
                cap2=cap2,
                subtitle=subtitle,
                banner=banner,
                orientation=s.get("orientation", "vertical"),
                theme_name=applied_theme,
                card_width_ratio=float(s.get("card_width_ratio", 0.50)),
                bullet_font_size=float(s.get("bullet_font_size", 16.0)),
                target_slide=target_slide,
            )
        elif stype in ("metrics_summary", "metrics_cards", "multi_card_summary"):
            slide_obj = add_metrics_summary_slide(
                prs,
                title=title,
                cards=s.get("cards", []),
                summary_bullets=s.get("summary_bullets", s.get("summary", None)),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                card_font_size=float(s.get("card_font_size", 13.5)),
                summary_font_size=float(s.get("summary_font_size", 13.5)),
                target_slide=target_slide,
            )
        elif stype in ("thank_you", "closing", "qa"):
            slide_obj = add_thank_you_slide(
                prs,
                title=title or "THANK YOU FOR LISTENING!",
                subtitle=subtitle,
                presenter=s.get("presenter"),
                advisor=s.get("advisor"),
                qa_text=s.get("qa_text", "Questions & Answers Session"),
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype == "kpi_cards":
            slide_obj = add_kpi_cards_slide(
                prs,
                title=title,
                cards=s.get("cards", []),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("grid_cards", "cards"):
            slide_obj = add_grid_cards_slide(
                prs,
                title=title,
                cards=s.get("cards", []),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype == "table":
            slide_obj = add_table_slide(
                prs,
                title=title,
                headers=s.get("headers", []),
                rows=s.get("rows", []),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("chart", "native_chart", "chart_slide"):
            try:
                from .charts import add_chart_slide
            except (ImportError, ValueError):
                from core.pptx.charts import add_chart_slide
            slide_obj = add_chart_slide(prs, s, theme=theme, target_slide=target_slide)
        elif stype in ("code", "code_block", "ascii_diagram"):
            slide_obj = add_code_slide(
                prs,
                title=title,
                code=s.get("code", s.get("content", "")),
                language=s.get("language", "text"),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("kpi_summary", "kpi_metrics", "kpi_summary_slide"):
            slide_obj = add_kpi_summary_slide(
                prs,
                title=title,
                metrics=s.get("metrics", s.get("cards", [])),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("timeline", "roadmap", "timeline_roadmap", "timeline_slide"):
            slide_obj = add_timeline_roadmap_slide(
                prs,
                title=title,
                milestones=s.get("milestones", s.get("items", s.get("steps", []))),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("swot", "swot_matrix", "swot_slide"):
            slide_obj = add_swot_matrix_slide(
                prs,
                title=title,
                swot_data=s.get("swot", s.get("data", s.get("quadrants", {}))),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )
        elif stype in ("process", "chevron", "process_chevron", "process_slide", "steps"):
            slide_obj = add_process_chevron_slide(
                prs,
                title=title,
                steps=s.get("steps", s.get("items", [])),
                subtitle=subtitle,
                banner=banner,
                theme_name=applied_theme,
                target_slide=target_slide,
            )

        if slide_obj is not None and is_in_place:
            _update_slide_number(slide_obj, slide_num, theme)

    # Trim extra slides if slide_count specified and drop package relationships cleanly
    raw_target_count = spec.get("slide_count")
    if raw_target_count is not None:
        try:
            target_count = max(0, int(raw_target_count))
        except (TypeError, ValueError):
            target_count = len(prs.slides)
        while len(prs.slides) > target_count:
            idx_to_del = len(prs.slides) - 1
            slide_id = prs.slides._sldIdLst[idx_to_del]
            r_id = getattr(slide_id, "rId", None)
            prs.slides._sldIdLst.remove(slide_id)
            if r_id:
                try:
                    prs.part.drop_rel(r_id)
                except Exception:
                    pass

    return safe_save_pptx(prs, output_path)
