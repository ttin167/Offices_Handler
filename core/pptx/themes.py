"""core.pptx.themes — Presentation Theme Palettes & Illustration Asset Resolver."""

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

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

SLIDE_WIDTH_IN = 13.333
SLIDE_HEIGHT_IN = 7.5

THEMES: Dict[str, Dict[str, Any]] = {
    "corporate_blue": {
        "bg_color": RGBColor(248, 250, 252),        # #f8fafc
        "title_color": RGBColor(0, 0, 0),           # Pure Black (PPTX_INV_10)
        "subtitle_color": RGBColor(0, 0, 0),        # Pure Black (PPTX_INV_10)
        "text_color": RGBColor(0, 0, 0),            # Pure Black (PPTX_INV_10)
        "accent_color": RGBColor(37, 99, 235),      # #2563eb Cobalt Blue
        "accent_light": RGBColor(239, 246, 255),    # #eff6ff Blue-50
        "card_bg": RGBColor(255, 255, 255),         # #ffffff
        "card_border": RGBColor(203, 213, 225),     # #cbd5e1
        "font_heading": "Calibri",
        "font_body": "Calibri",
    },
    "modern_dark": {
        "bg_color": RGBColor(15, 23, 42),           # #0f172a Slate-900
        "title_color": RGBColor(56, 189, 248),      # #38bdf8 Cyan Neon
        "subtitle_color": RGBColor(148, 163, 184),  # #94a3b8 Slate-400
        "text_color": RGBColor(241, 245, 249),      # #f1f5f9
        "accent_color": RGBColor(56, 189, 248),     # #38bdf8
        "accent_light": RGBColor(30, 41, 59),       # #1e293b
        "card_bg": RGBColor(30, 41, 59),            # #1e293b
        "card_border": RGBColor(51, 65, 85),        # #334155
        "font_heading": "Arial",
        "font_body": "Arial",
    },
    "cyber_tech_dark": {
        "bg_color": RGBColor(8, 12, 20),           # #080c14 Dark Navy Slate
        "title_color": RGBColor(56, 189, 248),      # #38bdf8 Cyan Neon
        "subtitle_color": RGBColor(148, 163, 184),  # #94a3b8 Slate-400
        "text_color": RGBColor(226, 232, 240),      # #e2e8f0 Slate-200
        "accent_color": RGBColor(14, 165, 233),     # #0ea5e9 Cyan-500
        "accent_light": RGBColor(15, 23, 42),       # #0f172a
        "card_bg": RGBColor(15, 23, 42),            # #0f172a
        "card_border": RGBColor(30, 41, 59),        # #1e293b
        "font_heading": "Segoe UI",
        "font_body": "Segoe UI",
    },
    "minimalist_nordic": {
        "bg_color": RGBColor(250, 250, 249),        # #fafaf9 Warm Stone
        "title_color": RGBColor(0, 0, 0),           # Pure Black (PPTX_INV_10)
        "subtitle_color": RGBColor(0, 0, 0),        # Pure Black (PPTX_INV_10)
        "text_color": RGBColor(0, 0, 0),            # Pure Black (PPTX_INV_10)
        "accent_color": RGBColor(13, 148, 136),     # #0d9488 Nordic Teal
        "accent_light": RGBColor(240, 253, 250),    # #f0fdfa Teal-50
        "card_bg": RGBColor(255, 255, 255),         # #ffffff
        "card_border": RGBColor(229, 231, 235),     # #e5e7eb
        "font_heading": "Segoe UI",
        "font_body": "Segoe UI",
    },
    "academic_light": {
        "bg_color": RGBColor(255, 255, 255),        # #ffffff
        "title_color": RGBColor(0, 0, 0),           # Pure Black (PPTX_INV_10)
        "subtitle_color": RGBColor(0, 0, 0),        # Pure Black (PPTX_INV_10)
        "text_color": RGBColor(0, 0, 0),            # Pure Black (PPTX_INV_10)
        "accent_color": RGBColor(2, 132, 199),      # #0284c7 Sky-600
        "accent_light": RGBColor(240, 249, 255),    # #f0f9ff
        "card_bg": RGBColor(248, 250, 252),         # #f8fafc
        "card_border": RGBColor(226, 232, 240),     # #e2e8f0
        "font_heading": "Times New Roman",
        "font_body": "Times New Roman",
    },
    "thesis_blue": {
        "bg_color": RGBColor(248, 250, 252),        # #f8fafc
        "title_color": RGBColor(0, 0, 0),           # Pure Black (PPTX_INV_10)
        "subtitle_color": RGBColor(0, 0, 0),        # Pure Black (PPTX_INV_10)
        "text_color": RGBColor(0, 0, 0),            # Pure Black (PPTX_INV_10)
        "accent_color": RGBColor(0, 81, 226),       # #0051e2 Royal Blue
        "accent_light": RGBColor(239, 246, 255),    # #eff6ff Blue-50
        "card_bg": RGBColor(255, 255, 255),         # #ffffff
        "card_border": RGBColor(203, 213, 225),     # #cbd5e1
        "font_heading": "Tahoma",
        "font_body": "Calibri",
    },
}


def get_theme(theme_name: str) -> Dict[str, Any]:
    return THEMES.get(theme_name, THEMES["corporate_blue"])


# ---------------------------------------------------------------------------
# Vector Illustrations & Asset Resolver
# ---------------------------------------------------------------------------

ILLUSTRATION_ALIASES: Dict[str, str] = {
    "cloud": "cloud_architecture.png",
    "cloud_architecture": "cloud_architecture.png",
    "cloud_architecture.png": "cloud_architecture.png",
    "data": "data_analytics.png",
    "analytics": "data_analytics.png",
    "data_analytics": "data_analytics.png",
    "data_analytics.png": "data_analytics.png",
    "security": "security_shield.png",
    "shield": "security_shield.png",
    "security_shield": "security_shield.png",
    "security_shield.png": "security_shield.png",
    "team": "team_collaboration.png",
    "collaboration": "team_collaboration.png",
    "team_collaboration": "team_collaboration.png",
    "team_collaboration.png": "team_collaboration.png",
    "workflow": "workflow_automation.png",
    "automation": "workflow_automation.png",
    "workflow_automation": "workflow_automation.png",
    "workflow_automation.png": "workflow_automation.png",
}


def _resolve_asset_path(image_path: Optional[str]) -> str:
    """
    Resolves an image path or illustration keyword alias to an absolute filesystem path.
    Supports aliases like 'cloud', 'analytics', 'workflow_automation', etc.
    """
    if not image_path:
        return ""
    if os.path.isfile(image_path):
        return os.path.abspath(image_path)

    clean_name = os.path.basename(image_path).strip().lower()
    target_filename = ILLUSTRATION_ALIASES.get(clean_name, clean_name)

    search_candidates = [
        os.path.join(BASE_DIR, "diagram_assets", "illustrations", target_filename),
        os.path.join(BASE_DIR, "diagram_assets", target_filename),
        os.path.join("diagram_assets", "illustrations", target_filename),
        os.path.join("diagram_assets", target_filename),
        os.path.join(BASE_DIR, target_filename),
    ]
    for c in search_candidates:
        if os.path.isfile(c):
            return os.path.abspath(c)
    return image_path
