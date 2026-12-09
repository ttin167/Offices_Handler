# -*- coding: utf-8 -*-
"""core.converter.md_toc — Interactive GFM & Word OpenXML Bookmark TOC Engine."""

from __future__ import annotations
import os
import re
import shutil
import sys
import yaml
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

import pymupdf
import docx
import docx.text
import docx.text.paragraph
import docx.table
import docx.oxml
from docx.document import Document as DocumentType
from docx.shared import Pt, Inches, Length, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from xml.sax.saxutils import escape as xml_escape

from core.utils.vn_text import VIETNAMESE_ACCENT_MAP, remove_vietnamese_accents

NS_W = nsdecls("w")
NS_W_R = nsdecls("w", "r")
TOC_LINE_REGEX = re.compile(r"^(.*?)(?:\.{2,}|…+|(?:\.\s+){2,}\.|\t)\s*(\d+)$")

def slugify_markdown_heading(text: str) -> str:
    """
    Generate a normalized GFM-compliant anchor slug matching VS Code and GitHub Markdown parsers.
    Preserves Vietnamese unicode characters while stripping markdown syntax and punctuation.
    """
    t = re.sub(r"\[(.*?)\]\(.*?\)", r"\1", text)
    t = re.sub(r"[*_`$]", "", t)
    t = t.replace(r"\ge", "ge").replace(r"\le", "le")
    t = t.strip().lower()
    t = re.sub(r"[^\w\s-]", "", t, flags=re.UNICODE)
    t = re.sub(r"\s+", "-", t)
    return t.strip("-")


def make_word_bookmark_name(slug_or_text: str, idx: int) -> str:
    """
    Generate a valid Word OpenXML bookmark name complying with ISO/IEC 29500:
    - Starts with underscore or letter
    - Length <= 40 characters
    - Contains only [a-zA-Z0-9_] (unaccented ASCII)
    """
    ascii_str = remove_vietnamese_accents(slug_or_text)
    clean = re.sub(r"[^a-zA-Z0-9_]", "_", ascii_str).strip("_")
    clean = re.sub(r"_+", "_", clean)
    name = f"_bm_{idx}_{clean}"
    return name[:40]


def normalize_text_for_match(text: str) -> str:
    """Normalize heading or TOC text for fuzzy cross-matching."""
    t = re.sub(r"\[(.*?)\]\(.*?\)", r"\1", text)
    t = re.sub(r"[*_`$]", "", t)
    t = remove_vietnamese_accents(t).lower()
    t = re.sub(r"[^a-z0-9]", "", t)
    return t


def _attach_bookmark_to_heading(h_para: docx.text.paragraph.Paragraph, bm_id: int, bm_name: str) -> None:
    """Insert <w:bookmarkStart> and <w:bookmarkEnd> tags into a heading paragraph."""
    bm_start = parse_xml(f'<w:bookmarkStart {NS_W} w:id="{bm_id}" w:name="{bm_name}"/>')
    bm_end = parse_xml(f'<w:bookmarkEnd {NS_W} w:id="{bm_id}"/>')
    h_para._p.insert(0, bm_start)
    h_para._p.append(bm_end)


def generate_markdown_toc(md_content: str, min_level: int = 1, max_level: int = 3) -> str:
    """
    Generate an interactive, GFM/VS Code compliant Table of Contents block from Markdown content.
    Produces clean nested bullet lists with clickable anchor links [Title](#slug).
    """
    lines = md_content.splitlines()
    in_code_block = False
    toc_lines: List[str] = []

    for line in lines:
        s_line = line.strip()
        if s_line.startswith("```"):
            in_code_block = not in_code_block
            continue
        if in_code_block:
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", s_line)
        if m:
            lvl = len(m.group(1))
            if lvl < min_level or lvl > max_level:
                continue
            h_text = m.group(2).strip()
            # Skip the TOC heading itself
            if "mục lục" in h_text.lower() or "table of contents" in h_text.lower():
                continue
            slug = slugify_markdown_heading(h_text)
            indent = "  " * (lvl - min_level)
            toc_lines.append(f"{indent}- [{h_text}](#{slug})")

    return "\n".join(toc_lines)


def update_markdown_toc_in_file(md_path: str, max_level: int = 3) -> bool:
    """
    Synchronize or insert an interactive Table of Contents into a Markdown file.
    If <!-- TOC_START --> and <!-- TOC_END --> markers exist, replaces content between them.
    Otherwise, inserts beneath the first H1/H2 header.
    """
    if not os.path.isfile(md_path):
        return False
    with open(md_path, "r", encoding="utf-8") as f:
        content = f.read()

    new_toc = generate_markdown_toc(content, min_level=2, max_level=max_level)
    if not new_toc:
        return False

    toc_block = f"<!-- TOC_START -->\n{new_toc}\n<!-- TOC_END -->"
    if "<!-- TOC_START -->" in content and "<!-- TOC_END -->" in content:
        updated = re.sub(
            r"<!-- TOC_START -->.*?<!-- TOC_END -->",
            lambda _m: toc_block,
            content,
            flags=re.DOTALL,
        )
    else:
        # Check if there is already a ## MỤC LỤC section
        m_toc_sec = re.search(r"(##\s+MỤC LỤC[^\n]*\n)(.*?)(?=\n##|\n---|\Z)", content, flags=re.DOTALL | re.IGNORECASE)
        if m_toc_sec:
            updated = content[:m_toc_sec.start(2)] + f"\n{new_toc}\n" + content[m_toc_sec.end(2):]
        else:
            # Insert after the first H1
            m_h1 = re.search(r"(^#\s+[^\n]+\n)", content, flags=re.MULTILINE)
            if m_h1:
                insert_pos = m_h1.end()
                updated = content[:insert_pos] + f"\n## MỤC LỤC TỔNG QUAN\n\n{new_toc}\n\n---\n" + content[insert_pos:]
            else:
                updated = f"## MỤC LỤC TỔNG QUAN\n\n{new_toc}\n\n---\n\n" + content

    with open(md_path, "w", encoding="utf-8") as f:
        f.write(updated)
    return True
