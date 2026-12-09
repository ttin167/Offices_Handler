# -*- coding: utf-8 -*-
"""core.converter.md_styles — PDF/DOCX Styling Schema Extractor & Decoupled Markdown Exporter."""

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

from .md_toc import NS_W, NS_W_R, TOC_LINE_REGEX

def _hex_to_rgb(hex_str: str) -> RGBColor:
    cleaned = hex_str.lstrip("#")
    if len(cleaned) == 6:
        try:
            r = int(cleaned[0:2], 16)
            g = int(cleaned[2:4], 16)
            b = int(cleaned[4:6], 16)
            return RGBColor(r, g, b)
        except ValueError:
            pass
    return RGBColor(30, 41, 59)


def _parse_length(val: Any, default_inches: float = 1.0) -> Union[Inches, Pt, Length]:
    if val is None:
        return Inches(default_inches)
    if isinstance(val, (int, float)):
        return Inches(float(val))
    val_s = str(val).strip().lower()
    if val_s.endswith("in") or val_s.endswith("inch") or val_s.endswith("inches"):
        num = re.sub(r"[a-z]", "", val_s).strip()
        try:
            return Inches(float(num))
        except ValueError:
            return Inches(default_inches)
    elif val_s.endswith("cm"):
        num = val_s.replace("cm", "").strip()
        try:
            return Inches(float(num) / 2.54)
        except ValueError:
            return Inches(default_inches)
    elif val_s.endswith("pt"):
        num = val_s.replace("pt", "").strip()
        try:
            return Pt(float(num))
        except ValueError:
            return Inches(default_inches)
    try:
        return Inches(float(val_s))
    except ValueError:
        return Inches(default_inches)


def _pdf_fill_to_hex(fill: Any) -> Optional[str]:
    """Convert PyMuPDF drawing fill tuple (1-tuple gray, 3-tuple RGB, or 4-tuple CMYK) to #RRGGBB."""
    if fill is None:
        return None
    if isinstance(fill, (int, float)):
        v = max(0, min(255, int(round(float(fill) * 255))))
        return f"#{v:02X}{v:02X}{v:02X}"
    if not isinstance(fill, (list, tuple)):
        return None
    n = len(fill)
    try:
        if n == 1:
            v = max(0, min(255, int(round(float(fill[0]) * 255))))
            return f"#{v:02X}{v:02X}{v:02X}"
        if n == 3:
            r, g, b_val = (max(0, min(255, int(round(float(c_val) * 255)))) for c_val in fill)
            return f"#{r:02X}{g:02X}{b_val:02X}"
        if n == 4:
            c, m, y, k = (max(0.0, min(1.0, float(x))) for x in fill)
            r = max(0, min(255, int(round((1.0 - c) * (1.0 - k) * 255))))
            g = max(0, min(255, int(round((1.0 - m) * (1.0 - k) * 255))))
            b_val = max(0, min(255, int(round((1.0 - y) * (1.0 - k) * 255))))
            return f"#{r:02X}{g:02X}{b_val:02X}"
    except (TypeError, ValueError):
        return None
    return None


def extract_pdf_styling_metadata(doc: pymupdf.Document) -> Dict[str, Any]:
    """
    Scan PDF sample pages to detect ground truth geometry and styling:
    - Page dimensions & margins (top, bottom, left, right).
    - Dominant body font family & size.
    - Prominent heading color (e.g. Red #C00000).
    - Dominant table header background fill color (e.g. Peach #FFE8E0).
    """
    if len(doc) == 0:
        return {}

    first_page = doc[0]
    p_w, p_h = first_page.rect.width, first_page.rect.height
    is_letter = abs(p_w - 612) < 30 and abs(p_h - 792) < 30
    page_size = "Letter" if is_letter else "A4"

    sample_limit = min(20, len(doc))
    lefts, rights, tops, bottoms = [], [], [], []
    fonts: Dict[str, int] = {}
    colors: Dict[str, int] = {}
    heading_colors: Dict[str, int] = {}
    fill_counts: Dict[str, int] = {}

    for p_idx in range(sample_limit):
        p = doc[p_idx]

        # Scan text blocks for margins
        blocks = p.get_text("blocks")
        for b in blocks:
            if b[1] > 45 and b[3] < p_h - 45 and (b[2] - b[0]) > 40:
                lefts.append(b[0])
                rights.append(p_w - b[2])
                tops.append(b[1])
                bottoms.append(p_h - b[3])

        # Scan text spans for fonts & colors
        td = p.get_text("dict")
        for b in td.get("blocks", []):
            if "lines" not in b:
                continue
            for l in b["lines"]:
                for s in l.get("spans", []):
                    txt = s.get("text", "").strip()
                    if not txt:
                        continue
                    font_base = s.get("font", "Calibri").split(",")[0].split("-")[0]
                    sz = round(s.get("size", 11.0), 1)
                    c = s.get("color", 0)
                    hex_c = f"#{c:06X}" if isinstance(c, int) else "#000000"

                    fonts[font_base] = fonts.get(font_base, 0) + len(txt)
                    colors[hex_c] = colors.get(hex_c, 0) + len(txt)

                    if sz >= 14 or "Bold" in s.get("font", ""):
                        if hex_c not in ("#000000", "#FFFFFF", "#202124", "#333333"):
                            heading_colors[hex_c] = heading_colors.get(hex_c, 0) + len(txt)

        # Scan drawings for table header vector fills (supports gray, RGB, CMYK tuples)
        for d in p.get_drawings():
            hex_fill = _pdf_fill_to_hex(d.get("fill"))
            if hex_fill and hex_fill not in ("#000000", "#FFFFFF"):
                fill_counts[hex_fill] = fill_counts.get(hex_fill, 0) + 1

    def to_in_str(val_list: List[float], default_in: float) -> str:
        if not val_list:
            return f"{default_in:.2f}in"
        val_in = round(min(val_list) / 72.0, 2)
        val_in = max(0.40, min(1.25, val_in))
        return f"{val_in:.2f}in"

    margin_left = to_in_str(lefts, 1.0)
    margin_right = to_in_str(rights, 0.55)
    margin_top = to_in_str(tops, 0.63)
    margin_bottom = to_in_str(bottoms, 0.87)

    dom_font = sorted(fonts.items(), key=lambda x: x[1], reverse=True)[0][0] if fonts else "Calibri"
    dom_color = sorted(colors.items(), key=lambda x: x[1], reverse=True)[0][0] if colors else "#000000"
    heading_color = sorted(heading_colors.items(), key=lambda x: x[1], reverse=True)[0][0] if heading_colors else "#C00000"
    table_header_bg = sorted(fill_counts.items(), key=lambda x: x[1], reverse=True)[0][0] if fill_counts else "#FFE8E0"

    return {
        "geometry": {
            "page_size": page_size,
            "margin": {
                "top": margin_top,
                "bottom": margin_bottom,
                "left": margin_left,
                "right": margin_right
            }
        },
        "typography": {
            "font_family": f"{dom_font}, Arial, sans-serif",
            "font_size": "11pt",
            "body_color": dom_color,
            "line_spacing": 1.15
        },
        "headings": {
            "color": heading_color,
            "h1_size": "16pt",
            "h2_size": "13pt",
            "h3_size": "12pt",
            "h4_size": "11pt"
        },
        "tables": {
            "header_background": table_header_bg,
            "border_color": "#000000",
            "cell_padding": "6pt"
        },
        "lists": {
            "bullet_glyph": "•",
            "space_before": "2pt",
            "space_after": "2pt"
        }
    }


def extract_docx_styling_metadata(doc: DocumentType) -> Dict[str, Any]:
    """Extract geometry and styling schema from an existing DOCX document."""
    sec = doc.sections[0]
    p_w = sec.page_width.inches if sec.page_width else 8.5
    p_h = sec.page_height.inches if sec.page_height else 11.0
    page_size = "Letter" if abs(p_w - 8.5) < 0.5 and abs(p_h - 11.0) < 0.5 else "A4"

    top_m = f"{sec.top_margin.inches:.2f}in" if sec.top_margin else "0.63in"
    bottom_m = f"{sec.bottom_margin.inches:.2f}in" if sec.bottom_margin else "0.87in"
    left_m = f"{sec.left_margin.inches:.2f}in" if sec.left_margin else "1.00in"
    right_m = f"{sec.right_margin.inches:.2f}in" if sec.right_margin else "0.55in"

    # Font & Color detection
    fonts: Dict[str, int] = {}
    colors: Dict[str, int] = {}
    heading_colors: Dict[str, int] = {}

    for p in doc.paragraphs:
        for r in p.runs:
            txt = r.text.strip()
            if not txt:
                continue
            if r.font.name:
                fonts[r.font.name] = fonts.get(r.font.name, 0) + len(txt)
            if r.font.color and r.font.color.rgb:
                hex_c = f"#{r.font.color.rgb}"
                colors[hex_c] = colors.get(hex_c, 0) + len(txt)
                style_name = (p.style.name if p.style and p.style.name else "")
                if style_name.startswith("Heading") or r.bold:
                    if hex_c.upper() not in ("#000000", "#FFFFFF", "#1E293B", "#333333", "#202124"):
                        heading_colors[hex_c.upper()] = heading_colors.get(hex_c.upper(), 0) + len(txt)

    dom_font = sorted(fonts.items(), key=lambda x: x[1], reverse=True)[0][0] if fonts else "Calibri"
    dom_color = sorted(colors.items(), key=lambda x: x[1], reverse=True)[0][0] if colors else "#000000"
    heading_color = sorted(heading_colors.items(), key=lambda x: x[1], reverse=True)[0][0] if heading_colors else "#C00000"

    # Table header fill detection
    table_header_bg = "#FFE8E0"
    for t in doc.tables:
        if t.rows:
            tcPr = t.rows[0].cells[0]._tc.get_or_add_tcPr()
            shd = tcPr.find(qn("w:shd"))
            if shd is not None:
                fill_val = shd.get(qn("w:fill"))
                if fill_val and fill_val.lower() not in ("auto", "none", "ffffff", "000000"):
                    table_header_bg = f"#{fill_val.upper()}"
                    break

    return {
        "geometry": {
            "page_size": page_size,
            "margin": {
                "top": top_m,
                "bottom": bottom_m,
                "left": left_m,
                "right": right_m
            }
        },
        "typography": {
            "font_family": f"{dom_font}, Arial, sans-serif",
            "font_size": "11pt",
            "body_color": dom_color,
            "line_spacing": 1.15
        },
        "headings": {
            "color": heading_color,
            "h1_size": "16pt",
            "h2_size": "13pt",
            "h3_size": "12pt",
            "h4_size": "11pt"
        },
        "tables": {
            "header_background": table_header_bg,
            "border_color": "#000000",
            "cell_padding": "6pt"
        },
        "lists": {
            "bullet_glyph": "•",
            "space_before": "2pt",
            "space_after": "2pt"
        }
    }


# ==============================================================================
# 1. DOCX -> Decoupled (Data .md + Style .style.yaml)
# ==============================================================================
def docx_to_decoupled(
    docx_path: str,
    md_path: Optional[str] = None,
    style_yaml_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None
) -> Tuple[bool, str, str]:
    """
    Extracts a pristine DOCX into two decoupled files:
    1. [name].md: Pure GFM Markdown containing 100% semantic content (no styling tags).
    2. [name].style.yaml: Structured layout & typography schema (CSS equivalent).
    """
    if not os.path.isfile(docx_path):
        return False, f"File không tồn tại: {docx_path}", ""

    stem = os.path.splitext(docx_path)[0]
    if not md_path:
        md_path = stem + ".md"
    if not style_yaml_path:
        style_yaml_path = stem + ".style.yaml"

    out_dir = os.path.dirname(os.path.abspath(md_path))
    base_name = os.path.splitext(os.path.basename(md_path))[0]
    assets_dir = os.path.join(out_dir, f"{base_name}_assets")
    os.makedirs(assets_dir, exist_ok=True)

    doc = docx.Document(docx_path)

    # 1. Extract and Save Style YAML
    style_meta = extract_docx_styling_metadata(doc)
    with open(style_yaml_path, "w", encoding="utf-8") as f_yaml:
        yaml.dump(style_meta, f_yaml, sort_keys=False, allow_unicode=True)

    # 2. Extract Images from relationships keyed by rId (matches a:blip r:embed / v:imagedata r:id)
    img_map: Dict[str, str] = {}
    img_idx = 0
    for r_id, rel in doc.part.rels.items():
        if getattr(rel, "is_external", False):
            continue
        rel_type = str(getattr(rel, "reltype", "") or "").lower()
        target_ref = str(getattr(rel, "target_ref", "") or "")
        if not (rel_type.endswith("/image") or "/image" in rel_type or "image" in target_ref.lower()):
            continue
        try:
            blob = rel.target_part.blob
        except Exception:
            continue
        img_idx += 1
        img_ext = os.path.splitext(target_ref)[1] or ".png"
        img_name = f"docx_img_{img_idx}{img_ext}"
        img_disk = os.path.join(assets_dir, img_name)
        with open(img_disk, "wb") as f_im:
            f_im.write(blob)
        img_map[r_id] = f"{base_name}_assets/{img_name}"

    md_lines: List[str] = []
    total_elements = len(doc.paragraphs) + len(doc.tables)
    in_consolas_block = False
    consolas_lines: List[str] = []

    def flush_consolas_block() -> None:
        nonlocal in_consolas_block, consolas_lines
        if in_consolas_block and consolas_lines:
            md_lines.append("\n```\n" + "\n".join(consolas_lines) + "\n```\n")
            consolas_lines = []
            in_consolas_block = False

    # Iterate elements preserving order
    # Extract document body elements in XML sequence
    doc_body = doc._element.body
    curr_idx = 0

    for child in doc_body:
        curr_idx += 1
        if progress_callback and total_elements > 0:
            percent = (curr_idx / total_elements) * 90.0
            progress_callback(percent, f"Đang bóc tách Markdown thuần ({curr_idx}/{total_elements})...")

        tag = child.tag.split("}")[-1]

        if tag == "p":
            p = docx.text.paragraph.Paragraph(child, doc)
            raw_txt = p.text
            txt = raw_txt.strip()

            # Check if this paragraph is a pure Consolas code block line
            non_empty_runs = [r for r in p.runs if r.text and r.text.strip()]
            is_consolas_para = (
                bool(non_empty_runs)
                and all((r.font.name or "").lower() in ("consolas", "courier new", "monospace") for r in non_empty_runs)
            )
            if is_consolas_para:
                in_consolas_block = True
                consolas_lines.append(raw_txt.rstrip("\r\n"))
                continue
            else:
                flush_consolas_block()

            # Check if this paragraph contains embedded images/drawings
            blip_nodes = child.xpath(".//a:blip") or child.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
            if not blip_nodes:
                blip_nodes = child.findall(".//{urn:schemas-microsoft-com:vml}imagedata")

            p_images = []
            for b in blip_nodes:
                r_id = (
                    b.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                    or b.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                    or b.get(qn("r:id"))
                    or b.get(qn("r:embed"))
                )
                if r_id and r_id in img_map:
                    p_images.append(img_map[r_id])

            if p_images:
                for img_rel in p_images:
                    md_lines.append(f"\n![Image]({img_rel})\n")
                if not txt:
                    continue

            if not txt:
                continue

            # Strip redundant generic diagram fallback captions
            if txt in ("Sơ đồ Mermaid", "Sơ đồ PlantUML", "Sơ đồ Plantuml", "Sơ đồ Draw.io", "Sơ đồ Canvas"):
                continue

            style_name = (p.style.name if p.style and p.style.name else "").lower()
            pPr = p._p.pPr
            has_num = pPr is not None and pPr.find(qn("w:numPr")) is not None
            has_tabs = pPr is not None and pPr.find(qn("w:tabs")) is not None

            # Reconstruct inline backticks for mixed paragraphs containing Consolas runs
            if non_empty_runs and any((r.font.name or "").lower() in ("consolas", "courier new") for r in non_empty_runs):
                rebuilt_parts: List[str] = []
                for r in p.runs:
                    if not r.text:
                        continue
                    if (r.font.name or "").lower() in ("consolas", "courier new") and r.text.strip():
                        rebuilt_parts.append(f"`{r.text}`")
                    elif r.bold and r.text.strip():
                        rebuilt_parts.append(f"**{r.text}**")
                    else:
                        rebuilt_parts.append(r.text)
                txt_with_code = "".join(rebuilt_parts).strip()
            else:
                txt_with_code = txt

            # Check if TOC line with tab stop
            if has_tabs or "\t" in txt or TOC_LINE_REGEX.match(txt):
                m_t = TOC_LINE_REGEX.match(txt)
                if m_t:
                    md_lines.append(f"{m_t.group(1).strip()} ... {m_t.group(2).strip()}")
                    continue
                elif "\t" in txt:
                    parts = txt.split("\t", 1)
                    md_lines.append(f"{parts[0].strip()} ... {parts[1].strip()}")
                    continue

            # Headings
            if "heading 1" in style_name or re.match(r"^[IVXLCDM]+\.\s+[A-Z]", txt):
                clean_h = txt.strip()
                md_lines.append(f"\n# {clean_h}\n")
            elif "heading 2" in style_name or re.match(r"^\d+\.\s+[A-Z]", txt):
                clean_h = txt.strip()
                md_lines.append(f"\n## {clean_h}\n")
            elif "heading 3" in style_name or re.match(r"^\d+\.\d+\s+[A-Z]", txt):
                clean_h = txt.strip()
                md_lines.append(f"\n### {clean_h}\n")
            elif "heading 4" in style_name or re.match(r"^\d+\.\d+\.\d+\s+[A-Z]", txt):
                clean_h = txt.strip()
                md_lines.append(f"\n#### {clean_h}\n")
            # Bullet list items
            elif has_num or "bullet" in style_name or txt.startswith("•") or txt.startswith("+") or txt.startswith("-"):
                item_clean = re.sub(r"^[\uf06c\uf0b7•+\-*]\s*", "", txt_with_code).strip()
                md_lines.append(f"- {item_clean}")
            # Captions
            elif txt.startswith("Table ") or txt.startswith("Figure "):
                md_lines.append(f"*{txt}*\n")
            else:
                md_lines.append(f"{txt_with_code}\n")

        elif tag == "tbl":
            flush_consolas_block()
            t = docx.table.Table(child, doc)
            if not t.rows:
                continue

            cleaned_rows: List[List[str]] = []
            for row in t.rows:
                row_cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                if any(c for c in row_cells):
                    cleaned_rows.append(row_cells)

            if not cleaned_rows:
                continue

            # Filter duplicate columns from merged cells
            num_cols = len(cleaned_rows[0])
            table_md = []
            # Header
            table_md.append("| " + " | ".join(cleaned_rows[0]) + " |")
            table_md.append("| " + " | ".join(["---"] * num_cols) + " |")
            for r in cleaned_rows[1:]:
                # Pad or trim to num_cols
                padded = r[:num_cols] + [""] * max(0, num_cols - len(r))
                table_md.append("| " + " | ".join(padded) + " |")

            md_lines.append("\n" + "\n".join(table_md) + "\n")

    flush_consolas_block()

    with open(md_path, "w", encoding="utf-8") as f_md:
        f_md.write("\n".join(md_lines))

    if progress_callback:
        progress_callback(100.0, f"Hoàn tất bóc tách: {os.path.basename(md_path)} & {os.path.basename(style_yaml_path)}")

    return True, md_path, style_yaml_path
