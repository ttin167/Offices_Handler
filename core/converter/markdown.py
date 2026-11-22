"""
Bidirectional Markdown Converter for PDF, DOCX, and Markdown (.md)
Implements decoupled Document Architecture:
- Data Layer: Pure standard GFM Markdown (.md) containing 100% data fidelity (Headings, Bullets, Tables, Images).
- Presentation Layer: Clean YAML stylesheet (.style.yaml) acting like CSS for layout & styling.
- Round-trip compiler: (Data .md + Style .style.yaml) -> DOCX -> PDF.
"""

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

NS_W = nsdecls("w")
NS_W_R = nsdecls("w", "r")
TOC_LINE_REGEX = re.compile(r"^(.*?)(?:\.{2,}|…+|(?:\.\s+){2,}\.|\t)\s*(\d+)$")

VIETNAMESE_ACCENT_MAP = {
    'à': 'a', 'á': 'a', 'ả': 'a', 'ã': 'a', 'ạ': 'a',
    'ă': 'a', 'ằ': 'a', 'ắ': 'a', 'ẳ': 'a', 'ẵ': 'a', 'ặ': 'a',
    'â': 'a', 'ầ': 'a', 'ấ': 'a', 'ẩ': 'a', 'ẫ': 'a', 'ậ': 'a',
    'đ': 'd',
    'è': 'e', 'é': 'e', 'ẻ': 'e', 'ẽ': 'e', 'ẹ': 'e',
    'ê': 'e', 'ề': 'e', 'ế': 'e', 'ể': 'e', 'ễ': 'e', 'ệ': 'e',
    'ì': 'i', 'í': 'i', 'ỉ': 'i', 'ĩ': 'i', 'ị': 'i',
    'ò': 'o', 'ó': 'o', 'ỏ': 'o', 'õ': 'o', 'ọ': 'o',
    'ô': 'o', 'ồ': 'o', 'ố': 'o', 'ổ': 'o', 'ỗ': 'o', 'ộ': 'o',
    'ơ': 'o', 'ờ': 'o', 'ớ': 'o', 'ở': 'o', 'ỡ': 'o', 'ợ': 'o',
    'ù': 'u', 'ú': 'u', 'ủ': 'u', 'ũ': 'u', 'ụ': 'u',
    'ư': 'u', 'ừ': 'u', 'ứ': 'u', 'ử': 'u', 'ữ': 'u', 'ự': 'u',
    'ỳ': 'y', 'ý': 'y', 'ỷ': 'y', 'ỹ': 'y', 'ỵ': 'y',
}


def remove_vietnamese_accents(text: str) -> str:
    """Strip Vietnamese diacritics into unaccented ASCII characters."""
    res = []
    for ch in text:
        low = ch.lower()
        if low in VIETNAMESE_ACCENT_MAP:
            rep = VIETNAMESE_ACCENT_MAP[low]
            res.append(rep.upper() if ch.isupper() else rep)
        else:
            res.append(ch)
    return "".join(res)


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
        updated = re.sub(r"<!-- TOC_START -->.*?<!-- TOC_END -->", toc_block, content, flags=re.DOTALL)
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


try:
    from core.docx.post_processor import calculate_heuristic_column_widths
    from core.docx.math import add_math_to_paragraph
    from core.docx.lists import ListContextTracker, apply_list_formatting
except (ImportError, ValueError):
    from core.docx.post_processor import calculate_heuristic_column_widths  # type: ignore
    from core.docx.math import add_math_to_paragraph  # type: ignore
    from core.docx.lists import ListContextTracker, apply_list_formatting  # type: ignore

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

        # Scan drawings for table header vector fills
        for d in p.get_drawings():
            fill = d.get("fill")
            if fill:
                r, g, b_val = [int(c_val * 255) for c_val in fill]
                hex_fill = f"#{r:02X}{g:02X}{b_val:02X}"
                if hex_fill not in ("#000000", "#FFFFFF"):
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

    # 2. Extract Images from relationships
    img_map = {}
    img_idx = 0
    for rel in doc.part.rels.values():
        if "image" in rel.target_ref:
            img_idx += 1
            img_ext = os.path.splitext(rel.target_ref)[1] or ".png"
            img_name = f"docx_img_{img_idx}{img_ext}"
            img_disk = os.path.join(assets_dir, img_name)
            with open(img_disk, "wb") as f_im:
                f_im.write(rel.target_part.blob)
            img_map[rel.target_ref] = f"{base_name}_assets/{img_name}"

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


# ==============================================================================
# Helper: Diagram Rendering & Embedding for Markdown Code Blocks
# ==============================================================================
def _render_and_embed_mermaid_diagram(
    doc: DocumentType,
    code: str,
    assets_dir: str,
    font_family: str
) -> bool:
    """Render Mermaid code block into high-res PNG and embed into Word document."""
    try:
        try:
            from core.diagrams.legacy.mermaid import render_mermaid_to_png, calculate_aspect_dimensions
        except (ImportError, ValueError):
            from legacy_engines.mermaid_renderer import render_mermaid_to_png, calculate_aspect_dimensions

        import hashlib
        code_hash = hashlib.md5(f"{code}_s3".encode("utf-8")).hexdigest()[:10]
        out_png = os.path.join(assets_dir, f"diag_mermaid_{code_hash}.png")

        if not (os.path.isfile(out_png) and os.path.getsize(out_png) > 0):
            res = render_mermaid_to_png({
                "mermaid_code": code,
                "output_path": out_png,
                "scale": 3,
            })
            if not res or not res.get("success"):
                return False

        if os.path.isfile(out_png):
            from PIL import Image
            with Image.open(out_png) as im:
                w_px, h_px = im.size
            w_cm, h_cm = calculate_aspect_dimensions(w_px, h_px, max_w_cm=14.0, max_h_cm=18.0)

            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(8)
            p_img.paragraph_format.space_after = Pt(6)
            r_img = p_img.add_run()
            r_img.add_picture(out_png, width=Inches(w_cm / 2.54))

            # Extract title if present in code
            t_match = re.search(r'title\s+["\']?([^"\'\n]+)["\']?', code, re.IGNORECASE)
            if t_match:
                cap_text = f"Sơ đồ: {t_match.group(1).strip()}"
                p_cap = doc.add_paragraph()
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_cap = p_cap.add_run(cap_text)
                r_cap.font.name = font_family
                r_cap.font.size = Pt(9.5)
                r_cap.italic = True
                p_cap.paragraph_format.space_before = Pt(2)
                p_cap.paragraph_format.space_after = Pt(8)
            return True
    except Exception as exc:
        print(f"[WARN] Failed to render Mermaid diagram: {exc}", file=sys.stderr)
        return False
    return False


def _render_and_embed_plantuml_diagram(
    doc: DocumentType,
    code: str,
    assets_dir: str,
    font_family: str
) -> bool:
    """Render PlantUML code block into high-res PNG and embed into Word document."""
    try:
        try:
            from legacy_engines.plantuml_renderer import render_plantuml_to_png, calculate_aspect_dimensions
        except (ImportError, ValueError):
            from core.diagrams.legacy.plantuml import render_plantuml_to_png, calculate_aspect_dimensions

        import hashlib
        code_hash = hashlib.md5(code.encode("utf-8")).hexdigest()[:10]
        out_png = os.path.join(assets_dir, f"diag_plantuml_{code_hash}.png")

        puml_code = code.strip()
        if not puml_code.startswith("@startuml"):
            puml_code = f"@startuml\n{puml_code}\n@enduml"

        if not (os.path.isfile(out_png) and os.path.getsize(out_png) > 0):
            res = render_plantuml_to_png({
                "plantuml_code": puml_code,
                "output_path": out_png,
                "scale": 2,
            })
            if not res or not res.get("success"):
                return False

        if os.path.isfile(out_png):
            from PIL import Image
            with Image.open(out_png) as im:
                w_px, h_px = im.size
            w_cm, h_cm = calculate_aspect_dimensions(w_px, h_px, max_w_cm=14.0, max_h_cm=18.0)

            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(8)
            p_img.paragraph_format.space_after = Pt(2)
            r_img = p_img.add_run()
            r_img.add_picture(out_png, width=Inches(w_cm / 2.54))

            t_match = re.search(r'title\s+([^\n]+)', code, re.IGNORECASE)
            if t_match:
                cap_text = f"Sơ đồ: {t_match.group(1).strip()}"
                p_cap = doc.add_paragraph()
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_cap = p_cap.add_run(cap_text)
                r_cap.font.name = font_family
                r_cap.font.size = Pt(9.5)
                r_cap.italic = True
                p_cap.paragraph_format.space_before = Pt(2)
                p_cap.paragraph_format.space_after = Pt(8)
            return True
    except Exception as exc:
        print(f"[WARN] Failed to render PlantUML diagram: {exc}", file=sys.stderr)
        return False
    return False


def _render_and_embed_mxgraph_diagram(
    doc: DocumentType,
    code: str,
    assets_dir: str,
    font_family: str
) -> bool:
    """Render Draw.io / mxGraph code block into high-res PNG and embed into Word document."""
    try:
        try:
            from core.diagrams.mxgraph import render_mxgraph_to_png
        except (ImportError, ValueError):
            from core.diagrams.mxgraph import render_mxgraph_to_png

        import hashlib
        code_hash = hashlib.md5(code.encode("utf-8")).hexdigest()[:10]
        out_png = os.path.join(assets_dir, f"diag_drawio_{code_hash}.png")

        if not (os.path.isfile(out_png) and os.path.getsize(out_png) > 0):
            res_png = render_mxgraph_to_png(code, out_png, scale=2)
            actual_png = res_png.get("png_path") if isinstance(res_png, dict) else (res_png if isinstance(res_png, str) else out_png)
            if not actual_png or not os.path.isfile(actual_png):
                return False
            out_png = actual_png

        if os.path.isfile(out_png):
            from PIL import Image
            with Image.open(out_png) as im:
                w_px, h_px = im.size
            max_w_cm = 14.0
            max_h_cm = 18.0
            if w_px > 0 and h_px > 0:
                scaled_h = (h_px / w_px) * max_w_cm
                if scaled_h <= max_h_cm:
                    w_cm, h_cm = max_w_cm, scaled_h
                else:
                    h_cm = max_h_cm
                    w_cm = min((w_px / h_px) * max_h_cm, max_w_cm)
            else:
                w_cm, h_cm = max_w_cm, max_h_cm

            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(8)
            p_img.paragraph_format.space_after = Pt(6)
            r_img = p_img.add_run()
            r_img.add_picture(out_png, width=Inches(w_cm / 2.54))
            return True
    except Exception as exc:
        print(f"[WARN] Failed to render Draw.io diagram: {exc}", file=sys.stderr)
        return False
    return False


def _flush_fenced_code_block(
    doc: DocumentType,
    lang: str,
    lines: List[str],
    assets_dir: str,
    font_family: str,
    theme: Optional[Any] = None,
) -> None:
    """Flush collected lines of a fenced code block, rendering diagrams or styled code cards."""
    content = "\n".join(lines).strip()
    if not content:
        return

    clean_lang = (lang or "").strip().lower()
    rendered = False

    from core.docx.design_system import apply_run_font, build_code_card, get_theme
    active_theme = theme or get_theme("modern_tech")

    # Try unified diagram bridge first (Canvas, Mermaid, PlantUML, Draw.io)
    try:
        from core.diagrams.bridge import render_diagram_code_to_png, calculate_aspect_dimensions
    except (ImportError, ValueError):
        try:
            from core.diagrams.bridge import render_diagram_code_to_png, calculate_aspect_dimensions
        except (ImportError, ValueError):
            render_diagram_code_to_png = None
            calculate_aspect_dimensions = None

    if render_diagram_code_to_png and clean_lang in (
        "mermaid", "mmd", "plantuml", "puml", "drawio", "mxgraph", "xml",
        "canvas", "spec", "diagram-spec", "diagram", "json"
    ):
        diag_res = render_diagram_code_to_png(content, clean_lang, base_dir=assets_dir, scale=3)
        if diag_res and diag_res.get("png_path") and os.path.isfile(diag_res["png_path"]):
            out_png = diag_res["png_path"]
            w_px, h_px = diag_res["dimensions_px"]
            w_cm, h_cm = calculate_aspect_dimensions(w_px, h_px, max_w_cm=14.0, max_h_cm=18.0) if calculate_aspect_dimensions else (14.0, 10.0)

            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(8)
            p_img.paragraph_format.space_after = Pt(4)
            p_img.paragraph_format.first_line_indent = Pt(0)
            title = diag_res.get("title")
            if title:
                p_img.paragraph_format.keep_with_next = True
            r_img = p_img.add_run()
            r_img.add_picture(out_png, width=Mm(w_cm * 10.0), height=Mm(h_cm * 10.0))

            if title:
                cap_text = f"Sơ đồ: {title}"
                p_cap = doc.add_paragraph()
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_cap.paragraph_format.first_line_indent = Pt(0)
                p_cap.paragraph_format.space_before = Pt(2)
                p_cap.paragraph_format.space_after = Pt(8)
                r_cap = p_cap.add_run(cap_text)
                apply_run_font(r_cap, font_family, 9.5, italic=True)
            rendered = True

    # Fallback to legacy individual handlers if bridge didn't handle it
    if not rendered:
        if clean_lang in ("mermaid", "mmd"):
            rendered = _render_and_embed_mermaid_diagram(doc, content, assets_dir, font_family)
        elif clean_lang in ("plantuml", "puml"):
            rendered = _render_and_embed_plantuml_diagram(doc, content, assets_dir, font_family)
        elif clean_lang in ("drawio", "mxgraph"):
            rendered = _render_and_embed_mxgraph_diagram(doc, content, assets_dir, font_family)
        elif clean_lang in ("chart", "charts", "chart-spec", "chart_spec"):
            try:
                import json
                try:
                    from core.docx.charts import add_chart_to_doc
                except (ImportError, ValueError):
                    from core.docx.charts import add_chart_to_doc  # type: ignore

                spec_dict = None
                try:
                    spec_dict = json.loads(content)
                except Exception:
                    try:
                        spec_dict = yaml.safe_load(content)
                    except Exception:
                        pass

                if isinstance(spec_dict, dict):
                    add_chart_to_doc(doc, spec_dict)
                    rendered = True
            except Exception as chart_err:
                print(f"[WARN] Failed to render chart block: {chart_err}", file=sys.stderr)

    if not rendered:
        # Styled shaded monospace paragraph block (keeps code lines directly inspectable in doc.paragraphs)
        accent_clr = active_theme.color_accent.lstrip("#")
        for line in lines:
            p_code = doc.add_paragraph()
            p_code.paragraph_format.space_before = Pt(1)
            p_code.paragraph_format.space_after = Pt(1)
            p_code.paragraph_format.line_spacing = 1.08
            p_code.paragraph_format.left_indent = Inches(0.2)
            p_code.paragraph_format.first_line_indent = Pt(0)
            pPr_c = p_code._p.get_or_add_pPr()
            pPr_c.insert(0, parse_xml(f'<w:shd {NS_W} w:val="clear" w:color="auto" w:fill="F8FAFC"/>'))
            pPr_c.insert(
                0,
                parse_xml(
                    f'<w:pBdr {NS_W}>'
                    f'  <w:left w:val="single" w:sz="18" w:space="6" w:color="{accent_clr}"/>'
                    f'</w:pBdr>'
                ),
            )
            r_code = p_code.add_run(line)
            apply_run_font(r_code, active_theme.font_code, 9.5)


# ==============================================================================
# 2. Decoupled (Data .md + Style .style.yaml) -> DOCX
# ==============================================================================
def decoupled_to_docx(
    md_path: str,
    docx_path: Optional[str] = None,
    style_yaml_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    theme: Optional[str] = None,
    cover_page: bool = False,
    enable_math: bool = True,
    page_size: Optional[str] = None,
) -> Tuple[bool, str]:
    """
    Compiles pure Markdown data (.md) + YAML stylesheet (.style.yaml) into a high-fidelity DOCX.
    Automatically finds [stem].style.yaml in the same directory if not explicitly specified.
    """
    if not os.path.isfile(md_path):
        return False, f"File không tồn tại: {md_path}"

    stem = os.path.splitext(md_path)[0]
    if not docx_path:
        docx_path = stem + ".docx"

    # Auto-discover style yaml
    if not style_yaml_path:
        candidate = stem + ".style.yaml"
        if os.path.isfile(candidate):
            style_yaml_path = candidate
        else:
            candidate_base = re.sub(r"(_clean|_extracted|_perfect.*)$", "", stem, flags=re.IGNORECASE) + ".style.yaml"
            if os.path.isfile(candidate_base):
                style_yaml_path = candidate_base

    style_meta: Dict[str, Any] = {}
    if style_yaml_path and os.path.isfile(style_yaml_path):
        try:
            with open(style_yaml_path, "r", encoding="utf-8") as f_y:
                style_meta = yaml.safe_load(f_y) or {}
        except Exception:
            style_meta = {}

    with open(md_path, "r", encoding="utf-8") as f_md:
        body = f_md.read()

    # Fallback to embedded frontmatter if pure yaml not provided
    if not style_meta and body.startswith("---"):
        parts = body.split("---", 2)
        if len(parts) >= 3:
            try:
                style_meta = yaml.safe_load(parts[1]) or {}
            except Exception:
                pass
            body = parts[2]

    from core.docx.design_system import (
        CODE_FONT_NAMES,
        DocxTheme,
        SYMBOL_FONT_NAMES,
        apply_document_typography,
        apply_run_font,
        build_callout_box,
        build_cover_page,
        get_theme,
        inject_native_toc,
        set_cell_properties_clean,
        set_element_rfonts,
        setup_header_footer,
    )
    from core.docx.lists import ensure_numbering_definitions

    base_theme = get_theme(theme or style_meta.get("theme", "modern_tech"))

    geom = style_meta.get("geometry", {})
    margins = geom.get("margin", {})
    typo = style_meta.get("typography", {})
    headings = style_meta.get("headings", {})
    tables_meta = style_meta.get("tables", {})

    font_family = str(typo.get("font_family", base_theme.font_primary)).split(",")[0].strip().replace("'", "").replace('"', "")
    heading_hex = str(headings.get("color", f"#{base_theme.color_primary}")).lstrip("#")
    body_hex = str(typo.get("body_color", f"#{base_theme.color_body}")).lstrip("#")
    header_bg_hex = str(tables_meta.get("header_background", f"#{base_theme.table_header_fill}")).lstrip("#")
    border_hex = str(tables_meta.get("border_color", f"#{base_theme.table_border_color}")).lstrip("#")

    body_size_pt = float(_parse_length(typo.get("font_size"), default_inches=base_theme.body_size_pt / 72.0).pt)
    line_spacing = float(typo.get("line_spacing", base_theme.line_spacing))
    space_after_pt = float(_parse_length(typo.get("paragraph_spacing_after"), default_inches=base_theme.space_after_pt / 72.0).pt)
    first_indent_cm = (
        float(_parse_length(typo.get("first_line_indent"), default_inches=0.0).cm)
        if "first_line_indent" in typo and typo.get("first_line_indent") is not None
        else 0.0
    )

    if isinstance(margins, dict):
        top_cm = float(_parse_length(margins.get("top"), default_inches=base_theme.margin_top_cm / 2.54).cm)
        bot_cm = float(_parse_length(margins.get("bottom"), default_inches=base_theme.margin_bottom_cm / 2.54).cm)
        left_cm = float(_parse_length(margins.get("left"), default_inches=base_theme.margin_left_cm / 2.54).cm)
        right_cm = float(_parse_length(margins.get("right"), default_inches=base_theme.margin_right_cm / 2.54).cm)
    else:
        single_cm = float(_parse_length(margins, default_inches=base_theme.margin_top_cm / 2.54).cm)
        top_cm = bot_cm = left_cm = right_cm = single_cm

    heading_sizes_pt: Dict[int, float] = {}
    for lvl in range(1, 7):
        hk = f"h{lvl}_size"
        if hk in headings and headings.get(hk) is not None:
            heading_sizes_pt[lvl] = float(_parse_length(headings[hk], default_inches=body_size_pt / 72.0).pt)

    resolved_page_size = str(page_size or geom.get("page_size", "A4")).strip() or "A4"

    active_theme = DocxTheme(
        name=base_theme.name,
        font_primary=font_family,
        font_heading=font_family,
        font_code=base_theme.font_code,
        body_size_pt=body_size_pt,
        color_primary=heading_hex,
        color_accent=base_theme.color_accent,
        color_body=body_hex,
        color_muted=base_theme.color_muted,
        table_header_fill=header_bg_hex,
        table_header_text=base_theme.table_header_text,
        table_zebra_fill=base_theme.table_zebra_fill,
        table_border_color=border_hex,
        margin_top_cm=top_cm,
        margin_bottom_cm=bot_cm,
        margin_left_cm=left_cm,
        margin_right_cm=right_cm,
        line_spacing=line_spacing,
        space_after_pt=space_after_pt,
    )

    doc = docx.Document()
    apply_document_typography(
        doc,
        theme=active_theme,
        body_size_pt=body_size_pt,
        line_spacing=line_spacing,
        space_after_pt=space_after_pt,
        first_line_indent_cm=first_indent_cm,
        configure_page=True,
        page_size=resolved_page_size,
        margins_cm=(top_cm, bot_cm, left_cm, right_cm),
        heading_sizes_pt=heading_sizes_pt or None,
        heading_color_hex=heading_hex,
        body_color_hex=body_hex,
    )
    ensure_numbering_definitions(doc, font_name=font_family)

    if cover_page or style_meta.get("cover_page") or style_meta.get("cover", False):
        title_cover = style_meta.get("title") or os.path.splitext(os.path.basename(md_path))[0].replace("_", " ").title()
        subtitle_cover = style_meta.get("subtitle", "")
        author_cover = style_meta.get("author", "Lead Solution Architect")
        org_cover = style_meta.get("org", "KHỐI CÔNG NGHỆ THÔNG TIN & CHUYỂN ĐỔI SỐ")
        build_cover_page(doc, title=title_cover, subtitle=subtitle_cover, author=author_cover, org=org_cover, theme=active_theme)

    # Calculate Tab Stop position at right margin (in twips)
    sec = doc.sections[0]
    try:
        pw = sec.page_width or Mm(210)
        lm = sec.left_margin or Mm(25)
        rm = sec.right_margin or Mm(20)
        printable_w = int(pw) - int(lm) - int(rm)
        tab_pos_twips = int(printable_w / 635)
    except Exception:
        tab_pos_twips = 9355

    h_color = _hex_to_rgb(heading_hex)

    base_dir = os.path.dirname(os.path.abspath(md_path))
    docx_dir = os.path.dirname(os.path.abspath(docx_path))
    docx_stem = os.path.splitext(os.path.basename(docx_path))[0]
    assets_dir = os.path.join(docx_dir, f"{docx_stem}_assets")
    os.makedirs(assets_dir, exist_ok=True)

    lines = body.split("\n")
    total_lines = len(lines)

    in_table = False
    in_code_block = False
    code_block_lang = ""
    code_block_lines: List[str] = []
    in_signature_block = False
    table_buffer: List[List[str]] = []
    col_alignments: List[WD_ALIGN_PARAGRAPH] = []
    list_tracker = ListContextTracker(doc)

    in_callout = False
    callout_lines: List[str] = []

    def flush_callout():
        nonlocal in_callout, callout_lines
        if not in_callout or not callout_lines:
            in_callout = False
            callout_lines.clear()
            return
        try:
            first_l = callout_lines[0]
            m_ct = re.match(r"^\[!(NOTE|TIP|WARNING|IMPORTANT|CAUTION|INFO)\]\s*(.*)$", first_l, re.IGNORECASE)
            if m_ct:
                c_type = m_ct.group(1).upper()
                rest = m_ct.group(2).strip()
                b_lines = ([rest] if rest else []) + callout_lines[1:]
                build_callout_box(doc, c_type, content=b_lines, theme=active_theme, render_fn=_render_runs)
            else:
                build_callout_box(doc, "INFO", content=callout_lines, title="GHI CHÚ / TRÍCH DẪN", theme=active_theme, render_fn=_render_runs)
        except Exception:
            for cl in callout_lines:
                p_c = doc.add_paragraph()
                p_c.paragraph_format.left_indent = Inches(0.2)
                _render_runs(p_c, cl)
        in_callout = False
        callout_lines.clear()

    # Pass 1: Scan headings for Bookmarks and Interactive TOC mapping
    heading_catalog: List[Dict[str, Any]] = []
    heading_by_slug: Dict[str, Dict[str, Any]] = {}
    heading_by_clean: Dict[str, Dict[str, Any]] = {}
    heading_by_line_idx: Dict[int, Dict[str, Any]] = {}

    in_cb_scan = False
    bm_counter = 1
    for l_idx, raw_l in enumerate(lines):
        s_l = raw_l.strip()
        if s_l.startswith("```"):
            in_cb_scan = not in_cb_scan
            continue
        if in_cb_scan:
            continue
        m_head = re.match(r"^(#{1,6})\s+(.*)$", s_l)
        if m_head:
            lvl = len(m_head.group(1))
            h_raw = m_head.group(2).strip()
            slug = slugify_markdown_heading(h_raw)
            clean_text = normalize_text_for_match(h_raw)
            bm_name = make_word_bookmark_name(slug or clean_text or f"h_{bm_counter}", bm_counter)
            h_info = {
                "idx": bm_counter,
                "level": lvl,
                "text": h_raw,
                "slug": slug,
                "clean": clean_text,
                "bm_name": bm_name,
                "bm_id": bm_counter,
            }
            heading_catalog.append(h_info)
            heading_by_line_idx[l_idx] = h_info
            if slug:
                heading_by_slug[slug] = h_info
                col_slug = re.sub(r"-+", "-", slug)
                heading_by_slug[col_slug] = h_info
                unacc_slug = remove_vietnamese_accents(col_slug)
                heading_by_slug[unacc_slug] = h_info
            if clean_text:
                heading_by_clean[clean_text] = h_info
            bm_counter += 1

    def resolve_heading_bookmark(target_str: Optional[str], text_str: Optional[str] = None) -> Optional[str]:
        if target_str:
            cl_target = target_str.lstrip("#").strip()
            if cl_target in heading_by_slug:
                return heading_by_slug[cl_target]["bm_name"]
            col_target = re.sub(r"-+", "-", cl_target)
            if col_target in heading_by_slug:
                return heading_by_slug[col_target]["bm_name"]
            unacc = remove_vietnamese_accents(col_target)
            if unacc in heading_by_slug:
                return heading_by_slug[unacc]["bm_name"]
            slug_t = slugify_markdown_heading(cl_target)
            if slug_t in heading_by_slug:
                return heading_by_slug[slug_t]["bm_name"]
        if text_str:
            cl_t = normalize_text_for_match(text_str)
            if cl_t in heading_by_clean:
                return heading_by_clean[cl_t]["bm_name"]
            for h_c, h_i in heading_by_clean.items():
                if cl_t and h_c and (cl_t in h_c or h_c in cl_t):
                    return h_i["bm_name"]
                t_no_num = re.sub(r"^\d+(\.\d+)*\s*", "", cl_t).strip()
                h_no_num = re.sub(r"^\d+(\.\d+)*\s*", "", h_c).strip()
                if t_no_num and h_no_num and (t_no_num == h_no_num or t_no_num.startswith(h_no_num) or h_no_num.startswith(t_no_num)):
                    return h_i["bm_name"]
        return None

    def _render_runs(p_dest: docx.text.paragraph.Paragraph, text_val: str) -> None:
        _add_formatted_runs(
            p_dest,
            text_val,
            font_name=font_family,
            heading_lookup_fn=resolve_heading_bookmark,
            link_color_hex=heading_hex.lstrip("#"),
            enable_math=enable_math,
        )

    def flush_table():
        nonlocal in_table, table_buffer, col_alignments
        if not table_buffer:
            return
        col_count = max((len(row) for row in table_buffer), default=0)
        if col_count == 0 or len(table_buffer) == 0:
            table_buffer.clear()
            col_alignments.clear()
            in_table = False
            return

        t = doc.add_table(rows=len(table_buffer), cols=col_count)
        t.autofit = False  # Enforce explicit heuristic column geometry

        # Calculate heuristic column widths based on Square Root Damped Weighting
        total_w_twips = tab_pos_twips or 9360
        col_widths_twips = calculate_heuristic_column_widths(table_buffer, total_w_twips)

        # Set <w:tblGrid>
        tblGrid = t._tbl.tblGrid
        if tblGrid is not None:
            for cg in list(tblGrid):
                tblGrid.remove(cg)
            for w_tw in col_widths_twips:
                tblGrid.append(parse_xml(f'<w:gridCol {NS_W} w:w="{w_tw}"/>'))

        for r_idx, row_data in enumerate(table_buffer):
            row = t.rows[r_idx]
            trPr = row._tr.get_or_add_trPr()
            trPr.append(parse_xml(f'<w:cantSplit {NS_W}/>'))

            if r_idx == 0 and len(table_buffer) > 1:
                trPr.append(parse_xml(f'<w:tblHeader {NS_W}/>'))

            for c_idx, val in enumerate(row_data):
                if c_idx < len(row.cells):
                    cell = row.cells[c_idx]
                    if c_idx < len(col_widths_twips):
                        cell.width = Inches(col_widths_twips[c_idx] / 1440.0)

                    tcPr = cell._tc.get_or_add_tcPr()
                    cell_fill = header_bg_hex if r_idx == 0 else ("F8FAFC" if r_idx % 2 == 1 else "FFFFFF")
                    set_cell_properties_clean(
                        cell._tc,
                        border_color=border_hex,
                        border_sz="4",
                        fill_hex=cell_fill,
                        margins_dxa=(120, 120, 160, 160),
                        valign="center",
                    )

                    cell.text = ""
                    # Handle multiple lines or list items inside table cells
                    cell_lines = re.split(r"<br\s*/?>|\n", val)
                    cell_lines = [cl for cl in cell_lines if cl.strip()]

                    if not cell_lines:
                        cp = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
                        cp.paragraph_format.space_before = Pt(2.0)
                        cp.paragraph_format.space_after = Pt(2.0)
                        cp.paragraph_format.first_line_indent = Pt(0)
                    else:
                        cell_list_tracker = ListContextTracker(doc)
                        for l_idx, c_line in enumerate(cell_lines):
                            cp = cell.paragraphs[0] if (l_idx == 0 and cell.paragraphs) else cell.add_paragraph()
                            cp.paragraph_format.first_line_indent = Pt(0)
                            c_item = cell_list_tracker.parse_markdown_line(c_line)
                            if c_item:
                                _render_runs(cp, c_item.text)
                                num_id = cell_list_tracker.get_num_id_for_item(c_item)
                                apply_list_formatting(cp, c_item.item_type, c_item.level, num_id, c_item.is_checked)
                            else:
                                cell_list_tracker.reset_all_lists()
                                _render_runs(cp, c_line)
                                cp.paragraph_format.space_before = Pt(2.0)
                                cp.paragraph_format.space_after = Pt(2.0)
                                cp.paragraph_format.line_spacing = 1.15

                            if c_idx < len(col_alignments):
                                cp.alignment = col_alignments[c_idx]
                            else:
                                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if (c_idx == 0 or r_idx == 0) else WD_ALIGN_PARAGRAPH.LEFT
                            for cr in cp.runs:
                                cur_fn = (cr.font.name or "").strip().lower()
                                target_fn = cr.font.name if (cur_fn in CODE_FONT_NAMES or cur_fn in SYMBOL_FONT_NAMES) else font_family
                                if r_idx == 0:
                                    apply_run_font(
                                        cr,
                                        target_fn,
                                        10.0,
                                        bold=True,
                                        color_rgb=RGBColor(0xFF, 0xFF, 0xFF),
                                    )
                                else:
                                    apply_run_font(
                                        cr,
                                        target_fn,
                                        9.5,
                                        color_rgb=_hex_to_rgb(body_hex),
                                    )

        table_buffer.clear()
        col_alignments.clear()
        in_table = False

    for idx, line in enumerate(lines):
        if progress_callback and total_lines > 0:
            percent = (idx / total_lines) * 90.0
            progress_callback(percent, f"Đang kết xuất DOCX ({idx + 1}/{total_lines})...")

        s_line = line.strip()

        # Handle Fenced Code Blocks
        if s_line.startswith("```"):
            if in_table:
                flush_table()
            if not in_code_block:
                in_code_block = True
                code_block_lang = s_line.lstrip("`").strip().lower()
                code_block_lines = []
            else:
                in_code_block = False
                _flush_fenced_code_block(doc, code_block_lang, code_block_lines, assets_dir, font_family, theme=active_theme)
                code_block_lang = ""
                code_block_lines = []
            continue

        if in_code_block:
            code_block_lines.append(line.rstrip("\r\n"))
            continue

        # Handle Tables (only when not in code block and has meaningful cells)
        is_valid_table_row = (
            s_line.startswith("|")
            and len(s_line) > 1
            and (
                (s_line.endswith("|") and "|" in s_line[1:-1])
                or (in_table and s_line.count("|") >= 2)
            )
        )
        if is_valid_table_row:
            if in_callout:
                flush_callout()
            norm_tline = s_line if s_line.endswith("|") else (s_line + " |")
            parts = [p.strip() for p in norm_tline.split("|")[1:-1]]
            if not in_table:
                in_table = True
                table_buffer.append(parts)
            else:
                if all(re.match(r"^[-:]+$", p) for p in parts):
                    col_alignments.clear()
                    for p_al in parts:
                        if p_al.startswith(":") and p_al.endswith(":"):
                            col_alignments.append(WD_ALIGN_PARAGRAPH.CENTER)
                        elif p_al.endswith(":"):
                            col_alignments.append(WD_ALIGN_PARAGRAPH.RIGHT)
                        else:
                            col_alignments.append(WD_ALIGN_PARAGRAPH.LEFT)
                    continue
                table_buffer.append(parts)
            continue
        elif in_table:
            flush_table()

        # Handle Callout Boxes and Blockquotes (> [!NOTE] or > quote)
        if s_line.startswith(">"):
            in_callout = True
            raw_c = re.sub(r"^>\s?", "", s_line).strip()
            callout_lines.append(raw_c)
            continue
        elif in_callout:
            flush_callout()

        if not s_line:
            continue

        # Handle Images & Diagrams
        img_match = re.search(r"!\[(.*?)\]\((.*?)\)", s_line)
        if img_match:
            list_tracker.reset_all_lists()
            caption_text = img_match.group(1).strip()
            img_rel_path = img_match.group(2).strip()
            full_img_path = img_rel_path if os.path.isabs(img_rel_path) else os.path.join(base_dir, img_rel_path)

            try:
                from core.diagrams.bridge import render_diagram_file_to_png, calculate_aspect_dimensions
            except (ImportError, ValueError):
                try:
                    from core.diagrams.bridge import render_diagram_file_to_png, calculate_aspect_dimensions
                except (ImportError, ValueError):
                    render_diagram_file_to_png = None
                    calculate_aspect_dimensions = None

            diag_res = render_diagram_file_to_png(full_img_path, base_dir=base_dir) if render_diagram_file_to_png else None
            if diag_res and diag_res.get("png_path") and os.path.isfile(diag_res["png_path"]):
                png_path = diag_res["png_path"]
                w_px, h_px = diag_res["dimensions_px"]
                w_cm, h_cm = calculate_aspect_dimensions(w_px, h_px, max_w_cm=14.0, max_h_cm=18.0) if calculate_aspect_dimensions else (14.0, 10.0)
                final_cap = caption_text or (diag_res.get("title") if diag_res.get("engine") != "image" else "")

                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(8)
                p_img.paragraph_format.space_after = Pt(2)
                p_img.paragraph_format.first_line_indent = Pt(0)
                if final_cap:
                    p_img.paragraph_format.keep_with_next = True
                p_img.add_run().add_picture(png_path, width=Mm(w_cm * 10.0), height=Mm(h_cm * 10.0))

                if final_cap:
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.first_line_indent = Pt(0)
                    p_cap.paragraph_format.space_before = Pt(2)
                    p_cap.paragraph_format.space_after = Pt(8)
                    r_cap = p_cap.add_run(final_cap)
                    apply_run_font(r_cap, font_family, 9.5, italic=True)
                continue
            elif os.path.isfile(full_img_path):
                # Fallback image with aspect-ratio width & height clamping (ERR_DOCX_005)
                try:
                    from PIL import Image as _PILImage
                    usable_w_cm = max(6.0, float((sec.page_width or Mm(210)).cm - (sec.left_margin or Mm(25)).cm - (sec.right_margin or Mm(20)).cm))
                    usable_h_cm = max(6.0, float((sec.page_height or Mm(297)).cm - (sec.top_margin or Mm(20)).cm - (sec.bottom_margin or Mm(20)).cm - 2.0))
                    with _PILImage.open(full_img_path) as _im:
                        iw_px, ih_px = _im.size
                    img_aspect = iw_px / max(1, ih_px)
                    f_w_cm = min(usable_w_cm, 14.5)
                    f_h_cm = f_w_cm / img_aspect
                    if f_h_cm > usable_h_cm:
                        f_h_cm = usable_h_cm
                        f_w_cm = f_h_cm * img_aspect
                    if f_w_cm > usable_w_cm:
                        f_w_cm = usable_w_cm
                        f_h_cm = f_w_cm / img_aspect
                except Exception:
                    f_w_cm, f_h_cm = 14.0, 9.0

                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(8)
                p_img.paragraph_format.space_after = Pt(2)
                p_img.paragraph_format.first_line_indent = Pt(0)
                if caption_text:
                    p_img.paragraph_format.keep_with_next = True
                p_img.add_run().add_picture(full_img_path, width=Mm(f_w_cm * 10.0), height=Mm(f_h_cm * 10.0))
                if caption_text:
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.first_line_indent = Pt(0)
                    p_cap.paragraph_format.space_before = Pt(2)
                    p_cap.paragraph_format.space_after = Pt(8)
                    r_cap = p_cap.add_run(caption_text)
                    apply_run_font(r_cap, font_family, 9.5, italic=True)
                continue

        # Table & Figure Captions
        if s_line.startswith("*Table ") or s_line.startswith("*Figure ") or s_line.startswith("*Bảng ") or s_line.startswith("*Hình "):
            list_tracker.reset_all_lists()
            caption_text = s_line.strip("*")
            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.first_line_indent = Pt(0)
            r_cap = p_cap.add_run(caption_text)
            apply_run_font(r_cap, font_family, 10.0, italic=True)
            p_cap.paragraph_format.space_before = Pt(3)
            p_cap.paragraph_format.space_after = Pt(8)
            continue

        # TOC lines with dot leaders
        m_toc = TOC_LINE_REGEX.match(s_line)
        if m_toc:
            list_tracker.reset_all_lists()
            title_p = m_toc.group(1).strip()
            page_p = m_toc.group(2).strip()
            bm_target = resolve_heading_bookmark(None, title_p)
            p_toc = doc.add_paragraph()
            _apply_tab_stop_to_paragraph(
                p_toc,
                title_p,
                page_p,
                font_name=font_family,
                tab_pos_twips=tab_pos_twips,
                bookmark_anchor=bm_target,
                color_rgb=_hex_to_rgb(body_hex),
            )
            continue

        # Horizontal Rule (Divider)
        if s_line in ("---", "***"):
            list_tracker.reset_all_lists()
            p_hr = doc.add_paragraph()
            p_hr.paragraph_format.space_before = Pt(4)
            p_hr.paragraph_format.space_after = Pt(6)
            p_hr.paragraph_format.first_line_indent = Pt(0)
            pPr_hr = p_hr._p.get_or_add_pPr()
            pPr_hr.insert(
                0,
                parse_xml(
                    f'<w:pBdr {NS_W}>'
                    f'  <w:bottom w:val="single" w:sz="6" w:space="1" w:color="{border_hex}"/>'
                    f'</w:pBdr>'
                ),
            )
            continue

        # Headings
        if s_line.startswith("# "):
            list_tracker.reset_all_lists()
            h = doc.add_heading(s_line[2:].strip(), level=1)
            h.paragraph_format.space_before = Pt(14)
            h.paragraph_format.space_after = Pt(6)
            h.paragraph_format.first_line_indent = Pt(0)
            h.paragraph_format.keep_with_next = True
            for r in h.runs:
                set_element_rfonts(r._r.get_or_add_rPr(), font_family)
            h_info = heading_by_line_idx.get(idx)
            if h_info:
                _attach_bookmark_to_heading(h, h_info["bm_id"], h_info["bm_name"])
        elif s_line.startswith("## "):
            list_tracker.reset_all_lists()
            h = doc.add_heading(s_line[3:].strip(), level=2)
            h.paragraph_format.space_before = Pt(12)
            h.paragraph_format.space_after = Pt(4)
            h.paragraph_format.first_line_indent = Pt(0)
            h.paragraph_format.keep_with_next = True
            for r in h.runs:
                set_element_rfonts(r._r.get_or_add_rPr(), font_family)
            h_info = heading_by_line_idx.get(idx)
            if h_info:
                _attach_bookmark_to_heading(h, h_info["bm_id"], h_info["bm_name"])
        elif s_line.startswith("### "):
            list_tracker.reset_all_lists()
            h = doc.add_heading(s_line[4:].strip(), level=3)
            h.paragraph_format.space_before = Pt(8)
            h.paragraph_format.space_after = Pt(3)
            h.paragraph_format.first_line_indent = Pt(0)
            h.paragraph_format.keep_with_next = True
            for r in h.runs:
                set_element_rfonts(r._r.get_or_add_rPr(), font_family)
            h_info = heading_by_line_idx.get(idx)
            if h_info:
                _attach_bookmark_to_heading(h, h_info["bm_id"], h_info["bm_name"])
        elif s_line.startswith("#### "):
            list_tracker.reset_all_lists()
            h = doc.add_heading(s_line[5:].strip(), level=4)
            h.paragraph_format.space_before = Pt(6)
            h.paragraph_format.space_after = Pt(2)
            h.paragraph_format.first_line_indent = Pt(0)
            h.paragraph_format.keep_with_next = True
            for r in h.runs:
                set_element_rfonts(r._r.get_or_add_rPr(), font_family)
            h_info = heading_by_line_idx.get(idx)
            if h_info:
                _attach_bookmark_to_heading(h, h_info["bm_id"], h_info["bm_name"])
        elif s_line.startswith("##### "):
            list_tracker.reset_all_lists()
            h_text = s_line[6:].strip()
            try:
                h = doc.add_heading(h_text, level=5)
            except Exception:
                h = doc.add_heading(h_text, level=4)
            h.paragraph_format.space_before = Pt(5)
            h.paragraph_format.space_after = Pt(2)
            h.paragraph_format.first_line_indent = Pt(0)
            h.paragraph_format.keep_with_next = True
            for r in h.runs:
                apply_run_font(r, font_family, bold=True, color_rgb=h_color)
            h_info = heading_by_line_idx.get(idx)
            if h_info:
                _attach_bookmark_to_heading(h, h_info["bm_id"], h_info["bm_name"])
        elif s_line.startswith("###### "):
            list_tracker.reset_all_lists()
            h_text = s_line[7:].strip()
            try:
                h = doc.add_heading(h_text, level=6)
            except Exception:
                h = doc.add_heading(h_text, level=4)
            h.paragraph_format.space_before = Pt(4)
            h.paragraph_format.space_after = Pt(2)
            h.paragraph_format.first_line_indent = Pt(0)
            h.paragraph_format.keep_with_next = True
            for r in h.runs:
                apply_run_font(r, font_family, bold=True, color_rgb=h_color)
            h_info = heading_by_line_idx.get(idx)
            if h_info:
                _attach_bookmark_to_heading(h, h_info["bm_id"], h_info["bm_name"])
        else:
            # Check for list items (Ordered, Bullet, Checkbox with multi-level indentation)
            list_item = list_tracker.parse_markdown_line(line)
            if list_item:
                p = doc.add_paragraph()
                p.paragraph_format.first_line_indent = Pt(0)
                _render_runs(p, list_item.text)
                num_id = list_tracker.get_num_id_for_item(list_item)
                apply_list_formatting(p, list_item.item_type, list_item.level, num_id, list_item.is_checked)
                if str(typo.get("align", "")).lower() == "justify" or len(s_line) > 100:
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                continue

            # Plain paragraph: reset list tracker (Zero auto-numbering on plain text)
            list_tracker.reset_all_lists()
            p = doc.add_paragraph()
            _render_runs(p, s_line)
            p.paragraph_format.line_spacing = line_spacing
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(space_after_pt)
            if s_line.startswith("$$") and s_line.endswith("$$"):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)

            # Detect Signature block at the end
            if "NGƯỜI LẬP KẾ HOẠCH" in s_line:
                in_signature_block = True
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
                p.paragraph_format.space_before = Pt(14)
            elif in_signature_block:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
                if "(Đã ký)" in s_line:
                    p.paragraph_format.space_after = Pt(18)  # Leave room for signature
            elif s_line.startswith("**Kính gửi:") or s_line.startswith("**Ứng viên:") or s_line.startswith("**Vị trí") or s_line.startswith("**Tài liệu") or s_line.startswith("**Thời điểm") or s_line.startswith("**Email:"):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Pt(0)
            elif str(typo.get("align", "")).lower() == "justify" or (len(s_line) > 100 and not s_line.startswith("**")):
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    if in_table:
        flush_table()

    if in_callout:
        flush_callout()

    if in_code_block and code_block_lines:
        _flush_fenced_code_block(doc, code_block_lang, code_block_lines, assets_dir, font_family, theme=active_theme)

    try:
        doc_title_hdr = str(style_meta.get("title") or docx_stem.replace("_", " ").strip())
        setup_header_footer(doc, header_title=doc_title_hdr, theme=active_theme)
    except Exception:
        pass

    try:
        from core.docx.post_processor import safe_save_docx
        docx_path = safe_save_docx(doc, docx_path)
    except Exception:
        doc.save(docx_path)

    if progress_callback:
        progress_callback(100.0, f"Đã tạo file Word: {os.path.basename(docx_path)}")

    return True, docx_path


def _apply_tab_stop_to_paragraph(
    p: docx.text.paragraph.Paragraph,
    title_text: str,
    page_num_text: str,
    font_name: str = "Calibri",
    font_size_pt: float = 11.0,
    tab_pos_twips: int = 9355,
    bookmark_anchor: Optional[str] = None,
    color_rgb: Optional[RGBColor] = None,
) -> None:
    """Format paragraph with right-aligned Tab Stop with dot leader and optional interactive hyperlink."""
    p.text = ""
    p.paragraph_format.first_line_indent = Pt(0)
    pPr = p._p.get_or_add_pPr()
    for old_tabs in pPr.findall(qn("w:tabs")):
        pPr.remove(old_tabs)
    pPr.append(parse_xml(
        f'<w:tabs {NS_W}>'
        f'<w:tab w:val="right" w:leader="dot" w:pos="{tab_pos_twips}"/>'
        f'</w:tabs>'
    ))
    pPr.append(parse_xml(f'<w:spacing {NS_W} w:before="60" w:after="40" w:line="240" w:lineRule="auto"/>'))

    size_val = int(font_size_pt * 2)
    hex_color = f"{color_rgb[0]:02X}{color_rgb[1]:02X}{color_rgb[2]:02X}" if color_rgb else "1E293B"
    safe_font = xml_escape(font_name or "Calibri")

    rPr_xml = (
        f'<w:rPr {NS_W}>'
        f'<w:rFonts {NS_W} w:ascii="{safe_font}" w:hAnsi="{safe_font}" w:eastAsia="{safe_font}" w:cs="{safe_font}"/>'
        f'<w:sz {NS_W} w:val="{size_val}"/><w:szCs {NS_W} w:val="{size_val}"/>'
        f'<w:color {NS_W} w:val="{hex_color}"/>'
        f'<w:u {NS_W} w:val="none"/>'
        f'</w:rPr>'
    )

    r_title = parse_xml(f'<w:r {NS_W}>{rPr_xml}<w:t>{xml_escape(title_text)}</w:t></w:r>')
    r_tab = parse_xml(f'<w:r {NS_W}><w:t xml:space="preserve">\t</w:t></w:r>')
    r_num = parse_xml(f'<w:r {NS_W}>{rPr_xml}<w:t>{xml_escape(page_num_text)}</w:t></w:r>')

    if bookmark_anchor:
        hl = parse_xml(f'<w:hyperlink {NS_W} w:anchor="{bookmark_anchor}"/>')
        hl.append(r_title)
        hl.append(r_tab)
        hl.append(r_num)
        p._p.append(hl)
    else:
        p._p.append(r_title)
        p._p.append(r_tab)
        p._p.append(r_num)


SYMBOL_FALLBACK_REGEX = re.compile(
    r"([\u2190-\u21FF\u25A0-\u25FF\u2600-\u27BF]|\U0001F300-\U0001FAFF)"
)


def _add_symbol_fallback_runs(
    p: docx.text.paragraph.Paragraph,
    text: str,
    base_font: Optional[str] = None,
    bold: bool = False,
    italic: bool = False,
    color_rgb: Optional[RGBColor] = None,
    size_pt: Optional[float] = None,
) -> None:
    """
    Appends text runs with 4-channel OpenXML font binding and fallback to
    Segoe UI Symbol / Segoe UI Emoji (Windows) or DejaVu Sans / Noto Color Emoji (Linux).
    """
    if not text:
        return
    from core.docx.design_system import apply_run_font

    is_win = sys.platform == "win32"
    tokens = SYMBOL_FALLBACK_REGEX.split(text)
    for tok in tokens:
        if not tok:
            continue
        r = p.add_run(tok)

        if SYMBOL_FALLBACK_REGEX.match(tok):
            if tok in "↔→←↑↓↻⇄⇒⇌":
                target_font = "Segoe UI Symbol" if is_win else "DejaVu Sans"
            else:
                target_font = "Segoe UI Emoji" if is_win else "Noto Color Emoji"
            apply_run_font(r, target_font, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb)
        else:
            apply_run_font(r, base_font or "", size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb)


def _render_text_runs(
    p: docx.text.paragraph.Paragraph,
    text: str,
    font_name: Optional[str] = None,
    color_rgb: Optional[RGBColor] = None,
    bold: bool = False,
    italic: bool = False,
    enable_math: bool = False,
) -> None:
    """Render text runs with inline code (`...`), bold, italic, LaTeX math, and symbol fallbacks."""
    if not text:
        return
    if enable_math and re.search(r"(\$\$.+?\$\$|\$[^\$\n]+?\$)", text) and not ("[" in text and "]" in text):
        add_math_to_paragraph(p, text, font_name=font_name or "Calibri")
        return

    code_splits = re.split(r"(`[^`]+`)", text)
    for c_seg in code_splits:
        if not c_seg:
            continue
        if c_seg.startswith("`") and c_seg.endswith("`") and len(c_seg) >= 2:
            _add_symbol_fallback_runs(
                p,
                c_seg[1:-1],
                base_font="Consolas",
                bold=bold,
                italic=False,
                color_rgb=color_rgb,
                size_pt=9.5,
            )
            continue
        clean_seg = c_seg.replace("`", "")
        tokens = re.split(r"(\*\*.*?\*\*|\*.*?\*)", clean_seg)
        for token in tokens:
            if not token:
                continue
            if token.startswith("**") and token.endswith("**") and len(token) >= 4:
                _add_symbol_fallback_runs(p, token[2:-2], base_font=font_name, bold=True, italic=italic, color_rgb=color_rgb)
            elif token.startswith("*") and token.endswith("*") and len(token) >= 2:
                _add_symbol_fallback_runs(p, token[1:-1], base_font=font_name, bold=bold, italic=True, color_rgb=color_rgb)
            else:
                _add_symbol_fallback_runs(p, token, base_font=font_name, bold=bold, italic=italic, color_rgb=color_rgb)


def _add_formatted_runs(
    p: docx.text.paragraph.Paragraph,
    text: str,
    font_name: Optional[str] = None,
    heading_lookup_fn: Optional[Callable[[Optional[str], Optional[str]], Optional[str]]] = None,
    link_color_hex: str = "0F294A",
    enable_math: bool = False,
) -> None:
    """
    Parse inline Markdown links, line breaks, backticks, bold, italic, and LaTeX math
    into docx runs with font fallback and interactive hyperlinks (Clean Publication Style).
    """
    cleaned_text = re.sub(r"<br\s*/?>", "\n", text)

    # Quick check for math-only line without links (only if math is enabled)
    if enable_math and re.search(r"(\$\$.+?\$\$|\$[^\$\n]+?\$)", cleaned_text) and "[" not in cleaned_text:
        add_math_to_paragraph(p, cleaned_text, font_name=font_name or "Calibri")
        return

    safe_hl_font = xml_escape(font_name or "Calibri")
    link_pattern = re.compile(r"(\[.*?\]\(.*?\))")
    link_match_pattern = re.compile(r"^\[(.*?)\]\((.*?)\)$")

    parts = link_pattern.split(cleaned_text)
    for part in parts:
        if not part:
            continue
        m_link = link_match_pattern.match(part)
        if m_link:
            label = m_link.group(1).strip()
            target = m_link.group(2).strip()
            # 1. Internal bookmark link
            if target.startswith("#"):
                bm_name = heading_lookup_fn(target, label) if heading_lookup_fn else None
                if bm_name:
                    hl = parse_xml(f'<w:hyperlink {NS_W} w:anchor="{bm_name}"/>')
                    r = parse_xml(
                        f'<w:r {NS_W}><w:rPr>'
                        f'<w:rFonts {NS_W} w:ascii="{safe_hl_font}" w:hAnsi="{safe_hl_font}" w:eastAsia="{safe_hl_font}" w:cs="{safe_hl_font}"/>'
                        f'<w:color {NS_W} w:val="{link_color_hex}"/>'
                        f'<w:u {NS_W} w:val="none"/>'
                        f'</w:rPr><w:t>{xml_escape(label)}</w:t></w:r>'
                    )
                    hl.append(r)
                    p._p.append(hl)
                else:
                    _render_text_runs(p, label, font_name=font_name, enable_math=enable_math)
            # 2. External URL link
            elif target.startswith(("http://", "https://", "mailto:")):
                try:
                    r_id = p.part.relate_to(target, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
                    hl = parse_xml(f'<w:hyperlink {NS_W_R} r:id="{r_id}"/>')
                    r = parse_xml(
                        f'<w:r {NS_W}><w:rPr>'
                        f'<w:rFonts {NS_W} w:ascii="{safe_hl_font}" w:hAnsi="{safe_hl_font}" w:eastAsia="{safe_hl_font}" w:cs="{safe_hl_font}"/>'
                        f'<w:color {NS_W} w:val="{link_color_hex}"/>'
                        f'<w:u {NS_W} w:val="none"/>'
                        f'</w:rPr><w:t>{xml_escape(label)}</w:t></w:r>'
                    )
                    hl.append(r)
                    p._p.append(hl)
                except Exception:
                    _render_text_runs(p, label, font_name=font_name, enable_math=enable_math)
            else:
                _render_text_runs(p, label, font_name=font_name, enable_math=enable_math)
        else:
            _render_text_runs(p, part, font_name=font_name, enable_math=enable_math)


# ==============================================================================
# 3. Facade wrappers (Compatible with CLI & GUI)
# ==============================================================================
def docx_to_markdown(
    docx_path: str,
    md_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None
) -> Tuple[bool, str]:
    """Wraps docx_to_decoupled: outputs both [name].md and [name].style.yaml."""
    ok, out_md, _ = docx_to_decoupled(docx_path, md_path=md_path, progress_callback=progress_callback)
    return ok, out_md


def markdown_to_docx(
    md_path: str,
    docx_path: Optional[str] = None,
    style_yaml_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    theme: Optional[str] = None,
    cover_page: bool = False,
    enable_math: bool = True,
    page_size: Optional[str] = None,
) -> Tuple[bool, str]:
    """Wraps decoupled_to_docx: auto-discovers [name].style.yaml."""
    return decoupled_to_docx(
        md_path,
        docx_path=docx_path,
        style_yaml_path=style_yaml_path,
        progress_callback=progress_callback,
        theme=theme,
        cover_page=cover_page,
        enable_math=enable_math,
        page_size=page_size,
    )


def pdf_to_markdown(
    pdf_path: str,
    md_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None
) -> Tuple[bool, str]:
    """
    Full 3-stage PDF -> Markdown pipeline:
    1. Converts PDF -> pristine DOCX using Flow Engine + Smart Post-Processor v6.
    2. Bóc tách DOCX -> [name].md (Data) + [name].style.yaml (Style).
    """
    if not os.path.isfile(pdf_path):
        return False, f"File không tồn tại: {pdf_path}"

    if not md_path:
        md_path = os.path.splitext(pdf_path)[0] + ".md"

    # Temporary pristine DOCX
    temp_docx = os.path.splitext(md_path)[0] + "_temp_stage1.docx"

    try:
        from .engine import convert_pdf_to_docx_flow
    except ImportError:
        from core.converter.engine import convert_pdf_to_docx_flow

    if progress_callback:
        progress_callback(10.0, "Tầng 1/2: Chuyển đổi PDF sang DOCX chuẩn 100% (Post-Processor v6)...")

    ok_d, res_d = convert_pdf_to_docx_flow(pdf_path, temp_docx, progress_callback=progress_callback)
    if not ok_d:
        return False, f"Lỗi tại Tầng 1 (PDF -> DOCX): {res_d}"

    if progress_callback:
        progress_callback(60.0, "Tầng 2/2: Bóc tách DOCX sang Data .md và Style .style.yaml...")

    style_yaml_path = os.path.splitext(md_path)[0] + ".style.yaml"
    ok_md, out_md, out_yaml = docx_to_decoupled(temp_docx, md_path, style_yaml_path, progress_callback=progress_callback)

    if os.path.exists(temp_docx):
        try:
            os.remove(temp_docx)
        except Exception:
            pass

    return ok_md, out_md


# ==============================================================================
# 4. DOCX -> PDF & Markdown -> PDF
# ==============================================================================
def _find_edge_path() -> Optional[str]:
    import shutil
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        shutil.which("msedge"),
        shutil.which("msedge.exe"),
    ]
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return None


def _md_to_html_printable(
    md_text: str,
    base_dir: str,
    style_meta: Optional[Dict[str, Any]] = None,
    theme: Optional[str] = None,
) -> str:
    """Converts GFM markdown to self-contained HTML for PDF printing matching DocxTheme & Style YAML."""
    import html as html_lib
    from pathlib import Path
    from core.docx.design_system import CALLOUT_SPECS, get_theme

    meta = style_meta or {}
    base_theme = get_theme(theme or meta.get("theme", "modern_tech"))
    geom = meta.get("geometry", {})
    margins = geom.get("margin", {})
    typo = meta.get("typography", {})
    headings_m = meta.get("headings", {})
    tables_m = meta.get("tables", {})

    raw_font = str(typo.get("font_family", base_theme.font_primary)).split(",")[0].strip().replace("'", "").replace('"', "")
    if "times" in raw_font.lower() or "serif" in raw_font.lower():
        css_font = f"'{raw_font}', 'Times New Roman', Times, serif"
    else:
        css_font = f"'{raw_font}', 'Carlito', 'Segoe UI', Arial, sans-serif"

    page_sz_css = "Letter portrait" if str(geom.get("page_size", "A4")).strip().lower() == "letter" else "A4 portrait"
    m_top = margins.get("top", f"{base_theme.margin_top_cm * 10:.0f}mm") if isinstance(margins, dict) else "20mm"
    m_right = margins.get("right", f"{base_theme.margin_right_cm * 10:.0f}mm") if isinstance(margins, dict) else "20mm"
    m_bot = margins.get("bottom", f"{base_theme.margin_bottom_cm * 10:.0f}mm") if isinstance(margins, dict) else "20mm"
    m_left = margins.get("left", f"{base_theme.margin_left_cm * 10:.0f}mm") if isinstance(margins, dict) else "25mm"

    h_clr = "#" + str(headings_m.get("color", base_theme.color_primary)).lstrip("#")
    accent_clr = "#" + str(base_theme.color_accent).lstrip("#")
    body_clr = "#" + str(typo.get("body_color", base_theme.color_body)).lstrip("#")
    th_bg = "#" + str(tables_m.get("header_background", base_theme.table_header_fill)).lstrip("#")
    th_fg = "#" + str(base_theme.table_header_text).lstrip("#")
    brd_clr = "#" + str(tables_m.get("border_color", base_theme.table_border_color)).lstrip("#")
    zebra_bg = "#" + str(base_theme.table_zebra_fill).lstrip("#")
    body_sz = typo.get("font_size", f"{base_theme.body_size_pt:g}pt")
    line_h = float(typo.get("line_spacing", 1.35))

    def _render_inline_html(raw: str) -> str:
        esc = html_lib.escape(raw)
        esc = re.sub(r"`([^`]+)`", r"<code>\1</code>", esc)
        esc = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", esc)
        esc = re.sub(r"\*([^*\n]+)\*", r"<em>\1</em>", esc)
        esc = re.sub(
            r"\[([^\]]+)\]\(([^)]+)\)",
            lambda m: f'<a href="{html_lib.escape(m.group(2), quote=True)}">{m.group(1)}</a>',
            esc,
        )
        return esc

    html_lines = [
        "<!DOCTYPE html>",
        "<html lang=\"vi\">",
        "<head>",
        "  <meta charset=\"utf-8\">",
        f"  <title>{html_lib.escape(str(meta.get('title', 'Document')))}</title>",
        "  <style>",
        "    @page {",
        f"      size: {page_sz_css};",
        f"      margin: {m_top} {m_right} {m_bot} {m_left};",
        "    }",
        "    @media print {",
        "      body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }",
        "    }",
        "    body {",
        f"      font-family: {css_font};",
        f"      font-size: {body_sz};",
        f"      line-height: {line_h};",
        f"      color: {body_clr};",
        "      margin: 0;",
        "      padding: 0;",
        "    }",
        "    h1 {",
        "      font-size: 18pt;",
        "      font-weight: 700;",
        f"      color: {h_clr};",
        f"      border-bottom: 2px solid {accent_clr};",
        "      padding-bottom: 5px;",
        "      margin-top: 20px;",
        "      margin-bottom: 10px;",
        "      page-break-after: avoid;",
        "    }",
        "    h2 {",
        "      font-size: 14pt;",
        "      font-weight: 600;",
        f"      color: {h_clr};",
        f"      border-bottom: 1px solid {brd_clr};",
        "      padding-bottom: 3px;",
        "      margin-top: 16px;",
        "      margin-bottom: 8px;",
        "      page-break-after: avoid;",
        "    }",
        "    h3 {",
        "      font-size: 12pt;",
        "      font-weight: 600;",
        f"      color: {h_clr};",
        "      margin-top: 14px;",
        "      margin-bottom: 6px;",
        "      page-break-after: avoid;",
        "    }",
        "    h4, h5, h6 {",
        "      font-size: 11pt;",
        "      font-weight: 600;",
        f"      color: {h_clr};",
        "      margin-top: 12px;",
        "      margin-bottom: 4px;",
        "      page-break-after: avoid;",
        "    }",
        "    p {",
        "      margin: 6px 0;",
        "      text-align: left;",
        "    }",
        "    ul, ol {",
        "      margin: 6px 0 6px 22px;",
        "      padding-left: 0;",
        "    }",
        "    li {",
        "      margin-bottom: 4px;",
        "    }",
        "    table {",
        "      width: 100%;",
        "      border-collapse: collapse;",
        "      margin: 14px 0;",
        "      font-size: 9.5pt;",
        "    }",
        "    thead { display: table-header-group; }",
        "    tr { page-break-inside: avoid; break-inside: avoid; }",
        "    th, td {",
        f"      border: 1px solid {brd_clr};",
        "      padding: 6px 8px;",
        "      text-align: left;",
        "      vertical-align: middle;",
        "    }",
        "    th {",
        f"      background-color: {th_bg};",
        f"      color: {th_fg};",
        "      font-weight: 600;",
        "    }",
        "    tr:nth-child(even) td {",
        f"      background-color: {zebra_bg};",
        "    }",
        "    code {",
        "      font-family: Consolas, 'Courier New', monospace;",
        "      font-size: 9pt;",
        "      background: #f1f5f9;",
        "      padding: 1px 4px;",
        "      border-radius: 3px;",
        f"      color: {h_clr};",
        "    }",
        "    pre {",
        "      background: #f8fafc;",
        f"      color: {h_clr};",
        f"      border: 1px solid {brd_clr};",
        f"      border-left: 4px solid {accent_clr};",
        "      padding: 10px 14px;",
        "      border-radius: 4px;",
        "      overflow-x: auto;",
        "      font-size: 9pt;",
        "      page-break-inside: avoid;",
        "      margin: 12px 0;",
        "    }",
        "    pre code {",
        "      background: transparent;",
        "      color: inherit;",
        "      padding: 0;",
        "      border-radius: 0;",
        "    }",
        "    blockquote, .callout {",
        f"      border-left: 4px solid {accent_clr};",
        "      margin: 10px 0;",
        "      padding: 8px 14px;",
        f"      background: {zebra_bg};",
        f"      color: {body_clr};",
        "      page-break-inside: avoid;",
        "    }",
        "    .callout-title {",
        "      font-weight: 700;",
        "      font-size: 9.5pt;",
        "      margin-bottom: 4px;",
        "    }",
        "    hr {",
        "      border: 0;",
        f"      border-top: 1px solid {brd_clr};",
        "      margin: 16px 0;",
        "    }",
        "    img {",
        "      max-width: 100%;",
        "      max-height: 210mm;",
        "      height: auto;",
        "      display: block;",
        "      margin: 12px auto;",
        "      page-break-inside: avoid;",
        "      border-radius: 4px;",
        "    }",
        "  </style>",
        "</head>",
        "<body>"
    ]

    in_code_block = False
    code_block_lang = ""
    code_block_lines: list[str] = []
    in_table = False
    in_ul = False
    in_ol = False
    callout_buf: list[str] = []

    def flush_html_callout() -> list[str]:
        nonlocal callout_buf
        if not callout_buf:
            return []
        first_l = callout_buf[0]
        m_ct = re.match(r"^\[!(NOTE|TIP|WARNING|IMPORTANT|CAUTION|INFO)\]\s*(.*)$", first_l, re.IGNORECASE)
        if m_ct:
            c_key = m_ct.group(1).upper()
            spec = CALLOUT_SPECS.get(c_key, CALLOUT_SPECS["NOTE"])
            rest = m_ct.group(2).strip()
            body_lines = ([rest] if rest else []) + callout_buf[1:]
            res = [
                f'<div class="callout" style="border-left-color:#{spec["border"]};background:#{spec["fill"]};">',
                f'  <div class="callout-title" style="color:#{spec["border"]};">{html_lib.escape(spec["label"])}</div>',
            ]
            for bl in body_lines:
                if bl.strip():
                    res.append(f"  <p>{_render_inline_html(bl)}</p>")
            res.append("</div>")
        else:
            res = ["<blockquote>"]
            for bl in callout_buf:
                if bl.strip():
                    res.append(f"  <p>{_render_inline_html(bl)}</p>")
            res.append("</blockquote>")
        callout_buf.clear()
        return res

    def close_lists() -> list[str]:
        nonlocal in_ul, in_ol
        res = []
        if in_ul:
            res.append("</ul>")
            in_ul = False
        if in_ol:
            res.append("</ol>")
            in_ol = False
        return res

    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i]

        if line.startswith("```"):
            html_lines.extend(flush_html_callout())
            html_lines.extend(close_lists())
            if in_table:
                html_lines.append("</tbody></table>")
                in_table = False
            if in_code_block:
                code_content = "\n".join(code_block_lines).strip()
                code_lang = (code_block_lang or "").strip().lower()
                diag_res = None
                if code_lang in (
                    "mermaid", "mmd", "plantuml", "puml", "drawio", "mxgraph", "xml",
                    "canvas", "spec", "diagram-spec", "diagram", "json"
                ):
                    try:
                        from core.diagrams.bridge import render_diagram_code_to_png
                    except (ImportError, ValueError):
                        try:
                            from core.diagrams.bridge import render_diagram_code_to_png
                        except (ImportError, ValueError):
                            render_diagram_code_to_png = None

                    if render_diagram_code_to_png:
                        diag_res = render_diagram_code_to_png(code_content, code_lang, base_dir=base_dir, scale=3)

                if diag_res and diag_res.get("png_path") and os.path.isfile(diag_res["png_path"]):
                    diag_png = diag_res["png_path"]
                    img_uri = Path(os.path.abspath(diag_png)).as_uri()
                    cap_text = diag_res.get("title") or ""
                    html_lines.append('<div class="diagram-figure" style="text-align: center; margin: 14px auto;">')
                    html_lines.append(f'  <img src="{img_uri}" alt="{html_lib.escape(cap_text)}" style="max-width: 100%; height: auto; display: block; margin: 0 auto; border-radius: 4px;" />')
                    if cap_text:
                        html_lines.append(f'  <p style="font-size: 9.5pt; font-style: italic; color: #64748b; margin-top: 6px; text-align: center;">{html_lib.escape(cap_text)}</p>')
                    html_lines.append('</div>')
                else:
                    html_lines.append("<pre><code>")
                    for cl in code_block_lines:
                        html_lines.append(html_lib.escape(cl))
                    html_lines.append("</code></pre>")

                in_code_block = False
                code_block_lines = []
                code_block_lang = ""
            else:
                in_code_block = True
                code_block_lang = line[3:].strip()
                code_block_lines = []
            i += 1
            continue

        if in_code_block:
            code_block_lines.append(line)
            i += 1
            continue

        stripped = line.strip()
        if stripped.startswith(">"):
            html_lines.extend(close_lists())
            if in_table:
                html_lines.append("</tbody></table>")
                in_table = False
            callout_buf.append(re.sub(r"^>\s?", "", stripped).strip())
            i += 1
            continue
        elif callout_buf:
            html_lines.extend(flush_html_callout())

        is_html_table_row = (
            stripped.startswith("|")
            and len(stripped) > 1
            and (
                (stripped.endswith("|") and "|" in stripped[1:-1])
                or (in_table and stripped.count("|") >= 2)
            )
        )
        if is_html_table_row:
            norm_s = stripped if stripped.endswith("|") else (stripped + " |")
            html_lines.extend(close_lists())
            if not in_table:
                in_table = True
                html_lines.append("<table>")
                cells = [c.strip() for c in norm_s[1:-1].split("|")]
                th_html = "".join(f"<th>{_render_inline_html(c)}</th>" for c in cells)
                html_lines.append(f"<thead><tr>{th_html}</tr></thead><tbody>")
                if i + 1 < len(lines) and "---" in lines[i+1]:
                    i += 1
            else:
                cells = [c.strip() for c in norm_s[1:-1].split("|")]
                td_html = "".join(f"<td>{_render_inline_html(c)}</td>" for c in cells)
                html_lines.append(f"<tr>{td_html}</tr>")
            i += 1
            continue
        elif in_table:
            html_lines.append("</tbody></table>")
            in_table = False

        if not stripped:
            html_lines.extend(close_lists())
            i += 1
            continue

        if stripped.startswith("# "):
            html_lines.extend(close_lists())
            html_lines.append(f"<h1>{html_lib.escape(stripped[2:])}</h1>")
        elif stripped.startswith("## "):
            html_lines.extend(close_lists())
            html_lines.append(f"<h2>{html_lib.escape(stripped[3:])}</h2>")
        elif stripped.startswith("### "):
            html_lines.extend(close_lists())
            html_lines.append(f"<h3>{html_lib.escape(stripped[4:])}</h3>")
        elif stripped.startswith("#### "):
            html_lines.extend(close_lists())
            html_lines.append(f"<h4>{html_lib.escape(stripped[5:])}</h4>")
        elif stripped.startswith("##### "):
            html_lines.extend(close_lists())
            html_lines.append(f"<h5>{html_lib.escape(stripped[6:])}</h5>")
        elif stripped.startswith("- ") or stripped.startswith("* "):
            if in_ol:
                html_lines.append("</ol>")
                in_ol = False
            if not in_ul:
                html_lines.append("<ul>")
                in_ul = True
            html_lines.append(f"<li>{_render_inline_html(stripped[2:])}</li>")
        elif re.match(r"^\d+\.\s+", stripped):
            if in_ul:
                html_lines.append("</ul>")
                in_ul = False
            if not in_ol:
                html_lines.append("<ol>")
                in_ol = True
            content = re.sub(r"^\d+\.\s+", "", stripped)
            html_lines.append(f"<li>{_render_inline_html(content)}</li>")
        elif stripped in ("---", "***"):
            html_lines.extend(close_lists())
            html_lines.append("<hr>")
        elif re.match(r"^!\[(.*?)\]\((.*?)\)$", stripped):
            html_lines.extend(close_lists())
            m = re.match(r"^!\[(.*?)\]\((.*?)\)$", stripped)
            if m:
                alt, img_url = m.group(1), m.group(2)
                try:
                    from core.diagrams.bridge import render_diagram_file_to_png
                except (ImportError, ValueError):
                    try:
                        from core.diagrams.bridge import render_diagram_file_to_png
                    except (ImportError, ValueError):
                        render_diagram_file_to_png = None

                diag_file_res = render_diagram_file_to_png(img_url, base_dir=base_dir, scale=3) if render_diagram_file_to_png else None
                if diag_file_res and diag_file_res.get("png_path") and os.path.isfile(diag_file_res["png_path"]):
                    resolved_img = diag_file_res["png_path"]
                    alt = alt or (diag_file_res.get("title") if diag_file_res.get("engine") != "image" else "")
                else:
                    resolved_img = img_url if os.path.isabs(img_url) else os.path.normpath(os.path.join(base_dir, img_url))

                if alt in ("Image", "Sơ đồ Mermaid", "Sơ đồ PlantUML", "Sơ đồ Draw.io"):
                    alt = ""

                img_uri = Path(os.path.abspath(resolved_img)).as_uri()
                html_lines.append('<div class="diagram-figure" style="text-align: center; margin: 14px auto;">')
                html_lines.append(f'  <img src="{img_uri}" alt="{html_lib.escape(alt or "")}" style="max-width: 100%; height: auto; display: block; margin: 0 auto; border-radius: 4px;" />')
                if alt:
                    html_lines.append(f'  <p style="font-size: 9.5pt; font-style: italic; color: #64748b; margin-top: 6px; text-align: center;">{html_lib.escape(alt)}</p>')
                html_lines.append('</div>')
        else:
            html_lines.extend(close_lists())
            html_lines.append(f"<p>{_render_inline_html(stripped)}</p>")

        i += 1

    html_lines.extend(flush_html_callout())
    html_lines.extend(close_lists())
    if in_table:
        html_lines.append("</tbody></table>")
    if in_code_block:
        html_lines.append("</code></pre>")

    html_lines.append("</body></html>")
    return "\n".join(html_lines)


def _docx_to_pdf_via_edge(
    docx_path: str,
    pdf_path: str,
    progress_callback: Optional[Callable[[float, str], None]] = None
) -> Tuple[bool, str]:
    import subprocess
    import shutil
    from pathlib import Path

    edge_exe = _find_edge_path()
    if not edge_exe:
        return False, "Không tìm thấy Microsoft Edge trên hệ thống để xuất bản PDF."

    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    temp_dir = os.path.join(os.path.dirname(abs_pdf), f".temp_pdf_{os.getpid()}")
    os.makedirs(temp_dir, exist_ok=True)

    temp_md = os.path.join(temp_dir, "doc.md")
    temp_yaml = os.path.join(temp_dir, "doc.style.yaml")
    temp_html = os.path.join(temp_dir, "doc.html")

    try:
        if progress_callback:
            progress_callback(25.0, "Đang bóc tách nội dung DOCX sang Markdown...")

        ok_md, out_md, _ = docx_to_decoupled(abs_docx, temp_md, temp_yaml)
        if not ok_md or not os.path.isfile(temp_md):
            return False, f"Không thể giải mã DOCX: {out_md}"

        with open(temp_md, "r", encoding="utf-8") as f:
            md_text = f.read()

        parsed_yaml: Dict[str, Any] = {}
        if os.path.isfile(temp_yaml):
            try:
                with open(temp_yaml, "r", encoding="utf-8") as fy:
                    loaded = yaml.safe_load(fy)
                    if isinstance(loaded, dict):
                        parsed_yaml = loaded
            except Exception:
                pass

        if progress_callback:
            progress_callback(50.0, "Đang định dạng trang in A4...")

        html_content = _md_to_html_printable(md_text, base_dir=temp_dir, style_meta=parsed_yaml)
        with open(temp_html, "w", encoding="utf-8") as f:
            f.write(html_content)

        if progress_callback:
            progress_callback(75.0, "Đang xuất bản PDF chuẩn vector qua Edge Engine...")

        cmd = [
            edge_exe,
            "--headless",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--print-to-pdf={abs_pdf}",
            Path(temp_html).as_uri(),
        ]

        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
        if proc.returncode != 0 and not os.path.isfile(abs_pdf):
            return False, f"Lỗi Edge Print to PDF (code {proc.returncode}): {proc.stderr}"

        if not os.path.isfile(abs_pdf) or os.path.getsize(abs_pdf) == 0:
            return False, "Tệp PDF xuất ra bị rỗng hoặc không tồn tại."

        # Stamp Unicode vector page numbering at bottom-right only if not already present
        try:
            import fitz
            from core.converter.pdf_toolkit import _find_system_font, _measure_text_width

            ttf_font = _find_system_font()
            pdf_doc = fitz.open(abs_pdf)
            total_p = len(pdf_doc)
            for p_idx in range(total_p):
                page = pdf_doc[p_idx]
                pw, ph = page.rect.width, page.rect.height
                bottom_strip = page.get_text("text", clip=fitz.Rect(0, ph * 0.90, pw, ph)).strip()
                if re.search(r"Trang\s+\d+\s*/\s*\d+", bottom_strip, re.IGNORECASE):
                    continue
                fontname = "helv"
                used_ff: Optional[str] = None
                if ttf_font:
                    try:
                        page.insert_font(fontname="edge_pg_font", fontfile=ttf_font)
                        fontname = "edge_pg_font"
                        used_ff = ttf_font
                    except Exception:
                        pass
                label = f"Trang {p_idx + 1:02d}/{total_p:02d}"
                text_w = _measure_text_width(label, 9.0, fontfile=used_ff)
                pt = fitz.Point(pw - 36.0 - text_w, ph - 18.0)
                shape = page.new_shape()
                shape.insert_text(pt, label, fontname=fontname, fontsize=9, color=(0.25, 0.3, 0.38))
                shape.commit()
            tmp_stamped = abs_pdf + ".stamped.pdf"
            pdf_doc.save(tmp_stamped, garbage=3, deflate=True)
            pdf_doc.close()
            os.replace(tmp_stamped, abs_pdf)
        except Exception:
            pass

        if progress_callback:
            progress_callback(100.0, f"Hoàn tất xuất PDF: {os.path.basename(abs_pdf)}")

        return True, abs_pdf

    except Exception as exc:
        return False, f"Lỗi trong quá trình xuất PDF: {exc}"
    finally:
        try:
            shutil.rmtree(temp_dir, ignore_errors=True)
        except Exception:
            pass


def docx_to_pdf(
    docx_path: str,
    pdf_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None
) -> Tuple[bool, str]:
    if not os.path.isfile(docx_path):
        return False, f"File không tồn tại: {docx_path}"

    if not pdf_path:
        pdf_path = os.path.splitext(docx_path)[0] + ".pdf"

    # Tier 1: Microsoft Word COM Automation (Pixel-perfect 100% vector fidelity on Windows)
    if sys.platform == "win32":
        try:
            if progress_callback:
                progress_callback(50.0, "Đang xuất bản PDF qua Microsoft Word COM...")

            def _word_com_convert() -> str:
                import gc
                import pythoncom
                pythoncom.CoInitialize()
                import win32com.client as win32
                word = win32.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
                try:
                    from core.converter.com_watchdog import ComProcessWatchdog
                    ComProcessWatchdog.register_pid_from_hwnd(getattr(word, "Hwnd", None))
                except Exception:
                    pass

                abs_docx = os.path.abspath(docx_path)
                abs_pdf = os.path.abspath(pdf_path)
                doc = None

                try:
                    doc = word.Documents.Open(abs_docx, ReadOnly=True)
                    doc.SaveAs2(abs_pdf, FileFormat=17)
                finally:
                    if doc is not None:
                        try:
                            doc.Close(SaveChanges=False)
                        except Exception:
                            pass
                        doc = None
                    try:
                        word.Quit()
                    except Exception:
                        pass
                    word = None
                    gc.collect()
                    try:
                        pythoncom.CoUninitialize()
                    except Exception:
                        pass
                return abs_pdf

            try:
                from core.converter.com_watchdog import ComProcessWatchdog
                ComProcessWatchdog.run_with_timeout(_word_com_convert, timeout_sec=30.0, app_type="word")
            except (ImportError, ValueError):
                _word_com_convert()

            abs_pdf = os.path.abspath(pdf_path)
            if os.path.isfile(abs_pdf) and os.path.getsize(abs_pdf) > 0:
                if progress_callback:
                    progress_callback(100.0, f"Hoàn tất xuất PDF (Word COM): {os.path.basename(abs_pdf)}")
                return True, abs_pdf
        except Exception as exc:
            pass

    # Tier 2: LibreOffice Headless (Cross-platform on Linux/Docker/Windows)
    soffice_candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.com",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.com",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "/usr/local/bin/soffice",
        "/opt/libreoffice/program/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        shutil.which("soffice"),
        shutil.which("libreoffice"),
    ]
    soffice_path = next((c for c in soffice_candidates if c and os.path.isfile(c)), None)
    if soffice_path:
        try:
            if progress_callback:
                progress_callback(50.0, "Chuyển sang LibreOffice export PDF...")
            abs_docx = os.path.abspath(docx_path)
            out_dir = os.path.dirname(os.path.abspath(pdf_path))
            import subprocess
            cmd = [soffice_path, "--headless", "--nologo", "--convert-to", "pdf", "--outdir", out_dir, abs_docx]
            subprocess.run(cmd, capture_output=True, text=True, timeout=30)
            expected_out = os.path.join(out_dir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
            if os.path.isfile(expected_out):
                if expected_out != os.path.abspath(pdf_path):
                    shutil.move(expected_out, os.path.abspath(pdf_path))
                if progress_callback:
                    progress_callback(100.0, f"Hoàn tất xuất PDF (LibreOffice): {os.path.basename(pdf_path)}")
                return True, pdf_path
        except Exception:
            pass

    # Tier 3: Microsoft Edge Headless Print to PDF (Vector fallback)
    edge_exe = _find_edge_path()
    if edge_exe:
        ok_edge, res_edge = _docx_to_pdf_via_edge(docx_path, pdf_path, progress_callback)
        if ok_edge and os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0:
            return True, pdf_path

    return False, "Không thể xuất PDF: Cần Microsoft Word, LibreOffice hoặc Microsoft Edge để chuyển đổi DOCX sang PDF."


def markdown_to_pdf(
    md_path: str,
    pdf_path: Optional[str] = None,
    style_yaml_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    theme: Optional[str] = None,
    cover_page: bool = False,
    enable_math: bool = True,
    page_size: Optional[str] = None,
) -> Tuple[bool, str]:
    if not pdf_path:
        pdf_path = os.path.splitext(md_path)[0] + ".pdf"

    temp_docx = os.path.splitext(md_path)[0] + "_temp.docx"

    if progress_callback:
        progress_callback(10.0, "Bước 1/2: Biên dịch Markdown + Style.yaml sang DOCX...")

    ok_docx, res_docx = markdown_to_docx(
        md_path,
        temp_docx,
        style_yaml_path=style_yaml_path,
        progress_callback=progress_callback,
        theme=theme,
        cover_page=cover_page,
        enable_math=enable_math,
        page_size=page_size,
    )
    if not ok_docx:
        return False, res_docx

    if progress_callback:
        progress_callback(60.0, "Bước 2/2: Xuất DOCX sang PDF chất lượng cao...")

    ok_pdf, res_pdf = docx_to_pdf(temp_docx, pdf_path, progress_callback)

    if os.path.exists(temp_docx):
        try:
            os.remove(temp_docx)
        except Exception:
            pass

    return ok_pdf, res_pdf


def markdown_to_html(
    md_path: str,
    html_path: Optional[str] = None,
    style_yaml_path: Optional[str] = None,
    progress_callback: Optional[Callable[[float, str], None]] = None,
    theme: Optional[str] = None,
) -> Tuple[bool, str]:
    """Compile a Markdown file into standalone HTML5 matching DocxTheme & Style YAML."""
    if not os.path.isfile(md_path):
        return False, f"File Markdown không tồn tại: {md_path}"

    dest = html_path or (os.path.splitext(md_path)[0] + ".html")
    out_dir = os.path.dirname(os.path.abspath(dest))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    if progress_callback:
        progress_callback(20.0, "Đang biên dịch Markdown sang HTML5 chuẩn in...")

    with open(md_path, "r", encoding="utf-8") as f:
        md_text = f.read()

    style_meta: Dict[str, Any] = {}
    yaml_candidate = style_yaml_path or (os.path.splitext(md_path)[0] + ".style.yaml")
    if yaml_candidate and os.path.isfile(yaml_candidate):
        try:
            with open(yaml_candidate, "r", encoding="utf-8") as fy:
                loaded = yaml.safe_load(fy)
                if isinstance(loaded, dict):
                    style_meta = loaded
        except Exception:
            pass

    html_content = _md_to_html_printable(
        md_text,
        base_dir=os.path.dirname(os.path.abspath(md_path)),
        style_meta=style_meta,
        theme=theme,
    )
    with open(dest, "w", encoding="utf-8") as out_f:
        out_f.write(html_content)

    if progress_callback:
        progress_callback(100.0, f"Hoàn tất xuất HTML5: {os.path.basename(dest)}")
    return True, dest
