"""
core.docx.presets — Presets & Administrative Document Standards (v4.0).

Supports:
1. Vietnam Decree 30/2020/ND-CP (Nghị định 30/2020/NĐ-CP về công tác văn thư):
   - A4 page setup: Top 20-25mm, Bottom 20-25mm, Left 30-35mm, Right 15-20mm.
   - Typography: Times New Roman, 13-14pt, 1.3-1.5 line spacing.
   - Administrative 2-Column Header (Cơ quan chủ quản / Quốc hiệu - Tiêu ngữ) with rule lines.
2. Academic Thesis & Corporate Report Presets.
3. OpenXML table & typography invariants compliance.
"""

from __future__ import annotations

import os
import re
from typing import Any, Dict, List, Optional, Tuple, Union

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Mm, Pt, RGBColor
import yaml

from core.docx.design_system import (
    CODE_FONT_NAMES,
    DocxTheme,
    SYMBOL_FONT_NAMES,
    THEME_EXECUTIVE_CLASSIC,
    THEME_MODERN_TECH,
    THEME_NGHIDINH30,
    apply_document_typography,
    apply_run_font,
    get_theme,
    set_element_rfonts,
)

_CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
_WORKSPACE_ROOT = os.path.dirname(os.path.dirname(_CURRENT_DIR))
_PRESETS_DIR = os.path.join(_WORKSPACE_ROOT, "presets")

BUILTIN_ND30_PRESET: Dict[str, Any] = {
    "geometry": {
        "page_size": "A4",
        "orientation": "portrait",
        "margin": {
            "top": "20mm",
            "bottom": "20mm",
            "left": "30mm",
            "right": "20mm",
        },
    },
    "typography": {
        "font_family": "Times New Roman",
        "font_size": "13pt",
        "body_color": "#000000",
        "line_spacing": 1.3,
        "paragraph_spacing_after": "4pt",
        "paragraph_spacing_before": "0pt",
        "first_line_indent": "1.27cm",
    },
    "headings": {
        "color": "#000000",
        "h1_size": "14pt",
        "h2_size": "13pt",
        "h3_size": "13pt",
    },
    "page_numbers": {
        "position": "top_center",
    },
    "tables": {
        "header_background": "#F2F2F2",
        "border_color": "#000000",
        "cell_valign": "center",
    },
}

BUILTIN_MODERN_PRESET: Dict[str, Any] = {
    "geometry": {
        "page_size": "A4",
        "orientation": "portrait",
        "margin": {
            "top": "20mm",
            "bottom": "20mm",
            "left": "25mm",
            "right": "20mm",
        },
    },
    "typography": {
        "font_family": "Calibri",
        "font_size": "11pt",
        "body_color": "#334155",
        "line_spacing": 1.2,
        "paragraph_spacing_after": "5pt",
        "paragraph_spacing_before": "0pt",
        "first_line_indent": "0cm",
    },
    "headings": {
        "color": "#0F172A",
        "h1_size": "16pt",
        "h2_size": "13.5pt",
        "h3_size": "12pt",
    },
    "page_numbers": {
        "position": "bottom_right",
    },
    "tables": {
        "header_background": "#0F172A",
        "border_color": "#E2E8F0",
        "cell_valign": "center",
    },
}

BUILTIN_CORPORATE_PRESET: Dict[str, Any] = {
    "geometry": {
        "page_size": "A4",
        "orientation": "portrait",
        "margin": {
            "top": "22mm",
            "bottom": "22mm",
            "left": "25mm",
            "right": "20mm",
        },
    },
    "typography": {
        "font_family": "Calibri",
        "font_size": "11pt",
        "body_color": "#1E293B",
        "line_spacing": 1.25,
        "paragraph_spacing_after": "6pt",
        "paragraph_spacing_before": "0pt",
        "first_line_indent": "0cm",
    },
    "headings": {
        "color": "#0F172A",
        "h1_size": "16pt",
        "h2_size": "13.5pt",
        "h3_size": "12pt",
    },
    "page_numbers": {
        "position": "bottom_right",
    },
    "tables": {
        "header_background": "#0F172A",
        "border_color": "#CBD5E1",
        "cell_valign": "center",
    },
}

BUILTIN_EXECUTIVE_PRESET: Dict[str, Any] = {
    "geometry": {
        "page_size": "A4",
        "orientation": "portrait",
        "margin": {
            "top": "25mm",
            "bottom": "20mm",
            "left": "25mm",
            "right": "20mm",
        },
    },
    "typography": {
        "font_family": "Times New Roman",
        "font_size": "12pt",
        "body_color": "#1E293B",
        "line_spacing": 1.25,
        "paragraph_spacing_after": "6pt",
        "paragraph_spacing_before": "0pt",
        "first_line_indent": "0cm",
    },
    "headings": {
        "color": "#0F172A",
        "h1_size": "16pt",
        "h2_size": "14pt",
        "h3_size": "12.5pt",
    },
    "page_numbers": {
        "position": "bottom_right",
    },
    "tables": {
        "header_background": "#0F172A",
        "border_color": "#CBD5E1",
        "cell_valign": "center",
    },
}


def _parse_dimension(val: Any, default_pt: float = 12.0) -> Pt:
    """Parse string dimension (e.g. '20mm', '1.0in', '13pt', '1.27cm') to Pt/Inches/Mm."""
    if isinstance(val, (int, float)):
        return Pt(val)
    if not isinstance(val, str):
        return Pt(default_pt)

    val = val.strip().lower()
    m_mm = re.match(r"^([\d.]+)\s*mm$", val)
    if m_mm:
        return Mm(float(m_mm.group(1)))
    m_cm = re.match(r"^([\d.]+)\s*cm$", val)
    if m_cm:
        return Mm(float(m_cm.group(1)) * 10.0)
    m_in = re.match(r"^([\d.]+)\s*in(?:ch)?$", val)
    if m_in:
        return Inches(float(m_in.group(1)))
    m_pt = re.match(r"^([\d.]+)\s*pt$", val)
    if m_pt:
        return Pt(float(m_pt.group(1)))

    try:
        return Pt(float(val))
    except Exception:
        return Pt(default_pt)


def _format_mm(mm_val: float) -> Union[int, float]:
    rounded = round(mm_val)
    if abs(mm_val - rounded) < 0.05:
        return int(rounded)
    return round(mm_val, 2)


def list_available_presets() -> List[str]:
    """Scan and list all available preset names."""
    presets = [
        "nd30",
        "nd30_hanh_chinh",
        "modern_tech",
        "modern_report",
        "corporate_report",
        "executive_classic",
        "academic_thesis",
    ]
    if os.path.isdir(_PRESETS_DIR):
        for f in os.listdir(_PRESETS_DIR):
            if f.endswith(".style.yaml"):
                stem = f[:-11]
                if stem not in presets:
                    presets.append(stem)
    return presets


def load_preset(preset_name: str = "nd30") -> Dict[str, Any]:
    """Load preset configuration dictionary by name or file path."""
    clean_name = preset_name.strip().lower()
    if clean_name in ("nd30", "nd30_hanh_chinh", "hanh_chinh", "nd30_report"):
        target_file = os.path.join(_PRESETS_DIR, "nd30_hanh_chinh.style.yaml")
    elif os.path.isfile(preset_name):
        target_file = preset_name
    else:
        target_file = os.path.join(_PRESETS_DIR, f"{clean_name}.style.yaml")

    if os.path.isfile(target_file):
        try:
            with open(target_file, "r", encoding="utf-8") as f:
                data = yaml.safe_load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass

    if clean_name in ("modern_report", "modern", "modern_tech", "default"):
        return dict(BUILTIN_MODERN_PRESET)
    if clean_name in ("corporate_report", "corporate"):
        return dict(BUILTIN_CORPORATE_PRESET)
    if clean_name in ("executive", "executive_classic", "classic"):
        return dict(BUILTIN_EXECUTIVE_PRESET)
    return dict(BUILTIN_ND30_PRESET)


def _extract_run_font_lower(run: Any) -> str:
    if run.font.name:
        return run.font.name.strip().lower()
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        rf = rPr.find(qn("w:rFonts"))
        if rf is not None:
            for attr in ("w:ascii", "w:hAnsi", "w:cs"):
                v = rf.get(qn(attr))
                if v and v.strip():
                    return v.strip().lower()
    return ""


def _normalize_paragraph_runs(paragraph: Any, prose_font: str, heading_font: str) -> int:
    """Bind existing non-code/non-symbol runs inside a paragraph to preset fonts."""
    updated = 0
    try:
        st_name = (paragraph.style.name or "") if paragraph.style else ""
    except Exception:
        st_name = ""
    is_heading = st_name.startswith("Heading") or st_name in ("Title", "Subtitle")
    target_font = heading_font if is_heading else prose_font

    for run in paragraph.runs:
        cur = _extract_run_font_lower(run)
        if cur in CODE_FONT_NAMES or cur in SYMBOL_FONT_NAMES:
            orig_font = run.font.name or ("Consolas" if cur in CODE_FONT_NAMES else "Segoe UI Symbol")
            set_element_rfonts(run._r.get_or_add_rPr(), orig_font)
            continue
        apply_run_font(run, target_font)
        rPr = run._r.find(qn("w:rPr"))
        if rPr is not None:
            for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
                q_attr = qn(f"w:{attr}")
                if q_attr in rPr.attrib:
                    del rPr.attrib[q_attr]
        updated += 1
    return updated


def _normalize_table_runs(table: Any, prose_font: str, heading_font: str) -> int:
    count = 0
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                count += _normalize_paragraph_runs(p, prose_font, heading_font)
            for nested in cell.tables:
                count += _normalize_table_runs(nested, prose_font, heading_font)
    return count


def apply_preset_to_document(
    doc: docx.Document,
    preset: str | Dict[str, Any] = "nd30",
    normalize_existing_runs: bool = True,
) -> Dict[str, Any]:
    """
    Applies page geometry, typography, margins, and 4-channel OpenXML font bindings
    from a preset to an existing docx.Document.
    """
    cfg = load_preset(preset) if isinstance(preset, str) else preset
    preset_key = preset.strip().lower() if isinstance(preset, str) else "custom"
    geom = cfg.get("geometry", {})
    margins = geom.get("margin", {})
    typo = cfg.get("typography", {})
    headings_cfg = cfg.get("headings", {})
    tables_cfg = cfg.get("tables", {})
    pn_cfg = cfg.get("page_numbers", {})

    top_len = _parse_dimension(margins.get("top", "20mm"), default_pt=56.7)
    bottom_len = _parse_dimension(margins.get("bottom", "20mm"), default_pt=56.7)
    left_len = _parse_dimension(margins.get("left", "30mm" if "nd30" in preset_key else "25mm"), default_pt=70.9)
    right_len = _parse_dimension(margins.get("right", "20mm"), default_pt=56.7)

    page_size = str(geom.get("page_size", "A4")).strip() or "A4"

    font_family = str(typo.get("font_family", "Times New Roman")).split(",")[0].strip().replace('"', '').replace("'", "")
    font_size_len = _parse_dimension(typo.get("font_size", "13pt"), default_pt=13.0)
    font_size_pt = float(font_size_len.pt)
    line_spacing = float(typo.get("line_spacing", 1.3))
    space_after_pt = float(_parse_dimension(typo.get("paragraph_spacing_after", "4pt"), default_pt=4.0).pt)
    first_indent_cm = float(_parse_dimension(typo.get("first_line_indent", "0cm"), default_pt=0.0).cm)

    body_color = str(typo.get("body_color", "#000000")).lstrip("#")
    head_color = str(headings_cfg.get("color", body_color)).lstrip("#")

    if "nd30" in preset_key or "hanh_chinh" in preset_key:
        base_theme = THEME_NGHIDINH30
    elif "times" in font_family.lower() or preset_key in ("executive", "executive_classic", "academic_thesis", "academic", "classic"):
        base_theme = THEME_EXECUTIVE_CLASSIC
    else:
        base_theme = THEME_MODERN_TECH

    resolved_theme = DocxTheme(
        name=base_theme.name,
        font_primary=font_family,
        font_heading=font_family,
        font_code=base_theme.font_code,
        body_size_pt=font_size_pt,
        color_primary=head_color,
        color_accent=base_theme.color_accent,
        color_body=body_color,
        color_muted=base_theme.color_muted,
        table_header_fill=str(tables_cfg.get("header_background", base_theme.table_header_fill)).lstrip("#"),
        table_header_text=base_theme.table_header_text,
        table_zebra_fill=base_theme.table_zebra_fill,
        table_border_color=str(tables_cfg.get("border_color", base_theme.table_border_color)).lstrip("#"),
        margin_top_cm=float(top_len.cm),
        margin_bottom_cm=float(bottom_len.cm),
        margin_left_cm=float(left_len.cm),
        margin_right_cm=float(right_len.cm),
        line_spacing=line_spacing,
        space_after_pt=space_after_pt,
    )

    heading_sizes: Dict[int, float] = {}
    for lvl in range(1, 5):
        key = f"h{lvl}_size"
        if key in headings_cfg:
            heading_sizes[lvl] = float(_parse_dimension(headings_cfg[key], default_pt=font_size_pt).pt)

    apply_document_typography(
        doc,
        theme=resolved_theme,
        body_size_pt=font_size_pt,
        line_spacing=line_spacing,
        space_after_pt=space_after_pt,
        first_line_indent_cm=first_indent_cm,
        configure_page=True,
        page_size=page_size,
        margins_cm=(float(top_len.cm), float(bottom_len.cm), float(left_len.cm), float(right_len.cm)),
        heading_sizes_pt=heading_sizes or None,
        heading_color_hex=head_color,
        body_color_hex=body_color,
    )

    runs_normalized = 0
    if normalize_existing_runs:
        for p in doc.paragraphs:
            runs_normalized += _normalize_paragraph_runs(p, font_family, font_family)
        for tbl in doc.tables:
            runs_normalized += _normalize_table_runs(tbl, font_family, font_family)
        for sec in doc.sections:
            for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
                for p in hf.paragraphs:
                    runs_normalized += _normalize_paragraph_runs(p, font_family, font_family)
                for tbl in hf.tables:
                    runs_normalized += _normalize_table_runs(tbl, font_family, font_family)

    default_pn_pos = "top_center" if ("nd30" in preset_key or "hanh_chinh" in preset_key) else "bottom_right"
    pn_pos = str(pn_cfg.get("position", default_pn_pos))

    return {
        "success": True,
        "preset_applied": preset if isinstance(preset, str) else "custom",
        "font_family": font_family,
        "font_size": str(font_size_len),
        "font_size_pt": round(font_size_pt, 1),
        "line_spacing": line_spacing,
        "page_number_position": pn_pos,
        "runs_normalized": runs_normalized,
        "margins_mm": {
            "top": _format_mm(float(top_len.mm)),
            "bottom": _format_mm(float(bottom_len.mm)),
            "left": _format_mm(float(left_len.mm)),
            "right": _format_mm(float(right_len.mm)),
        },
    }


def build_administrative_header(
    doc: docx.Document,
    agency_parent: str = "BỘ THÔNG TIN VÀ TRUYỀN THÔNG",
    agency_name: str = "CỤC CÔNG NGHỆ THÔNG TIN",
    document_no: str = "Số: 128/CNTT-VP",
    location_date: str = "Hà Nội, ngày 18 tháng 10 năm 2026",
    republic_title: str = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
    motto: str = "Độc lập - Tự do - Hạnh phúc",
    insert_at_top: bool = False,
) -> Any:
    """
    Constructs a compliant Decree 30/2020/ND-CP two-column administrative header table:
    - Column 1: Issuing Agency + Document Number
    - Column 2: Republic Title + National Motto + Location/Date
    - Invariants: Invisible borders, cantSplit, tblHeader, vAlign='top', and cell ends with <w:p> (ERR_DOCX_001).
    """
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Enforce Invisible Table Borders
    tblPr = table._tbl.tblPr
    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>\n'
        f'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'</w:tblBorders>'
    )
    tblPr.append(tblBorders)

    row = table.rows[0]
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    trPr.append(OxmlElement("w:tblHeader"))

    # Set Column Widths (Left ~45%, Right ~55%)
    row.cells[0].width = Mm(75)
    row.cells[1].width = Mm(90)

    # Column 1 (Left): Issuing Agency
    c1 = row.cells[0]
    c1.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.line_spacing = 1.15
    p1.paragraph_format.space_after = Pt(2)
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.first_line_indent = Pt(0)
    r1 = p1.add_run(agency_parent.upper())
    apply_run_font(r1, "Times New Roman", 12.0)

    p2 = c1.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.line_spacing = 1.15
    p2.paragraph_format.space_after = Pt(3)
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.first_line_indent = Pt(0)
    r2 = p2.add_run(agency_name.upper())
    apply_run_font(r2, "Times New Roman", 12.0, bold=True)

    # Separator line under Agency Name (centered dash/line)
    p_line1 = c1.add_paragraph()
    p_line1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line1.paragraph_format.line_spacing = 1.0
    p_line1.paragraph_format.space_after = Pt(4)
    p_line1.paragraph_format.space_before = Pt(0)
    p_line1.paragraph_format.first_line_indent = Pt(0)
    r_sep1 = p_line1.add_run("—————")
    apply_run_font(r_sep1, "Times New Roman", 10.0, bold=True)

    p3 = c1.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.line_spacing = 1.15
    p3.paragraph_format.space_after = Pt(0)
    p3.paragraph_format.space_before = Pt(0)
    p3.paragraph_format.first_line_indent = Pt(0)
    r3 = p3.add_run(document_no)
    apply_run_font(r3, "Times New Roman", 12.0)

    # Column 2 (Right): Republic Title & Motto
    c2 = row.cells[1]
    c2.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    p_rep = c2.paragraphs[0]
    p_rep.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_rep.paragraph_format.line_spacing = 1.15
    p_rep.paragraph_format.space_after = Pt(2)
    p_rep.paragraph_format.space_before = Pt(0)
    p_rep.paragraph_format.first_line_indent = Pt(0)
    r_rep = p_rep.add_run(republic_title.upper())
    apply_run_font(r_rep, "Times New Roman", 12.5, bold=True)

    p_motto = c2.add_paragraph()
    p_motto.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_motto.paragraph_format.line_spacing = 1.15
    p_motto.paragraph_format.space_after = Pt(3)
    p_motto.paragraph_format.space_before = Pt(0)
    p_motto.paragraph_format.first_line_indent = Pt(0)
    r_motto = p_motto.add_run(motto)
    apply_run_font(r_motto, "Times New Roman", 13.0, bold=True)

    # Rule line under National Motto (solid line as wide as the text)
    p_line2 = c2.add_paragraph()
    p_line2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line2.paragraph_format.line_spacing = 1.0
    p_line2.paragraph_format.space_after = Pt(6)
    p_line2.paragraph_format.space_before = Pt(0)
    p_line2.paragraph_format.first_line_indent = Pt(0)
    r_sep2 = p_line2.add_run("——————————")
    apply_run_font(r_sep2, "Times New Roman", 11.0, bold=True)

    p_loc = c2.add_paragraph()
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_loc.paragraph_format.line_spacing = 1.15
    p_loc.paragraph_format.space_after = Pt(0)
    p_loc.paragraph_format.space_before = Pt(0)
    p_loc.paragraph_format.first_line_indent = Pt(0)
    r_loc = p_loc.add_run(location_date)
    apply_run_font(r_loc, "Times New Roman", 13.0, italic=True)

    # If insert_at_top is requested, move table element to the very beginning of the body
    if insert_at_top:
        doc._body._element.insert(0, table._tbl)

    return table


def build_administrative_signature_block(
    doc: docx.Document,
    recipients: Optional[Union[List[str], str]] = None,
    signer_authority: str = "",
    signer_title: str = "GIÁM ĐỐC",
    signer_name: str = "",
    font_name: str = "Times New Roman",
) -> Any:
    """
    Append a Decree 30/2020/ND-CP compliant two-column footer block at the end of `doc`:
    - Left column (45%): `Nơi nhận:` (12pt italic bold) + bullet lines (11pt regular)
    - Right column (55%): Optional authority (`TM./KT.`), Title (13pt bold uppercase),
      4-line signature space, and Signer full name (13pt bold).
    - Enforces invisible borders, cantSplit (ERR_DOCX_003), and trailing <w:p> (ERR_DOCX_001).
    """
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(6)
    spacer.paragraph_format.space_after = Pt(2)

    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    tblPr = table._tbl.tblPr
    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>\n'
        f'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>\n'
        f'</w:tblBorders>'
    )
    tblPr.append(tblBorders)

    row = table.rows[0]
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))

    row.cells[0].width = Mm(75)
    row.cells[1].width = Mm(90)

    # Normalize recipients list
    if isinstance(recipients, str):
        rec_lines = [ln.strip() for ln in re.split(r"[\r\n;]+", recipients) if ln.strip()]
    elif isinstance(recipients, list):
        rec_lines = [str(ln).strip() for ln in recipients if str(ln).strip()]
    else:
        rec_lines = ["Như trên;", "Lưu: VT, HC."]

    if not rec_lines:
        rec_lines = ["Như trên;", "Lưu: VT, HC."]

    # Left Column: Nơi nhận
    c_left = row.cells[0]
    c_left.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    p_hdr = c_left.paragraphs[0]
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_hdr.paragraph_format.line_spacing = 1.15
    p_hdr.paragraph_format.space_before = Pt(0)
    p_hdr.paragraph_format.space_after = Pt(2)
    p_hdr.paragraph_format.first_line_indent = Pt(0)
    r_hdr = p_hdr.add_run("Nơi nhận:")
    apply_run_font(r_hdr, font_name, 12.0, bold=True, italic=True)

    for line in rec_lines:
        clean_line = line if line.startswith("-") else f"- {line}"
        p_rec = c_left.add_paragraph()
        p_rec.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_rec.paragraph_format.line_spacing = 1.1
        p_rec.paragraph_format.space_before = Pt(0)
        p_rec.paragraph_format.space_after = Pt(1)
        p_rec.paragraph_format.first_line_indent = Pt(0)
        r_rec = p_rec.add_run(clean_line)
        apply_run_font(r_rec, font_name, 11.0)

    # Right Column: Authority + Title + Signature Space + Full Name
    c_right = row.cells[1]
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    first_para_used = False

    auth_clean = (signer_authority or "").strip()
    if auth_clean:
        p_auth = c_right.paragraphs[0]
        first_para_used = True
        p_auth.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_auth.paragraph_format.line_spacing = 1.15
        p_auth.paragraph_format.space_before = Pt(0)
        p_auth.paragraph_format.space_after = Pt(2)
        p_auth.paragraph_format.first_line_indent = Pt(0)
        r_auth = p_auth.add_run(auth_clean.upper())
        apply_run_font(r_auth, font_name, 13.0, bold=True)

    p_title = c_right.add_paragraph() if first_para_used else c_right.paragraphs[0]
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    p_title.paragraph_format.first_line_indent = Pt(0)
    r_title = p_title.add_run((signer_title or "GIÁM ĐỐC").strip().upper())
    apply_run_font(r_title, font_name, 13.0, bold=True)

    p_note = c_right.add_paragraph()
    p_note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_note.paragraph_format.line_spacing = 1.0
    p_note.paragraph_format.space_before = Pt(0)
    p_note.paragraph_format.space_after = Pt(36)
    p_note.paragraph_format.first_line_indent = Pt(0)
    r_note = p_note.add_run("(Ký, ghi rõ họ tên và đóng dấu)")
    apply_run_font(r_note, font_name, 11.0, italic=True)

    p_name = c_right.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.line_spacing = 1.15
    p_name.paragraph_format.space_before = Pt(18)
    p_name.paragraph_format.space_after = Pt(0)
    p_name.paragraph_format.first_line_indent = Pt(0)
    r_name = p_name.add_run((signer_name or "").strip() or "....................................")
    apply_run_font(r_name, font_name, 13.0, bold=True)

    return table
