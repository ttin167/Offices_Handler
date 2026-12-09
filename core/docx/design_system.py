"""
core.docx.design_system — Centralized Enterprise Document Design System & Premium Styler.

Implements:
1. Multi-Theme Registry:
   - 'modern_tech' (Default): Clean Slate/Indigo theme (Calibri / Consolas, #0F172A, #2563EB, #E2E8F0).
   - 'executive_classic': Formal Corporate Report (Times New Roman, #0F294A, #881337).
   - 'nghidinh30': Vietnam Administrative Standard (Decree 30/2020/ND-CP).
2. Deep OpenXML Font Binding & Page Layout (`set_element_rfonts`, `apply_run_font`, `apply_document_typography`):
   - Strips theme font/color locks (`w:asciiTheme`, `w:hAnsiTheme`, `w:themeColor`) and binds all 4 font
     channels (`w:ascii`, `w:hAnsi`, `w:eastAsia`, `w:cs`) across `docDefaults`, Styles, and Runs so
     Vietnamese diacritics never fall back to mismatched fonts across Word and LibreOffice.
   - Enforces ECMA-376 `<w:tcPr>` element ordering (`tcBorders` -> `shd` -> `tcMar` -> `vAlign`).
3. Executive Cover Page Builder (Modern Bauhaus accent bar, metadata grid card, clean typography).
4. Native Dynamic Table of Contents (Word TOC field with F9 update capability).
5. Dual Header/Footer Injector (Right-aligned title header + 'Trang X / Y' page numbering footer).
6. High-Impact Callout Cards (NOTE, TIP, WARNING, IMPORTANT) with colored accent borders and soft background.
7. Fenced Code Block Cards with language badges and monospace typography.
8. Modern Clean Studio Table Engine (6pt/8pt cell padding, ultra-thin borders, intelligent data auto-alignment).
9. Template Token Formatters (Currency, Dates, Number formatting, Vietnamese words).
"""

from __future__ import annotations

import datetime
import html
import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple, Union

import docx
from docx import Document
from docx.document import Document as DocumentType
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Mm, Pt, RGBColor

NS_W = nsdecls("w")


# ---------------------------------------------------------------------------
# 1. Theme Data Structure & Registry
# ---------------------------------------------------------------------------

@dataclass
class DocxTheme:
    name: str
    font_primary: str = "Calibri"
    font_heading: str = "Calibri"
    font_code: str = "Consolas"
    body_size_pt: float = 11.0
    
    # Color Palette (Hex without #)
    color_primary: str = "0F172A"       # Deep Slate / Dark Title
    color_accent: str = "2563EB"        # Royal Blue / Interactive
    color_body: str = "334155"          # Charcoal Text
    color_muted: str = "64748B"         # Muted Gray
    
    # Table Styling
    table_header_fill: str = "0F172A"   # Dark Navy / Slate Header
    table_header_text: str = "FFFFFF"   # Pure White Text
    table_zebra_fill: str = "F8FAFC"    # Soft Light Row
    table_border_color: str = "E2E8F0"  # Ultra-thin Clean Border
    table_pad_top_pt: float = 6.0
    table_pad_bottom_pt: float = 6.0
    table_pad_left_pt: float = 8.0
    table_pad_right_pt: float = 8.0

    # Margins (Centimeters)
    margin_top_cm: float = 2.0
    margin_bottom_cm: float = 2.0
    margin_left_cm: float = 2.5
    margin_right_cm: float = 2.0

    # Line & Paragraph Spacing
    line_spacing: float = 1.2
    space_after_pt: float = 5.0

    def hex_to_rgb(self, hex_val: str) -> RGBColor:
        clean = hex_val.lstrip("#")
        if len(clean) == 6:
            return RGBColor(int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))
        return RGBColor(15, 23, 42)


THEME_MODERN_TECH = DocxTheme(
    name="modern_tech",
    font_primary="Calibri",
    font_heading="Calibri",
    font_code="Consolas",
    body_size_pt=11.0,
    color_primary="0F172A",
    color_accent="2563EB",
    color_body="1E293B",
    color_muted="64748B",
    table_header_fill="0F172A",
    table_header_text="FFFFFF",
    table_zebra_fill="F8FAFC",
    table_border_color="E2E8F0",
    table_pad_top_pt=6.0,
    table_pad_bottom_pt=6.0,
    table_pad_left_pt=8.0,
    table_pad_right_pt=8.0,
    margin_top_cm=2.0,
    margin_bottom_cm=2.0,
    margin_left_cm=2.5,
    margin_right_cm=2.0,
    line_spacing=1.2,
    space_after_pt=5.0,
)

THEME_EXECUTIVE_CLASSIC = DocxTheme(
    name="executive_classic",
    font_primary="Times New Roman",
    font_heading="Times New Roman",
    font_code="Courier New",
    body_size_pt=12.0,
    color_primary="0F294A",
    color_accent="881337",
    color_body="000000",
    color_muted="475569",
    table_header_fill="0F294A",
    table_header_text="FFFFFF",
    table_zebra_fill="F1F5F9",
    table_border_color="CBD5E1",
    table_pad_top_pt=5.0,
    table_pad_bottom_pt=5.0,
    table_pad_left_pt=7.0,
    table_pad_right_pt=7.0,
    margin_top_cm=2.5,
    margin_bottom_cm=2.5,
    margin_left_cm=3.0,
    margin_right_cm=2.0,
    line_spacing=1.25,
    space_after_pt=5.0,
)

THEME_NGHIDINH30 = DocxTheme(
    name="nghidinh30",
    font_primary="Times New Roman",
    font_heading="Times New Roman",
    font_code="Courier New",
    body_size_pt=13.0,
    color_primary="000000",
    color_accent="000000",
    color_body="000000",
    color_muted="333333",
    table_header_fill="F2F2F2",
    table_header_text="000000",
    table_zebra_fill="FFFFFF",
    table_border_color="000000",
    table_pad_top_pt=4.0,
    table_pad_bottom_pt=4.0,
    table_pad_left_pt=6.0,
    table_pad_right_pt=6.0,
    margin_top_cm=2.0,
    margin_bottom_cm=2.0,
    margin_left_cm=3.0,
    margin_right_cm=2.0,
    line_spacing=1.3,
    space_after_pt=6.0,
)

THEME_REGISTRY: Dict[str, DocxTheme] = {
    "modern_tech": THEME_MODERN_TECH,
    "modern": THEME_MODERN_TECH,
    "modern_report": THEME_MODERN_TECH,
    "default": THEME_MODERN_TECH,
    "executive_classic": THEME_EXECUTIVE_CLASSIC,
    "executive": THEME_EXECUTIVE_CLASSIC,
    "classic": THEME_EXECUTIVE_CLASSIC,
    "corporate_report": THEME_EXECUTIVE_CLASSIC,
    "academic_thesis": THEME_EXECUTIVE_CLASSIC,
    "academic": THEME_EXECUTIVE_CLASSIC,
    "nghidinh30": THEME_NGHIDINH30,
    "nd30": THEME_NGHIDINH30,
    "nd30_hanh_chinh": THEME_NGHIDINH30,
    "nd30_report": THEME_NGHIDINH30,
}


def get_theme(name: Optional[str] = None) -> DocxTheme:
    """Retrieve theme by key name, falling back to modern_tech."""
    if not name:
        return THEME_MODERN_TECH
    key = name.strip().lower().replace("-", "_")
    return THEME_REGISTRY.get(key, THEME_MODERN_TECH)


# ---------------------------------------------------------------------------
# 1.5. Deep OpenXML Font Binding, Page Setup & Schema-Safe Element Helpers
# ---------------------------------------------------------------------------

CODE_FONT_NAMES = {
    "consolas",
    "courier new",
    "monospace",
    "cascadia code",
    "fira code",
    "jetbrains mono",
}

SYMBOL_FONT_NAMES = {
    "segoe ui symbol",
    "segoe ui emoji",
    "wingdings",
    "symbol",
    "dejavu sans",
    "noto color emoji",
    "cambria math",
}


def set_element_rfonts(rPr: Any, font_name: str) -> None:
    """
    Bind all 4 OpenXML font channels (`ascii`, `hAnsi`, `eastAsia`, `cs`) on `<w:rPr>`
    and strip any theme-font attributes (`asciiTheme`, `hAnsiTheme`, etc.) so Vietnamese
    diacritics never silently fall back to mismatched system fonts.
    """
    if rPr is None or not font_name:
        return
    for existing in rPr.findall(qn("w:rFonts")):
        rPr.remove(existing)
    rFonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rFonts.set(qn(f"w:{attr}"), font_name)

    # ECMA-376 <w:rPr>: <w:rStyle> (if present) precedes <w:rFonts>
    r_style = rPr.find(qn("w:rStyle"))
    if r_style is not None:
        r_style.addnext(rFonts)
    else:
        rPr.insert(0, rFonts)


def _strip_color_theme_attrs(rPr: Any) -> None:
    """Remove Word themeColor locks from <w:color> inside <w:rPr>."""
    if rPr is None:
        return
    for clr in rPr.findall(qn("w:color")):
        for attr in ("themeColor", "themeTint", "themeShade"):
            q_attr = qn(f"w:{attr}")
            if q_attr in clr.attrib:
                del clr.attrib[q_attr]


def apply_run_font(
    run: Any,
    font_name: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_rgb: Optional[RGBColor] = None,
) -> Any:
    """Apply font family (4 OpenXML channels), size, weight, and color cleanly to a Run."""
    if font_name:
        run.font.name = font_name
        set_element_rfonts(run._r.get_or_add_rPr(), font_name)
    if size_pt is not None:
        run.font.size = Pt(float(size_pt))
    if bold is not None:
        run.bold = bool(bold)
    if italic is not None:
        run.italic = bool(italic)
    if color_rgb is not None:
        run.font.color.rgb = color_rgb
        _strip_color_theme_attrs(run._r.get_or_add_rPr())
    return run


def resolve_document_font(doc: DocumentType, fallback: str = "Calibri") -> str:
    """Detect the effective base font family of a Document from Normal style or docDefaults."""
    try:
        normal_st = doc.styles["Normal"]
        rPr = normal_st._element.find(qn("w:rPr"))
        if rPr is not None:
            rf = rPr.find(qn("w:rFonts"))
            if rf is not None:
                for attr in ("w:ascii", "w:hAnsi", "w:cs"):
                    val = rf.get(qn(attr))
                    if val and val.strip():
                        return val.strip()
        if normal_st.font.name:
            return normal_st.font.name
    except Exception:
        pass

    try:
        styles_el = doc.styles.element
        doc_defaults = styles_el.find(qn("w:docDefaults"))
        if doc_defaults is not None:
            rPr_def = doc_defaults.find(qn("w:rPrDefault"))
            if rPr_def is not None:
                rPr = rPr_def.find(qn("w:rPr"))
                if rPr is not None:
                    rf = rPr.find(qn("w:rFonts"))
                    if rf is not None:
                        for attr in ("w:ascii", "w:hAnsi", "w:cs"):
                            val = rf.get(qn(attr))
                            if val and val.strip():
                                return val.strip()
    except Exception:
        pass

    return fallback


def set_cell_properties_clean(
    tc_elem: Any,
    *,
    border_color: Optional[str] = None,
    border_sz: str = "4",
    borders_xml: Optional[str] = None,
    fill_hex: Optional[str] = None,
    margins_dxa: Optional[Tuple[int, int, int, int]] = None,
    valign: Optional[str] = None,
) -> None:
    """
    Update `<w:tcPr>` cell borders, shading, margins, and vertical alignment without
    creating duplicate tags and strictly preserving ECMA-376 element ordering:
    `tcW` -> `gridSpan`/`hMerge`/`vMerge` -> `tcBorders` -> `shd` -> `tcMar` -> `vAlign`.
    """
    tcPr = tc_elem.get_or_add_tcPr()

    if borders_xml is not None or border_color is not None:
        for old in tcPr.findall(qn("w:tcBorders")):
            tcPr.remove(old)
    if fill_hex is not None:
        for old in tcPr.findall(qn("w:shd")):
            tcPr.remove(old)
    if margins_dxa is not None:
        for old in tcPr.findall(qn("w:tcMar")):
            tcPr.remove(old)
    if valign is not None:
        for old in tcPr.findall(qn("w:vAlign")):
            tcPr.remove(old)

    # Preserve non-managed properties in their natural ECMA-376 slots
    new_nodes: List[Any] = []
    if borders_xml is not None:
        new_nodes.append(parse_xml(borders_xml))
    elif border_color is not None:
        clean_bc = border_color.lstrip("#")
        new_nodes.append(
            parse_xml(
                f'<w:tcBorders {NS_W}>'
                f'  <w:top w:val="single" w:sz="{border_sz}" w:space="0" w:color="{clean_bc}"/>'
                f'  <w:left w:val="single" w:sz="{border_sz}" w:space="0" w:color="{clean_bc}"/>'
                f'  <w:bottom w:val="single" w:sz="{border_sz}" w:space="0" w:color="{clean_bc}"/>'
                f'  <w:right w:val="single" w:sz="{border_sz}" w:space="0" w:color="{clean_bc}"/>'
                f'</w:tcBorders>'
            )
        )

    if fill_hex is not None:
        clean_fill = fill_hex.lstrip("#").upper()
        if len(clean_fill) == 8:
            clean_fill = clean_fill[2:8]
        new_nodes.append(
            parse_xml(f'<w:shd {NS_W} w:val="clear" w:color="auto" w:fill="{clean_fill}"/>')
        )

    if margins_dxa is not None:
        mt, mb, ml, mr = margins_dxa
        new_nodes.append(
            parse_xml(
                f'<w:tcMar {NS_W}>'
                f'  <w:top w:w="{mt}" w:type="dxa"/>'
                f'  <w:bottom w:w="{mb}" w:type="dxa"/>'
                f'  <w:left w:w="{ml}" w:type="dxa"/>'
                f'  <w:right w:w="{mr}" w:type="dxa"/>'
                f'</w:tcMar>'
            )
        )

    if valign is not None:
        new_nodes.append(parse_xml(f'<w:vAlign {NS_W} w:val="{valign}"/>'))

    # Insert every newly created node at its strict ECMA-376 CT_TcPr sequence position
    tcpr_order = {
        qn("w:cnfStyle"): 0,
        qn("w:tcW"): 1,
        qn("w:gridSpan"): 2,
        qn("w:hMerge"): 3,
        qn("w:vMerge"): 4,
        qn("w:tcBorders"): 5,
        qn("w:shd"): 6,
        qn("w:noWrap"): 7,
        qn("w:tcMar"): 8,
        qn("w:textDirection"): 9,
        qn("w:tcFitText"): 10,
        qn("w:vAlign"): 11,
        qn("w:hideMark"): 12,
        qn("w:headers"): 13,
    }
    for node in new_nodes:
        node_rank = tcpr_order.get(node.tag, 99)
        insert_idx = len(tcPr)
        for idx, child in enumerate(list(tcPr)):
            if tcpr_order.get(child.tag, 99) > node_rank:
                insert_idx = idx
                break
        tcPr.insert(insert_idx, node)


def configure_document_page_setup(
    doc: DocumentType,
    page_size: str = "A4",
    margins_cm: Tuple[float, float, float, float] = (2.0, 2.0, 2.5, 2.0),
) -> None:
    """Apply consistent A4 (default) or Letter page geometry and margins across all sections."""
    is_letter = str(page_size or "A4").strip().lower() == "letter"
    top_cm, bottom_cm, left_cm, right_cm = margins_cm
    for sec in doc.sections:
        if is_letter:
            sec.page_width = Inches(8.5)
            sec.page_height = Inches(11.0)
        else:
            sec.page_width = Mm(210)
            sec.page_height = Mm(297)
        sec.top_margin = Cm(top_cm)
        sec.bottom_margin = Cm(bottom_cm)
        sec.left_margin = Cm(left_cm)
        sec.right_margin = Cm(right_cm)


def apply_document_typography(
    doc: DocumentType,
    theme: Optional[DocxTheme] = None,
    *,
    body_size_pt: Optional[float] = None,
    line_spacing: Optional[float] = None,
    space_after_pt: Optional[float] = None,
    first_line_indent_cm: float = 0.0,
    configure_page: bool = True,
    page_size: str = "A4",
    margins_cm: Optional[Tuple[float, float, float, float]] = None,
    heading_sizes_pt: Optional[Dict[int, float]] = None,
    heading_color_hex: Optional[str] = None,
    body_color_hex: Optional[str] = None,
) -> DocxTheme:
    """
    Configure full document-level OpenXML typography (`docDefaults`, `Normal`, `List Paragraph`,
    `Title`, `Subtitle`, `Heading 1..6`) and page geometry so newly created or edited documents
    share cohesive, clean typography without hidden theme font/color overrides.
    """
    th = theme or THEME_MODERN_TECH
    eff_size = float(body_size_pt if body_size_pt is not None else th.body_size_pt)
    eff_ls = float(line_spacing if line_spacing is not None else th.line_spacing)
    eff_sa = float(space_after_pt if space_after_pt is not None else th.space_after_pt)
    eff_body_hex = (body_color_hex or th.color_body).lstrip("#")
    eff_head_hex = (heading_color_hex or th.color_primary).lstrip("#")
    body_rgb = th.hex_to_rgb(eff_body_hex)
    head_rgb = th.hex_to_rgb(eff_head_hex)

    if configure_page:
        eff_margins = margins_cm or (
            th.margin_top_cm,
            th.margin_bottom_cm,
            th.margin_left_cm,
            th.margin_right_cm,
        )
        configure_document_page_setup(doc, page_size=page_size, margins_cm=eff_margins)

    # 1. Configure <w:docDefaults>/<w:rPrDefault>/<w:rPr>
    try:
        styles_el = doc.styles.element
        doc_defaults = styles_el.find(qn("w:docDefaults"))
        if doc_defaults is None:
            doc_defaults = OxmlElement("w:docDefaults")
            styles_el.insert(0, doc_defaults)
        rPrDefault = doc_defaults.find(qn("w:rPrDefault"))
        if rPrDefault is None:
            rPrDefault = OxmlElement("w:rPrDefault")
            doc_defaults.insert(0, rPrDefault)
        def_rPr = rPrDefault.find(qn("w:rPr"))
        if def_rPr is None:
            def_rPr = OxmlElement("w:rPr")
            rPrDefault.append(def_rPr)
        set_element_rfonts(def_rPr, th.font_primary)

        half_pts = str(int(round(eff_size * 2)))
        for sz_tag in ("w:sz", "w:szCs"):
            sz_el = def_rPr.find(qn(sz_tag))
            if sz_el is None:
                sz_el = OxmlElement(sz_tag)
                def_rPr.append(sz_el)
            sz_el.set(qn("w:val"), half_pts)
    except Exception:
        pass

    # 2. Configure Base Body Styles
    for st_name in ("Normal", "List Paragraph", "No Spacing"):
        if st_name not in doc.styles:
            continue
        st = doc.styles[st_name]
        st.font.name = th.font_primary
        st.font.size = Pt(eff_size)
        st.font.color.rgb = body_rgb
        st_rPr = st._element.get_or_add_rPr()
        set_element_rfonts(st_rPr, th.font_primary)
        _strip_color_theme_attrs(st_rPr)
        if st_name == "Normal":
            st.paragraph_format.line_spacing = eff_ls
            st.paragraph_format.space_before = Pt(0)
            st.paragraph_format.space_after = Pt(eff_sa)
            if first_line_indent_cm > 0:
                st.paragraph_format.first_line_indent = Cm(first_line_indent_cm)

    # 3. Configure Title / Subtitle
    if "Title" in doc.styles:
        t_st = doc.styles["Title"]
        t_st.font.name = th.font_heading
        t_st.font.size = Pt(round(eff_size + 9.0, 1))
        t_st.font.bold = True
        t_st.font.color.rgb = head_rgb
        t_rPr = t_st._element.get_or_add_rPr()
        set_element_rfonts(t_rPr, th.font_heading)
        _strip_color_theme_attrs(t_rPr)
        t_st.paragraph_format.space_before = Pt(6)
        t_st.paragraph_format.space_after = Pt(10)

    if "Subtitle" in doc.styles:
        sub_st = doc.styles["Subtitle"]
        sub_st.font.name = th.font_primary
        sub_st.font.size = Pt(round(eff_size + 2.0, 1))
        sub_st.font.italic = True
        sub_st.font.color.rgb = th.hex_to_rgb(th.color_muted)
        sub_rPr = sub_st._element.get_or_add_rPr()
        set_element_rfonts(sub_rPr, th.font_primary)
        _strip_color_theme_attrs(sub_rPr)

    # 4. Configure Heading 1..6 Hierarchy
    default_h_sizes: Dict[int, float] = (
        {1: 14.0, 2: 13.0, 3: 13.0, 4: 13.0, 5: 13.0, 6: 13.0}
        if th.name == "nghidinh30"
        else {
            1: round(eff_size + 5.0, 1),
            2: round(eff_size + 2.5, 1),
            3: round(eff_size + 1.0, 1),
            4: round(eff_size, 1),
            5: round(eff_size, 1),
            6: round(max(10.0, eff_size - 0.5), 1),
        }
    )
    if heading_sizes_pt:
        default_h_sizes.update(heading_sizes_pt)

    heading_spacing: Dict[int, Tuple[float, float]] = {
        1: (14.0, 6.0),
        2: (11.0, 4.0),
        3: (8.0, 3.0),
        4: (6.0, 2.0),
        5: (5.0, 2.0),
        6: (4.0, 2.0),
    }

    for lvl in range(1, 7):
        st_name = f"Heading {lvl}"
        if st_name not in doc.styles:
            continue
        h_st = doc.styles[st_name]
        h_st.font.name = th.font_heading
        h_st.font.size = Pt(default_h_sizes[lvl])
        h_st.font.bold = True
        h_st.font.italic = False
        h_st.font.color.rgb = head_rgb
        h_rPr = h_st._element.get_or_add_rPr()
        set_element_rfonts(h_rPr, th.font_heading)
        _strip_color_theme_attrs(h_rPr)
        sb, sa = heading_spacing[lvl]
        h_st.paragraph_format.space_before = Pt(sb)
        h_st.paragraph_format.space_after = Pt(sa)
        h_st.paragraph_format.line_spacing = 1.15
        h_st.paragraph_format.keep_with_next = True

    return th


# ---------------------------------------------------------------------------
# 2. Executive Cover Page Builder
# ---------------------------------------------------------------------------

def build_cover_page(
    doc: DocumentType,
    title: str,
    subtitle: str = "",
    author: str = "Lead Solution Architect",
    org: str = "KHỐI CÔNG NGHỆ THÔNG TIN & CHUYỂN ĐỔI SỐ",
    date_str: Optional[str] = None,
    version_str: str = "v1.0 (Enterprise Specification)",
    theme: Optional[DocxTheme] = None,
) -> None:
    """
    Renders a publication-grade Executive Cover Page with geometric accent band,
    spacious title typography, and a structured metadata card.
    """
    th = theme or THEME_MODERN_TECH
    today = date_str or datetime.date.today().strftime("%d/%m/%Y")

    # Top accent band: Decorative colored divider bar
    p_band = doc.add_paragraph()
    p_band.paragraph_format.space_before = Pt(12)
    p_band.paragraph_format.space_after = Pt(28)
    pPr = p_band._p.get_or_add_pPr()
    for old_bdr in pPr.findall(qn("w:pBdr")):
        pPr.remove(old_bdr)
    pBdr = parse_xml(
        f'<w:pBdr {NS_W}>'
        f'  <w:bottom w:val="single" w:sz="36" w:space="1" w:color="{th.color_accent}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)

    # Organization / Sub-header
    if org:
        p_org = doc.add_paragraph()
        p_org.paragraph_format.space_after = Pt(36)
        r_org = p_org.add_run(org.upper())
        apply_run_font(r_org, th.font_heading, 10.5, bold=True, color_rgb=th.hex_to_rgb(th.color_muted))

    # Title
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_after = Pt(12)
    p_title.paragraph_format.line_spacing = 1.12
    r_title = p_title.add_run(title.upper())
    apply_run_font(r_title, th.font_heading, 24.0, bold=True, color_rgb=th.hex_to_rgb(th.color_primary))

    # Subtitle
    if subtitle:
        p_sub = doc.add_paragraph()
        p_sub.paragraph_format.space_after = Pt(48)
        r_sub = p_sub.add_run(subtitle)
        apply_run_font(r_sub, th.font_primary, 13.0, italic=True, color_rgb=th.hex_to_rgb(th.color_accent))
    else:
        doc.add_paragraph().paragraph_format.space_after = Pt(36)

    # Spacer
    for _ in range(3):
        doc.add_paragraph()

    # Metadata Grid Box (Clean single-cell card with left accent bar)
    t_card = doc.add_table(rows=1, cols=1)
    t_card.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_card.autofit = False

    trPr_card = t_card.rows[0]._tr.get_or_add_trPr()
    if trPr_card.find(qn("w:tblHeader")) is None:
        trPr_card.append(parse_xml(f'<w:tblHeader {NS_W}/>'))
    if trPr_card.find(qn("w:cantSplit")) is None:
        trPr_card.append(parse_xml(f'<w:cantSplit {NS_W}/>'))

    # Compute printable width safely for A4 or Letter sections
    try:
        sec0 = doc.sections[0]
        usable_emu = int(sec0.page_width) - int(sec0.left_margin) - int(sec0.right_margin)
        card_width = min(Inches(6.5), usable_emu) if usable_emu > 0 else Mm(160)
    except Exception:
        card_width = Mm(160)

    cell_card = t_card.cell(0, 0)
    cell_card.width = card_width

    card_borders_xml = (
        f'<w:tcBorders {NS_W}>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{th.color_accent}"/>'
        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="{th.table_border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{th.table_border_color}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{th.table_border_color}"/>'
        f'</w:tcBorders>'
    )
    set_cell_properties_clean(
        cell_card._tc,
        borders_xml=card_borders_xml,
        fill_hex=th.table_zebra_fill,
        margins_dxa=(240, 240, 300, 300),
    )

    p_c0 = cell_card.paragraphs[0]
    p_c0.paragraph_format.space_before = Pt(4)
    p_c0.paragraph_format.space_after = Pt(2)
    r_hdr = p_c0.add_run("THÔNG TIN HỒ SƠ TÀI LIỆU")
    apply_run_font(r_hdr, th.font_heading, 10.0, bold=True, color_rgb=th.hex_to_rgb(th.color_primary))

    meta_items = [
        ("Tác giả / Chủ biên:", author),
        ("Phiên bản đặc tả:", version_str),
        ("Ngày phát hành:", today),
        ("Môi trường biên dịch:", "Antigravity High-Fidelity Doc Engine"),
    ]
    for label, val in meta_items:
        p_row = cell_card.add_paragraph()
        p_row.paragraph_format.space_before = Pt(1)
        p_row.paragraph_format.space_after = Pt(2)
        r_l = p_row.add_run(f"• {label} ")
        apply_run_font(r_l, th.font_primary, 9.5, bold=True, color_rgb=th.hex_to_rgb(th.color_muted))
        r_v = p_row.add_run(val)
        apply_run_font(r_v, th.font_primary, 9.5, color_rgb=th.hex_to_rgb(th.color_body))

    # End with clean page break
    doc.add_page_break()


# ---------------------------------------------------------------------------
# 3. Native Dynamic Table of Contents (Word F9 TOC Field)
# ---------------------------------------------------------------------------

def inject_native_toc(
    doc: DocumentType,
    title: str = "MỤC LỤC TÀI LIỆU",
    max_level: int = 3,
    theme: Optional[DocxTheme] = None,
) -> None:
    """
    Injects a native Word Table of Contents field code:
    <w:fldSimple w:instr="TOC \\o &quot;1-3&quot; \\h \\z \\u"/>
    Word recalculates exact page numbers upon opening or when pressing F9.
    """
    th = theme or THEME_MODERN_TECH

    p_toc_title = doc.add_paragraph()
    p_toc_title.paragraph_format.space_before = Pt(14)
    p_toc_title.paragraph_format.space_after = Pt(10)
    r_t = p_toc_title.add_run(title.upper())
    apply_run_font(r_t, th.font_heading, 16.0, bold=True, color_rgb=th.hex_to_rgb(th.color_primary))

    p_field = doc.add_paragraph()
    p_field.paragraph_format.space_after = Pt(16)
    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), f'TOC \\o "1-{max_level}" \\h \\z \\u')

    # Fallback initial prompt text inside field (bound cleanly to 4 OpenXML font channels)
    r_fld = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    set_element_rfonts(rPr, th.font_primary)
    rPr.append(OxmlElement("w:i"))
    color_el = OxmlElement("w:color")
    color_el.set(qn("w:val"), th.color_muted)
    rPr.append(color_el)
    for sz_tag in ("w:sz", "w:szCs"):
        sz_el = OxmlElement(sz_tag)
        sz_el.set(qn("w:val"), "20")
        rPr.append(sz_el)
    t_el = OxmlElement("w:t")
    t_el.text = "Nhấp chuột phải hoặc bấm F9 để cập nhật toàn bộ mục lục..."
    r_fld.append(rPr)
    r_fld.append(t_el)
    fldSimple.append(r_fld)

    p_field._p.append(fldSimple)
    doc.add_page_break()


# ---------------------------------------------------------------------------
# 4. Dual Header & Footer with 'Trang X / Y' Native Fields
# ---------------------------------------------------------------------------

def _build_field_simple_xml(instr: str, font_name: str, color_hex: str, size_pt: float = 8.5, placeholder: str = "1") -> Any:
    """Create a schema-clean `<w:fldSimple>` element with explicit 4-channel `<w:rFonts>` and size."""
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    set_element_rfonts(rPr, font_name)
    clr = OxmlElement("w:color")
    clr.set(qn("w:val"), color_hex.lstrip("#"))
    rPr.append(clr)
    half_pts = str(int(round(size_pt * 2)))
    for sz_tag in ("w:sz", "w:szCs"):
        sz_el = OxmlElement(sz_tag)
        sz_el.set(qn("w:val"), half_pts)
        rPr.append(sz_el)
    t_el = OxmlElement("w:t")
    t_el.text = placeholder
    r_el.append(rPr)
    r_el.append(t_el)
    fld.append(r_el)
    return fld


def setup_header_footer(
    doc: DocumentType,
    header_title: str = "",
    classification: str = "TÀI LIỆU NỘI BỘ",
    theme: Optional[DocxTheme] = None,
    confidentiality: Optional[str] = None,
) -> None:
    """
    Configures sections with:
    - Right-aligned document title in header.
    - Footer with Left classification tag + Right 'Trang {PAGE} / {NUMPAGES}' field.
    """
    if confidentiality is not None:
        classification = confidentiality
    th = theme or THEME_MODERN_TECH
    muted_rgb = th.hex_to_rgb(th.color_muted)

    for sec in doc.sections:
        # 1. Header
        if header_title:
            hp = sec.header.paragraphs[0] if sec.header.paragraphs else sec.header.add_paragraph()
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            hp.paragraph_format.first_line_indent = Pt(0)
            hp.text = ""
            r_hdr = hp.add_run(header_title)
            apply_run_font(r_hdr, th.font_primary, 8.5, color_rgb=muted_rgb)

        # 2. Footer
        fp = sec.footer.paragraphs[0] if sec.footer.paragraphs else sec.footer.add_paragraph()
        fp.text = ""
        fp.paragraph_format.space_before = Pt(4)
        fp.paragraph_format.space_after = Pt(0)
        fp.paragraph_format.first_line_indent = Pt(0)

        # Tab stop at right margin for 2-column footer (Left: Class, Right: Page X/Y)
        try:
            pw = sec.page_width or Mm(210)
            lm = sec.left_margin or Cm(2.5)
            rm = sec.right_margin or Cm(2.0)
            avail_w_twips = max(1440, int((int(pw) - int(lm) - int(rm)) / 635))
        except Exception:
            avail_w_twips = 9355

        pPr = fp._p.get_or_add_pPr()
        for old_tabs in pPr.findall(qn("w:tabs")):
            pPr.remove(old_tabs)
        tabs_el = parse_xml(
            f'<w:tabs {NS_W}>'
            f'  <w:tab w:val="right" w:pos="{avail_w_twips}"/>'
            f'</w:tabs>'
        )
        pPr.append(tabs_el)

        # Left label: Classification
        r_left = fp.add_run(classification.upper())
        apply_run_font(r_left, th.font_primary, 8.5, bold=True, color_rgb=muted_rgb)

        # Tab separator
        r_tab = fp.add_run("\t")
        apply_run_font(r_tab, th.font_primary, 8.5)

        # Right label: Trang {PAGE} / {NUMPAGES}
        r_pg_label = fp.add_run("Trang ")
        apply_run_font(r_pg_label, th.font_primary, 8.5, color_rgb=muted_rgb)

        fp._p.append(_build_field_simple_xml("PAGE", th.font_primary, th.color_muted, 8.5, "1"))

        r_sep = fp.add_run(" / ")
        apply_run_font(r_sep, th.font_primary, 8.5, color_rgb=muted_rgb)

        fp._p.append(_build_field_simple_xml("NUMPAGES", th.font_primary, th.color_muted, 8.5, "1"))


# ---------------------------------------------------------------------------
# 5. High-Impact Callout Cards (NOTE, TIP, WARNING, IMPORTANT)
# ---------------------------------------------------------------------------

CALLOUT_SPECS: Dict[str, Dict[str, str]] = {
    "NOTE": {"border": "0284C7", "fill": "F0F9FF", "icon": "", "label": "LƯU Ý / GHI CHÚ"},
    "INFO": {"border": "0284C7", "fill": "F0F9FF", "icon": "", "label": "THÔNG TIN"},
    "TIP": {"border": "16A34A", "fill": "F0FDF4", "icon": "💡", "label": "MẸO HỮU ÍCH"},
    "WARNING": {"border": "D97706", "fill": "FFFBEB", "icon": "⚠", "label": "CẢNH BÁO"},
    "IMPORTANT": {"border": "DC2626", "fill": "FEF2F2", "icon": "🛑", "label": "QUAN TRỌNG"},
    "CAUTION": {"border": "DC2626", "fill": "FEF2F2", "icon": "🛑", "label": "CHÚ Ý NGUY HIỂM"},
}


def render_inline_markdown_runs(
    paragraph: Any,
    text: str,
    font_name: str = "Calibri",
    font_size_pt: float = 9.5,
    color_rgb: Optional[RGBColor] = None,
    font_code: str = "Consolas",
) -> None:
    """
    Renders inline markdown (bold **...**, italic *...*, code `...`) into docx runs.
    Eliminates raw markdown artifacts from callouts, table cells, and cards.
    """
    if not text:
        return

    # Split by inline code blocks `...` first
    code_parts = re.split(r"(`[^`]+`)", text)
    for c_part in code_parts:
        if not c_part:
            continue
        if c_part.startswith("`") and c_part.endswith("`") and len(c_part) >= 2:
            r = paragraph.add_run(c_part[1:-1])
            apply_run_font(r, font_code, font_size_pt, color_rgb=color_rgb)
            continue

        # Split by bold **...** and italic *...*
        tokens = re.split(r"(\*\*.*?\*\*|\*[^*\n]+?\*)", c_part)
        for tok in tokens:
            if not tok:
                continue
            if tok.startswith("**") and tok.endswith("**") and len(tok) >= 4:
                r = paragraph.add_run(tok[2:-2])
                apply_run_font(r, font_name, font_size_pt, bold=True, color_rgb=color_rgb)
            elif tok.startswith("*") and tok.endswith("*") and len(tok) >= 2:
                r = paragraph.add_run(tok[1:-1])
                apply_run_font(r, font_name, font_size_pt, italic=True, color_rgb=color_rgb)
            else:
                r = paragraph.add_run(tok)
                apply_run_font(r, font_name, font_size_pt, color_rgb=color_rgb)


def build_callout_box(
    doc: DocumentType,
    callout_type: str,
    content: Union[str, List[str]],
    title: Optional[str] = None,
    theme: Optional[DocxTheme] = None,
    render_fn: Optional[Any] = None,
) -> Any:
    """
    Renders an eye-catching callout card with a colored accent border and soft pastel fill.
    Supports inline Markdown formatting (bold, italic, code) in content lines.
    """
    th = theme or THEME_MODERN_TECH
    c_type = callout_type.strip().upper().replace("[!", "").replace("]", "").strip()
    spec = CALLOUT_SPECS.get(c_type, CALLOUT_SPECS["NOTE"])

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    trPr_box = tbl.rows[0]._tr.get_or_add_trPr()
    if trPr_box.find(qn("w:tblHeader")) is None:
        trPr_box.append(parse_xml(f'<w:tblHeader {NS_W}/>'))
    if trPr_box.find(qn("w:cantSplit")) is None:
        trPr_box.append(parse_xml(f'<w:cantSplit {NS_W}/>'))

    try:
        sec0 = doc.sections[0]
        usable_emu = int(sec0.page_width) - int(sec0.left_margin) - int(sec0.right_margin)
        box_width = min(Inches(6.5), usable_emu) if usable_emu > 0 else Mm(160)
    except Exception:
        box_width = Mm(160)

    cell = tbl.cell(0, 0)
    cell.width = box_width

    callout_borders_xml = (
        f'<w:tcBorders {NS_W}>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{spec["border"]}"/>'
        f'  <w:top w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:bottom w:val="none"/>'
        f'</w:tcBorders>'
    )
    set_cell_properties_clean(
        cell._tc,
        borders_xml=callout_borders_xml,
        fill_hex=spec["fill"],
        margins_dxa=(160, 160, 240, 240),
    )

    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(3)
    p0.paragraph_format.space_after = Pt(2)
    p0.paragraph_format.first_line_indent = Pt(0)
    header_label = title or spec["label"]
    icon_val = spec.get("icon", "").strip()
    if icon_val:
        hdr_text = f"{icon_val}  {header_label}"
    elif header_label.startswith("[") and header_label.endswith("]"):
        hdr_text = header_label
    else:
        hdr_text = f"[{header_label}]"
    r_hdr = p0.add_run(hdr_text)
    apply_run_font(r_hdr, th.font_heading, 9.5, bold=True, color_rgb=th.hex_to_rgb(spec["border"]))

    lines = [content] if isinstance(content, str) else content
    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.first_line_indent = Pt(0)

        if render_fn is not None:
            render_fn(p, stripped)
        else:
            render_inline_markdown_runs(
                p,
                stripped,
                font_name=th.font_primary,
                font_size_pt=9.5,
                color_rgb=th.hex_to_rgb(th.color_body),
                font_code=th.font_code,
            )

    # Empty paragraph spacer after table
    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_after = Pt(6)
    return tbl


# ---------------------------------------------------------------------------
# 6. Fenced Code Block Card Generator
# ---------------------------------------------------------------------------

def build_code_card(
    doc: DocumentType,
    code_text: str = "",
    language: str = "",
    theme: Optional[DocxTheme] = None,
    code: Optional[str] = None,
    lang: Optional[str] = None,
) -> Any:
    """
    Renders code in a stylized single-cell card with subtle background,
    language badge pill, and Consolas typography.
    """
    th = theme or THEME_MODERN_TECH
    actual_code = code if code is not None else code_text
    actual_lang = lang if lang is not None else language

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    trPr_box = tbl.rows[0]._tr.get_or_add_trPr()
    if trPr_box.find(qn("w:tblHeader")) is None:
        trPr_box.append(parse_xml(f'<w:tblHeader {NS_W}/>'))
    if trPr_box.find(qn("w:cantSplit")) is None:
        trPr_box.append(parse_xml(f'<w:cantSplit {NS_W}/>'))

    try:
        sec0 = doc.sections[0]
        usable_emu = int(sec0.page_width) - int(sec0.left_margin) - int(sec0.right_margin)
        box_width = min(Inches(6.5), usable_emu) if usable_emu > 0 else Mm(160)
    except Exception:
        box_width = Mm(160)

    cell = tbl.cell(0, 0)
    cell.width = box_width

    set_cell_properties_clean(
        cell._tc,
        border_color=th.table_border_color,
        border_sz="6",
        fill_hex="F8FAFC",
        margins_dxa=(160, 160, 220, 220),
    )

    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(2)
    p0.paragraph_format.space_after = Pt(4)
    p0.paragraph_format.first_line_indent = Pt(0)

    # Language badge pill
    lang_tag = actual_lang.strip().upper() if actual_lang else "CODE"
    r_lang = p0.add_run(f"[{lang_tag}]")
    apply_run_font(r_lang, th.font_code, 8.0, bold=True, color_rgb=th.hex_to_rgb(th.color_accent))

    # Code lines
    for line in actual_code.splitlines():
        p_code = cell.add_paragraph()
        p_code.paragraph_format.space_before = Pt(0)
        p_code.paragraph_format.space_after = Pt(1)
        p_code.paragraph_format.line_spacing = 1.05
        p_code.paragraph_format.first_line_indent = Pt(0)
        r_c = p_code.add_run(line if line else " ")
        apply_run_font(r_c, th.font_code, 9.0, color_rgb=th.hex_to_rgb(th.color_primary))

    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_after = Pt(6)
    return tbl


# ---------------------------------------------------------------------------
# 7. Modern Clean Studio Table Engine
# ---------------------------------------------------------------------------

_NUMBER_REGEX = re.compile(r"^[-+]?[\d.,]+%?$")
_ID_REGEX = re.compile(r"^(#?\d+|[A-Z]{2,}-\d+|\d{1,2}/\d{1,2}/\d{2,4})$", re.IGNORECASE)


def detect_column_alignment(values: List[str]) -> WD_ALIGN_PARAGRAPH:
    """
    Intelligently detects whether a column should be centered, right-aligned, or left-aligned:
    - Pure numbers, percentages, currencies -> RIGHT
    - Short IDs, STT, dates -> CENTER
    - Text sentences -> LEFT
    """
    non_empty = [v.strip() for v in values if v and v.strip()]
    if not non_empty:
        return WD_ALIGN_PARAGRAPH.LEFT

    num_count = sum(1 for v in non_empty if _NUMBER_REGEX.match(v) and len(v) <= 15)
    id_count = sum(1 for v in non_empty if _ID_REGEX.match(v) and len(v) <= 12)

    total = len(non_empty)
    if num_count / total >= 0.7:
        return WD_ALIGN_PARAGRAPH.RIGHT
    if id_count / total >= 0.7:
        return WD_ALIGN_PARAGRAPH.CENTER
    return WD_ALIGN_PARAGRAPH.LEFT


def format_table_modern_clean(
    table: Any,
    theme: Optional[DocxTheme] = None,
    col_alignments: Optional[List[WD_ALIGN_PARAGRAPH]] = None,
) -> None:
    """
    Applies the Modern Clean Studio styling to any OpenXML table:
    - cantSplit on all rows, tblHeader on row 0.
    - Ultra-thin borders (#E2E8F0) with ECMA-376 valid <w:tcPr> order.
    - Roomy cell padding (6pt top/bottom, 8pt left/right).
    - Theme header fill (#0F172A) with white bold text.
    - Zebra striping on alternating data rows (#F8FAFC).
    - Preserves inline monospace/symbol runs inside data cells.
    """
    th = theme or THEME_MODERN_TECH
    rows = table.rows
    if not rows:
        return

    # Compute alignments if not explicitly passed
    if col_alignments is None and len(rows) > 1:
        num_cols = len(rows[0].cells)
        col_alignments = []
        for c_idx in range(num_cols):
            col_vals = [r.cells[c_idx].text for r in rows[1:] if c_idx < len(r.cells)]
            col_alignments.append(detect_column_alignment(col_vals))

    pad_v_dxa = int(th.table_pad_top_pt * 20)
    pad_h_dxa = int(th.table_pad_left_pt * 20)
    header_txt_rgb = th.hex_to_rgb(th.table_header_text)
    body_txt_rgb = th.hex_to_rgb(th.color_body)

    for r_idx, row in enumerate(rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(parse_xml(f'<w:cantSplit {NS_W}/>'))
        if r_idx == 0 and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(parse_xml(f'<w:tblHeader {NS_W}/>'))

        is_header = (r_idx == 0)
        row_fill = th.table_header_fill if is_header else (th.table_zebra_fill if r_idx % 2 == 1 else "FFFFFF")

        for c_idx, cell in enumerate(row.cells):
            set_cell_properties_clean(
                cell._tc,
                border_color=th.table_border_color,
                border_sz="4",
                fill_hex=row_fill,
                margins_dxa=(pad_v_dxa, pad_v_dxa, pad_h_dxa, pad_h_dxa),
                valign="center",
            )

            # Apply paragraph alignment and font colors without destroying inline code/symbol runs
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(1.5)
                p.paragraph_format.space_after = Pt(1.5)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.first_line_indent = Pt(0)

                if is_header:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for r in p.runs:
                        apply_run_font(r, th.font_heading, 9.5, bold=True, color_rgb=header_txt_rgb)
                else:
                    if col_alignments and c_idx < len(col_alignments):
                        p.alignment = col_alignments[c_idx]
                    for r in p.runs:
                        cur_name = (r.font.name or "").strip().lower()
                        target_color = None if r.font.color.rgb else body_txt_rgb
                        if cur_name in CODE_FONT_NAMES or cur_name in SYMBOL_FONT_NAMES:
                            apply_run_font(r, r.font.name or th.font_code, 9.0, color_rgb=target_color)
                        else:
                            apply_run_font(r, th.font_primary, 9.0, color_rgb=target_color)


# ---------------------------------------------------------------------------
# 8. Template Token Formatters (Date, Currency, Number)
# ---------------------------------------------------------------------------

def _read_vn_three_digits(num: int, read_zero_hundreds: bool) -> str:
    """Read a 0..999 block into standard Vietnamese words."""
    digits = ("không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín")
    hundreds = num // 100
    tens = (num % 100) // 10
    units = num % 10
    parts: List[str] = []

    if hundreds > 0 or read_zero_hundreds:
        parts.append(f"{digits[hundreds]} trăm")
        if tens == 0 and units > 0:
            parts.append("lẻ")

    if tens == 1:
        parts.append("mười")
    elif tens > 1:
        parts.append(f"{digits[tens]} mươi")

    if units > 0:
        if units == 1 and tens >= 2:
            parts.append("mốt")
        elif units == 5 and tens >= 1:
            parts.append("lăm")
        else:
            parts.append(digits[units])

    return " ".join(parts)


def _parse_vn_number(val: Any) -> Optional[float]:
    """Parse standard, VN thousands-dot (15.000.000), and VN comma-decimal (1.500.000,50) numbers."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = re.sub(r"[^\d\-,.]", "", str(val).strip())
    if not cleaned or cleaned in {"-", ".", ","}:
        return None
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "." in cleaned:
        if re.fullmatch(r"-?\d{1,3}(?:\.\d{3})+", cleaned):
            cleaned = cleaned.replace(".", "")
    elif "," in cleaned:
        if re.fullmatch(r"-?\d{1,3}(?:,\d{3})+", cleaned):
            cleaned = cleaned.replace(",", "")
        else:
            cleaned = cleaned.replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return None


def number_to_vietnamese_words(
    val: Any,
    currency_unit: str = "đồng",
    capitalize: bool = True,
) -> str:
    """Convert numeric or formatted money value into standard Vietnamese words."""
    if val is None or str(val).strip() == "":
        return ""
    parsed = _parse_vn_number(val)
    if parsed is None:
        return str(val)
    raw_num = round(parsed)

    is_negative = raw_num < 0
    n = abs(raw_num)
    if n == 0:
        text = "không"
    else:
        scales = ("", "nghìn", "triệu", "tỷ", "nghìn tỷ", "triệu tỷ")
        groups: List[int] = []
        while n > 0:
            groups.append(n % 1000)
            n //= 1000
        groups.reverse()
        total_groups = len(groups)
        word_parts: List[str] = []
        for idx, blk in enumerate(groups):
            if blk == 0:
                continue
            scale_idx = total_groups - 1 - idx
            scale = scales[scale_idx] if scale_idx < len(scales) else ""
            blk_text = _read_vn_three_digits(blk, read_zero_hundreds=(idx > 0))
            word_parts.append(f"{blk_text} {scale}".strip())
        text = " ".join(word_parts).strip()

    if is_negative:
        text = f"âm {text}"
    if currency_unit:
        text = f"{text} {currency_unit}".strip()
    if capitalize and text:
        text = text[0].upper() + text[1:]
    return text


def format_token_value(val: Any, spec: str = "") -> str:
    """
    Formats token value dynamically based on spec:
    - {{DATE:dd/MM/yyyy}} or {{DATE:date_vn}}
    - {{NUM:#,##0}} or {{CURRENCY:VND}}
    - {{AMOUNT:vn_words}} / {{AMOUNT:bang_chu}} / {{NUM:words_plain}}
    - {{NAME:upper}} / {{NAME:lower}} / {{NAME:title}}
    """
    if val is None:
        return ""

    if not spec:
        return str(val)

    clean_spec = spec.strip().lower()

    if clean_spec in {"upper", "uppercase"}:
        return str(val).upper()
    if clean_spec in {"lower", "lowercase"}:
        return str(val).lower()
    if clean_spec in {"title", "titlecase"}:
        return str(val).title()

    if clean_spec in {"vn_words", "bang_chu", "chu_vnd", "vnd_words"}:
        return number_to_vietnamese_words(val, currency_unit="đồng", capitalize=True)
    if clean_spec in {"words_plain", "num_words", "chu_so"}:
        return number_to_vietnamese_words(val, currency_unit="", capitalize=True)

    # Date formatting (supports ISO and dd/mm/yyyy)
    if clean_spec.startswith("date"):
        try:
            if isinstance(val, (datetime.date, datetime.datetime)):
                d_obj = val
            else:
                s_val = str(val).strip()
                m_vn = re.fullmatch(r"(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})", s_val)
                if m_vn:
                    d_obj = datetime.date(int(m_vn.group(3)), int(m_vn.group(2)), int(m_vn.group(1)))
                else:
                    d_obj = datetime.datetime.fromisoformat(s_val)
            if "vn" in clean_spec:
                return f"{d_obj.strftime('%d')} tháng {d_obj.strftime('%m')} năm {d_obj.strftime('%Y')}"
            return d_obj.strftime("%d/%m/%Y")
        except Exception:
            return str(val)

    # Currency formatting
    if "vnd" in clean_spec or "currency" in clean_spec or "money" in clean_spec:
        num = _parse_vn_number(val)
        return f"{num:,.0f} ₫".replace(",", ".") if num is not None else str(val)
    if "usd" in clean_spec:
        num = _parse_vn_number(val)
        return f"${num:,.2f}" if num is not None else str(val)

    # Number formatting
    if clean_spec == "int" or clean_spec.startswith("int"):
        num = _parse_vn_number(val)
        return f"{round(num):,}" if num is not None else str(val)

    if clean_spec.startswith("num") or "#" in clean_spec:
        num = _parse_vn_number(val)
        if num is None:
            return str(val)
        return f"{num:,.2f}" if (num % 1 != 0) else f"{num:,.0f}"

    return str(val)
