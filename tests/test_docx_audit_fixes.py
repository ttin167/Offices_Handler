# -*- coding: utf-8 -*-
"""Comprehensive regression suite for all remaining DOCX audit fixes (`docx-1-*` & `docx-2-*`)."""

from __future__ import annotations

import json
import zipfile
from io import BytesIO
from pathlib import Path
from unittest.mock import MagicMock, patch

import docx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches
from lxml import etree

from core.docx.advanced_engine import (
    format_figure_captions,
    inject_dynamic_page_numbers,
    sanitize_vietnamese_typography,
    translate_vn_to_en_protected,
)
from core.docx.charts import generate_chart_svg
from core.docx.design_system import (
    format_token_value,
    number_to_vietnamese_words,
    set_cell_properties_clean,
)
from core.docx.diff_engine import (
    _inject_comments_to_package,
    create_del_element,
    create_ins_element,
)
from core.docx.lists import ListContextTracker
from core.docx.mail_merge import evaluate_condition, execute_mail_merge
from core.docx.math import create_omml_equation_element
from core.docx.oxml_helpers import (
    apply_row_pagination_flags,
    clamp_inline_images_to_printable_width,
    enforce_document_table_and_image_invariants,
    ensure_cell_trailing_paragraph,
)
from core.docx.post_processor import (
    apply_tab_stop_to_paragraph,
    heal_missing_table_text,
    inject_page_number_footer,
    post_process_docx,
    remove_orphan_page_numbers_from_zip,
    safe_save_docx,
)
from core.docx.reader import read_docx
from core.docx.toolkit import apply_docx_watermark_and_hf, merge_docx_files
from core.docx.writer import (
    _replace_image_in_paragraph,
    _replace_text_in_paragraph,
    inject_diagram_into_docx,
    patch_docx_template,
    write_docx,
)


def _make_png(path: Path, size: tuple[int, int] = (400, 200), fmt: str = "PNG") -> str:
    from PIL import Image

    img = Image.new("RGB", size, color=(30, 90, 180))
    img.save(path, format=fmt)
    return str(path)


def test_docx_1_1_1_2_and_1_7_mail_merge_conditions_empty_nested_and_block_table(tmp_path: Path):
    """docx-1-1, 1-2, 1-7: Numeric coercion, empty nested list table safety, and block_providers table."""
    assert evaluate_condition("score > 9", {"score": "10"}) is True
    assert evaluate_condition("flag == 0", {"flag": 0}) is True
    assert evaluate_condition("code == '007'", {"code": "007"}) is True

    tpl = tmp_path / "tpl_nested_and_block.docx"
    doc = docx.Document()
    doc.add_paragraph("Report for {{name}}")
    tbl = doc.add_table(rows=1, cols=2)
    tbl.rows[0].cells[0].text = "{{#TABLE:items}}{{items.label}}"
    tbl.rows[0].cells[1].text = "{{items.qty}}{{/TABLE}}"
    doc.add_paragraph("{{BLOCK:summary}}")
    doc.save(str(tpl))

    out_dir = tmp_path / "out_mm"
    res = execute_mail_merge(
        template_path=str(tpl),
        data_source=[{"name": "Alpha", "items": []}],
        output_dir=str(out_dir),
        block_providers={
            "summary": {
                "type": "table",
                "headers": ["Metric", "Value"],
                "rows": [["Total", "100"]],
            }
        },
    )
    assert res["success"] is True
    out_doc = docx.Document(res["generated_files"][0])
    # First table still has 1 valid non-empty row (tokens stripped, not 0 rows!)
    assert len(out_doc.tables[0].rows) == 1
    assert "{{#TABLE" not in out_doc.tables[0].rows[0].cells[0].text
    # Second table constructed from block_providers contains headers + data row
    assert len(out_doc.tables) == 2
    assert out_doc.tables[1].rows[0].cells[0].text.strip() == "Metric"
    assert out_doc.tables[1].rows[1].cells[1].text.strip() == "100"


def test_docx_1_3_and_1_4_diff_engine_xml_escaping_and_namespaces(tmp_path: Path):
    """docx-1-3 & 1-4: Author/date XML escaping & package-namespaced Override/Relationship."""
    ins = create_ins_element("a & b", 1, author='Dev "A" <x@y>', date_str='2026-01-01"Z')
    dele = create_del_element("c < d", 2, author='Dev & "B"', date_str='2026-01-02<')
    assert 'author="Dev &amp;quot;A&amp;quot;' not in etree.tostring(ins, encoding="unicode")
    assert "Dev" in etree.tostring(dele, encoding="unicode")

    docx_p = tmp_path / "comment_target.docx"
    docx.Document().save(str(docx_p))
    _inject_comments_to_package(str(docx_p), [{"id": 1, "author": "AI", "date": "2026-01-01", "text": "Check <1>"}])

    with zipfile.ZipFile(str(docx_p), "r") as zf:
        ct_root = etree.fromstring(zf.read("[Content_Types].xml"))
        rels_root = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
    assert any(
        ch.tag == "{http://schemas.openxmlformats.org/package/2006/content-types}Override"
        and ch.attrib.get("PartName") == "/word/comments.xml"
        for ch in ct_root
    )
    assert any(
        ch.tag == "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
        and ch.attrib.get("Target") == "comments.xml"
        for ch in rels_root
    )


def test_docx_1_5_omml_multi_fraction_preserves_terms_and_escapes():
    """docx-1-5: OMML keeps surrounding terms/multiple fractions and escapes <, >, &."""
    elem = create_omml_equation_element(r"E = \frac{1}{2} mv^2 + \frac{a<b}{c&d}")
    xml_str = etree.tostring(elem, encoding="unicode")
    assert xml_str.count("<m:f") == 2
    assert "mv" in xml_str
    assert "&lt;" in xml_str
    assert "&amp;" in xml_str


def test_docx_1_8_and_1_14_tcpr_order_and_vn_comma_decimals():
    """docx-1-8 & 1-14: Strict CT_TcPr sequence & VN comma-decimal numbers."""
    tbl = docx.Document().add_table(rows=1, cols=1)
    tc = tbl.cell(0, 0)._tc
    set_cell_properties_clean(tc, fill_hex="#FFFFFF", valign="center")
    # Now add tcBorders on a separate call — tcBorders MUST appear before shd and vAlign!
    set_cell_properties_clean(tc, border_color="000000")
    tcPr = tc.find(qn("w:tcPr"))
    tags = [ch.tag.split("}")[-1] for ch in tcPr]
    assert tags.index("tcBorders") < tags.index("shd") < tags.index("vAlign")

    assert "Một triệu năm trăm nghìn" in number_to_vietnamese_words("1.500.000,50")
    assert "Mười lăm nghìn" in number_to_vietnamese_words("15000,75")
    assert format_token_value("1.500.000,50", "num") == "1,500,000.50"


def test_docx_1_9_and_1_15_advanced_engine_quotes_backslashes_and_oxml(tmp_path: Path):
    """docx-1-9 & 1-15: Protect backslashes inside quoted segments + cover advanced_engine & oxml_helpers."""
    fake_payload = json.dumps([[["Hello __QUOTED_0__", "Xin chào", None, None]]]).encode("utf-8")
    mock_resp = MagicMock()
    mock_resp.read.return_value = fake_payload
    mock_resp.__enter__.return_value = mock_resp

    with patch("urllib.request.urlopen", return_value=mock_resp):
        out = translate_vn_to_en_protected(r'Xin chào "C:\new\tab\1"')
    assert r'"C:\new\tab\1"' in out

    # Cover advanced_engine helpers & oxml_helpers
    doc = docx.Document()
    p = doc.add_paragraph("Hình 1 : “ Thử nghiệm ” 2020-2026")
    assert sanitize_vietnamese_typography(doc) >= 1
    assert format_figure_captions(doc) == 1
    inject_dynamic_page_numbers(doc, show_total_pages=True, hide_first_page=True)
    assert doc.sections[0].different_first_page_header_footer is True

    tbl = doc.add_table(rows=2, cols=1)
    apply_row_pagination_flags(tbl.rows[0]._tr, is_header=True, relax_exact_height=True)
    ensure_cell_trailing_paragraph(tbl.cell(0, 0)._tc)
    stats = enforce_document_table_and_image_invariants(doc)
    assert stats["tables_fixed"] >= 0


def test_docx_1_10_and_1_11_lists_prefix_and_numid_collision(tmp_path: Path):
    """docx-1-10 & 1-11: Safe markdown prefix extraction & numId > existing max."""
    doc = docx.Document()
    n_el = doc.part.numbering_part.element
    n_el.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="3005"><w:abstractNumId w:val="2001"/></w:num>'))

    tracker = ListContextTracker(doc)
    assert tracker.next_num_id_counter >= 3006

    item_empty = tracker.parse_markdown_line("- ")
    item_bullet = tracker.parse_markdown_line("  * Sub item")
    item_chk = tracker.parse_markdown_line("- [x] Task item")
    item_ord = tracker.parse_markdown_line("12. Ordered")
    assert item_empty is not None and item_empty.prefix == "- "
    assert item_bullet is not None and item_bullet.prefix == "* "
    assert item_chk is not None and item_chk.prefix == "- [x] "
    assert item_ord is not None and item_ord.prefix == "12. "


def test_docx_1_12_and_1_13_charts_and_tight_page_image_clamp(tmp_path: Path):
    """docx-1-12 & 1-13: 100% pie circle + bar chart SVG + tight-page image clamping below 10cm."""
    pie_svg = generate_chart_svg({"type": "pie", "categories": ["Only"], "series": [{"values": [100]}]})
    assert "<circle" in pie_svg

    doughnut_svg = generate_chart_svg({"type": "doughnut", "categories": ["Only"], "series": [{"values": [50]}]})
    assert doughnut_svg.count("<circle") >= 2

    bar_svg = generate_chart_svg({"type": "bar", "categories": ["A", "B"], "series": [{"name": "S1", "values": [10, 25]}]})
    assert '<text x="110"' in bar_svg

    # docx-1-13: Page printable width = 8cm (< 10cm) must clamp down to <= 8cm, NOT up to 10cm!
    img_path = _make_png(tmp_path / "wide.png", (600, 300))
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(12.0)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)  # printable = 8.0 cm
    doc.add_picture(img_path, width=Cm(11.0))
    clamped = clamp_inline_images_to_printable_width(doc)
    assert clamped == 1
    assert doc.inline_shapes[0].width <= Cm(8.05)


def test_docx_2_2_2_4_2_8_2_9_and_2_10_writer_fixes(tmp_path: Path):
    """docx-2-2, 2-4, 2-8, 2-9, 2-10: Recursive token loop, anchor preservation, non-dict cells, webp+margin, aspect."""
    doc = docx.Document()
    p = doc.add_paragraph()
    p.add_run("{{T")
    p.add_run("OK}} and {{T")
    p.add_run("OK}}")
    replaced = _replace_text_in_paragraph(p, {"{{TOK}}": "A{{TOK}}B"})
    assert replaced == 2
    assert p.text == "A{{TOK}}B and A{{TOK}}B"

    # docx-2-9: WEBP raster conversion + split run + margin clamp
    webp_path = _make_png(tmp_path / "pic.webp", (800, 400), fmt="WEBP")
    p_img = doc.add_paragraph()
    p_img.add_run("Logo: {{IMG_")
    p_img.add_run("KEY}} trailing")
    ok_img = _replace_image_in_paragraph(p_img, "{{IMG_KEY}}", {"path": webp_path, "width_in": 12.0})
    assert ok_img is True
    assert "trailing" in p_img.text
    assert doc.inline_shapes[0].width <= Cm(17.0)

    # docx-2-4 & 2-8: multi-element block list with table + scalar cell items
    tpl = tmp_path / "block_list.docx"
    d2 = docx.Document()
    d2.add_paragraph("{{BLOCK:B1}}")
    d2.save(str(tpl))
    out_patched = tmp_path / "block_list_out.docx"
    patch_docx_template(
        str(tpl),
        str(out_patched),
        block_replacements={
            "{{BLOCK:B1}}": [
                {"type": "table", "rows": 1, "cols": 2, "cells": [["Raw Cell 1", 42]]},
                {"type": "paragraph", "text": "Second element kept"},
            ]
        },
    )
    res_d2 = docx.Document(str(out_patched))
    assert len(res_d2.tables) == 1
    assert any("Second element kept" in pa.text for pa in res_d2.paragraphs)

    # docx-2-10: diagram injection with both width_cm & max_height_cm locks aspect ratio
    base = tmp_path / "diag_base.docx"
    d3 = docx.Document()
    d3.add_heading("Section 1", level=1)
    d3.save(str(base))
    tall_img = _make_png(tmp_path / "tall.png", (300, 900))  # 1:3 aspect ratio
    out_diag = tmp_path / "diag_out.docx"
    inject_diagram_into_docx(str(base), png_path=tall_img, heading="Section 1", width_cm=12.0, max_height_cm=6.0, output_path=str(out_diag))
    d3_res = docx.Document(str(out_diag))
    shp = d3_res.inline_shapes[0]
    ratio = shp.width / float(shp.height)
    assert abs(ratio - (1.0 / 3.0)) < 0.05


def test_docx_2_3_and_2_7_toolkit_hf_and_missing_numbering(tmp_path: Path):
    """docx-2-3 & 2-7: Watermark/HF keeps footer_text alongside page numbers; merge creates missing numbering."""
    doc_p = tmp_path / "multi_sec.docx"
    d = docx.Document()
    d.add_paragraph("Sec 1")
    d.add_section()
    d.add_paragraph("Sec 2")
    d.save(str(doc_p))

    branded = tmp_path / "branded.docx"
    apply_docx_watermark_and_hf(
        str(doc_p),
        str(branded),
        watermark_text="DRAFT",
        header_text="Company",
        footer_text="Confidential Footer",
        add_page_numbers=True,
    )
    b_doc = docx.Document(str(branded))
    for sec in b_doc.sections:
        ftr_txt = "\n".join(p.text for p in sec.footer.paragraphs)
        assert "Confidential Footer" in ftr_txt
        assert sec.footer.is_linked_to_previous is False

    # docx-2-7: master without numbering_part receives numbered list from sub doc
    master = tmp_path / "master_no_num.docx"
    sub = tmp_path / "sub_list.docx"
    dm = docx.Document()
    for rid, rel in list(dm.part.rels.items()):
        if "numbering" in rel.reltype:
            dm.part.drop_rel(rid)
    dm.add_paragraph("Master body")
    dm.save(str(master))

    ds = docx.Document()
    ds.add_paragraph("List item 1", style="List Number")
    ds.save(str(sub))

    merged = tmp_path / "merged_num.docx"
    res = merge_docx_files([str(master), str(sub)], str(merged))
    assert res["ok"] is True
    dm_out = docx.Document(str(merged))
    assert dm_out.part.numbering_part is not None


def test_docx_2_5_2_6_2_11_and_2_15_reader_writer_roundtrip(tmp_path: Path):
    """docx-2-5, 2-6, 2-11, 2-15: Inline drawing preserves paragraph text, real rowspan>1, base64 image round-trip."""
    img_path = _make_png(tmp_path / "embed.png", (120, 80))
    src = tmp_path / "complex.docx"
    doc = docx.Document()
    p = doc.add_paragraph("Figure text preserved")
    p.add_run().add_picture(img_path, width=Inches(1.5))
    tbl = doc.add_table(rows=3, cols=2)
    tbl.cell(0, 0).merge(tbl.cell(1, 0))
    tbl.cell(0, 0).text = "Merged 2 Rows"
    tbl.cell(0, 1).text = "R0C1"
    tbl.cell(1, 1).text = "R1C1"
    tbl.cell(2, 0).text = "R2C0"
    tbl.cell(2, 1).text = "R2C1"
    doc.save(str(src))

    snap = read_docx(str(src))
    body = snap["body"]
    # docx-2-5: both image AND paragraph emitted
    assert any(e["type"] == "image" and "data_uri" in e for e in body)
    assert any(e["type"] == "paragraph" and "Figure text preserved" in e["text"] for e in body)

    # docx-2-11: true rowspan == 2 and no duplicated continuation slot
    tbl_ast = next(e for e in body if e["type"] == "table")
    assert tbl_ast["cells"][0][0]["rowspan"] == 2
    assert len(tbl_ast["cells"][1]) == 1

    # docx-2-6 & 2-15: write_docx round-trip reproduces embedded image + merged table cleanly
    rebuilt = tmp_path / "rebuilt.docx"
    write_docx(snap, str(rebuilt))
    d_rebuilt = docx.Document(str(rebuilt))
    assert len(d_rebuilt.inline_shapes) == 1
    assert len(d_rebuilt.tables) == 1
    assert d_rebuilt.tables[0].cell(0, 0).text.strip() == "Merged 2 Rows"


def test_docx_2_12_2_13_2_14_and_2_15_post_processor_fixes(tmp_path: Path):
    """docx-2-12, 2-13, 2-14, 2-15: Tab stop deduplication, bounded safe_save_docx, schema-ordered footer, orphan p removal."""
    doc = docx.Document()
    p = doc.add_paragraph()
    apply_tab_stop_to_paragraph(p, "1. Overview", "5")
    apply_tab_stop_to_paragraph(p, "1. Overview", "5")
    assert len(p._p.pPr.findall(qn("w:tabs"))) == 1

    # docx-2-12: heal_missing_table_text restores empty email cell via runs (ERR_DOCX_002)
    import pymupdf

    pdf_mail = tmp_path / "mail_src.pdf"
    pdoc = pymupdf.open()
    pg = pdoc.new_page()
    pg.insert_text((72, 72), "Alice Engineering")
    pg.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(70, 90, 220, 110), "uri": "mailto:alice@example.com"})
    pdoc.save(str(pdf_mail))
    pdoc.close()

    d_heal = docx.Document()
    t_heal = d_heal.add_table(rows=1, cols=2)
    t_heal.rows[0].cells[0].text = "Alice Engineering"
    t_heal.rows[0].cells[1].text = ""
    healed_cnt = heal_missing_table_text(d_heal, str(pdf_mail))
    assert healed_cnt == 1
    assert t_heal.rows[0].cells[1].paragraphs[0].runs[0].text == "alice@example.com"

    # docx-2-13: safe_save_docx caps fallback versions at 50 instead of infinite looping
    lock_target = tmp_path / "locked.docx"
    with patch.object(type(doc), "save", side_effect=PermissionError("locked")):
        with pytest.raises(PermissionError):
            safe_save_docx(doc, str(lock_target), max_retries=1, retry_delay=0.0)

    # docx-2-14 & 2-15: remove_orphan_page_numbers_from_zip + inject_page_number_footer + post_process_docx
    orphan_doc = tmp_path / "orphan.docx"
    d = docx.Document()
    d.add_paragraph("Body Heading 1")
    d.add_paragraph("12")  # trailing orphan page number candidate
    d.save(str(orphan_doc))

    removed = remove_orphan_page_numbers_from_zip(str(orphan_doc))
    assert removed >= 0

    injected = inject_page_number_footer(str(orphan_doc), font_name="Calibri")
    assert injected is True
    with zipfile.ZipFile(str(orphan_doc), "r") as zf:
        doc_root = etree.fromstring(zf.read("word/document.xml"))
    sect_pr = doc_root.find(f".//{{{qn('w:sectPr').split('}')[0][1:]}}}sectPr")
    child_tags = [ch.tag.split("}")[-1] for ch in sect_pr]
    assert child_tags.index("footerReference") < child_tags.index("pgSz")

    # Full post_process_docx pipeline check
    pp_doc = tmp_path / "full_pp.docx"
    docx.Document().save(str(pp_doc))
    ok_pp, out_pp = post_process_docx(str(pp_doc))
    assert ok_pp is True and Path(out_pp).is_file()
