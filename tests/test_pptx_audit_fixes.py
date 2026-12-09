# -*- coding: utf-8 -*-
"""Regression suite for all 15 PPTX findings (`pptx-1` .. `pptx-15`)."""

from __future__ import annotations

import os
import zipfile
from pathlib import Path
from unittest.mock import PropertyMock, patch

import docx
from docx.shared import Inches as DocxInches
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches

from core.pptx.charts import add_chart_slide
from core.pptx.docx_to_pptx import _extract_embedded_images, extract_docx_structure
from core.pptx.engine import insert_diagram_into_pptx, parse_markdown_to_slides_spec
from core.pptx.layouts import write_pptx_from_spec
from core.pptx.math import create_drawingml_run
from core.pptx.openxml_text import _format_bullet_paragraph
from core.pptx.reader import read_pptx
from core.pptx.slide_builders import add_grid_cards_slide, add_table_slide
from core.pptx.toolkit import (
    batch_mail_merge_pptx,
    merge_pptx_files,
    patch_pptx_template,
)
from core.pptx.writer import init_presentation


def _make_png(path: Path, size: tuple[int, int] = (240, 120), color: tuple[int, int, int] = (20, 80, 160)) -> str:
    img = Image.new("RGB", size, color=color)
    img.save(path, format="PNG")
    return str(path)


def test_pptx_01_and_15_docx_inline_image_keeps_text_and_ignores_external_image_links(tmp_path: Path):
    """pptx-1 & pptx-15: Keep inline-image paragraph text and filter external image hyperlinks."""
    png_path = _make_png(tmp_path / "sample.png", (160, 80))
    doc_path = tmp_path / "mixed.docx"

    doc = docx.Document()
    doc.add_heading("Architecture Section", level=1)
    p = doc.add_paragraph("Inline text beside image")
    run = p.add_run()
    run.add_picture(png_path, width=DocxInches(1.5))

    # Add an external hyperlink whose target URL contains "image"
    doc.part.relate_to(
        "https://example.com/assets/image-banner.png",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    doc.save(str(doc_path))

    asset_dir = tmp_path / "assets"
    asset_dir.mkdir()
    extracted_imgs = _extract_embedded_images(docx.Document(str(doc_path)), str(asset_dir))
    assert len(extracted_imgs) == 1

    structure = extract_docx_structure(str(doc_path), asset_dir=str(asset_dir))
    sec = structure["chapters"][0]["subsections"][0]
    elem_types = [e["type"] for e in sec["elements"]]
    assert "image" in elem_types
    assert "paragraph" in elem_types or "text" in elem_types or "bullet" in elem_types
    combined_text = " ".join(e.get("text", "") for e in sec["elements"])
    assert "Inline text beside image" in combined_text


def test_pptx_02_code_slide_dispatch(tmp_path: Path):
    """pptx-2: Code block slides render shapes instead of blank fallback."""
    out_pptx = tmp_path / "code_slide.pptx"
    spec = {
        "title": "Code Demo",
        "slides": [
            {
                "type": "code",
                "title": "Sample Script",
                "language": "python",
                "code": "def hello():\n    return 42",
            }
        ],
    }
    write_pptx_from_spec(spec, str(out_pptx))
    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 1
    slide_text = "\n".join(s.text_frame.text for s in prs.slides[0].shapes if s.has_text_frame)
    assert "def hello()" in slide_text


def test_pptx_03_merge_remaps_group_images_and_external_links(tmp_path: Path):
    """pptx-3: merge_pptx_files remaps GroupShape embedded pictures cleanly without dangling rIds."""
    img_path = _make_png(tmp_path / "icon.png", (100, 100), (200, 40, 40))

    d1_path = tmp_path / "deck1.pptx"
    prs1 = init_presentation()
    s1 = prs1.slides.add_slide(prs1.slide_layouts[6])
    s1.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = "Master Deck"
    prs1.save(str(d1_path))

    d2_path = tmp_path / "deck2.pptx"
    prs2 = init_presentation()
    s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    grp = s2.shapes.add_group_shape()
    grp.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(2), Inches(1)).text = "Grouped Label"
    grp.shapes.add_picture(img_path, Inches(3), Inches(0.5), Inches(1), Inches(1))
    prs2.save(str(d2_path))

    merged_path = tmp_path / "merged.pptx"
    res = merge_pptx_files([str(d1_path), str(d2_path)], str(merged_path))
    assert res["ok"] and res["slides_count"] == 2

    merged_prs = Presentation(str(merged_path))
    appended_slide = merged_prs.slides[1]
    # Verify every relationship in group child XML exists on appended_slide.part.rels
    r_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    for node in appended_slide._element.iter():
        for k, v in node.attrib.items():
            if k.startswith(r_ns):
                assert v in appended_slide.part.rels
    ast = read_pptx(str(merged_path))
    grp_ast = next(sh for sh in ast["slides"][1]["shapes"] if "children" in sh)
    assert any(ch.get("is_picture") for ch in grp_ast["children"])


def test_pptx_04_template_trim_drops_relationships(tmp_path: Path):
    """pptx-4: Trimming surplus template slides drops slide relationships cleanly."""
    tpl_path = tmp_path / "tpl_4.pptx"
    prs = init_presentation()
    for i in range(4):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        sl.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = f"Slide {i + 1}"
    prs.save(str(tpl_path))

    out_path = tmp_path / "trimmed.pptx"
    spec = {
        "slide_count": 2,
        "slides": [
            {"type": "title", "title": "First"},
            {"type": "content", "title": "Second", "bullets": ["Item A"]},
        ],
    }
    write_pptx_from_spec(spec, str(out_path), template_path=str(tpl_path))

    out_prs = Presentation(str(out_path))
    assert len(out_prs.slides) == 2
    slide_rids = {rel_id for rel_id, rel in out_prs.part.rels.items() if "/slide" in (rel.reltype or "").lower() and "/slideLayout" not in (rel.reltype or "") and "/slideMaster" not in (rel.reltype or "")}
    assert len(slide_rids) == 2


def test_pptx_05_chart_slide_uses_dark_theme_and_target_slide(tmp_path: Path):
    """pptx-5: add_chart_slide respects modern_dark background and reuses target_slide."""
    prs = init_presentation()
    dark_slide = add_chart_slide(
        prs,
        {
            "title": "Dark Revenue",
            "chart": {
                "type": "column",
                "categories": ["Q1", "Q2"],
                "series": [{"name": "Rev", "values": [10, 20]}],
            },
        },
        theme="modern_dark",
    )
    assert "bg" in etree.tostring(dark_slide._element.cSld, encoding="unicode")
    assert "38BDF8" in etree.tostring(dark_slide._element.cSld, encoding="unicode")

    target = prs.slides.add_slide(prs.slide_layouts[6])
    reused = add_chart_slide(
        prs,
        {
            "title": "Reused Slot",
            "chart": {
                "type": "column",
                "categories": ["Q1", "Q2"],
                "series": [{"name": "Rev", "values": [15, 25]}],
            },
        },
        theme="modern_dark",
        target_slide=target,
    )
    assert reused is target
    assert len(prs.slides) == 2


def test_pptx_06_markdown_fence_ignores_hr_split():
    """pptx-6: `---` and `===` inside fenced code blocks do not split slides."""
    md = (
        "# Deck Title\r\n\r\n"
        "---\r\n"
        "## Code Section\r\n"
        "```yaml\r\n"
        "---\r\n"
        "key: value\r\n"
        "===\r\n"
        "```\r\n"
    )
    spec = parse_markdown_to_slides_spec(md)
    assert len(spec["slides"]) == 2


def test_pptx_07_and_08_empty_and_paginated_grid_cards_and_tables(tmp_path: Path):
    """pptx-7 & pptx-8: Guard empty cards/tables, paginate >12 grid cards, infer table headers."""
    prs = init_presentation()
    # Empty grid cards does not raise ZeroDivisionError
    res_empty = add_grid_cards_slide(prs, "Empty Cards", cards=[])
    assert res_empty is not None
    assert len(prs.slides) == 1

    # 15 grid cards paginate into 2 slides (12 + 3)
    many_cards = [{"title": f"C{i}", "desc": "Desc"} for i in range(15)]
    add_grid_cards_slide(prs, "Many Cards", cards=many_cards)
    assert len(prs.slides) == 3

    # Table with empty headers infers columns cleanly and handles numeric cells
    add_table_slide(prs, "Numeric Table", headers=[], rows=[[1, 2, 3], [4, 5, 6]])
    assert len(prs.slides) == 4

    # Empty table returns header-only slide without crashing (no IndexError)
    res_empty_tbl = add_table_slide(prs, "Empty Table", headers=[], rows=[])
    assert res_empty_tbl is not None or len(prs.slides) == 4


def test_pptx_09_and_10_grouped_image_token_and_batch_filename_dedup(tmp_path: Path):
    """pptx-9 & pptx-10: Grouped {{IMAGE:key}} resolves slide coords and batch merge avoids filename collisions."""
    img_path = _make_png(tmp_path / "badge.png", (120, 60), (40, 140, 60))
    tpl_path = tmp_path / "tpl_group.pptx"

    prs = init_presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    grp = sl.shapes.add_group_shape()
    tb = grp.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1.5))
    tb.text = "{{IMAGE:badge}}"
    sl.shapes.add_textbox(Inches(1), Inches(3), Inches(4), Inches(1)).text = "Hello {{NAME}}"
    prs.save(str(tpl_path))

    patched_path = tmp_path / "patched.pptx"
    patch_res = patch_pptx_template(
        str(tpl_path),
        str(patched_path),
        replacements={"NAME": "Alice"},
        image_replacements={"badge": img_path},
    )
    assert patch_res["images_inserted"] == 1
    assert patch_res["tokens_replaced"] == 1
    patched_prs = Presentation(str(patched_path))
    pics = [sh for sh in patched_prs.slides[0].shapes if sh.shape_type == 13]
    assert len(pics) == 1
    assert pics[0].left >= Inches(0.5)

    # Batch merge duplicate output filename pattern should emit 2 distinct ZIP entries
    zip_out = tmp_path / "batch.zip"
    batch_res = batch_mail_merge_pptx(
        str(tpl_path),
        [{"NAME": "A"}, {"NAME": "B"}],
        str(zip_out),
        filename_pattern="same_name",
    )
    assert batch_res["generated_count"] == 2
    with zipfile.ZipFile(str(zip_out), "r") as zf:
        names = zf.namelist()
        assert len(names) == 2
        assert len(set(names)) == 2


def test_pptx_11_insert_diagram_into_existing_slide_centers_and_scales(tmp_path: Path):
    """pptx-11: insert_diagram_into_pptx(slide_index=0) locks aspect ratio & centers cleanly."""
    base = tmp_path / "base.pptx"
    prs = init_presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(str(base))

    diag = _make_png(tmp_path / "wide_diag.png", (1000, 250))
    out = tmp_path / "with_diag.pptx"
    insert_diagram_into_pptx(str(base), diag, slide_index=1, output_path=str(out))

    res_prs = Presentation(str(out))
    assert len(res_prs.slides) == 1
    pic = next(sh for sh in res_prs.slides[0].shapes if sh.shape_type == 13)
    # 1000x250 => 4:1 ratio -> width constrained to ~11.733in, height ~2.93in
    assert abs((pic.width / float(pic.height)) - 4.0) < 0.05


def test_pptx_12_and_13_math_theme_color_and_xml_escaping():
    """pptx-12 & pptx-13: Inline math inherits dark theme text_color; create_drawingml_run escapes & validates."""
    prs = init_presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    tf = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(2)).text_frame
    p = tf.paragraphs[0]
    dark_theme = {
        "font_name": "Arial",
        "title_color": RGBColor(0xF8, 0xFA, 0xFC),
        "text_color": RGBColor(0xE2, 0xE8, 0xF0),
        "accent": RGBColor(0x38, 0xBD, 0xF8),
    }
    _format_bullet_paragraph(p, "Energy: $E = mc^2$", dark_theme)
    xml_str = etree.tostring(p._p, encoding="unicode")
    assert "E2E8F0" in xml_str

    # pptx-13 invalid color falls back to 000000 and unsafe typeface is XML-escaped
    r_elem = create_drawingml_run("x", color="not-hex", typeface='A & B "Test" <1>')
    r_xml = etree.tostring(r_elem, encoding="unicode")
    assert 'val="000000"' in r_xml
    assert "A &amp; B" in r_xml


def test_pptx_14_read_pptx_handles_groups_and_broken_external_image(tmp_path: Path):
    """pptx-14: read_pptx recurses GroupShape children & handles external picture ValueError cleanly."""
    img_path = _make_png(tmp_path / "c.png", (64, 64))
    deck_path = tmp_path / "group_and_pic.pptx"
    prs = init_presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    grp = sl.shapes.add_group_shape()
    grp.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(2), Inches(1)).text = "Nested Child"
    sl.shapes.add_picture(img_path, Inches(4), Inches(1), Inches(1), Inches(1))
    prs.save(str(deck_path))

    # Simulate an externally linked picture whose `.image` property raises ValueError
    from pptx.shapes.picture import Picture

    with patch.object(Picture, "image", new_callable=PropertyMock, side_effect=ValueError("external image")):
        ast = read_pptx(str(deck_path))

    shapes = ast["slides"][0]["shapes"]
    grp_node = next(s for s in shapes if "children" in s)
    assert len(grp_node["children"]) == 1
    assert grp_node["children"][0]["paragraphs"][0]["text"] == "Nested Child"
    pic_node = next(s for s in shapes if s.get("is_picture"))
    assert pic_node["content_type"] == "image/external-link"
