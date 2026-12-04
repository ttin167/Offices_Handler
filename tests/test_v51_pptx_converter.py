# -*- coding: utf-8 -*-
"""Automated tests for v5.1.0 PowerPoint Toolkit & Extended Conversion Matrix."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path

import openpyxl
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from core.converter.engine import convert_universal
from core.pptx.toolkit import (
    batch_mail_merge_pptx,
    compress_pptx_images,
    extract_pptx_notes_and_text,
    inspect_pptx_tokens,
    merge_pptx_files,
    patch_pptx_template,
    split_pptx_slides,
)


def _create_template_pptx(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Báo cáo {{DonVi}}"
    tb = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(2))
    tb.text_frame.text = "Ngân sách: {{SoTien:vnd}} ({{SoTien:vn_words}})"
    slide.notes_slide.notes_text_frame.text = "Kịch bản thuyết trình cho {{DonVi}}"
    prs.save(str(path))


def test_pptx_inspect_patch_and_batch_merge(tmp_path: Path) -> None:
    tpl = tmp_path / "tpl.pptx"
    _create_template_pptx(tpl)

    insp = inspect_pptx_tokens(str(tpl))
    assert "DonVi" in insp["tokens"]
    assert "SoTien" in insp["tokens"]

    patched = tmp_path / "patched.pptx"
    res = patch_pptx_template(
        str(tpl),
        str(patched),
        replacements={"DonVi": "Phòng Tài Chính", "SoTien": 2500000},
    )
    assert res["ok"] is True
    assert res["tokens_replaced"] >= 3

    prs_out = Presentation(str(patched))
    texts = "\n".join(shp.text_frame.text for shp in prs_out.slides[0].shapes if shp.has_text_frame)
    assert "Phòng Tài Chính" in texts
    assert "hai triệu năm trăm nghìn đồng" in texts.lower()

    data_json = tmp_path / "records.json"
    data_json.write_text(
        json.dumps([{"DonVi": "Chi nhánh HN", "SoTien": 1000000}, {"DonVi": "Chi nhánh HCM", "SoTien": 2000000}], ensure_ascii=False),
        encoding="utf-8",
    )
    out_zip = tmp_path / "batch_slides.zip"
    r_batch = batch_mail_merge_pptx(str(tpl), str(data_json), str(out_zip))
    assert r_batch["generated_count"] == 2
    with zipfile.ZipFile(str(out_zip), "r") as zf:
        assert len(zf.namelist()) == 2


def test_pptx_compress_merge_split_and_notes(tmp_path: Path) -> None:
    # Create a noisy high-res photo so compression measurably reduces bytes
    big_img = tmp_path / "big.jpg"
    im = Image.effect_noise((2200, 1400), 64).convert("RGB")
    im.save(str(big_img), format="JPEG", quality=98)

    deck1 = tmp_path / "deck1.pptx"
    prs1 = Presentation()
    s1 = prs1.slides.add_slide(prs1.slide_layouts[5])
    s1.shapes.title.text = "Slide 1"
    s1.shapes.add_picture(str(big_img), Inches(1), Inches(1.5), width=Inches(6))
    s1.notes_slide.notes_text_frame.text = "Ghi chú Slide 1"
    s2 = prs1.slides.add_slide(prs1.slide_layouts[5])
    s2.shapes.title.text = "Slide 2"
    prs1.save(str(deck1))

    cmp_out = tmp_path / "deck1_cmp.pptx"
    r_cmp = compress_pptx_images(str(deck1), output_path=str(cmp_out), max_dimension=800, jpeg_quality=65)
    assert r_cmp["images_compressed"] == 1
    assert r_cmp["compressed_bytes"] < r_cmp["original_bytes"]

    deck2 = tmp_path / "deck2.pptx"
    prs2 = Presentation()
    s3 = prs2.slides.add_slide(prs2.slide_layouts[5])
    s3.shapes.title.text = "Slide 3"
    prs2.save(str(deck2))

    merged = tmp_path / "merged.pptx"
    r_m = merge_pptx_files([str(deck1), str(deck2)], str(merged))
    assert r_m["slides_count"] == 3

    split_out = tmp_path / "split.pptx"
    r_s = split_pptx_slides(str(merged), "1, 3", str(split_out))
    assert r_s["kept_slides"] == 2

    notes_md = tmp_path / "notes.md"
    r_n = extract_pptx_notes_and_text(str(deck1), str(notes_md), target_format="md")
    assert r_n["notes_count"] == 1
    assert "Ghi chú Slide 1" in notes_md.read_text(encoding="utf-8")


def test_extended_universal_conversion_matrix(tmp_path: Path) -> None:
    # 1. HTML -> MD & DOCX
    html_file = tmp_path / "report.html"
    html_file.write_text(
        "<html><body><h1>Báo cáo Quý 4</h1><p>Nội dung <strong>quan trọng</strong>.</p>"
        "<table><tr><th>Mã</th><th>Giá trị</th></tr><tr><td>001</td><td>100</td></tr></table></body></html>",
        encoding="utf-8",
    )
    ok_md, out_md, _ = convert_universal(str(html_file), str(tmp_path / "report.md"))
    assert ok_md is True
    assert "# Báo cáo Quý 4" in Path(out_md).read_text(encoding="utf-8")

    ok_docx, out_docx, _ = convert_universal(str(html_file), str(tmp_path / "report.docx"))
    assert ok_docx is True and Path(out_docx).is_file()

    # 2. CSV -> XLSX -> JSON & CSV
    csv_file = tmp_path / "staff.csv"
    csv_file.write_text("MaNV,SDT,Luong\n001,0912345678,15000000\n002,0987654321,18000000\n", encoding="utf-8-sig")
    ok_x, out_x, _ = convert_universal(str(csv_file), str(tmp_path / "staff.xlsx"))
    assert ok_x is True
    wb = openpyxl.load_workbook(out_x)
    ws = wb.active
    assert ws is not None
    assert ws["B2"].value == "0912345678"
    assert ws["B2"].number_format == "@"

    ok_j, out_j, _ = convert_universal(out_x, str(tmp_path / "staff.json"))
    assert ok_j is True
    records = json.loads(Path(out_j).read_text(encoding="utf-8"))
    assert len(records) == 2
    assert records[0]["SDT"] == "0912345678"

    # 3. PPTX -> MD & DOCX & PDF
    ppt = tmp_path / "sample.pptx"
    _create_template_pptx(ppt)
    ok_pm, out_pm, _ = convert_universal(str(ppt), str(tmp_path / "sample.md"))
    assert ok_pm is True and Path(out_pm).is_file()
    ok_pp, out_pp, _ = convert_universal(str(ppt), str(tmp_path / "sample.pdf"))
    assert ok_pp is True and Path(out_pp).is_file()
