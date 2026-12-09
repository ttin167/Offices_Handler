# -*- coding: utf-8 -*-
"""Automated tests for v5.1.0 Searchable PDF OCR, Signature Verify, Split MB/Bookmark & Dynamic Stamp."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pymupdf as fitz
from PIL import Image

from core.converter.ocr_pipeline import _build_searchable_pdf
from core.converter.pdf_toolkit import (
    crypto_sign_pdf,
    split_pdf_by_bookmarks,
    split_pdf_by_size,
    stamp_business_badge_pdf,
    verify_pdf_crypto_signature,
)


def _create_sample_pdf(path: Path, pages: int = 4, with_toc: bool = False) -> None:
    doc = fitz.open()
    for idx in range(1, pages + 1):
        p = doc.new_page(width=595, height=842)
        p.insert_text(fitz.Point(72, 100), f"Trang so {idx} - Hop dong kinh te 2026", fontsize=14)
    if with_toc:
        doc.set_toc([[1, "Chuong 1 Gioi thieu", 1], [1, "Chuong 2 Dieu khoan", 3]])
    doc.save(str(path))
    doc.close()


def test_build_searchable_pdf_embeds_vietnamese_text_layer(tmp_path: Path) -> None:
    img = Image.new("RGB", (600, 800), color=(255, 255, 255))
    pages_results = [
        {
            "text": "Hợp đồng lao động số 2026/HĐLĐ\nNguyễn Văn An",
            "boxes": [
                {"left": 40, "top": 60, "width": 200, "height": 28, "text": "Hợp đồng 2026"},
                {"left": 40, "top": 120, "width": 180, "height": 28, "text": "Nguyễn Văn An"},
            ],
        }
    ]
    out_pdf = tmp_path / "searchable.pdf"
    meta = _build_searchable_pdf([img], pages_results, str(out_pdf), dpi=300)
    assert meta["searchable_pdf"] is True
    assert meta["text_items_embedded"] == 2
    assert out_pdf.is_file()

    doc = fitz.open(str(out_pdf))
    try:
        assert len(doc) == 1
        extracted = doc[0].get_text()
        assert "2026" in extracted
        assert "An" in extracted
        assert len(doc[0].get_images()) >= 1
    finally:
        doc.close()


def test_pdf_crypto_sign_and_verify_roundtrip(tmp_path: Path) -> None:
    src = tmp_path / "unsigned.pdf"
    signed = tmp_path / "signed.pdf"
    _create_sample_pdf(src, pages=2)

    crypto_sign_pdf(str(src), str(signed), signer_name="Ban Giám Đốc", reason="Phê duyệt v5.1")
    report = verify_pdf_crypto_signature(str(signed))
    assert report.get("is_signed") is True
    assert report.get("sha256")


def test_split_pdf_by_size_and_bookmarks(tmp_path: Path) -> None:
    src = tmp_path / "bookmarked.pdf"
    _create_sample_pdf(src, pages=4, with_toc=True)

    zip_mb = tmp_path / "split_mb.zip"
    r_mb = split_pdf_by_size(str(src), max_mb=0.05, output_zip=str(zip_mb))
    assert r_mb["success"] is True
    assert r_mb["parts_count"] >= 1
    assert zip_mb.is_file()

    zip_toc = tmp_path / "split_toc.zip"
    r_toc = split_pdf_by_bookmarks(str(src), output_zip=str(zip_toc), level=1)
    assert r_toc["success"] is True
    assert r_toc["parts_count"] == 2
    with zipfile.ZipFile(str(zip_toc), "r") as zf:
        names = zf.namelist()
        assert len(names) == 2
        assert any("Chuong 1" in n for n in names)


def test_stamp_business_badge_pdf(tmp_path: Path) -> None:
    src = tmp_path / "invoice.pdf"
    out = tmp_path / "invoice_stamped.pdf"
    _create_sample_pdf(src, pages=2)

    res = stamp_business_badge_pdf(
        str(src),
        str(out),
        preset="DA_THANH_TOAN",
        subtitle="Kế toán trưởng",
        include_date=True,
        position="top_right",
        pages="all",
    )
    assert res["success"] is True
    assert res["stamped_pages"] == [1, 2]
    assert out.is_file()

    doc = fitz.open(str(out))
    try:
        txt = doc[0].get_text()
        assert "THANH" in txt or "Ngày" in txt
    finally:
        doc.close()


def test_parse_page_ranges_malformed_and_non_monotonic_bookmarks(tmp_path: Path) -> None:
    """Verifies converter-2-15."""
    import pytest
    from core.converter.pdf_toolkit import _parse_page_ranges

    with pytest.raises(ValueError):
        _parse_page_ranges("1-bad", total_pages=5)
    with pytest.raises(ValueError):
        _parse_page_ranges("2-", total_pages=5)

    # Non-monotonic TOC pages [page 4, page 1, page 3] should partition cleanly without overlap
    src = tmp_path / "non_mono.pdf"
    _create_sample_pdf(src, pages=5, with_toc=False)
    doc = fitz.open(str(src))
    doc.set_toc([[1, "Phu Luc", 4], [1, "Mo Dau", 1], [1, "Noi Dung", 3]])
    src_toc = tmp_path / "non_mono_toc.pdf"
    doc.save(str(src_toc))
    doc.close()

    out_zip = tmp_path / "non_mono_split.zip"
    res = split_pdf_by_bookmarks(str(src_toc), str(out_zip), level=1)
    assert res["success"] is True
    assert res["parts_count"] == 3
    assert [(p["title"], p["pages"]) for p in res["parts"]] == [
        ("Mo Dau", "1-2"),
        ("Noi Dung", "3-3"),
        ("Phu Luc", "4-5"),
    ]

