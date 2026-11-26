# -*- coding: utf-8 -*-
"""Automated tests for v5.1.0 Word NĐ 30/2020 Footer Block, Page-1 Hide & Clean Revisions."""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from core.docx.diff_engine import compare_docx_documents
from core.docx.presets import build_administrative_signature_block
from core.docx.toolkit import accept_revisions_and_clean_comments, polish_docx_document


def test_nd30_signature_block_and_hide_first_page(tmp_path: Path) -> None:
    src = tmp_path / "draft.docx"
    doc = Document()
    doc.add_paragraph("Kính gửi các đơn vị trực thuộc về việc triển khai kế hoạch năm 2026.")
    doc.save(str(src))

    out = tmp_path / "nd30_polished.docx"
    res = polish_docx_document(
        str(src),
        output_path=str(out),
        preset="nd30",
        add_page_numbers=True,
        admin_footer={
            "recipients": ["Như trên;", "Ban Giám đốc (để b/c);", "Lưu: VT, HC."],
            "signer_authority": "KT. GIÁM ĐỐC",
            "signer_title": "PHÓ GIÁM ĐỐC",
            "signer_name": "Nguyễn Văn An",
        },
    )
    assert res["ok"] is True
    assert res["hide_first_page_number"] is True
    assert res["admin_footer_added"] is True

    out_doc = Document(str(out))
    assert out_doc.sections[0].different_first_page_header_footer is True
    assert len(out_doc.tables) >= 1
    sig_tbl = out_doc.tables[-1]
    assert "Nơi nhận:" in sig_tbl.cell(0, 0).text
    assert "Nguyễn Văn An" in sig_tbl.cell(0, 1).text
    # ERR_DOCX_001 & ERR_DOCX_003 check
    for row in sig_tbl.rows:
        assert row._tr.find(qn("w:trPr")) is not None
        for cell in row.cells:
            assert cell._tc[-1].tag == qn("w:p")


def test_accept_revisions_and_clean_comments(tmp_path: Path) -> None:
    v1 = tmp_path / "contract_v1.docx"
    v2 = tmp_path / "contract_v2.docx"
    redline = tmp_path / "contract_redline.docx"

    d1 = Document()
    d1.add_paragraph("Giá trị hợp đồng là 100 triệu đồng.")
    d1.save(str(v1))

    d2 = Document()
    d2.add_paragraph("Giá trị hợp đồng là 150 triệu đồng thanh toán 2 đợt.")
    d2.save(str(v2))

    compare_docx_documents(
        str(v1),
        str(v2),
        str(redline),
        author="Pháp chế",
        comments=[{"text": "Đã rà soát điều khoản thanh toán"}],
    )

    with zipfile.ZipFile(str(redline), "r") as zin:
        doc_xml_before = zin.read("word/document.xml").decode("utf-8")
        assert "w:ins" in doc_xml_before or "w:del" in doc_xml_before

    cleaned = tmp_path / "contract_final.docx"
    res = accept_revisions_and_clean_comments(str(redline), output_path=str(cleaned))
    assert res["ok"] is True
    assert res["insertions_accepted"] >= 1 or res["deletions_removed"] >= 1

    with zipfile.ZipFile(str(cleaned), "r") as zout:
        names = [n.lower() for n in zout.namelist()]
        assert "word/comments.xml" not in names
        doc_xml_after = zout.read("word/document.xml").decode("utf-8")
        assert "<w:ins" not in doc_xml_after
        assert "<w:del" not in doc_xml_after
        assert "commentReference" not in doc_xml_after

    # Verify python-docx opens cleanly and kept the accepted v2 text
    final_doc = Document(str(cleaned))
    full_text = "\n".join(p.text for p in final_doc.paragraphs)
    assert "150" in full_text
    assert "100" not in full_text


def test_standalone_signature_block_builder() -> None:
    doc = Document()
    tbl = build_administrative_signature_block(
        doc,
        recipients="Phòng Kế toán;\nLưu: VT.",
        signer_title="GIÁM ĐỐC",
        signer_name="Trần Minh B",
    )
    assert len(tbl.rows) == 1
    assert len(tbl.columns) == 2
    assert "Phòng Kế toán" in tbl.cell(0, 0).text
    assert "GIÁM ĐỐC" in tbl.cell(0, 1).text
