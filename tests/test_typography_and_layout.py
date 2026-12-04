"""
Regression tests for core typography, OpenXML 4-channel font binding, A4 page layout,
image aspect/height clamping, PDF Unicode/rotation rendering, and pre-print scaling guards.
"""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

import fitz
import openpyxl
from PIL import Image
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from core.converter.markdown import decoupled_to_docx
from core.converter.ocr_pipeline import VietnameseOcrPipeline
from core.converter.pdf_toolkit import (
    crypto_sign_pdf,
    normalize_and_number_pdf,
    sign_pdf_with_stamp,
    stamp_watermark_pdf,
)
from core.docx.design_system import (
    THEME_MODERN_TECH,
    THEME_NGHIDINH30,
    apply_document_typography,
    get_theme,
    resolve_document_font,
)
from core.docx.diff_engine import RedlineDiffEngine
from core.docx.math import add_math_to_paragraph
from core.docx.toolkit import polish_docx_document
from core.docx.writer import (
    insert_paragraph_at_anchor,
    insert_table_at_anchor,
    write_docx,
)
from core.printing.print_optimizer import PrintOptimizer
from core.xlsx.reporting import excel_to_brief
from tools.unified_qa_diagnostic import DocxDiagnosticEngine


def _make_sample_pdf(path: str, margin_pt: float = 72.0, pages: int = 2) -> None:
    doc = fitz.open()
    for i in range(pages):
        page = doc.new_page(width=595.28, height=841.89)
        page.insert_text((margin_pt, margin_pt + 20.0), f"Sample Page {i + 1}", fontsize=12, fontname="helv")
    doc.save(path)
    doc.close()


class TestDesignSystemAndOpenXmlBinding:
    def test_modern_theme_defaults_to_calibri_and_a4(self):
        th = get_theme("modern_tech")
        assert th.font_primary == "Calibri"
        assert th.font_heading == "Calibri"

        doc = Document()
        apply_document_typography(doc, theme=th, configure_page=True, page_size="A4")
        sec = doc.sections[0]
        assert abs(sec.page_width.mm - 210.0) < 0.6
        assert abs(sec.page_height.mm - 297.0) < 0.6

        # 4 OpenXML font channels bound cleanly on Normal & Heading 1
        for st_name in ("Normal", "Heading 1"):
            rPr = doc.styles[st_name]._element.find(qn("w:rPr"))
            assert rPr is not None
            rFonts = rPr.find(qn("w:rFonts"))
            assert rFonts is not None
            for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
                assert rFonts.get(qn(f"w:{attr}")) == "Calibri"
            assert rFonts.get(qn("w:asciiTheme")) is None

        assert resolve_document_font(doc) == "Calibri"


class TestMarkdownToDocxLayout:
    def test_decoupled_to_docx_a4_fonts_code_in_table_and_tall_image_clamp(self, tmp_path: Path):
        tall_img = tmp_path / "tall_flow.png"
        Image.new("RGB", (120, 1400), color=(37, 99, 235)).save(tall_img)

        md_file = tmp_path / "report.md"
        md_file.write_text(
            "# Báo Cáo Kiến Trúc Hệ Thống\n\n"
            "Tài liệu mô tả quy trình **thanh toán** tiếng Việt đầy đủ dấu.\n\n"
            "> [!NOTE]\n"
            "> Lưu ý: sử dụng `apply_document_typography` làm chuẩn.\n\n"
            "---\n\n"
            "| Thành phần | Hàm xử lý | Trạng thái |\n"
            "|:---|:---|:---:|\n"
            "| Font Engine | `apply_run_font` | 100% |\n"
            "| PDF Print | `stamp_watermark_pdf` | 99% |\n\n"
            "```python\n"
            "def hello():\n"
            "    return 'xin chào'\n"
            "```\n\n"
            "![Kiến trúc dọc](tall_flow.png)\n",
            encoding="utf-8",
        )

        out_docx = tmp_path / "report.docx"
        ok, res = decoupled_to_docx(str(md_file), docx_path=str(out_docx))
        assert ok, res

        doc = Document(res)
        sec = doc.sections[0]
        assert abs(sec.page_width.mm - 210.0) < 0.6
        assert abs(sec.page_height.mm - 297.0) < 0.6

        # Heading must not fall back to legacy #C00000 red
        h1_style = doc.styles["Heading 1"]
        assert str(h1_style.font.color.rgb) != "C00000"

        # Table inline code run (`apply_run_font`) must retain Consolas font
        data_tbl = [t for t in doc.tables if len(t.rows) >= 3][0]
        code_cell_runs = data_tbl.rows[1].cells[1].paragraphs[0].runs
        assert any(r.font.name == "Consolas" for r in code_cell_runs)

        # Tall image must be clamped below usable printable height
        usable_h_cm = sec.page_height.cm - sec.top_margin.cm - sec.bottom_margin.cm
        inline_shapes = list(doc.inline_shapes)
        assert len(inline_shapes) == 1
        assert inline_shapes[0].height.cm <= usable_h_cm + 0.05

        # Footer binds PAGE/NUMPAGES with 4-channel rFonts
        footer_xml = sec.footer._element.xml
        assert 'w:instr="PAGE"' in footer_xml
        assert 'w:ascii="Calibri"' in footer_xml

        # 0 issues from OpenXML QA engine
        issues, _ = DocxDiagnosticEngine().diagnose(res)
        assert issues == []


class TestDocxPolishEditAndDiff:
    def test_polish_preserves_code_and_symbol_while_normalizing_prose(self, tmp_path: Path):
        src = tmp_path / "mixed.docx"
        doc = Document()
        p = doc.add_paragraph()
        r_prose = p.add_run("Đoạn văn bản gốc tiếng Việt ")
        r_prose.font.name = "Arial"
        r_code = p.add_run("get_theme()")
        r_code.font.name = "Consolas"
        r_sym = p.add_run(" → ")
        r_sym.font.name = "Segoe UI Symbol"
        doc.save(src)

        out = tmp_path / "mixed_polished.docx"
        res = polish_docx_document(str(src), str(out), preset="nd30")
        assert res["ok"] is True

        pol = Document(out)
        runs = pol.paragraphs[0].runs
        assert runs[0].font.name == "Times New Roman"
        assert runs[1].font.name == "Consolas"
        assert runs[2].font.name == "Segoe UI Symbol"
        assert "PAGE" in pol.sections[0].header._element.xml

    def test_insert_anchor_diff_and_math_inherit_document_font(self, tmp_path: Path):
        base = tmp_path / "base_tnr.docx"
        doc = Document()
        apply_document_typography(doc, theme=THEME_NGHIDINH30, configure_page=True, page_size="A4")
        doc.add_heading("1. Tổng quan", level=1)
        doc.add_paragraph("Nội dung phiên bản một.")
        doc.save(base)

        rev = tmp_path / "rev_tnr.docx"
        doc_rev = Document(base)
        doc_rev.paragraphs[1].text = "Nội dung phiên bản hai."
        doc_rev.save(rev)

        insert_paragraph_at_anchor(str(base), "Đoạn bổ sung kế thừa font.", after_heading="1. Tổng quan")
        insert_table_at_anchor(
            str(base),
            headers=["Cột A", "Mã"],
            rows=[["Giá trị", "`token_1`"]],
            after_heading="Đoạn bổ sung",
        )
        edited = Document(base)
        added_p = [p for p in edited.paragraphs if "Đoạn bổ sung" in p.text][0]
        assert added_p.runs[0].font.name == "Times New Roman"
        assert len(edited.tables) == 1
        assert any(r.font.name in ("Consolas", "Courier New") for r in edited.tables[0].rows[1].cells[1].paragraphs[0].runs)

        diff_out = tmp_path / "diff.docx"
        RedlineDiffEngine().compare_documents(str(base), str(rev), str(diff_out))
        diff_doc = Document(diff_out)
        assert abs(diff_doc.sections[0].page_width.mm - 210.0) < 0.6
        assert resolve_document_font(diff_doc) == "Times New Roman"

        # Math helper uses paragraph/doc font cleanly with a single <w:rFonts>
        math_doc = Document()
        apply_document_typography(math_doc, theme=THEME_MODERN_TECH)
        pm = math_doc.add_paragraph()
        add_math_to_paragraph(pm, "Giá trị $x^2$ và mũi tên → ok")
        for r in pm.runs:
            rPr = r._r.find(qn("w:rPr"))
            if rPr is not None:
                assert len(rPr.findall(qn("w:rFonts"))) <= 1

    def test_write_docx_a4_and_xlsx_brief(self, tmp_path: Path):
        out_docx = tmp_path / "snap.docx"
        write_docx(
            {"body": [{"type": "paragraph", "text": "Kiểm thử xuất DOCX chuẩn A4"}]},
            str(out_docx),
        )
        d = Document(out_docx)
        assert abs(d.sections[0].page_width.mm - 210.0) < 0.6
        assert resolve_document_font(d) == "Calibri"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "BaoCao"
        ws.append(["Khoản Mục", "Số Tiền"])
        ws.append(["Hạ tầng", 10000])
        ws.append(["Bảo trì", 5000])
        ws.append(["Tổng", "=SUM(B2:B3)"])
        xlsx_in = tmp_path / "data.xlsx"
        wb.save(xlsx_in)

        brief_docx = tmp_path / "brief.docx"
        res_b = excel_to_brief(str(xlsx_in), str(brief_docx), target_format="docx")
        assert res_b["success"] is True
        bd = Document(brief_docx)
        assert resolve_document_font(bd) == "Calibri"
        assert "15,000" in "\n".join(
            cell.text for t in bd.tables for row in t.rows for cell in row.cells
        )

        brief_pdf = tmp_path / "brief.pdf"
        res_p = excel_to_brief(str(xlsx_in), str(brief_pdf), target_format="pdf")
        assert res_p["success"] is True
        d_brief = fitz.open(brief_pdf)
        assert abs(d_brief[0].rect.width - 595.28) < 2.0
        assert abs(d_brief[0].rect.height - 841.89) < 2.0
        assert "15,000" in d_brief[0].get_text()
        d_brief.close()


class TestPdfAndPrintUpgrades:
    def test_pdf_watermark_rotation_and_vietnamese_bates(self, tmp_path: Path):
        src = tmp_path / "src.pdf"
        _make_sample_pdf(str(src), margin_pt=72.0, pages=2)

        wm_pdf = tmp_path / "wm.pdf"
        stamp_watermark_pdf(str(src), str(wm_pdf), watermark_text="BẢN LƯU HÀNH NỘI BỘ", angle=45.0)
        d_wm = fitz.open(wm_pdf)
        assert "BẢN LƯU HÀNH NỘI BỘ" in d_wm[0].get_text().replace("\xa0", " ")
        assert b" cm" in d_wm[0].read_contents()
        d_wm.close()

        norm_pdf = tmp_path / "norm.pdf"
        normalize_and_number_pdf(str(src), str(norm_pdf), bates_prefix="HỒ SƠ")
        d_norm = fitz.open(norm_pdf)
        assert abs(d_norm[0].rect.width - 595.28) < 0.5
        assert "HỒ SƠ | Trang 01/02" in d_norm[0].get_text().replace("\xa0", " ")
        d_norm.close()

    def test_print_optimizer_preserves_100pct_scale_when_margins_safe(self, tmp_path: Path):
        safe_pdf = tmp_path / "safe.pdf"
        _make_sample_pdf(str(safe_pdf), margin_pt=72.0, pages=1)
        out_safe = tmp_path / "safe_opt.pdf"
        PrintOptimizer.optimize_pdf(
            str(safe_pdf),
            str(out_safe),
            page_size="a4",
            scaling="fit",
            margin_guard_mm=5.0,
            watermark_text="TÀI LIỆU MẬT",
        )
        d_src = fitz.open(safe_pdf)
        d_opt = fitz.open(out_safe)
        src_blk = [b for b in d_src[0].get_text("blocks") if "Sample" in b[4]][0]
        opt_blk = [b for b in d_opt[0].get_text("blocks") if "Sample" in b[4]][0]
        assert abs(src_blk[0] - opt_blk[0]) < 1.5
        assert abs(src_blk[1] - opt_blk[1]) < 1.5
        assert "TÀI LIỆU MẬT" in d_opt[0].get_text().replace("\xa0", " ")
        d_src.close()
        d_opt.close()

        tight_pdf = tmp_path / "tight.pdf"
        _make_sample_pdf(str(tight_pdf), margin_pt=2.0, pages=1)
        out_tight = tmp_path / "tight_opt.pdf"
        PrintOptimizer.optimize_pdf(
            str(tight_pdf),
            str(out_tight),
            page_size="a4",
            scaling="fit",
            margin_guard_mm=10.0,
        )
        d_t = fitz.open(out_tight)
        tight_blk = [b for b in d_t[0].get_text("blocks") if "Sample" in b[4]][0]
        assert tight_blk[0] >= 10.0 * (72.0 / 25.4) - 2.0
        d_t.close()

    def test_pdf_sign_autofit_and_ocr_docx_typography(self, tmp_path: Path, monkeypatch):
        src = tmp_path / "contract.pdf"
        _make_sample_pdf(str(src), margin_pt=72.0, pages=2)

        sig_png = tmp_path / "sig.png"
        Image.new("RGBA", (180, 60), (15, 76, 129, 255)).save(sig_png)

        signed_pdf = tmp_path / "signed.pdf"
        res_sig = sign_pdf_with_stamp(
            str(src),
            str(signed_pdf),
            signatures=[
                {
                    "page": 1,
                    "image_path": str(sig_png),
                    "rect": [340, 650, 520, 710],
                    "signer_name": "Nguyễn Văn Minh",
                    "signer_title": "Giám đốc Kỹ thuật",
                    "signer_date": "21/11/2026",
                }
            ],
        )
        assert res_sig["signatures_applied"] == 1
        d_sig = fitz.open(signed_pdf)
        sig_text = d_sig[0].get_text().replace("\xa0", " ")
        d_sig.close()
        assert "Nguyễn Văn Minh" in sig_text

        crypto_out = tmp_path / "crypto_signed.pdf"
        res_crypto = crypto_sign_pdf(
            pdf_path=str(src),
            output_path=str(crypto_out),
            signer_name="Trần Thị Hương",
            reason="Phê duyệt tài liệu kỹ thuật phiên bản chính thức 2026 với mô tả chi tiết",
            location="Hà Nội, Việt Nam",
            page=2,
            rect=[310, 660, 550, 740],
        )
        assert res_crypto["success"] is True
        d_cry = fitz.open(crypto_out)
        cry_text = d_cry[1].get_text().replace("\xa0", " ")
        d_cry.close()
        assert "Trần Thị Hương" in cry_text

        pipeline = VietnameseOcrPipeline(lang="vie+eng", deskew=False, filter_red_stamp=False)
        counter = {"n": 0}

        def fake_process_image(_img):
            counter["n"] += 1
            return {
                "text": f"Nội dung quét trang {counter['n']}\nĐoạn văn tiếng Việt có dấu.",
                "success": True,
                "skew_angle": 0.0,
                "lang_used": "vie+eng",
                "backend": "mock",
                "error": None,
            }

        monkeypatch.setattr(pipeline, "process_image", fake_process_image)
        ocr_docx = tmp_path / "ocr_out.docx"
        res_ocr = pipeline.process_document(str(src), output_path=str(ocr_docx))
        assert res_ocr["total_pages"] == 2
        od = Document(ocr_docx)
        assert abs(od.sections[0].page_width.mm - 210.0) < 0.6
        assert resolve_document_font(od) == "Times New Roman"
        full_ocr_text = "\n".join(p.text for p in od.paragraphs)
        assert "<!-- Page" not in full_ocr_text
        assert "Nội dung quét trang 1" in full_ocr_text
        assert len(od.element.xpath(".//w:br[@w:type='page']")) >= 1


class TestUiPreviewAndPresetWiring:
    def test_docx_reader_exposes_inherited_font_sections_and_hf_tables(self, tmp_path: Path):
        from core.docx.design_system import setup_header_footer
        from core.docx.reader import read_docx

        md_in = tmp_path / "preview_src.md"
        md_in.write_text(
            "# Báo cáo kỹ thuật\n\nNội dung với `inline_code()` tiếng Việt.\n",
            encoding="utf-8",
        )
        docx_out = tmp_path / "preview_src.docx"
        ok, _ = decoupled_to_docx(str(md_in), str(docx_out), theme="modern_tech")
        assert ok is True

        doc = Document(docx_out)
        setup_header_footer(doc, header_title="Header Mẫu", classification="NỘI BỘ")
        doc.save(docx_out)

        snap = read_docx(str(docx_out))
        assert snap["default_font"] == "Calibri"
        assert snap["default_size_pt"] == 11.0
        assert "Header Mẫu" in snap["sections"][0]["header_text"]
        assert "NỘI BỘ" in snap["sections"][0]["footer_text"]
        all_run_fonts = [
            r.get("font_name")
            for el in snap["body"]
            if el.get("type") == "paragraph"
            for r in el.get("runs", [])
            if r.get("font_name")
        ]
        assert "Consolas" in all_run_fonts

    def test_presets_mapping_and_excel_brief_theme(self, tmp_path: Path):
        from core.docx.presets import load_preset
        from core.docx.toolkit import polish_docx_document
        from core.xlsx.reporting import excel_to_brief

        assert load_preset("modern_tech")["typography"]["font_family"] == "Calibri"
        assert load_preset("corporate_report")["typography"]["font_family"] == "Calibri"
        exec_cfg = load_preset("executive_classic")
        assert exec_cfg["typography"]["font_family"] == "Times New Roman"
        assert exec_cfg["geometry"]["margin"]["left"] == "25mm"

        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("Chữ Arial gốc")
        r.font.name = "Arial"
        src = tmp_path / "keep_runs.docx"
        doc.save(src)

        out_keep = tmp_path / "out_keep.docx"
        polish_docx_document(
            str(src),
            output_path=str(out_keep),
            preset="modern_tech",
            normalize_existing_runs=False,
        )
        d_keep = Document(out_keep)
        assert resolve_document_font(d_keep) == "Calibri"
        assert d_keep.paragraphs[0].runs[0].font.name == "Arial"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Mục", "Số"])
        ws.append(["A", 42])
        xlsx_in = tmp_path / "brief_theme.xlsx"
        wb.save(xlsx_in)
        brief_nd30 = tmp_path / "brief_nd30.docx"
        excel_to_brief(str(xlsx_in), str(brief_nd30), target_format="docx", theme="nghidinh30")
        assert resolve_document_font(Document(brief_nd30)) == "Times New Roman"
