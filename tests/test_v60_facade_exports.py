# -*- coding: utf-8 -*-
"""
tests/test_v60_facade_exports.py — v6.0.0 Facade Compatibility & ASTFormulaEvaluator v6 Suite.

Verifies:
1. 100% of public & legacy helper symbols remain importable from decomposed facades:
   - `core.pptx.writer` (+ submodules `themes`, `openxml_text`, `slide_builders`, `layouts`)
   - `core.converter.pdf_toolkit` (+ `PDFQuickToolkit` & submodules `pdf_ops_basic`, `pdf_forms_tables`, `pdf_security`)
   - `core.converter.markdown` (+ submodules `md_toc`, `md_styles`, `md_compiler`)
   - `core.xlsx.formula_evaluator` (+ submodules `formula_lexer`, `formula_functions`, `formula_xml_cache`)
   - `core.docx.oxml_helpers`
2. Upgraded `ASTFormulaEvaluator` v6 capabilities:
   - Global & sheet-scoped **Named Ranges** (`wb.defined_names`)
   - **Structured Table References** (`Table[Col]`, `Table[@Col]`, `Table[[#Totals],[Col]]`)
   - **3D Sheet Ranges** (`Sheet1:Sheet3!B2`, `'Jan 26:Mar 26'!B2:C3`)
   - **Incremental Dependency Graph** (`set_cell_value` recalculates only dirty dependents)
"""

from __future__ import annotations

import importlib
from pathlib import Path

import openpyxl
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo


def test_pptx_writer_facade_exports_complete() -> None:
    writer = importlib.import_module("core.pptx.writer")
    expected = [
        "BASE_DIR",
        "SLIDE_WIDTH_IN",
        "SLIDE_HEIGHT_IN",
        "THEMES",
        "get_theme",
        "ILLUSTRATION_ALIASES",
        "_resolve_asset_path",
        "A_NS",
        "set_paragraph_text_clean",
        "sanitize_openxml_presentation",
        "safe_save_pptx",
        "init_presentation",
        "_apply_slide_background",
        "_calculate_image_fit",
        "_format_bullet_paragraph",
        "_clean_slide_content",
        "_update_slide_number",
        "_prepare_slide",
        "_add_slide_header",
        "add_title_slide",
        "add_chapter_slide",
        "add_content_slide",
        "add_two_column_slide",
        "_render_device_mockup",
        "add_mockup_slide",
        "add_split_mockup_slide",
        "add_diagram_slide",
        "add_split_diagram_slide",
        "add_dual_diagram_slide",
        "add_metrics_summary_slide",
        "add_thank_you_slide",
        "add_kpi_cards_slide",
        "add_grid_cards_slide",
        "add_table_slide",
        "paginate_slide_specs",
        "add_kpi_summary_slide",
        "add_timeline_roadmap_slide",
        "add_swot_matrix_slide",
        "add_process_chevron_slide",
        "write_pptx_from_spec",
    ]
    assert hasattr(writer, "__all__")
    for name in expected:
        assert hasattr(writer, name), f"Missing export {name} on core.pptx.writer"
        assert name in writer.__all__, f"{name} missing from core.pptx.writer.__all__"


def test_pdf_toolkit_facade_exports_complete() -> None:
    pdf_toolkit = importlib.import_module("core.converter.pdf_toolkit")
    expected = [
        "SENSITIVE_PATTERNS",
        "merge_pdfs",
        "_parse_page_ranges",
        "split_pdf",
        "rotate_and_clean_pdf",
        "stamp_watermark_pdf",
        "compress_pdf",
        "redact_sensitive_pdf",
        "protect_pdf",
        "normalize_and_number_pdf",
        "stamp_giap_lai_pdf",
        "extract_pdf_tables_to_xlsx",
        "render_pdf_thumbnails",
        "reorganize_pdf_pages",
        "convert_images_to_pdf",
        "export_pdf_to_images_zip",
        "sign_pdf_with_stamp",
        "flatten_and_sanitize_pdf",
        "crypto_sign_pdf",
        "verify_pdf_crypto_signature",
        "convert_to_pdfa",
        "inspect_pdf_form_fields",
        "fill_pdf_form_fields",
        "split_pdf_by_size",
        "split_pdf_by_bookmarks",
        "DYNAMIC_STAMP_PRESETS",
        "stamp_business_badge_pdf",
        "PDFQuickToolkit",
    ]
    assert hasattr(pdf_toolkit, "__all__")
    for name in expected:
        assert hasattr(pdf_toolkit, name), f"Missing export {name} on core.converter.pdf_toolkit"
        assert name in pdf_toolkit.__all__, f"{name} missing from core.converter.pdf_toolkit.__all__"


def test_markdown_facade_exports_complete() -> None:
    md = importlib.import_module("core.converter.markdown")
    expected = [
        "VIETNAMESE_ACCENT_MAP",
        "remove_vietnamese_accents",
        "slugify_markdown_heading",
        "make_word_bookmark_name",
        "normalize_text_for_match",
        "generate_markdown_toc",
        "update_markdown_toc_in_file",
        "extract_pdf_styling_metadata",
        "extract_docx_styling_metadata",
        "docx_to_decoupled",
        "decoupled_to_docx",
        "docx_to_markdown",
        "markdown_to_docx",
        "pdf_to_markdown",
        "docx_to_pdf",
        "markdown_to_pdf",
        "markdown_to_html",
    ]
    assert hasattr(md, "__all__")
    for name in expected:
        assert hasattr(md, name), f"Missing export {name} on core.converter.markdown"
        assert name in md.__all__
    assert md.remove_vietnamese_accents("Nghị định 30/Đề án") == "Nghi dinh 30/De an"


def test_formula_evaluator_v6_named_ranges_tables_3d_and_incremental(tmp_path: Path) -> None:
    from core.xlsx.formula_evaluator import ASTFormulaEvaluator

    wb = openpyxl.Workbook()
    ws_jan = wb.active
    ws_jan.title = "Jan"
    ws_feb = wb.create_sheet("Feb")
    ws_mar = wb.create_sheet("Mar")
    ws_summary = wb.create_sheet("Summary")

    # Populate monthly sheets for 3D range test
    ws_jan["B2"] = 100
    ws_feb["B2"] = 250
    ws_mar["B2"] = 150
    ws_jan["C2"] = 10
    ws_feb["C2"] = 20
    ws_mar["C2"] = 30

    # Structured Table on Summary sheet: A1:C4 (with Totals row at row 5)
    ws_summary["A1"] = "Item"
    ws_summary["B1"] = "Qty"
    ws_summary["C1"] = "UnitPrice"
    rows = [
        ("Laptop", 2, 1500),
        ("Monitor", 4, 300),
        ("Dock", 5, 100),
    ]
    for r_idx, (item, qty, price) in enumerate(rows, start=2):
        ws_summary[f"A{r_idx}"] = item
        ws_summary[f"B{r_idx}"] = qty
        ws_summary[f"C{r_idx}"] = price
        ws_summary[f"D{r_idx}"] = "=SalesTbl[@Qty]*SalesTbl[@UnitPrice]"

    ws_summary["A5"] = "Total"
    ws_summary["B5"] = 11
    ws_summary["C5"] = 1900

    tbl = Table(displayName="SalesTbl", ref="A1:C5", totalsRowCount=1)
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    ws_summary.add_table(tbl)

    # Global & local Defined Names
    wb.defined_names.add(DefinedName(name="VAT_RATE", attr_text="0.1"))
    wb.defined_names.add(DefinedName(name="LineTotals", attr_text="Summary!$D$2:$D$4"))
    ws_summary.defined_names.add(DefinedName(name="LocalBonus", attr_text="200"))

    # Summary KPI formulas
    ws_summary["F1"] = "=SUM(Jan:Mar!B2)"  # 100 + 250 + 150 = 500
    ws_summary["F2"] = "=SUM(Jan:Mar!B2:C2)"  # 500 + 60 = 560
    ws_summary["F3"] = "=SUM(SalesTbl[Qty])"  # 2 + 4 + 5 = 11 (excludes Totals row 5!)
    ws_summary["F4"] = "=SalesTbl[[#Totals],[Qty]]"  # 11
    ws_summary["F5"] = "=SUM(LineTotals)*(1+VAT_RATE)+LocalBonus"  # (3000+1200+500)*1.1 + 200 = 5370
    ws_summary["G1"] = "=C2*10"  # Unrelated formula branch (1500 * 10 = 15000)

    xlsx_path = tmp_path / "v6_formulas.xlsx"
    wb.save(xlsx_path)
    wb.close()

    ev = ASTFormulaEvaluator(xlsx_path)
    assert ev.evaluate_cell("Summary", "D2") == 3000.0
    assert ev.evaluate_cell("Summary", "D3") == 1200.0
    assert ev.evaluate_cell("Summary", "D4") == 500.0
    assert ev.evaluate_cell("Summary", "F1") == 500.0
    assert ev.evaluate_cell("Summary", "F2") == 560.0
    assert ev.evaluate_cell("Summary", "F3") == 11.0
    assert ev.evaluate_cell("Summary", "F4") == 11
    assert round(ev.evaluate_cell("Summary", "F5"), 2) == 5370.0
    assert ev.evaluate_cell("Summary", "G1") == 15000.0

    # Test Incremental Dependency Graph:
    # Mutating B2 (Qty of Laptop: 2 -> 3) must invalidate D2 and F3 and F5,
    # while leaving G1 (depends only on C2) and F1 (depends on Jan:Mar!B2) cached!
    evals_before = ev.evaluation_count
    deps_b2 = ev.get_dependents("Summary", "B2")
    assert ("Summary", "D2") in deps_b2
    assert ("Summary", "F3") in deps_b2
    assert ("Summary", "F5") in deps_b2
    assert ("Summary", "G1") not in deps_b2

    ev.set_cell_value("Summary", "B2", 3)
    # Reading G1 and F1 should require ZERO formula evaluations (still cached)
    assert ev.evaluate_cell("Summary", "G1") == 15000.0
    assert ev.evaluate_cell("Summary", "F1") == 500.0
    assert ev.evaluation_count == evals_before

    # Reading F5 recomputes D2 (3*1500=4500) and F5 ((4500+1200+500)*1.1+200 = 7020)
    assert round(ev.evaluate_cell("Summary", "F5"), 2) == 7020.0
    assert ev.evaluate_cell("Summary", "F3") == 12.0
    assert ev.evaluation_count > evals_before


def test_mcp_and_cli_facade_exports_complete() -> None:
    mcp_srv = importlib.import_module("server.mcp_server")
    root_mcp = importlib.import_module("mcp_server")
    cli_mod = importlib.import_module("cli.ai_tools")
    srv_app = importlib.import_module("server.app")

    assert len(mcp_srv.TOOL_DEFINITIONS) == 60
    assert len(mcp_srv.TOOL_DISPATCHER) == 60
    for tool in mcp_srv.TOOL_DEFINITIONS:
        fn_name = f"execute_{tool['name']}"
        assert hasattr(mcp_srv, fn_name), f"Missing {fn_name} on server.mcp_server"
        assert fn_name in mcp_srv.__all__

    for sym in ("main", "handle_rpc_request", "run_stdio_server", "TOOL_DEFINITIONS", "TOOL_DISPATCHER", "SERVER_NAME", "SERVER_VERSION"):
        assert hasattr(root_mcp, sym)

    for cmd_sym in (
        "cmd_docx_read", "cmd_docx_write", "cmd_docx_diff", "cmd_pdf_tools",
        "cmd_convert", "cmd_xlsx_read", "cmd_xlsx_mutate", "cmd_pptx_create",
        "cmd_qa_audit", "cmd_doc_security", "build_parser", "main", "main_spec_render",
    ):
        assert hasattr(cli_mod, cmd_sym), f"Missing {cmd_sym} on cli.ai_tools"
        assert cmd_sym in cli_mod.__all__

    for app_sym in (
        "OfficeApiHandler", "StudioAPIHandler", "resolve_file_path",
        "run_server", "init_ephemeral_session_token", "EPHEMERAL_SESSION_TOKEN",
    ):
        assert hasattr(srv_app, app_sym)

