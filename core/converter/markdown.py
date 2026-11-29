# -*- coding: utf-8 -*-
"""
core.converter.markdown — Backward-Compatible Decoupled Markdown Facade (v6.0).

Decomposed into:
- `core.converter.md_toc`: Interactive 3-way GFM/DOCX/PDF TOC & bookmark slug engine
- `core.converter.md_styles`: PDF/DOCX style YAML extraction & `docx_to_decoupled`
- `core.converter.md_compiler`: `decoupled_to_docx`, `markdown_to_docx/pdf/html`, diagram code-fence renderer
"""

from __future__ import annotations

from .md_toc import NS_W, NS_W_R, TOC_LINE_REGEX, VIETNAMESE_ACCENT_MAP, remove_vietnamese_accents, slugify_markdown_heading, make_word_bookmark_name, normalize_text_for_match, _attach_bookmark_to_heading, generate_markdown_toc, update_markdown_toc_in_file
from .md_styles import _hex_to_rgb, _parse_length, extract_pdf_styling_metadata, extract_docx_styling_metadata, docx_to_decoupled
from .md_compiler import _render_and_embed_mermaid_diagram, _render_and_embed_plantuml_diagram, _render_and_embed_mxgraph_diagram, _flush_fenced_code_block, decoupled_to_docx, _apply_tab_stop_to_paragraph, SYMBOL_FALLBACK_REGEX, _add_symbol_fallback_runs, _render_text_runs, _add_formatted_runs, docx_to_markdown, markdown_to_docx, pdf_to_markdown, _find_edge_path, _md_to_html_printable, _docx_to_pdf_via_edge, docx_to_pdf, markdown_to_pdf, markdown_to_html

__all__ = ['NS_W', 'NS_W_R', 'TOC_LINE_REGEX', 'VIETNAMESE_ACCENT_MAP', 'remove_vietnamese_accents', 'slugify_markdown_heading', 'make_word_bookmark_name', 'normalize_text_for_match', '_attach_bookmark_to_heading', 'generate_markdown_toc', 'update_markdown_toc_in_file', '_hex_to_rgb', '_parse_length', 'extract_pdf_styling_metadata', 'extract_docx_styling_metadata', 'docx_to_decoupled', '_render_and_embed_mermaid_diagram', '_render_and_embed_plantuml_diagram', '_render_and_embed_mxgraph_diagram', '_flush_fenced_code_block', 'decoupled_to_docx', '_apply_tab_stop_to_paragraph', 'SYMBOL_FALLBACK_REGEX', '_add_symbol_fallback_runs', '_render_text_runs', '_add_formatted_runs', 'docx_to_markdown', 'markdown_to_docx', 'pdf_to_markdown', '_find_edge_path', '_md_to_html_printable', '_docx_to_pdf_via_edge', 'docx_to_pdf', 'markdown_to_pdf', 'markdown_to_html']
