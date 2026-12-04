"""
core.docx — Advanced Word OpenXML processing, reading, writing, styling, and patching.
"""

from __future__ import annotations

from .reader import read_docx, read_docx_to_json
from .writer import (
    write_docx,
    write_docx_from_json_file,
    patch_docx_template,
    inject_content_into_docx,
    inject_diagram_into_docx,
    insert_paragraph_at_anchor,
    insert_table_at_anchor,
)
from .presets import (
    apply_preset_to_document,
    load_preset,
    list_available_presets,
    build_administrative_header,
    build_administrative_signature_block,
)
from .advanced_engine import (
    inject_dynamic_page_numbers,
    format_figure_captions,
    rebuild_table_of_contents,
    sanitize_emojis_and_symbols,
    translate_vn_to_en_protected,
    safe_save_docx,
    VietnameseTypographySanitizer,
    sanitize_vietnamese_typography,
)
from .lists import ListContextTracker, apply_list_formatting, ensure_numbering_definitions
from .math import add_math_to_paragraph
from .mail_merge import (
    inspect_template_tokens,
    evaluate_condition,
    resolve_conditional_text,
    read_data_source,
    execute_mail_merge,
)
from .diff_engine import (
    RedlineDiffEngine,
    TrackChangeIdGenerator,
    tokenize_text,
    diff_token_sequences,
    compare_docx_documents,
)
from .post_processor import post_process_docx, calculate_heuristic_column_widths
from .design_system import (
    DocxTheme,
    get_theme,
    apply_document_typography,
    apply_run_font,
    resolve_document_font,
    build_cover_page,
    inject_native_toc,
    setup_header_footer,
    build_callout_box,
    build_code_card,
    format_table_modern_clean,
    detect_column_alignment,
    format_token_value,
    number_to_vietnamese_words,
    THEME_MODERN_TECH,
    THEME_EXECUTIVE_CLASSIC,
    THEME_NGHIDINH30,
)
from .toolkit import (
    polish_docx_document,
    merge_docx_files,
    split_docx_by_heading,
    apply_docx_watermark_and_hf,
    accept_revisions_and_clean_comments,
)
from core.writing_style import (
    analyze_docx_writing_style,
    apply_writing_style_to_document,
    apply_writing_style_to_docx,
    list_writing_styles,
)

__all__ = [
    "read_docx",
    "read_docx_to_json",
    "write_docx",
    "write_docx_from_json_file",
    "patch_docx_template",
    "inject_content_into_docx",
    "inject_diagram_into_docx",
    "insert_paragraph_at_anchor",
    "insert_table_at_anchor",
    "apply_document_typography",
    "apply_run_font",
    "resolve_document_font",
    "inject_dynamic_page_numbers",
    "format_figure_captions",
    "rebuild_table_of_contents",
    "sanitize_emojis_and_symbols",
    "translate_vn_to_en_protected",
    "safe_save_docx",
    "VietnameseTypographySanitizer",
    "sanitize_vietnamese_typography",
    "apply_preset_to_document",
    "load_preset",
    "list_available_presets",
    "build_administrative_header",
    "ListContextTracker",
    "apply_list_formatting",
    "ensure_numbering_definitions",
    "add_math_to_paragraph",
    "post_process_docx",
    "calculate_heuristic_column_widths",
    "inspect_template_tokens",
    "evaluate_condition",
    "resolve_conditional_text",
    "read_data_source",
    "execute_mail_merge",
    "RedlineDiffEngine",
    "TrackChangeIdGenerator",
    "tokenize_text",
    "diff_token_sequences",
    "compare_docx_documents",
    "number_to_vietnamese_words",
    "polish_docx_document",
    "merge_docx_files",
    "split_docx_by_heading",
    "apply_docx_watermark_and_hf",
    "analyze_docx_writing_style",
    "apply_writing_style_to_document",
    "apply_writing_style_to_docx",
    "list_writing_styles",
]
