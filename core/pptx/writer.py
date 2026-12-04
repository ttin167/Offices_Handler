"""
core.pptx.writer — Backward-Compatible Presentation Writer Facade (v6.0).

Decomposed into:
- `core.pptx.themes`: Palettes & asset aliases
- `core.pptx.openxml_text`: Run-level formatting (`PPTX_INV_09/10`), sanitization & headers
- `core.pptx.slide_builders`: Title, Content, Two-Column, Diagram, Mockup, Cards & Table slides
- `core.pptx.layouts`: KPI Summary, Timeline, SWOT, Process Chevron & `write_pptx_from_spec`
"""

from __future__ import annotations

from .themes import BASE_DIR, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN, THEMES, get_theme, ILLUSTRATION_ALIASES, _resolve_asset_path
from .openxml_text import A_NS, set_paragraph_text_clean, sanitize_openxml_presentation, safe_save_pptx, init_presentation, _apply_slide_background, _calculate_image_fit, _format_bullet_paragraph, _clean_slide_content, _update_slide_number, _prepare_slide, _add_slide_header
from .slide_builders import add_title_slide, add_chapter_slide, add_content_slide, add_two_column_slide, _render_device_mockup, add_mockup_slide, add_split_mockup_slide, add_diagram_slide, add_split_diagram_slide, add_dual_diagram_slide, add_metrics_summary_slide, add_thank_you_slide, add_kpi_cards_slide, add_grid_cards_slide, add_table_slide, paginate_slide_specs
from .layouts import add_kpi_summary_slide, add_timeline_roadmap_slide, add_swot_matrix_slide, add_process_chevron_slide, write_pptx_from_spec

__all__ = ['BASE_DIR', 'SLIDE_WIDTH_IN', 'SLIDE_HEIGHT_IN', 'THEMES', 'get_theme', 'ILLUSTRATION_ALIASES', '_resolve_asset_path', 'A_NS', 'set_paragraph_text_clean', 'sanitize_openxml_presentation', 'safe_save_pptx', 'init_presentation', '_apply_slide_background', '_calculate_image_fit', '_format_bullet_paragraph', '_clean_slide_content', '_update_slide_number', '_prepare_slide', '_add_slide_header', 'add_title_slide', 'add_chapter_slide', 'add_content_slide', 'add_two_column_slide', '_render_device_mockup', 'add_mockup_slide', 'add_split_mockup_slide', 'add_diagram_slide', 'add_split_diagram_slide', 'add_dual_diagram_slide', 'add_metrics_summary_slide', 'add_thank_you_slide', 'add_kpi_cards_slide', 'add_grid_cards_slide', 'add_table_slide', 'paginate_slide_specs', 'add_kpi_summary_slide', 'add_timeline_roadmap_slide', 'add_swot_matrix_slide', 'add_process_chevron_slide', 'write_pptx_from_spec']
