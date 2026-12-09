# -*- coding: utf-8 -*-
"""
core.docx.oxml_helpers — Shared OpenXML Invariant Helpers for Word Documents.

Centralizes enforcement of mandatory Word OpenXML invariants across
`core.docx.writer`, `core.docx.post_processor`, and `core.docx.toolkit`:
- ERR_DOCX_001 (The Last Paragraph Rule): Every `<w:tc>` ends with `<w:p>`.
- ERR_DOCX_003 (Multi-Page Table Flags): `<w:cantSplit/>` and `<w:tblHeader/>`.
- ERR_DOCX_005 (Printable Margin Overflow): Lock aspect ratio and clamp inline
  shape widths inside the section printable width (`<= 14.5 cm` on A4).
"""

from __future__ import annotations

from typing import Any, Dict

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

__all__ = [
    "ensure_cell_trailing_paragraph",
    "apply_row_pagination_flags",
    "clamp_inline_images_to_printable_width",
    "enforce_document_table_and_image_invariants",
]


def ensure_cell_trailing_paragraph(tc_elem: Any) -> bool:
    """
    ERR_DOCX_001 (The Last Paragraph Rule):
    Ensure `<w:tc>` contains at least one child and terminates with `<w:p>`.
    Returns True if a trailing `<w:p>` element was appended.
    """
    w_p = qn("w:p")
    if len(tc_elem) == 0 or tc_elem[-1].tag != w_p:
        tc_elem.append(OxmlElement("w:p"))
        return True
    return False


def apply_row_pagination_flags(
    tr_elem: Any,
    *,
    is_header: bool = False,
    cant_split: bool = True,
    relax_exact_height: bool = False,
) -> None:
    """
    ERR_DOCX_003 (Multi-Page Table Flags):
    Ensure `<w:trPr>` carries `<w:cantSplit/>` and (when `is_header=True`)
    `<w:tblHeader/>`. Optionally relaxes `w:hRule="exact"` to `"atLeast"`.
    """
    tr_pr = tr_elem.get_or_add_trPr()
    if cant_split and tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))
    if is_header and tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))
    if relax_exact_height:
        tr_height = tr_pr.find(qn("w:trHeight"))
        if tr_height is not None and tr_height.get(qn("w:hRule")) == "exact":
            tr_height.set(qn("w:hRule"), "atLeast")


def clamp_inline_images_to_printable_width(
    doc: Any,
    *,
    min_width_cm: float = 10.0,
    max_width_cm: float = 14.5,
) -> int:
    """
    ERR_DOCX_005 (Printable Margin Overflow):
    Clamp inline shapes so width never exceeds `page_width - left_margin - right_margin`
    (capped at `max_width_cm`) while preserving aspect ratio.
    """
    if not getattr(doc, "sections", None):
        return 0

    sec = doc.sections[0]
    pw = int(sec.page_width or Cm(21.0))
    lm = int(sec.left_margin or Cm(3.0))
    rm = int(sec.right_margin or Cm(1.5))
    printable_w = pw - lm - rm
    if printable_w <= 0:
        printable_w = int(Cm(max_width_cm))
    max_w_emu = min(int(Cm(max_width_cm)), printable_w)

    clamped = 0
    for shape in getattr(doc, "inline_shapes", ()):
        try:
            if shape.width and shape.width > max_w_emu and shape.width > 0:
                ratio = max_w_emu / float(shape.width)
                shape.width = max_w_emu
                if shape.height:
                    shape.height = int(shape.height * ratio)
                clamped += 1
        except Exception:
            continue
    return clamped


def enforce_document_table_and_image_invariants(doc: Any) -> Dict[str, int]:
    """
    Enforce ERR_DOCX_001, ERR_DOCX_003, and ERR_DOCX_005 across an entire Document.
    """
    tables_fixed = 0
    cells_repaired = 0

    for tbl in getattr(doc, "tables", ()):
        if not tbl.rows:
            continue
        tables_fixed += 1
        for r_idx, row in enumerate(tbl.rows):
            apply_row_pagination_flags(row._tr, is_header=(r_idx == 0), cant_split=True)
            for cell in row.cells:
                if ensure_cell_trailing_paragraph(cell._tc):
                    cells_repaired += 1

    images_clamped = clamp_inline_images_to_printable_width(doc)
    return {
        "tables_fixed": tables_fixed,
        "cells_repaired": cells_repaired,
        "images_clamped": images_clamped,
    }
