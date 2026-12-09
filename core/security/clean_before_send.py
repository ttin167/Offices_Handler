# -*- coding: utf-8 -*-
"""
core.security.clean_before_send — 1-Click "Clean Before Send" Document Finalizer (v5.1.0).

Combines format-specific external-delivery safeguards into a single non-destructive call:
- DOCX / DOCM: Accept All Track Changes + Strip Comments + Deep CDR + Strip Author Metadata + Optional PII Redact.
- XLSX / XLSM: Strip Cell Comments + Unhide veryHidden Sheets + Optional Paste Values (AST) + Defuse Formula/DDE + Deep CDR + Strip Metadata.
- PDF: Flatten Annotations/Forms + Scrub Hidden Metadata + Optional ISO PDF/A-2b Conversion.
- PPTX / PPTM: Optional Strip Speaker Notes + Deep CDR + Strip Author Metadata + Optional Image Compression.
"""

from __future__ import annotations

import os
import shutil
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional


def clean_before_send(
    input_path: str,
    output_path: Optional[str] = None,
    redact_pii: bool = False,
    paste_excel_values: bool = False,
    strip_pptx_notes: bool = False,
    compress_pptx: bool = False,
    convert_pdfa: bool = False,
) -> Dict[str, Any]:
    """Run comprehensive format-aware sanitization and revision cleanup prior to external sharing."""
    src = Path(input_path)
    if not src.is_file():
        raise FileNotFoundError(f"Input document not found: {input_path}")

    ext = src.suffix.lower()
    out_ext = ".docx" if ext == ".docm" else (".xlsx" if ext == ".xlsm" else (".pptx" if ext == ".pptm" else ext))
    dst = Path(output_path) if output_path else src.with_name(f"{src.stem}_clean_send{out_ext}")
    dst.parent.mkdir(parents=True, exist_ok=True)

    actions_taken: List[str] = []
    details: Dict[str, Any] = {}
    tmp_dir = tempfile.mkdtemp(prefix="ag_clean_send_")

    try:
        from core.security.sanitizer import sanitize_document

        if ext in (".docx", ".docm"):
            from core.docx.toolkit import accept_revisions_and_clean_comments

            step1 = os.path.join(tmp_dir, f"{src.stem}_revclean{ext}")
            rev_res = accept_revisions_and_clean_comments(
                str(src), output_path=step1, accept_track_changes=True, strip_comments=True
            )
            details["revisions"] = rev_res
            actions_taken.append(
                f"Accept Track Changes ({rev_res['insertions_accepted']} ins, {rev_res['deletions_removed']} del) & Strip Comments ({rev_res['comment_parts_removed']} parts)"
            )

            san_res = sanitize_document(
                step1,
                output_path=str(dst),
                defuse_formulas=True,
                strip_metadata=True,
                unhide_sheets=False,
                deep_cdr=True,
                redact_pii=redact_pii,
            )
            details["sanitizer"] = san_res
            actions_taken.append("Deep CDR & Strip Author/Revision Metadata")
            if redact_pii:
                actions_taken.append("Smart Vietnamese PII Redaction")

        elif ext in (".xlsx", ".xlsm"):
            from core.xlsx.office_ops import cleanup_and_finalize_workbook

            step1 = os.path.join(tmp_dir, f"{src.stem}_preclean{ext}")
            fin_res = cleanup_and_finalize_workbook(
                str(src),
                remove_blank_rows=False,
                remove_blank_cols=False,
                paste_values=paste_excel_values,
                strip_comments=True,
                output_path=step1,
                all_sheets=True,
            )
            details["excel_finalize"] = fin_res
            actions_taken.append(f"Strip Excel Comments ({fin_res['comments_removed']})")
            if paste_excel_values:
                actions_taken.append(f"Paste Values offline AST ({fin_res['formulas_flattened']} formulas)")

            san_res = sanitize_document(
                step1,
                output_path=str(dst),
                defuse_formulas=not paste_excel_values,
                strip_metadata=True,
                unhide_sheets=True,
                deep_cdr=True,
                redact_pii=redact_pii,
            )
            details["sanitizer"] = san_res
            actions_taken.append("Deep CDR, Unhide Sheets & Strip Metadata")
            if redact_pii:
                actions_taken.append("Smart Vietnamese PII Redaction")

        elif ext == ".pdf":
            from core.converter.pdf_toolkit import convert_to_pdfa, flatten_and_sanitize_pdf

            step1 = os.path.join(tmp_dir, f"{src.stem}_flat.pdf")
            flat_res = flatten_and_sanitize_pdf(
                str(src),
                step1,
                flatten_vector=True,
                strict_raster=False,
                sanitize_metadata=True,
            )
            details["pdf_flatten"] = flat_res
            actions_taken.append("Flatten PDF Forms/Annotations & Scrub Hidden Metadata")

            step2 = os.path.join(tmp_dir, f"{src.stem}_cdr.pdf") if convert_pdfa else str(dst)
            san_res = sanitize_document(
                step1,
                output_path=step2,
                defuse_formulas=False,
                strip_metadata=True,
                unhide_sheets=False,
                deep_cdr=True,
                redact_pii=redact_pii,
            )
            details["sanitizer"] = san_res
            actions_taken.append("PDF Deep CDR & Metadata Scrub")
            if redact_pii:
                actions_taken.append("Smart Vietnamese PII Redaction in PDF")

            if convert_pdfa:
                pdfa_res = convert_to_pdfa(step2, str(dst), part=2, conformance="B")
                details["pdfa"] = pdfa_res
                actions_taken.append("Convert to ISO 19005-2 PDF/A-2b")

        elif ext in (".pptx", ".pptm"):
            work_src = str(src)
            if strip_pptx_notes:
                from pptx import Presentation
                from core.pptx.writer import safe_save_pptx

                prs = Presentation(work_src)
                cleared_notes = 0
                for slide in prs.slides:
                    if getattr(slide, "has_notes_slide", False):
                        ntf = getattr(slide.notes_slide, "notes_text_frame", None)
                        if ntf is not None and ntf.text.strip():
                            ntf.text = ""
                            cleared_notes += 1
                step_notes = os.path.join(tmp_dir, f"{src.stem}_nonotes{ext}")
                safe_save_pptx(prs, step_notes)
                work_src = step_notes
                actions_taken.append(f"Strip Speaker Notes ({cleared_notes} slides)")

            if compress_pptx:
                from core.pptx.toolkit import compress_pptx_images

                step_cmp = os.path.join(tmp_dir, f"{src.stem}_cmp{ext}")
                cmp_res = compress_pptx_images(work_src, output_path=step_cmp)
                details["pptx_compress"] = cmp_res
                work_src = step_cmp
                actions_taken.append(f"Compress PPTX Media (-{cmp_res['saved_percent']}%)")

            san_res = sanitize_document(
                work_src,
                output_path=str(dst),
                defuse_formulas=False,
                strip_metadata=True,
                unhide_sheets=False,
                deep_cdr=True,
                redact_pii=redact_pii,
            )
            details["sanitizer"] = san_res
            actions_taken.append("Deep CDR & Strip PPTX Metadata")

        else:
            san_res = sanitize_document(
                str(src),
                output_path=str(dst),
                defuse_formulas=True,
                strip_metadata=True,
                unhide_sheets=True,
                deep_cdr=True,
                redact_pii=redact_pii,
            )
            details["sanitizer"] = san_res
            actions_taken.append("Standard Document Sanitization & Metadata Scrub")

        if not dst.is_file():
            # Some sanitizer paths may return alternate promoted filename
            cand = details.get("sanitizer", {}).get("output_file")
            if cand and os.path.isfile(cand):
                shutil.copy2(cand, str(dst))
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    return {
        "ok": True,
        "success": True,
        "input_path": str(src),
        "output_path": str(dst),
        "format": out_ext.lstrip("."),
        "actions_taken": actions_taken,
        "details": details,
    }
