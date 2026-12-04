# -*- coding: utf-8 -*-
"""
core.converter.pdf_toolkit — Backward-Compatible PDF Pro Toolkit Facade (v6.0).

Decomposed into:
- `core.converter.pdf_ops_basic`: Merge, split, rotate, watermark, compress, A4 normalize, giap-lai, reorganize, images<->PDF
- `core.converter.pdf_forms_tables`: Stamp signing, business badges, AcroForms, PDF->XLSX table extraction
- `core.converter.pdf_security`: True redaction, AES-256 protection, flatten/scrub, PKCS#7/PAdES signing & verification, PDF/A-2b
"""

from .pdf_ops_basic import merge_pdfs, _parse_page_ranges, split_pdf, rotate_and_clean_pdf, _find_system_font, _measure_text_width, _insert_textbox_autofit, stamp_watermark_pdf, compress_pdf, normalize_and_number_pdf, stamp_giap_lai_pdf, render_pdf_thumbnails, reorganize_pdf_pages, convert_images_to_pdf, export_pdf_to_images_zip, split_pdf_by_size, split_pdf_by_bookmarks
from .pdf_forms_tables import _resolve_signature_pages, sign_pdf_with_stamp, extract_pdf_tables_to_xlsx, inspect_pdf_form_fields, fill_pdf_form_fields, DYNAMIC_STAMP_PRESETS, _STAMP_COLORS, stamp_business_badge_pdf
from .pdf_security import SENSITIVE_PATTERNS, append_pdf_dss_dictionary, redact_sensitive_pdf, protect_pdf, flatten_and_sanitize_pdf, _extract_der_octet_length, _build_pkcs7_signature_hex, _patch_pdf_signature_byterange, _verify_sig_byterange_integrity, hmac_compare_digest, crypto_sign_pdf, verify_pdf_crypto_signature, _SRGB_ICC_CANDIDATES, _load_srgb_icc_profile, _audit_pdf_fonts, convert_to_pdfa


class PDFQuickToolkit:
    """Unified namespace facade for PDF Pro 20-Tool operations."""

    merge_pdfs = staticmethod(merge_pdfs)
    split_pdf = staticmethod(split_pdf)
    rotate_and_clean_pdf = staticmethod(rotate_and_clean_pdf)
    stamp_watermark_pdf = staticmethod(stamp_watermark_pdf)
    compress_pdf = staticmethod(compress_pdf)
    normalize_and_number_pdf = staticmethod(normalize_and_number_pdf)
    stamp_giap_lai_pdf = staticmethod(stamp_giap_lai_pdf)
    render_pdf_thumbnails = staticmethod(render_pdf_thumbnails)
    reorganize_pdf_pages = staticmethod(reorganize_pdf_pages)
    convert_images_to_pdf = staticmethod(convert_images_to_pdf)
    export_pdf_to_images_zip = staticmethod(export_pdf_to_images_zip)
    split_pdf_by_size = staticmethod(split_pdf_by_size)
    split_pdf_by_bookmarks = staticmethod(split_pdf_by_bookmarks)
    sign_pdf_with_stamp = staticmethod(sign_pdf_with_stamp)
    extract_pdf_tables_to_xlsx = staticmethod(extract_pdf_tables_to_xlsx)
    inspect_pdf_form_fields = staticmethod(inspect_pdf_form_fields)
    fill_pdf_form_fields = staticmethod(fill_pdf_form_fields)
    stamp_business_badge_pdf = staticmethod(stamp_business_badge_pdf)
    redact_sensitive_pdf = staticmethod(redact_sensitive_pdf)
    protect_pdf = staticmethod(protect_pdf)
    flatten_and_sanitize_pdf = staticmethod(flatten_and_sanitize_pdf)
    hmac_compare_digest = staticmethod(hmac_compare_digest)
    crypto_sign_pdf = staticmethod(crypto_sign_pdf)
    verify_pdf_crypto_signature = staticmethod(verify_pdf_crypto_signature)
    convert_to_pdfa = staticmethod(convert_to_pdfa)


__all__ = ['merge_pdfs', '_parse_page_ranges', 'split_pdf', 'rotate_and_clean_pdf', '_find_system_font', '_measure_text_width', '_insert_textbox_autofit', 'stamp_watermark_pdf', 'compress_pdf', 'normalize_and_number_pdf', 'stamp_giap_lai_pdf', 'render_pdf_thumbnails', 'reorganize_pdf_pages', 'convert_images_to_pdf', 'export_pdf_to_images_zip', 'split_pdf_by_size', 'split_pdf_by_bookmarks', '_resolve_signature_pages', 'sign_pdf_with_stamp', 'extract_pdf_tables_to_xlsx', 'inspect_pdf_form_fields', 'fill_pdf_form_fields', 'DYNAMIC_STAMP_PRESETS', '_STAMP_COLORS', 'stamp_business_badge_pdf', 'SENSITIVE_PATTERNS', 'redact_sensitive_pdf', 'protect_pdf', 'flatten_and_sanitize_pdf', '_extract_der_octet_length', '_build_pkcs7_signature_hex', '_patch_pdf_signature_byterange', '_verify_sig_byterange_integrity', 'hmac_compare_digest', 'append_pdf_dss_dictionary', 'crypto_sign_pdf', 'verify_pdf_crypto_signature', '_SRGB_ICC_CANDIDATES', '_load_srgb_icc_profile', '_audit_pdf_fonts', 'convert_to_pdfa', 'PDFQuickToolkit']
