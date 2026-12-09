# -*- coding: utf-8 -*-
"""core.converter.pdf_security — Redaction, Encryption, Flatten/CDR, PAdES Crypto Sign & PDF/A."""

import base64
import datetime
import html
import io
import math
import os
import re
import shutil
import sys
import tempfile
import zipfile
from typing import Any, Dict, List, Optional, Set, Tuple, Union

from PIL import Image, ImageCms, ImageOps

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None  # type: ignore

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore

try:
    from core.xlsx.writer import apply_worksheet_print_setup
except ImportError:
    apply_worksheet_print_setup = None  # type: ignore

from .pdf_ops_basic import (
    _find_system_font,
    _insert_textbox_autofit,
    _measure_text_width,
)
from .pdf_forms_tables import _resolve_signature_pages, sign_pdf_with_stamp

SENSITIVE_PATTERNS: Dict[str, str] = {
    "cccd": r"\b0\d{11}\b|\b\d{9}\b",
    "phone": r"(?:\+84|0)(?:3[2-9]|5[2689]|7[06-9]|8[1-9]|9[0-9])\d{7}\b",
    "email": r"\b[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+\b",
    "bank_card": r"\b(?:\d{4}[ -]?){3}\d{4}\b|\b\d{10,19}\b",
    "salary": r"\b\d{1,3}(?:\.\d{3}){1,3}\s*(?:VNĐ|VND|đ| đồng)\b",
}


def redact_sensitive_pdf(
    pdf_path: str,
    output_path: str,
    patterns: Optional[List[str]] = None,
    custom_terms: Optional[List[str]] = None,
    rect_list: Optional[List[Dict[str, Any]]] = None,
    fill_color: Tuple[float, float, float] = (0.0, 0.0, 0.0),
) -> Dict[str, Any]:
    """
    Permanently redacts sensitive information (CCCD, phone, email, bank card,
    custom keywords, or specified bounding boxes) from a PDF document.
    Deletes underlying character bytes and raster image pixels (True Redaction).
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)
    total_redactions = 0
    pages_affected: set[int] = set()
    matched_categories: Dict[str, int] = {}

    # Compile regex patterns
    active_patterns: List[Tuple[str, re.Pattern]] = []
    if patterns:
        for p in patterns:
            key = p.lower().strip()
            regex_str = SENSITIVE_PATTERNS.get(key, p)
            try:
                active_patterns.append((key, re.compile(regex_str, re.IGNORECASE)))
            except re.error:
                continue

    # Process each page
    for pno in range(len(doc)):
        page = doc[pno]
        page_text = page.get_text()
        page_had_redaction = False

        # 1. Search by Regex patterns
        for cat_name, rx in active_patterns:
            matches = rx.findall(page_text)
            for m in matches:
                m_str = m.strip() if isinstance(m, str) else str(m)
                if not m_str or len(m_str) < 3:
                    continue
                rects = page.search_for(m_str)
                for r in rects:
                    page.add_redact_annot(r, fill=fill_color)
                    total_redactions += 1
                    page_had_redaction = True
                    matched_categories[cat_name] = matched_categories.get(cat_name, 0) + 1

        # 2. Search by custom terms
        if custom_terms:
            for term in custom_terms:
                t_clean = term.strip()
                if not t_clean:
                    continue
                rects = page.search_for(t_clean)
                for r in rects:
                    page.add_redact_annot(r, fill=fill_color)
                    total_redactions += 1
                    page_had_redaction = True
                    matched_categories["custom_terms"] = matched_categories.get("custom_terms", 0) + 1

        # 3. Explicit coordinate rects
        if rect_list:
            for item in rect_list:
                item_page = item.get("page", 1) - 1
                if item_page == pno:
                    r = fitz.Rect(item["x0"], item["y0"], item["x1"], item["y1"])
                    page.add_redact_annot(r, fill=fill_color)
                    total_redactions += 1
                    page_had_redaction = True
                    matched_categories["coordinates"] = matched_categories.get("coordinates", 0) + 1

        # Apply redactions to cut both text and underlying image pixels
        if page_had_redaction:
            pages_affected.add(pno + 1)
            try:
                page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
            except (AttributeError, TypeError):
                page.apply_redactions()

    doc.save(dest, garbage=4, deflate=True, clean=True)
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "total_redactions": total_redactions,
        "pages_affected_count": len(pages_affected),
        "pages_affected": sorted(list(pages_affected)),
        "categories_breakdown": matched_categories,
    }


def protect_pdf(
    pdf_path: str,
    output_path: str,
    user_password: Optional[str] = None,
    owner_password: Optional[str] = None,
    allow_print: bool = True,
    allow_copy: bool = False,
    allow_modify: bool = False,
    allow_annotate: bool = False,
) -> Dict[str, Any]:
    """
    Encrypts a PDF using military-grade AES-256 encryption with separate User/Owner
    passwords and explicit feature permissions.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(src)

    # Calculate standard permission bits
    perm = 0
    if allow_print:
        perm |= fitz.PDF_PERM_PRINT
    if allow_copy:
        perm |= fitz.PDF_PERM_COPY
    if allow_modify:
        perm |= fitz.PDF_PERM_MODIFY
    if allow_annotate:
        perm |= fitz.PDF_PERM_ANNOTATE

    u_pw = user_password or ""
    o_pw = owner_password or user_password or "AdminSecret#2026"

    doc.save(
        dest,
        encryption=fitz.PDF_ENCRYPT_AES_256,
        user_pw=u_pw,
        owner_pw=o_pw,
        permissions=perm,
        garbage=3,
        deflate=True,
    )
    doc.close()

    return {
        "success": True,
        "output_path": dest,
        "encryption": "AES-256",
        "has_user_password": bool(user_password),
        "has_owner_password": bool(owner_password),
        "permissions": {
            "allow_print": allow_print,
            "allow_copy": allow_copy,
            "allow_modify": allow_modify,
            "allow_annotate": allow_annotate,
        },
    }


def flatten_and_sanitize_pdf(
    pdf_path: str,
    output_path: str,
    flatten_vector: bool = True,
    strict_raster: bool = False,
    sanitize_metadata: bool = True,
    raster_dpi: int = 200,
) -> Dict[str, Any]:
    """
    Hardens a PDF against tampering:
    1. flatten_vector: calls doc.bake(annots=True, widgets=True) to lock forms, fields & stamps into vector stream.
    2. strict_raster: if True, rasterizes each page to high-res images and re-assembles into an un-editable static image PDF.
    3. sanitize_metadata: strips title, author, producer, creation/mod dates, XMP XML, and scrubs attached/embedded files.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    if strict_raster:
        # Strict Raster Flattening: Render each page to image and rebuild PDF via staging file
        src_doc = fitz.open(src)
        new_doc = fitz.open()
        staged_tmp: Optional[str] = None
        try:
            matrix = fitz.Matrix(raster_dpi / 72.0, raster_dpi / 72.0)

            for pno in range(len(src_doc)):
                page = src_doc[pno]
                pw, ph = page.rect.width, page.rect.height
                pix = page.get_pixmap(matrix=matrix, alpha=False)
                img_bytes = pix.tobytes("png")

                new_page = new_doc.new_page(width=pw, height=ph)
                new_page.insert_image(fitz.Rect(0, 0, pw, ph), stream=img_bytes)

            if sanitize_metadata:
                new_doc.set_metadata({})
                try:
                    new_doc.del_xml_metadata()
                except Exception:
                    pass
                new_doc.scrub(attached_files=True, clean_pages=True, embedded_files=True, metadata=True, xml_metadata=True)

            total_pages = len(new_doc)
            fd_r, staged_tmp = tempfile.mkstemp(prefix=".flat_raster_", suffix=".pdf", dir=out_dir or ".")
            os.close(fd_r)
            new_doc.save(staged_tmp, garbage=4, deflate=True)
        finally:
            try:
                src_doc.close()
            except Exception:
                pass
            try:
                new_doc.close()
            except Exception:
                pass

        try:
            os.replace(staged_tmp, dest)
            staged_tmp = None
        finally:
            if staged_tmp and os.path.exists(staged_tmp):
                try:
                    os.remove(staged_tmp)
                except OSError:
                    pass

        return {
            "success": True,
            "output_path": dest,
            "filename": os.path.basename(dest),
            "mode": "strict_raster",
            "total_pages": total_pages,
            "sanitized": sanitize_metadata,
        }

    # Vector Flattening Mode (staged save for safe src == dest operation)
    doc = fitz.open(src)
    staged_tmp = None
    try:
        if flatten_vector:
            try:
                doc.bake(annots=True, widgets=True)
            except Exception as e:
                raise RuntimeError(f"Failed to flatten PDF vectors/widgets (doc.bake): {e}") from e

        if sanitize_metadata:
            doc.set_metadata({})
            try:
                doc.del_xml_metadata()
            except Exception:
                pass
            doc.scrub(attached_files=True, clean_pages=True, embedded_files=True, metadata=True, xml_metadata=True)

        total_pages = len(doc)
        fd_v, staged_tmp = tempfile.mkstemp(prefix=".flat_vec_", suffix=".pdf", dir=out_dir or ".")
        os.close(fd_v)
        doc.save(staged_tmp, garbage=4, deflate=True)
    finally:
        try:
            doc.close()
        except Exception:
            pass

    try:
        os.replace(staged_tmp, dest)
        staged_tmp = None
    finally:
        if staged_tmp and os.path.exists(staged_tmp):
            try:
                os.remove(staged_tmp)
            except OSError:
                pass

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "mode": "vector_bake",
        "total_pages": total_pages,
        "sanitized": sanitize_metadata,
    }


def _extract_der_octet_length(raw_padded: bytes) -> bytes:
    """Trim trailing zero padding from a fixed-size DER signature buffer using ASN.1 TLV header."""
    if len(raw_padded) < 2 or raw_padded[0] != 0x30:
        return raw_padded.rstrip(b"\x00")
    first_len = raw_padded[1]
    if first_len < 0x80:
        total_len = 2 + first_len
    else:
        num_octets = first_len & 0x7F
        if num_octets == 0 or 2 + num_octets > len(raw_padded):
            return raw_padded.rstrip(b"\x00")
        content_len = int.from_bytes(raw_padded[2 : 2 + num_octets], "big")
        total_len = 2 + num_octets + content_len
    return raw_padded[:total_len] if total_len <= len(raw_padded) else raw_padded.rstrip(b"\x00")


def _build_pkcs7_signature_hex(
    signed_bytes: bytes,
    pfx_path: str,
    pfx_password: Optional[str],
    target_hex_len: int,
) -> Tuple[str, Optional[str], Optional[str]]:
    """
    Sign `signed_bytes` using a PKCS#12 (.pfx/.p12) private key and X.509 certificate,
    producing a padded hex string of DER-encoded PKCS#7 detached SignedData.
    Fails closed by raising explicit exceptions rather than silently downgrading.
    """
    if not pfx_path or not os.path.isfile(os.path.abspath(pfx_path)):
        raise FileNotFoundError(
            f"PKCS#12 (.pfx/.p12) certificate file not found: {pfx_path!r}"
        )

    try:
        from cryptography.hazmat.primitives import hashes, serialization
        from cryptography.hazmat.primitives.serialization import pkcs12, pkcs7
        from cryptography.x509.oid import NameOID
    except ImportError as exc:
        raise RuntimeError(
            "cryptography library is required for PKCS#7 X.509 signing with pfx_path."
        ) from exc

    with open(os.path.abspath(pfx_path), "rb") as pf:
        pfx_data = pf.read()
    pwd_bytes = pfx_password.encode("utf-8") if pfx_password else None
    private_key, certificate, _ = pkcs12.load_key_and_certificates(pfx_data, pwd_bytes)
    if private_key is None or certificate is None:
        raise ValueError(
            "PKCS#12 (.pfx/.p12) file does not contain both a private key and signing certificate."
        )

    cert_serial = format(certificate.serial_number, "X")
    cn_attrs = certificate.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
    cert_subject = str(cn_attrs[0].value) if cn_attrs else None

    der_sig = (
        pkcs7.PKCS7SignatureBuilder()
        .set_data(signed_bytes)
        .add_signer(certificate, private_key, hashes.SHA256())
        .sign(
            serialization.Encoding.DER,
            [pkcs7.PKCS7Options.DetachedSignature, pkcs7.PKCS7Options.Binary],
        )
    )
    hex_sig = der_sig.hex().upper()
    if len(hex_sig) > target_hex_len:
        raise ValueError(
            f"PKCS#7 DER payload ({len(hex_sig)} hex chars) exceeds reserved buffer ({target_hex_len})."
        )
    return hex_sig.ljust(target_hex_len, "0"), cert_subject, cert_serial


def _patch_pdf_signature_byterange(
    pdf_path: str,
    contents_sentinel: bytes,
    pfx_path: Optional[str],
    pfx_password: Optional[str],
    seal_key_seed: str,
    cert_thumbprint: Optional[str] = None,
    pkcs11_library: Optional[str] = None,
    pkcs11_pin: Optional[str] = None,
    tsa_url: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Patch reserved fixed-width /ByteRange and /Contents placeholders in a saved PDF
    so /ByteRange covers exact byte offsets around `/Contents <...>` without altering
    file length or xref offsets.
    """
    import hashlib
    import hmac

    with open(pdf_path, "rb") as f:
        pdf_bytes = bytearray(f.read())

    br_pattern = re.compile(rb"/ByteRange\s*\[\s*1000000000\s+1000000001\s+1000000002\s+1000000003\s*\]")
    br_match = br_pattern.search(pdf_bytes)
    c_marker = b"<" + contents_sentinel + b">"
    c_idx = pdf_bytes.find(c_marker)
    if br_match is None or c_idx == -1:
        raise RuntimeError("Failed to locate reserved /ByteRange or /Contents markers in saved PDF.")

    c_end_idx = c_idx + len(c_marker)
    total_len = len(pdf_bytes)
    byte_range = [0, c_idx, c_end_idx, total_len - c_end_idx]

    br_orig = br_match.group(0)
    br_inner = f"[{byte_range[0]:10d} {byte_range[1]:10d} {byte_range[2]:10d} {byte_range[3]:10d}]".encode("ascii")
    prefix = br_orig[: br_orig.find(b"[")]
    br_patched = (prefix + br_inner).ljust(len(br_orig), b" ")
    if len(br_patched) != len(br_orig):
        # Preserve exact byte length: trim whitespace after '[' if serializer omitted spaces
        max_inner_len = len(br_orig) - len(prefix)
        compact_inner = f"[{byte_range[0]} {byte_range[1]} {byte_range[2]} {byte_range[3]}]".encode("ascii")
        if len(compact_inner) > max_inner_len:
            raise RuntimeError("Reserved /ByteRange placeholder is too narrow for PDF offsets.")
        br_patched = prefix + compact_inner[:-1] + (b" " * (max_inner_len - len(compact_inner))) + b"]"

    pdf_bytes[br_match.start() : br_match.end()] = br_patched

    signed_bytes = bytes(pdf_bytes[:c_idx]) + bytes(pdf_bytes[c_end_idx:])
    signed_sha256 = hashlib.sha256(signed_bytes).hexdigest()
    target_hex_len = len(contents_sentinel)

    sig_mode = "hmac_integrity_seal"
    pkcs7_hex, cert_subj, cert_ser = (None, None, None)
    if cert_thumbprint:
        from core.security.win_cert_signer import sign_pdf_digest_windows_store

        pkcs7_hex, cert_subj, cert_ser = sign_pdf_digest_windows_store(
            signed_bytes, cert_thumbprint, target_hex_len=target_hex_len
        )
        sig_mode = "win_store_usb_token"
    elif pkcs11_library:
        from core.security.win_cert_signer import sign_pdf_digest_pkcs11

        pkcs7_hex, cert_subj, cert_ser = sign_pdf_digest_pkcs11(
            signed_bytes,
            pkcs11_library,
            pkcs11_pin or "",
            target_hex_len=target_hex_len,
        )
        sig_mode = "pkcs11_token"
    elif pfx_path:
        pkcs7_hex, cert_subj, cert_ser = _build_pkcs7_signature_hex(
            signed_bytes, pfx_path, pfx_password, target_hex_len
        )
        if not pkcs7_hex:
            raise RuntimeError(
                "PKCS#7 X.509 signing returned empty payload; refusing to downgrade to HMAC seal."
            )
        sig_mode = "pkcs7_x509"

    if pkcs7_hex:
        payload_hex = pkcs7_hex
    elif pfx_path:
        raise RuntimeError(
            "PKCS#7 X.509 signing did not produce a detached signature; refusing HMAC downgrade."
        )
    else:
        seal_key = seal_key_seed.encode("utf-8")
        hmac_sig = hmac.new(seal_key, signed_bytes, hashlib.sha256).hexdigest().upper()
        payload_hex = (signed_sha256.upper() + hmac_sig).ljust(target_hex_len, "0")

    pdf_bytes[c_idx + 1 : c_end_idx - 1] = payload_hex.encode("ascii")
    with open(pdf_path, "wb") as f:
        f.write(pdf_bytes)

    tsa_info: Optional[Dict[str, Any]] = None
    if tsa_url:
        try:
            from core.security.win_cert_signer import request_rfc3161_timestamp

            tsa_res = request_rfc3161_timestamp(signed_bytes, tsa_url)
            tsa_info = {
                "tsa_url": tsa_url,
                "tsa_ok": bool(tsa_res.get("ok")),
                "tsa_bytes": len(tsa_res.get("response_der") or b""),
                "tsa_error": tsa_res.get("error"),
            }
        except Exception as exc:
            tsa_info = {"tsa_url": tsa_url, "tsa_ok": False, "tsa_error": str(exc)}

    return {
        "byte_range": byte_range,
        "signed_sha256": signed_sha256,
        "signature_mode": sig_mode,
        "cert_subject": cert_subj,
        "cert_serial": cert_ser,
        "tsa": tsa_info,
    }


def _verify_sig_byterange_integrity(
    raw_pdf: bytes,
    obj_str: str,
    subfilter: str,
) -> Dict[str, Any]:
    """
    Verify /ByteRange bounds and SHA-256 / PKCS#7 integrity for a PDF signature dictionary.
    Returns dict with byte_range, integrity_verified, tamper_detected, verification_mode.
    """
    import hashlib

    serial_m = re.search(r"/CertSerial\s*\(([^)]*)\)", obj_str)
    br_obj_m = re.search(r"/ByteRange\s*\[\s*(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*\]", obj_str)
    if not br_obj_m:
        return {
            "byte_range": [],
            "integrity_verified": False,
            "tamper_detected": False,
            "verification_mode": "metadata_only_no_byterange",
        }

    br_vals = [int(br_obj_m.group(i)) for i in range(1, 5)]
    if br_vals == [0, 0, 0, 0]:
        return {
            "byte_range": br_vals,
            "integrity_verified": False,
            "tamper_detected": False,
            "verification_mode": "legacy_placeholder_byterange",
        }

    a, b, c, d = br_vals
    file_len = len(raw_pdf)
    if a != 0 or b <= 0 or c <= b or d < 0 or (c + d) != file_len:
        return {
            "byte_range": br_vals,
            "integrity_verified": False,
            "tamper_detected": True,
            "verification_mode": "byterange_mismatch",
        }

    if raw_pdf[b : b + 1] != b"<" or raw_pdf[c - 1 : c] != b">":
        return {
            "byte_range": br_vals,
            "integrity_verified": False,
            "tamper_detected": True,
            "verification_mode": "contents_boundary_mismatch",
        }

    # Verify serialized /CertSerial exists (PyMuPDF may omit space before '(')
    if serial_m:
        serial_pat = rb"/CertSerial\s*\(" + re.escape(serial_m.group(1).encode("ascii", errors="ignore")) + rb"\)"
        if not re.search(serial_pat, raw_pdf):
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": True,
                "verification_mode": "missing_serial_anchor",
            }

    contents_hex = raw_pdf[b + 1 : c - 1].decode("ascii", errors="ignore").strip()
    signed_bytes = raw_pdf[a : a + b] + raw_pdf[c : c + d]
    actual_sha256 = hashlib.sha256(signed_bytes).hexdigest().lower()

    if "adbe.pkcs7" in subfilter.lower():
        try:
            der_bytes = _extract_der_octet_length(bytes.fromhex(contents_hex))
        except Exception:
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": True,
                "verification_mode": "pkcs7_der_corrupt",
                "computed_sha256": actual_sha256,
            }

        if sys.platform == "win32":
            try:
                from core.security.win_cert_signer import verify_pkcs7_detached_windows

                win_res = verify_pkcs7_detached_windows(signed_bytes, der_bytes)
                if win_res.get("supported"):
                    return {
                        "byte_range": br_vals,
                        "integrity_verified": bool(win_res.get("integrity_verified")),
                        "tamper_detected": bool(win_res.get("tamper_detected")),
                        "verification_mode": win_res.get("verification_mode", "pkcs7_win_cryptoapi_verified"),
                        "signer_cert_subject": win_res.get("signer_cert_subject"),
                        "signer_cert_serial": win_res.get("signer_cert_serial"),
                        "computed_sha256": actual_sha256,
                    }
            except Exception:
                return {
                    "byte_range": br_vals,
                    "integrity_verified": False,
                    "tamper_detected": False,
                    "verification_mode": "pkcs7_win_cryptoapi_error",
                    "computed_sha256": actual_sha256,
                }

        try:
            from cryptography.hazmat.primitives.serialization import pkcs7

            certs = pkcs7.load_der_pkcs7_certificates(der_bytes)
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": False,
                "verification_mode": "pkcs7_crypto_verification_unavailable",
                "embedded_certs": len(certs),
                "computed_sha256": actual_sha256,
            }
        except ImportError:
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": False,
                "verification_mode": "pkcs7_cryptography_missing",
                "computed_sha256": actual_sha256,
            }
        except Exception:
            return {
                "byte_range": br_vals,
                "integrity_verified": False,
                "tamper_detected": True,
                "verification_mode": "pkcs7_der_corrupt",
                "computed_sha256": actual_sha256,
            }

    embedded_sha256 = contents_hex[:64].lower()
    digest_matches = len(embedded_sha256) == 64 and hmac_compare_digest(embedded_sha256, actual_sha256)
    return {
        "byte_range": br_vals,
        "integrity_verified": digest_matches,
        "tamper_detected": not digest_matches,
        "verification_mode": "byterange_sha256_seal",
        "computed_sha256": actual_sha256,
    }


def hmac_compare_digest(a: str, b: str) -> bool:
    import hmac

    return hmac.compare_digest(a, b)


def append_pdf_dss_dictionary(
    doc: Any,
    *,
    certs_der: Optional[List[bytes]] = None,
    crls_der: Optional[List[bytes]] = None,
    ocsps_der: Optional[List[bytes]] = None,
    vri_key: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Create and attach an ISO 32000-2 / PAdES-LTV `/DSS` (Document Security Store)
    dictionary in the PDF Catalog (`Certs`, `CRLs`, `OCSPs`, and `/VRI` entries)
    so signature verification works offline long-term (PAdES-LTV).
    """
    def _create_stream_xref(payload: bytes) -> int:
        xref_id = doc.get_new_xref()
        doc.update_object(xref_id, "<< >>")
        doc.update_stream(xref_id, payload)
        return xref_id

    cert_refs = [f"{_create_stream_xref(b)} 0 R" for b in (certs_der or []) if b]
    crl_refs = [f"{_create_stream_xref(b)} 0 R" for b in (crls_der or []) if b]
    ocsp_refs = [f"{_create_stream_xref(b)} 0 R" for b in (ocsps_der or []) if b]

    dss_parts = ["<< /Type /DSS"]
    if cert_refs:
        dss_parts.append(f"/Certs [{' '.join(cert_refs)}]")
    else:
        dss_parts.append("/Certs []")
    if crl_refs:
        dss_parts.append(f"/CRLs [{' '.join(crl_refs)}]")
    if ocsp_refs:
        dss_parts.append(f"/OCSPs [{' '.join(ocsp_refs)}]")

    if vri_key:
        vri_entry = [f"/TU (D:{datetime.datetime.now(datetime.timezone.utc).strftime('%Y%m%d%H%M%SZ')})"]
        if cert_refs:
            vri_entry.append(f"/Cert [{' '.join(cert_refs)}]")
        vri_xref = doc.get_new_xref()
        doc.update_object(vri_xref, f"<< /{(vri_key or '').upper()} << {' '.join(vri_entry)} >> >>")
        dss_parts.append(f"/VRI {vri_xref} 0 R")

    dss_parts.append(">>")
    dss_xref = doc.get_new_xref()
    doc.update_object(dss_xref, " ".join(dss_parts))

    cat_xref = doc.pdf_catalog()
    doc.xref_set_key(cat_xref, "DSS", f"{dss_xref} 0 R")
    doc.xref_set_key(cat_xref, "Extensions", "<< /ADBE << /BaseVersion /1.7 /ExtensionLevel 8 >> >>")

    return {
        "dss_xref": dss_xref,
        "certs_count": len(cert_refs),
        "crls_count": len(crl_refs),
        "ocsps_count": len(ocsp_refs),
    }


def _escape_pdf_literal(val: str) -> str:
    """Escape backslashes and parentheses inside a PDF literal string `(...)`."""
    return (
        str(val or "")
        .replace("\\", "\\\\")
        .replace("(", "\\(")
        .replace(")", "\\)")
        .replace("\r", "\\r")
        .replace("\n", "\\n")
    )


def _attach_sig_to_acroform(doc: "fitz.Document", cat_xref: int, sig_xref: int) -> None:
    """Attach sig_xref into Catalog /AcroForm /Fields while preserving existing form fields/signatures."""
    sig_ref = f"{sig_xref} 0 R"
    ac_type, ac_val = doc.xref_get_key(cat_xref, "AcroForm")
    if ac_type == "null":
        doc.xref_set_key(cat_xref, "AcroForm", f"<< /SigFlags 3 /Fields [{sig_ref}] >>")
        return

    acro_host_xref = cat_xref
    fields_key = "AcroForm/Fields"
    sigflags_key = "AcroForm/SigFlags"
    if ac_type == "xref":
        m_ref = re.match(r"(\d+)\s+0\s+R", ac_val.strip())
        if m_ref:
            acro_host_xref = int(m_ref.group(1))
            fields_key = "Fields"
            sigflags_key = "SigFlags"

    existing_refs: List[str] = []
    try:
        f_type, f_val = doc.xref_get_key(acro_host_xref, fields_key)
        if f_type == "xref":
            m_f = re.match(r"(\d+)\s+0\s+R", f_val.strip())
            if m_f:
                f_val = doc.xref_object(int(m_f.group(1)), compressed=False)
                f_type = "array"
        if f_type == "array" and f_val:
            for m_item in re.finditer(r"\d+\s+0\s+R", f_val):
                existing_refs.append(m_item.group(0))
    except Exception:
        existing_refs = []

    if sig_ref not in existing_refs:
        existing_refs.append(sig_ref)

    doc.xref_set_key(acro_host_xref, sigflags_key, "3")
    doc.xref_set_key(acro_host_xref, fields_key, f"[{' '.join(existing_refs)}]")


def crypto_sign_pdf(
    pdf_path: Optional[str] = None,
    output_path: Optional[str] = None,
    signer_name: str = "Antigravity Authority",
    reason: str = "Phê duyệt & Xác thực tài liệu (PAdES/PKCS#7)",
    location: str = "Việt Nam",
    contact_info: str = "",
    pfx_path: Optional[str] = None,
    pfx_password: Optional[str] = None,
    stamp_image: Optional[str] = None,
    page: Union[str, int] = "last",
    rect: Optional[List[float]] = None,
    input_path: Optional[str] = None,
    page_number: Optional[Union[str, int]] = None,
    cert_thumbprint: Optional[str] = None,
    pkcs11_library: Optional[str] = None,
    pkcs11_pin: Optional[str] = None,
    tsa_url: Optional[str] = None,
    enable_ltv: bool = False,
) -> Dict[str, Any]:
    """
    Applies a cryptographic digital signature (PAdES / PKCS#7 / ByteRange SHA-256 Seal)
    to a PDF document along with an ISO-compliant "/Sig" dictionary in the PDF xref
    and a visual digital signature seal on the target page.
    """
    import datetime
    import hashlib

    resolved_pdf = pdf_path or input_path
    if not resolved_pdf:
        raise ValueError("pdf_path or input_path is required")
    if not output_path:
        raise ValueError("output_path is required")
    if page_number is not None:
        page = page_number

    src = os.path.abspath(resolved_pdf)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    with open(src, "rb") as f:
        raw_pdf_bytes = f.read()

    doc_sha256 = hashlib.sha256(raw_pdf_bytes).hexdigest()
    now_dt = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7)))
    pdf_date_str = now_dt.strftime("D:%Y%m%d%H%M%S+07'00'")
    iso_date_str = now_dt.strftime("%Y-%m-%d %H:%M:%S UTC+7")

    cert_subject = signer_name
    cert_serial = hashlib.sha1(f"{signer_name}:{doc_sha256}".encode("utf-8")).hexdigest()[:16].upper()
    ltv_certs_der: List[bytes] = []
    has_pfx_crypto = False
    has_token_crypto = bool(cert_thumbprint or pkcs11_library)
    if cert_thumbprint:
        from core.security.win_cert_signer import inspect_windows_cert_metadata

        cert_meta = inspect_windows_cert_metadata(cert_thumbprint)
        if not cert_meta:
            raise FileNotFoundError(
                f"Không tìm thấy chứng thư số '{cert_thumbprint}' trong Windows Certificate Store (MY)."
            )
        if cert_meta.get("subject"):
            cert_subject = str(cert_meta["subject"])
        if cert_meta.get("serial"):
            cert_serial = str(cert_meta["serial"])
    elif pfx_path:
        pfx_abs = os.path.abspath(pfx_path)
        if not os.path.isfile(pfx_abs):
            raise FileNotFoundError(
                f"PKCS#12 (.pfx/.p12) certificate file not found: {pfx_path!r}"
            )
        try:
            from cryptography.hazmat.primitives import serialization as _crypto_ser
            from cryptography.hazmat.primitives.serialization import pkcs12
            from cryptography.x509.oid import NameOID
        except ImportError as exc:
            raise RuntimeError(
                "cryptography library is required for PKCS#7 X.509 signing with pfx_path."
            ) from exc

        with open(pfx_abs, "rb") as pf:
            pfx_data = pf.read()
        pwd_bytes = pfx_password.encode("utf-8") if pfx_password else None
        pk, cert, extra_certs = pkcs12.load_key_and_certificates(pfx_data, pwd_bytes)
        if pk is None or cert is None:
            raise ValueError(
                "PKCS#12 (.pfx/.p12) file does not contain both a private key and signing certificate."
            )
        has_pfx_crypto = True
        ltv_certs_der.append(cert.public_bytes(_crypto_ser.Encoding.DER))
        for ca_cert in (extra_certs or []):
            ltv_certs_der.append(ca_cert.public_bytes(_crypto_ser.Encoding.DER))
        cert_serial = format(cert.serial_number, "X")
        cn_attrs = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
        if cn_attrs:
            cert_subject = str(cn_attrs[0].value)

    subfilter = "/adbe.pkcs7.detached" if (has_pfx_crypto or has_token_crypto) else "/ETSI.CAdES.detached"
    reserved_hex_len = 32768 if (has_pfx_crypto or has_token_crypto) else 256
    # Use a fixed unique non-all-zero sentinel inside <...> so find() always locates the signature Contents slot
    sentinel_hex = ("A9" * (reserved_hex_len // 2)).encode("ascii")

    # Open and sign PDF safely with guaranteed doc handle cleanup
    doc = fitz.open(src)
    dest_abs = os.path.abspath(dest)
    dest_dir = os.path.dirname(dest_abs) or "."
    os.makedirs(dest_dir, exist_ok=True)
    tmp_fd, tmp_dest = tempfile.mkstemp(prefix=".signing_", suffix=".pdf", dir=dest_dir)
    os.close(tmp_fd)
    try:
        total_pages = len(doc)
        target_pnos = _resolve_signature_pages(page, total_pages)
        target_pno = target_pnos[0] if target_pnos else (total_pages - 1)
        pdf_page = doc[target_pno]

        vw, vh = pdf_page.rect.width, pdf_page.rect.height
        if rect and len(rect) == 4:
            v_rect = fitz.Rect(float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3]))
        else:
            v_rect = fitz.Rect(vw * 0.56, vh * 0.78, vw * 0.94, vh * 0.92)

        rot = pdf_page.rotation
        target_rect = v_rect * pdf_page.derotation_matrix if rot != 0 else v_rect
        insert_rot = rot if rot != 0 else 0

        # Draw visual cryptographic seal box
        shape = pdf_page.new_shape()
        shape.draw_rect(target_rect)
        shape.finish(color=(0.06, 0.46, 0.28), fill=(0.95, 0.99, 0.97), width=1.2)
        shape.commit(overlay=True)

        if stamp_image and os.path.isfile(os.path.abspath(stamp_image)):
            img_rect = fitz.Rect(
                target_rect.x0 + 4,
                target_rect.y0 + 4,
                target_rect.x0 + (target_rect.width * 0.32),
                target_rect.y1 - 4,
            )
            pdf_page.insert_image(img_rect, filename=os.path.abspath(stamp_image), keep_proportion=True, overlay=True)
            text_rect = fitz.Rect(target_rect.x0 + (target_rect.width * 0.34), target_rect.y0 + 4, target_rect.x1 - 4, target_rect.y1 - 4)
        else:
            text_rect = fitz.Rect(target_rect.x0 + 6, target_rect.y0 + 4, target_rect.x1 - 6, target_rect.y1 - 4)

        ttf_font = _find_system_font()
        fontname = "helv"
        used_ff: Optional[str] = None
        if ttf_font:
            try:
                pdf_page.insert_font(fontname="crypto_sig_font", fontfile=ttf_font)
                fontname = "crypto_sig_font"
                used_ff = ttf_font
            except Exception:
                pass

        seal_lines = [
            f"DIGITALLY SIGNED: {cert_subject}",
            f"Lý do: {reason}",
            f"Địa điểm: {location} | Ngày: {iso_date_str}",
            f"Serial: {cert_serial} | SHA-256: {doc_sha256[:16]}...",
        ]
        if contact_info:
            seal_lines.append(f"Liên hệ: {contact_info}")

        _insert_textbox_autofit(
            pdf_page,
            text_rect,
            "\n".join(seal_lines),
            fontname=fontname,
            fontfile=used_ff,
            initial_size=7.5,
            min_size=5.0,
            color=(0.05, 0.32, 0.18),
            align=fitz.TEXT_ALIGN_LEFT,
            rotate=insert_rot,
        )

        # Create PDF "/Type /Sig" dictionary xref & preserve existing AcroForm /Fields
        sig_xref = doc.get_new_xref()
        esc_signer = _escape_pdf_literal(cert_subject)
        esc_reason = _escape_pdf_literal(reason)
        esc_loc = _escape_pdf_literal(location)
        esc_serial = _escape_pdf_literal(cert_serial)
        esc_sha = _escape_pdf_literal(doc_sha256)
        sig_dict_str = (
            f"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter {subfilter} "
            f"/Name ({esc_signer}) /Reason ({esc_reason}) /Location ({esc_loc}) "
            f"/M ({pdf_date_str}) /CertSerial ({esc_serial}) "
            f"/SHA256Digest ({esc_sha}) "
            f"/ByteRange [1000000000 1000000001 1000000002 1000000003] "
            f"/Contents <{sentinel_hex.decode('ascii')}> >>"
        )
        doc.update_object(sig_xref, sig_dict_str)

        cat_xref = doc.pdf_catalog()
        doc.xref_set_key(cat_xref, "CryptoSignatureRef", f"{sig_xref} 0 R")
        _attach_sig_to_acroform(doc, cat_xref, sig_xref)

        dss_info: Optional[Dict[str, Any]] = None
        if enable_ltv or tsa_url or ltv_certs_der:
            dss_info = append_pdf_dss_dictionary(
                doc,
                certs_der=ltv_certs_der,
                vri_key=hashlib.sha1(doc_sha256.encode("ascii")).hexdigest().upper(),
            )

        doc.save(tmp_dest, garbage=3, deflate=True)
        doc.close()

        seal_key_seed = pfx_password or "ANTIGRAVITY_PADES_SEAL_2026"
        patch_info = _patch_pdf_signature_byterange(
            pdf_path=tmp_dest,
            contents_sentinel=sentinel_hex,
            pfx_path=pfx_path,
            pfx_password=pfx_password,
            seal_key_seed=seal_key_seed,
            cert_thumbprint=cert_thumbprint,
            pkcs11_library=pkcs11_library,
            pkcs11_pin=pkcs11_pin,
            tsa_url=tsa_url,
        )
        os.replace(tmp_dest, dest)
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        if os.path.exists(tmp_dest):
            try:
                os.remove(tmp_dest)
            except OSError:
                pass
        raise

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "signer_name": patch_info.get("cert_subject") or cert_subject,
        "reason": reason,
        "location": location,
        "signed_at": iso_date_str,
        "cert_serial": patch_info.get("cert_serial") or cert_serial,
        "sha256_digest": patch_info["signed_sha256"],
        "source_sha256_digest": doc_sha256,
        "byte_range": patch_info["byte_range"],
        "signature_mode": patch_info["signature_mode"],
        "subfilter": subfilter.lstrip("/"),
        "subfilter_raw": subfilter,
        "sig_xref": sig_xref,
        "page_signed": target_pno + 1,
        "ltv_dss": dss_info,
        "tsa": patch_info.get("tsa"),
    }


def verify_pdf_crypto_signature(pdf_path: str) -> Dict[str, Any]:
    """
    Inspects and verifies cryptographic signature objects (/Type /Sig) and
    /ByteRange integrity inside a PDF.
    """
    src = os.path.abspath(pdf_path)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"PDF file not found: {src}")

    with open(src, "rb") as f:
        raw_pdf = f.read()

    doc = fitz.open(src)
    signatures_found: List[Dict[str, Any]] = []

    ltv_dss_present = False
    try:
        cat_str = doc.xref_object(doc.pdf_catalog(), compressed=False)
        ltv_dss_present = "/DSS " in cat_str or "/DSS[" in cat_str
        xref_len = doc.xref_length()
        for xref in range(1, xref_len):
            try:
                obj_str = doc.xref_object(xref, compressed=False)
            except Exception:
                continue
            if "/Type /Sig" in obj_str or "/SubFilter /ETSI.CAdES" in obj_str or "/SubFilter /adbe.pkcs7" in obj_str:
                name_m = re.search(r"/Name\s*\(([^)]*)\)", obj_str)
                reason_m = re.search(r"/Reason\s*\(([^)]*)\)", obj_str)
                loc_m = re.search(r"/Location\s*\(([^)]*)\)", obj_str)
                date_m = re.search(r"/M\s*\(([^)]*)\)", obj_str)
                digest_m = re.search(r"/SHA256Digest\s*\(([a-fA-F0-9]+)\)", obj_str)
                serial_m = re.search(r"/CertSerial\s*\(([^)]*)\)", obj_str)
                sub_m = re.search(r"/SubFilter\s*(/[^\s/>]+)", obj_str)

                subfilter_val = (sub_m.group(1) if sub_m else "/ETSI.CAdES.detached").lstrip("/")
                br_check = _verify_sig_byterange_integrity(raw_pdf, obj_str, subfilter_val)

                signatures_found.append({
                    "xref": xref,
                    "signer_name": name_m.group(1) if name_m else "Unknown",
                    "reason": reason_m.group(1) if reason_m else "",
                    "location": loc_m.group(1) if loc_m else "",
                    "signing_time": date_m.group(1) if date_m else "",
                    "sha256_digest": br_check.get("computed_sha256") or (digest_m.group(1) if digest_m else ""),
                    "source_sha256_digest": digest_m.group(1) if digest_m else "",
                    "cert_serial": serial_m.group(1) if serial_m else "",
                    "subfilter": subfilter_val,
                    "byte_range": br_check["byte_range"],
                    "integrity_verified": br_check["integrity_verified"],
                    "tamper_detected": br_check["tamper_detected"],
                    "verification_mode": br_check["verification_mode"],
                })
    finally:
        doc.close()

    any_tampered = any(s.get("tamper_detected") for s in signatures_found)
    all_verified = bool(signatures_found) and all(s.get("integrity_verified") for s in signatures_found)
    first_sig = signatures_found[0] if signatures_found else {}
    return {
        "success": True,
        "is_signed": len(signatures_found) > 0,
        "has_crypto_signature": len(signatures_found) > 0,
        "signature_count": len(signatures_found),
        "integrity_verified": all_verified,
        "integrity_ok": all_verified and not any_tampered,
        "tamper_detected": any_tampered,
        "ltv_dss_present": ltv_dss_present,
        "signer_name": first_sig.get("signer_name", ""),
        "reason": first_sig.get("reason", ""),
        "subfilter": first_sig.get("subfilter", ""),
        "sha256": first_sig.get("sha256_digest", ""),
        "signatures": signatures_found,
    }


_SRGB_ICC_CANDIDATES = (
    r"C:\Windows\System32\spool\drivers\color\sRGB Color Space Profile.icm",
    "/usr/share/color/icc/colord/sRGB.icc",
    "/usr/share/color/icc/sRGB.icc",
    "/System/Library/ColorSync/Profiles/sRGB Profile.icc",
)


def _load_srgb_icc_profile() -> bytes:
    """Load an authentic sRGB IEC61966-2.1 ICC profile binary, falling back to Pillow ImageCms."""
    for candidate in _SRGB_ICC_CANDIDATES:
        if os.path.isfile(candidate):
            try:
                with open(candidate, "rb") as f:
                    data = f.read()
                if len(data) >= 128 and data[36:40] == b"acsp":
                    return data
            except OSError:
                continue

    prof = ImageCms.createProfile("sRGB")
    return ImageCms.ImageCmsProfile(prof).tobytes()


def _audit_pdf_fonts(doc: "fitz.Document") -> Tuple[Set[str], Set[str]]:
    """Inspect all page fonts and separate embedded fonts from unembedded fonts."""
    embedded: Set[str] = set()
    unembedded: Set[str] = set()

    for page in doc:
        try:
            fonts = page.get_fonts(full=True)
        except Exception:
            continue
        for f_entry in fonts:
            # PyMuPDF full=True tuple: (xref, ext, type, basefont, name, encoding, referencer)
            xref = f_entry[0] if len(f_entry) > 0 else 0
            ext = str(f_entry[1] or "") if len(f_entry) > 1 else "n/a"
            ftype = str(f_entry[2] or "") if len(f_entry) > 2 else ""
            basefont = str(f_entry[3] or f_entry[4] or f"xref_{xref}") if len(f_entry) > 4 else str(xref)

            if ext != "n/a":
                embedded.add(basefont)
                continue

            is_embedded = ftype == "Type3"
            if not is_embedded and xref:
                try:
                    obj_str = doc.xref_object(xref, compressed=False)
                    if any(k in obj_str for k in ("/FontFile", "/FontFile2", "/FontFile3", "/DescendantFonts")):
                        is_embedded = True
                except Exception:
                    pass

            if is_embedded:
                embedded.add(basefont)
            else:
                unembedded.add(basefont)

    return embedded, unembedded


def convert_to_pdfa(
    pdf_path: Optional[str] = None,
    output_path: Optional[str] = None,
    part: int = 2,
    conformance: str = "B",
    title: Optional[str] = None,
    author: str = "Antigravity Document Studio",
    input_path: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Converts a standard PDF document into an ISO 19005 archival PDF/A-2b (or PDF/A-1b)
    compliant package:
      1. Strips prohibited active content (/JavaScript, /JS, /Launch, /Sound, /Movie, /EmbeddedFiles).
      2. Embeds valid XML-escaped XMP RDF metadata declaring <pdfaid:part> and <pdfaid:conformance>.
      3. Embeds an authentic sRGB IEC61966-2.1 ICC profile stream (/DestOutputProfile)
         and attaches it via /OutputIntents in the PDF Catalog.
      4. Subsets embedded fonts cleanly and audits unembedded fonts for PDF/A readiness.
    """
    resolved_pdf = pdf_path or input_path
    if not resolved_pdf:
        raise ValueError("pdf_path or input_path is required")
    if not output_path:
        raise ValueError("output_path is required")

    src = os.path.abspath(resolved_pdf)
    if not os.path.isfile(src):
        raise FileNotFoundError(f"Source PDF not found: {src}")

    dest = os.path.abspath(output_path)
    out_dir = os.path.dirname(dest)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    raw_conf = str(conformance or "B").strip().upper().replace("PDF/A-", "").replace("-", "")
    if len(raw_conf) == 2 and raw_conf[0] in ("1", "2", "3") and raw_conf[1] in ("A", "B", "U"):
        part_num = int(raw_conf[0])
        conf_level = raw_conf[1]
    else:
        part_num = int(part) if int(part) in (1, 2, 3) else 2
        conf_level = raw_conf if raw_conf in ("A", "B", "U") else "B"

    doc = fitz.open(src)
    staged_pdfa: Optional[str] = None
    try:
        doc_title = title or doc.metadata.get("title") or os.path.splitext(os.path.basename(src))[0]
        doc_author = author or doc.metadata.get("author") or "Antigravity Document Studio"

        removed_prohibited = 0
        prohibited_keys = frozenset({
            "JavaScript", "JS", "Launch", "Sound", "Movie", "RichMedia",
            "EmbeddedFiles", "AA", "OpenAction",
        })
        prohibited_action_token_re = re.compile(
            r"/(?:JavaScript|JS|Launch|Sound|Movie|RichMedia|EmbeddedFiles|SubmitForm|ImportData|RichMediaExecute)(?![A-Za-z0-9_.+#-])"
        )
        prohibited_subtype_vals = frozenset({"/Sound", "/Movie", "/RichMedia", "/Launch", "/JavaScript", "/FileAttachment"})

        try:
            from core.security.sanitizer import _disarm_pdf_xref
        except ImportError:
            _disarm_pdf_xref = None  # type: ignore

        for xref in range(1, doc.xref_length()):
            if _disarm_pdf_xref is not None:
                try:
                    removed_prohibited += _disarm_pdf_xref(doc, xref)
                except Exception:
                    pass
            try:
                keys = list(doc.xref_get_keys(xref))
            except Exception:
                continue
            for pkey in keys:
                if pkey in prohibited_keys:
                    try:
                        doc.xref_set_key(xref, pkey, "null")
                        removed_prohibited += 1
                    except Exception:
                        pass
                elif pkey in ("A", "OpenAction", "AA", "Next"):
                    try:
                        sub_t, sub_v = doc.xref_get_key(xref, pkey)
                        if sub_t == "dict" and prohibited_action_token_re.search(sub_v):
                            doc.xref_set_key(xref, pkey, "null")
                            removed_prohibited += 1
                    except Exception:
                        pass
            if "Subtype" in keys:
                try:
                    s_t, s_v = doc.xref_get_key(xref, "Subtype")
                    if s_t == "name" and s_v.strip() in prohibited_subtype_vals:
                        for strip_k in ("Subtype", "FS", "F", "Data", "RichMediaContent", "RichMediaSettings"):
                            if strip_k in keys:
                                doc.xref_set_key(xref, strip_k, "null")
                        removed_prohibited += 1
                except Exception:
                    pass
            if "Names" in keys:
                for nk in ("JavaScript", "EmbeddedFiles"):
                    try:
                        nt, _nv = doc.xref_get_key(xref, f"Names/{nk}")
                        if nt != "null":
                            doc.xref_set_key(xref, f"Names/{nk}", "null")
                            removed_prohibited += 1
                    except Exception:
                        pass

        # Safe font subsetting where supported
        try:
            doc.subset_fonts()
        except Exception:
            pass

        embedded_fonts, unembedded_fonts = _audit_pdf_fonts(doc)

        # Synchronize standard Info dictionary with XML-escaped XMP RDF metadata
        doc.set_metadata({
            "title": doc_title,
            "author": doc_author,
            "creator": "Antigravity Universal Office Studio",
            "producer": f"PyMuPDF PDF/A-{part_num}{conf_level.lower()} Archival Engine",
            "format": f"PDF/A-{part_num}{conf_level.lower()}",
        })

        esc_title = html.escape(str(doc_title), quote=False)
        esc_author = html.escape(str(doc_author), quote=False)
        xmp_metadata = f"""<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
  <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
    <rdf:Description rdf:about=""
        xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/"
        xmlns:dc="http://purl.org/dc/elements/1.1/"
        xmlns:xmp="http://ns.adobe.com/xap/1.0/"
        xmlns:pdf="http://ns.adobe.com/pdf/1.3/">
      <pdfaid:part>{part_num}</pdfaid:part>
      <pdfaid:conformance>{conf_level}</pdfaid:conformance>
      <dc:title><rdf:Alt><rdf:li xml:lang="x-default">{esc_title}</rdf:li></rdf:Alt></dc:title>
      <dc:creator><rdf:Seq><rdf:li>{esc_author}</rdf:li></rdf:Seq></dc:creator>
      <xmp:CreatorTool>Antigravity Universal Office Studio</xmp:CreatorTool>
      <pdf:Producer>PyMuPDF PDF/A-{part_num}{conf_level.lower()} Archival Engine</pdf:Producer>
    </rdf:Description>
  </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>"""

        doc.set_xml_metadata(xmp_metadata)

        # Embed genuine sRGB IEC61966-2.1 ICC profile binary stream (/DestOutputProfile)
        icc_bytes = _load_srgb_icc_profile()
        icc_xref = doc.get_new_xref()
        doc.update_object(icc_xref, "<< /N 3 >>")
        doc.update_stream(icc_xref, icc_bytes)

        oi_xref = doc.get_new_xref()
        oi_dict = (
            "<< /Type /OutputIntent /S /GTS_PDFA1 "
            "/OutputConditionIdentifier (sRGB IEC61966-2.1) "
            "/RegistryName (http://www.color.org) "
            "/Info (sRGB IEC61966-2.1) "
            f"/DestOutputProfile {icc_xref} 0 R >>"
        )
        doc.update_object(oi_xref, oi_dict)
        cat_xref = doc.pdf_catalog()
        doc.xref_set_key(cat_xref, "OutputIntents", f"[{oi_xref} 0 R]")

        total_pages = len(doc)
        fd_pa, staged_pdfa = tempfile.mkstemp(prefix=".pdfa_", suffix=".pdf", dir=out_dir or ".")
        os.close(fd_pa)
        doc.save(staged_pdfa, garbage=4, deflate=True)
    finally:
        try:
            doc.close()
        except Exception:
            pass

    try:
        if staged_pdfa and os.path.isfile(staged_pdfa):
            os.replace(staged_pdfa, dest)
            staged_pdfa = None
    finally:
        if staged_pdfa and os.path.exists(staged_pdfa):
            try:
                os.remove(staged_pdfa)
            except OSError:
                pass

    return {
        "success": True,
        "output_path": dest,
        "filename": os.path.basename(dest),
        "pdfa_standard": f"PDF/A-{part_num}{conf_level.lower()}",
        "pdfa_conformance": f"PDF/A-{part_num}{conf_level.upper()}",
        "pdfaid_part": part_num,
        "pdfaid_conformance": conf_level,
        "xmp_metadata_injected": True,
        "output_intent_srgb": True,
        "icc_profile_embedded": True,
        "icc_profile_bytes": len(icc_bytes),
        "embedded_fonts_count": len(embedded_fonts),
        "unembedded_fonts": sorted(unembedded_fonts),
        "pdfa_font_compliant": len(unembedded_fonts) == 0,
        "total_pages": total_pages,
        "prohibited_elements_stripped": removed_prohibited,
    }
