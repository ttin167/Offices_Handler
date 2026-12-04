# -*- coding: utf-8 -*-
"""
core.security.win_cert_signer — Windows Certificate Store (MY) USB Token & PKCS#11 PDF Signer (v5.3.0).

Zero-Pip Native First on Windows:
1. Enumerates personal X.509 certificates in Windows `CurrentUser\\MY` store via `crypt32.dll`
   (`CertOpenStore`, `CertEnumCertificatesInStore`), automatically surfacing plugged-in
   Vietnam CA USB Tokens (VNPT-CA, Viettel-CA, BkavCA, FPT-CA, CA2, NewTel-CA, SmartCard KSP).
2. Produces detached PKCS#7 / CMS (`adbe.pkcs7.detached`) signatures via `CryptSignMessage`,
   letting Windows CSP/KSP prompt natively for the USB Token PIN without private key export.
3. Verifies detached PKCS#7 signatures cleanly via Windows `CryptVerifyDetachedMessageSignature`
   without requiring third-party `cryptography` on Windows.
4. Supports optional direct PKCS#11 `.dll` middleware signing when `python-pkcs11` is installed.
"""

from __future__ import annotations

import ctypes
import datetime
import os
import sys
from typing import Any, Dict, List, Optional, Tuple


_HARDWARE_TOKEN_HINTS = (
    "smart card",
    "smartcard",
    "etoken",
    "safenet",
    "vnpt",
    "viettel",
    "bkav",
    "fpt",
    "nacen",
    "ca2",
    "newca",
    "trustca",
    "easyca",
    "hilo",
    "token",
    "usb",
    "bit4id",
    "feitian",
    "longmai",
    "entra",
    "gemalto",
)


def _filetime_to_iso(dw_low: int, dw_high: int) -> str:
    ticks = (int(dw_high) << 32) | int(dw_low)
    if ticks <= 0:
        return ""
    try:
        dt = datetime.datetime(1601, 1, 1, tzinfo=datetime.timezone.utc) + datetime.timedelta(
            microseconds=ticks // 10
        )
        return dt.strftime("%Y-%m-%d")
    except Exception:
        return ""


if sys.platform == "win32":
    from ctypes import wintypes

    _crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)

    X509_ASN_ENCODING = 0x00000001
    PKCS_7_ASN_ENCODING = 0x00010000
    MY_ENCODING_TYPE = X509_ASN_ENCODING | PKCS_7_ASN_ENCODING

    CERT_STORE_PROV_SYSTEM_W = ctypes.c_void_p(10)
    CERT_SYSTEM_STORE_CURRENT_USER = 0x00010000
    CERT_STORE_READONLY_FLAG = 0x00008000
    CERT_NAME_SIMPLE_DISPLAY_TYPE = 4
    CERT_NAME_ISSUER_FLAG = 0x1
    CERT_KEY_PROV_INFO_PROP_ID = 2
    CERT_SHA1_HASH_PROP_ID = 3
    SZ_OID_NIST_SHA256 = b"2.16.840.1.101.3.4.2.1"

    class CRYPTOAPI_BLOB(ctypes.Structure):
        _fields_ = [
            ("cbData", wintypes.DWORD),
            ("pbData", ctypes.c_void_p),
        ]

    class CRYPT_ALGORITHM_IDENTIFIER(ctypes.Structure):
        _fields_ = [
            ("pszObjId", ctypes.c_char_p),
            ("Parameters", CRYPTOAPI_BLOB),
        ]

    class CRYPT_KEY_PROV_INFO(ctypes.Structure):
        _fields_ = [
            ("pwszContainerName", wintypes.LPWSTR),
            ("pwszProvName", wintypes.LPWSTR),
            ("dwProvType", wintypes.DWORD),
            ("dwFlags", wintypes.DWORD),
            ("cProvParam", wintypes.DWORD),
            ("rgProvParam", ctypes.c_void_p),
            ("dwKeySpec", wintypes.DWORD),
        ]

    class CERT_INFO(ctypes.Structure):
        _fields_ = [
            ("dwVersion", wintypes.DWORD),
            ("SerialNumber", CRYPTOAPI_BLOB),
            ("SignatureAlgorithm", CRYPT_ALGORITHM_IDENTIFIER),
            ("Issuer", CRYPTOAPI_BLOB),
            ("NotBefore", wintypes.FILETIME),
            ("NotAfter", wintypes.FILETIME),
            ("Subject", CRYPTOAPI_BLOB),
        ]

    class CERT_CONTEXT(ctypes.Structure):
        _fields_ = [
            ("dwCertEncodingType", wintypes.DWORD),
            ("pbCertEncoded", ctypes.POINTER(ctypes.c_ubyte)),
            ("cbCertEncoded", wintypes.DWORD),
            ("pCertInfo", ctypes.POINTER(CERT_INFO)),
            ("hCertStore", ctypes.c_void_p),
        ]

    class CRYPT_SIGN_MESSAGE_PARA(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("dwMsgEncodingType", wintypes.DWORD),
            ("pSigningCert", ctypes.POINTER(CERT_CONTEXT)),
            ("HashAlgorithm", CRYPT_ALGORITHM_IDENTIFIER),
            ("pvHashAuxInfo", ctypes.c_void_p),
            ("cMsgCert", wintypes.DWORD),
            ("rgpMsgCert", ctypes.POINTER(ctypes.POINTER(CERT_CONTEXT))),
            ("cMsgCrl", wintypes.DWORD),
            ("rgpMsgCrl", ctypes.c_void_p),
            ("cAuthAttr", wintypes.DWORD),
            ("rgAuthAttr", ctypes.c_void_p),
            ("cUnauthAttr", wintypes.DWORD),
            ("rgUnauthAttr", ctypes.c_void_p),
            ("dwFlags", wintypes.DWORD),
            ("dwInnerContentType", wintypes.DWORD),
        ]

    class CRYPT_VERIFY_MESSAGE_PARA(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("dwMsgAndCertEncodingType", wintypes.DWORD),
            ("hCryptProv", ctypes.c_void_p),
            ("pfnGetSignerCertificate", ctypes.c_void_p),
            ("pvGetArg", ctypes.c_void_p),
        ]

    _crypt32.CertOpenStore.argtypes = [
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.c_void_p,
        wintypes.DWORD,
        wintypes.LPCWSTR,
    ]
    _crypt32.CertOpenStore.restype = ctypes.c_void_p

    _crypt32.CertCloseStore.argtypes = [ctypes.c_void_p, wintypes.DWORD]
    _crypt32.CertCloseStore.restype = wintypes.BOOL

    _crypt32.CertEnumCertificatesInStore.argtypes = [
        ctypes.c_void_p,
        ctypes.POINTER(CERT_CONTEXT),
    ]
    _crypt32.CertEnumCertificatesInStore.restype = ctypes.POINTER(CERT_CONTEXT)

    _crypt32.CertFreeCertificateContext.argtypes = [ctypes.POINTER(CERT_CONTEXT)]
    _crypt32.CertFreeCertificateContext.restype = wintypes.BOOL

    _crypt32.CertGetNameStringW.argtypes = [
        ctypes.POINTER(CERT_CONTEXT),
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.c_void_p,
        wintypes.LPWSTR,
        wintypes.DWORD,
    ]
    _crypt32.CertGetNameStringW.restype = wintypes.DWORD

    _crypt32.CertGetCertificateContextProperty.argtypes = [
        ctypes.POINTER(CERT_CONTEXT),
        wintypes.DWORD,
        ctypes.c_void_p,
        ctypes.POINTER(wintypes.DWORD),
    ]
    _crypt32.CertGetCertificateContextProperty.restype = wintypes.BOOL

    _crypt32.CryptSignMessage.argtypes = [
        ctypes.POINTER(CRYPT_SIGN_MESSAGE_PARA),
        wintypes.BOOL,
        wintypes.DWORD,
        ctypes.POINTER(ctypes.POINTER(ctypes.c_ubyte)),
        ctypes.POINTER(wintypes.DWORD),
        ctypes.POINTER(ctypes.c_ubyte),
        ctypes.POINTER(wintypes.DWORD),
    ]
    _crypt32.CryptSignMessage.restype = wintypes.BOOL

    _crypt32.CryptVerifyDetachedMessageSignature.argtypes = [
        ctypes.POINTER(CRYPT_VERIFY_MESSAGE_PARA),
        wintypes.DWORD,
        ctypes.POINTER(ctypes.c_ubyte),
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.POINTER(ctypes.POINTER(ctypes.c_ubyte)),
        ctypes.POINTER(wintypes.DWORD),
        ctypes.POINTER(ctypes.POINTER(CERT_CONTEXT)),
    ]
    _crypt32.CryptVerifyDetachedMessageSignature.restype = wintypes.BOOL


def _read_cert_thumbprint(p_cert: Any) -> str:
    cb = wintypes.DWORD(0)
    if not _crypt32.CertGetCertificateContextProperty(p_cert, CERT_SHA1_HASH_PROP_ID, None, ctypes.byref(cb)) or cb.value == 0:
        return ""
    buf = (ctypes.c_ubyte * cb.value)()
    if not _crypt32.CertGetCertificateContextProperty(p_cert, CERT_SHA1_HASH_PROP_ID, buf, ctypes.byref(cb)):
        return ""
    return bytes(buf[: cb.value]).hex().upper()


def _read_cert_name(p_cert: Any, flags: int = 0) -> str:
    buf = ctypes.create_unicode_buffer(512)
    n = _crypt32.CertGetNameStringW(
        p_cert,
        CERT_NAME_SIMPLE_DISPLAY_TYPE,
        flags,
        None,
        buf,
        len(buf),
    )
    return buf.value.strip() if n > 1 else ""


def _read_cert_key_provider(p_cert: Any) -> Tuple[bool, str]:
    cb = wintypes.DWORD(0)
    if not _crypt32.CertGetCertificateContextProperty(p_cert, CERT_KEY_PROV_INFO_PROP_ID, None, ctypes.byref(cb)) or cb.value == 0:
        return False, ""
    raw_buf = (ctypes.c_ubyte * cb.value)()
    if not _crypt32.CertGetCertificateContextProperty(p_cert, CERT_KEY_PROV_INFO_PROP_ID, raw_buf, ctypes.byref(cb)):
        return False, ""
    prov_info = ctypes.cast(raw_buf, ctypes.POINTER(CRYPT_KEY_PROV_INFO)).contents
    prov_name = str(prov_info.pwszProvName or "").strip()
    return True, prov_name


def _extract_cert_descriptor(p_cert: Any) -> Dict[str, Any]:
    thumb = _read_cert_thumbprint(p_cert)
    subject = _read_cert_name(p_cert, 0) or "(Không rõ tên)"
    issuer = _read_cert_name(p_cert, CERT_NAME_ISSUER_FLAG) or ""
    has_key, provider = _read_cert_key_provider(p_cert)

    serial_hex = ""
    not_before = ""
    not_after = ""
    is_expired = False
    try:
        info = p_cert.contents.pCertInfo.contents
        if info.SerialNumber.cbData > 0 and info.SerialNumber.pbData:
            arr = (ctypes.c_ubyte * info.SerialNumber.cbData).from_address(info.SerialNumber.pbData)
            serial_hex = bytes(arr)[::-1].hex().upper()
        not_before = _filetime_to_iso(info.NotBefore.dwLowDateTime, info.NotBefore.dwHighDateTime)
        not_after = _filetime_to_iso(info.NotAfter.dwLowDateTime, info.NotAfter.dwHighDateTime)
        if not_after:
            today = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d")
            is_expired = not_after < today
    except Exception:
        pass

    lower_probe = f"{provider} {issuer}".lower()
    is_hardware = any(h in lower_probe for h in _HARDWARE_TOKEN_HINTS)

    return {
        "thumbprint": thumb,
        "subject": subject,
        "issuer": issuer,
        "serial": serial_hex,
        "not_before": not_before,
        "not_after": not_after,
        "is_expired": is_expired,
        "has_private_key": has_key,
        "provider_name": provider,
        "is_hardware_token": is_hardware,
    }


def list_windows_personal_certs(require_private_key: bool = True) -> List[Dict[str, Any]]:
    """
    Enumerate certificates installed in Windows `CurrentUser\\MY` store.
    Includes inserted Vietnam CA USB Tokens (CSP/KSP) and personal software certificates.
    """
    if sys.platform != "win32":
        return []

    h_store = _crypt32.CertOpenStore(
        CERT_STORE_PROV_SYSTEM_W,
        0,
        None,
        CERT_SYSTEM_STORE_CURRENT_USER | CERT_STORE_READONLY_FLAG,
        "MY",
    )
    if not h_store:
        return []

    certs: List[Dict[str, Any]] = []
    p_ctx = ctypes.POINTER(CERT_CONTEXT)()
    try:
        while True:
            p_ctx = _crypt32.CertEnumCertificatesInStore(h_store, p_ctx)
            if not p_ctx:
                break
            desc = _extract_cert_descriptor(p_ctx)
            if require_private_key and not desc["has_private_key"]:
                continue
            certs.append(desc)
    finally:
        if p_ctx:
            _crypt32.CertFreeCertificateContext(p_ctx)
        _crypt32.CertCloseStore(h_store, 0)

    certs.sort(key=lambda c: (not c["is_hardware_token"], c["is_expired"], c["subject"].lower()))
    return certs


def inspect_windows_cert_metadata(cert_thumbprint: str) -> Optional[Dict[str, Any]]:
    """Find a single certificate in `CurrentUser\\MY` by SHA-1 thumbprint."""
    norm_target = "".join(cert_thumbprint.split()).upper()
    if not norm_target:
        return None
    for item in list_windows_personal_certs(require_private_key=False):
        if item["thumbprint"] == norm_target:
            return item
    return None


def sign_pdf_digest_windows_store(
    data_to_sign: bytes,
    cert_thumbprint: str,
    target_hex_len: int = 32768,
) -> Tuple[str, str, str]:
    """
    Sign raw PDF ByteRange payload (`signed_bytes`) using a certificate in Windows `MY`
    Store (`CryptSignMessage` detached CMS/PKCS#7).
    Automatically triggers Windows/USB Token driver native PIN dialog if needed.

    Returns `(padded_hex_sig, cert_subject, cert_serial)`.
    """
    if sys.platform != "win32":
        raise RuntimeError("Ký số qua Windows Certificate Store (MY) chỉ hỗ trợ trên hệ điều hành Windows.")

    norm_thumb = "".join(cert_thumbprint.split()).upper()
    if not norm_thumb:
        raise ValueError("Thiếu mã SHA-1 Thumbprint của chứng thư số USB Token (`cert_thumbprint`).")

    h_store = _crypt32.CertOpenStore(
        CERT_STORE_PROV_SYSTEM_W,
        0,
        None,
        CERT_SYSTEM_STORE_CURRENT_USER | CERT_STORE_READONLY_FLAG,
        "MY",
    )
    if not h_store:
        err = ctypes.get_last_error()
        raise RuntimeError(f"Không thể mở Windows Certificate Store MY (WinError {err}).")

    found_ctx = None
    p_enum = ctypes.POINTER(CERT_CONTEXT)()
    try:
        while True:
            p_enum = _crypt32.CertEnumCertificatesInStore(h_store, p_enum)
            if not p_enum:
                break
            if _read_cert_thumbprint(p_enum) == norm_thumb:
                found_ctx = p_enum
                break

        if not found_ctx:
            raise FileNotFoundError(
                f"Không tìm thấy chứng thư số với thumbprint '{norm_thumb}' trong Windows MY Store. "
                "Vui lòng kiểm tra USB Token đã được cắm và nhận driver."
            )

        desc = _extract_cert_descriptor(found_ctx)
        if not desc["has_private_key"]:
            raise RuntimeError(
                f"Chứng thư '{desc['subject']}' không có Private Key liên kết (hãy cắm đúng USB Token)."
            )

        msg_certs = (ctypes.POINTER(CERT_CONTEXT) * 1)(found_ctx)
        sign_para = CRYPT_SIGN_MESSAGE_PARA()
        sign_para.cbSize = ctypes.sizeof(CRYPT_SIGN_MESSAGE_PARA)
        sign_para.dwMsgEncodingType = MY_ENCODING_TYPE
        sign_para.pSigningCert = found_ctx
        sign_para.HashAlgorithm = CRYPT_ALGORITHM_IDENTIFIER(SZ_OID_NIST_SHA256, CRYPTOAPI_BLOB(0, None))
        sign_para.pvHashAuxInfo = None
        sign_para.cMsgCert = 1
        sign_para.rgpMsgCert = msg_certs

        raw_arr = (ctypes.c_ubyte * len(data_to_sign)).from_buffer_copy(data_to_sign)
        rgpb_to_be_signed = (ctypes.POINTER(ctypes.c_ubyte) * 1)(raw_arr)
        rgcb_to_be_signed = (wintypes.DWORD * 1)(len(data_to_sign))
        cb_signed = wintypes.DWORD(0)

        ok = _crypt32.CryptSignMessage(
            ctypes.byref(sign_para),
            True,  # fDetachedSignature = TRUE for PDF /adbe.pkcs7.detached
            1,
            rgpb_to_be_signed,
            rgcb_to_be_signed,
            None,
            ctypes.byref(cb_signed),
        )
        if not ok or cb_signed.value == 0:
            err = ctypes.get_last_error()
            raise RuntimeError(
                f"Ký số USB Token qua Windows CryptoAPI thất bại (WinError 0x{err:08X} - kiểm tra mã PIN hoặc kết nối Token)."
            )

        sig_buf = (ctypes.c_ubyte * cb_signed.value)()
        ok = _crypt32.CryptSignMessage(
            ctypes.byref(sign_para),
            True,
            1,
            rgpb_to_be_signed,
            rgcb_to_be_signed,
            sig_buf,
            ctypes.byref(cb_signed),
        )
        if not ok:
            err = ctypes.get_last_error()
            raise RuntimeError(f"CryptSignMessage xuất blob chữ ký thất bại (WinError 0x{err:08X}).")

        der_sig = bytes(sig_buf[: cb_signed.value])
        hex_sig = der_sig.hex().upper()
        if len(hex_sig) > target_hex_len:
            raise RuntimeError(
                f"Chuỗi chữ ký PKCS#7 ({len(hex_sig)} ký tự hex) vượt vùng đệm PDF ({target_hex_len})."
            )

        return (
            hex_sig.ljust(target_hex_len, "0"),
            desc["subject"],
            desc["serial"] or norm_thumb[:16],
        )
    finally:
        if found_ctx:
            _crypt32.CertFreeCertificateContext(found_ctx)
        elif p_enum:
            _crypt32.CertFreeCertificateContext(p_enum)
        _crypt32.CertCloseStore(h_store, 0)


def verify_pkcs7_detached_windows(
    signed_bytes: bytes,
    der_pkcs7_bytes: bytes,
) -> Dict[str, Any]:
    """
    Verify detached PKCS#7 / CMS signature directly via Windows `CryptVerifyDetachedMessageSignature`
    so verification works natively on Windows even without optional `cryptography`.
    """
    if sys.platform != "win32":
        return {"supported": False, "integrity_verified": False, "verification_mode": "win32_unavailable"}

    verify_para = CRYPT_VERIFY_MESSAGE_PARA()
    verify_para.cbSize = ctypes.sizeof(CRYPT_VERIFY_MESSAGE_PARA)
    verify_para.dwMsgAndCertEncodingType = MY_ENCODING_TYPE
    verify_para.hCryptProv = None
    verify_para.pfnGetSignerCertificate = None
    verify_para.pvGetArg = None

    sig_arr = (ctypes.c_ubyte * len(der_pkcs7_bytes)).from_buffer_copy(der_pkcs7_bytes)
    msg_arr = (ctypes.c_ubyte * len(signed_bytes)).from_buffer_copy(signed_bytes)
    rgpb_to_verify = (ctypes.POINTER(ctypes.c_ubyte) * 1)(msg_arr)
    rgcb_to_verify = (wintypes.DWORD * 1)(len(signed_bytes))
    pp_signer = ctypes.POINTER(CERT_CONTEXT)()

    ok = _crypt32.CryptVerifyDetachedMessageSignature(
        ctypes.byref(verify_para),
        0,
        sig_arr,
        len(der_pkcs7_bytes),
        1,
        rgpb_to_verify,
        rgcb_to_verify,
        ctypes.byref(pp_signer),
    )

    signer_desc: Dict[str, Any] = {}
    if pp_signer:
        try:
            signer_desc = _extract_cert_descriptor(pp_signer)
        finally:
            _crypt32.CertFreeCertificateContext(pp_signer)

    if ok:
        return {
            "supported": True,
            "integrity_verified": True,
            "tamper_detected": False,
            "verification_mode": "pkcs7_win_cryptoapi_verified",
            "signer_cert_subject": signer_desc.get("subject"),
            "signer_cert_serial": signer_desc.get("serial"),
        }

    return {
        "supported": True,
        "integrity_verified": False,
        "tamper_detected": True,
        "verification_mode": "pkcs7_win_cryptoapi_invalid",
    }


def sign_pdf_digest_pkcs11(
    data_to_sign: bytes,
    pkcs11_library: str,
    pin: str,
    cert_label: Optional[str] = None,
    target_hex_len: int = 32768,
) -> Tuple[str, str, str]:
    """
    Sign raw PDF ByteRange payload (`signed_bytes`) directly via a PKCS#11 `.dll`/`.so`
    hardware token driver (`python-pkcs11` + `cryptography`).
    """
    lib_path = os.path.abspath(pkcs11_library)
    if not os.path.isfile(lib_path):
        raise FileNotFoundError(f"Không tìm thấy thư viện PKCS#11 DLL: {pkcs11_library}")
    if not pin:
        raise ValueError("Cần nhập mã PIN để mở khóa phiên ký PKCS#11.")

    try:
        import pkcs11  # type: ignore
        from pkcs11 import Attribute, KeyType, Mechanism, ObjectClass
    except ImportError as exc:
        raise RuntimeError(
            "Chế độ PKCS#11 DLL trực tiếp yêu cầu cài gói `python-pkcs11`. "
            "Trên Windows, khuyến nghị dùng chế độ mặc định 'USB Token (Windows Store MY)' không cần cài thêm gói."
        ) from exc

    try:
        from cryptography import x509  # type: ignore
        from cryptography.x509.oid import NameOID
    except ImportError as exc:
        raise RuntimeError("Chế độ PKCS#11 DLL yêu cầu thêm gói `cryptography` để đóng gói CMS X.509.") from exc

    lib = pkcs11.lib(lib_path)
    slots = lib.get_slots(token_present=True)
    if not slots:
        raise RuntimeError("Không phát hiện Token nào đang cắm cho thư viện PKCS#11 đã chọn.")

    token = slots[0].get_token()
    with token.open(user_pin=pin) as session:
        cert_objs = list(session.get_objects({Attribute.CLASS: ObjectClass.CERTIFICATE}))
        if not cert_objs:
            raise RuntimeError("Không tìm thấy chứng thư số X.509 nào trong PKCS#11 Token.")

        chosen_cert = cert_objs[0]
        if cert_label:
            for c_obj in cert_objs:
                lbl = str(c_obj[Attribute.LABEL] or "")
                if cert_label.lower() in lbl.lower():
                    chosen_cert = c_obj
                    break

        cert_der = bytes(chosen_cert[Attribute.VALUE])
        parsed_cert = x509.load_der_x509_certificate(cert_der)
        priv_keys = list(session.get_objects({Attribute.CLASS: ObjectClass.PRIVATE_KEY}))
        if not priv_keys:
            raise RuntimeError("Không tìm thấy Private Key trên Token PKCS#11.")

        priv_key = priv_keys[0]
        mech = Mechanism.SHA256_RSA_PKCS
        if getattr(priv_key, "key_type", None) == KeyType.EC:
            mech = Mechanism.ECDSA_SHA256
        raw_sig = bytes(priv_key.sign(data_to_sign, mechanism=mech))

        # Wrap raw signature + X.509 signer info into minimal CMS SignedData DER when asn1crypto is present,
        # else fall back with explicit diagnostic.
        try:
            from asn1crypto import algos, cms, core  # type: ignore
            import hashlib

            digest = hashlib.sha256(data_to_sign).digest()
            parsed_asn1_cert = cms.Certificate.load(cert_der)
            sd = cms.SignedData({
                "version": "v1",
                "digest_algorithms": [algos.DigestAlgorithm({"algorithm": "sha256"})],
                "encap_content_info": {"content_type": "data"},
                "certificates": [parsed_asn1_cert],
                "signer_infos": [{
                    "version": "v1",
                    "sid": cms.SignerIdentifier({
                        "issuer_and_serial_number": {
                            "issuer": parsed_asn1_cert.issuer,
                            "serial_number": parsed_asn1_cert.serial_number,
                        }
                    }),
                    "digest_algorithm": {"algorithm": "sha256"},
                    "signature_algorithm": {"algorithm": "sha256_rsa"},
                    "signature": core.OctetString(raw_sig),
                }],
            })
            _ = digest
            ci = cms.ContentInfo({"content_type": "signed_data", "content": sd}).dump()
        except ImportError as exc:
            raise RuntimeError(
                "Đóng gói CMS SignedData cho PKCS#11 cần `asn1crypto` (`pip install asn1crypto`). "
                "Vui lòng dùng 'USB Token (Windows Store MY)' không cần thêm thư viện."
            ) from exc

        hex_sig = ci.hex().upper()
        if len(hex_sig) > target_hex_len:
            raise RuntimeError("Chữ ký PKCS#11 vượt kích thước đệm PDF.")

        cn_attrs = parsed_cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
        subj = str(cn_attrs[0].value) if cn_attrs else parsed_cert.subject.rfc4514_string()
        serial = format(parsed_cert.serial_number, "X")
        return hex_sig.ljust(target_hex_len, "0"), subj, serial


def _der_len(n: int) -> bytes:
    if n < 0x80:
        return bytes([n])
    raw = n.to_bytes((n.bit_length() + 7) // 8, "big")
    return bytes([0x80 | len(raw)]) + raw


def _der_tlv(tag: int, value: bytes) -> bytes:
    return bytes([tag]) + _der_len(len(value)) + value


def build_rfc3161_timestamp_request(digest_sha256: bytes) -> bytes:
    """
    Construct a minimal zero-dependency ASN.1 DER RFC 3161 `TimeStampReq`
    wrapping a 32-byte SHA-256 `MessageImprint` with `certReq = TRUE`.
    """
    if len(digest_sha256) != 32:
        raise ValueError("RFC 3161 TimeStampReq requires a 32-byte SHA-256 digest.")
    # OID 2.16.840.1.101.3.4.2.1 (id-sha256)
    oid_sha256 = _der_tlv(0x06, bytes.fromhex("608648016503040201"))
    alg_id = _der_tlv(0x30, oid_sha256 + _der_tlv(0x05, b""))
    msg_imprint = _der_tlv(0x30, alg_id + _der_tlv(0x04, digest_sha256))
    version = _der_tlv(0x02, b"\x01")
    nonce_bytes = os.urandom(8)
    nonce = _der_tlv(0x02, bytes([nonce_bytes[0] & 0x7F]) + nonce_bytes[1:])
    cert_req = _der_tlv(0x01, b"\xff")
    return _der_tlv(0x30, version + msg_imprint + nonce + cert_req)


def request_rfc3161_timestamp(
    signed_bytes: bytes,
    tsa_url: str,
    timeout: float = 8.0,
) -> Dict[str, Any]:
    """
    Request an RFC 3161 cryptographic timestamp token (`TimeStampResp`) over HTTPS/HTTP
    from `tsa_url`. Returns `{ok, tsa_url, digest_sha256, token_der, error}`.
    """
    import hashlib
    import urllib.request

    digest = hashlib.sha256(signed_bytes).digest()
    req_der = build_rfc3161_timestamp_request(digest)
    clean_url = (tsa_url or "").strip()
    if not clean_url.lower().startswith(("http://", "https://")):
        return {"ok": False, "tsa_url": clean_url, "error": "Invalid TSA URL scheme"}

    try:
        http_req = urllib.request.Request(
            clean_url,
            data=req_der,
            headers={
                "Content-Type": "application/timestamp-query",
                "User-Agent": "Antigravity-PAdES-LTV/6.0",
            },
            method="POST",
        )
        with urllib.request.urlopen(http_req, timeout=timeout) as resp:
            resp_der = resp.read()
        return {
            "ok": bool(resp_der),
            "tsa_url": clean_url,
            "digest_sha256": digest.hex(),
            "response_der": resp_der,
            "error": None if resp_der else "Empty TSA response",
        }
    except Exception as exc:
        return {
            "ok": False,
            "tsa_url": clean_url,
            "digest_sha256": digest.hex(),
            "response_der": b"",
            "error": str(exc),
        }
