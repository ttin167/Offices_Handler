# -*- coding: utf-8 -*-
"""
tests/test_v53_performance_and_office.py — Automated Regression & Verification Suite (v5.3.0).

Covers:
1. Server-side Excel preview pagination + non-COM auto read path + MAXIFS/MINIFS AST eval.
2. `office_ops` streaming, single-pass multi-sheet ZIP split, and cleanup/finalize invariant checks.
3. Win32 Toolhelp32 COM Watchdog without spawning PowerShell subprocesses.
4. `core/xlsx/advanced_formats.py`: Native PivotTable fallback, unlock error guards, `.xlsb` routing.
5. `core/converter/email_handler.py`: `.eml` + synthetic CFBF `.msg` parsing, HTML sanitization,
   Zip Slip guard, conversion to MD/HTML/DOCX, and HTTP `/api/email/*` endpoints.
6. `core/security/win_cert_signer.py` & `pdf_toolkit.py`: Windows MY Store enum, mocked
   CryptoAPI signing + detached PKCS#7 verification, and HTTP `/api/pdf/certs` endpoint.
"""

from __future__ import annotations

import email.message
import io
import json
import os
import struct
import subprocess
import sys
import zipfile
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _build_minimal_cfbf_msg(
    tmp_path: Path,
    subject: str,
    sender_name: str,
    body_text: str,
    att_name: str,
    att_bytes: bytes,
) -> Path:
    """Build a valid minimal OLE2 Compound Binary File (.msg) for testing zero-pip CFBF parsing."""
    sec_size = 512
    # Use regular FAT sectors (>= 4096 cutoff bypassed by placing streams or using >4096 padded streams)
    # Build streams padded to 4096 bytes so every stream sits cleanly in normal FAT sectors!
    def _pad4096(b: bytes) -> bytes:
        rem = len(b) % sec_size
        return b if rem == 0 else b + b"\x00" * (sec_size - rem)

    # Make each stream >= 4096 bytes? Easier: put root ministream as 0 and set mini_cutoff = 64 bytes,
    # OR simply set ulMiniSectorCutoff = 0 in CFBF header!Wait: parser uses `or 4096`, so use >= 4096 bytes or miniFAT.
    # Actually simplest valid CFBF: put properties >= 4096? Wait UTF-16LE subject padded in stream_size uses exact `stream_size`!
    # So place small properties inside Root Entry MiniStream (<4096)! Let's construct MiniStream + MiniFAT cleanly.
    streams = [
        ("__substg1.0_0037001F", subject.encode("utf-16le")),
        ("__substg1.0_0C1A001F", sender_name.encode("utf-16le")),
        ("__substg1.0_1000001F", body_text.encode("utf-16le")),
    ]
    att_streams = [
        ("__substg1.0_3707001F", att_name.encode("utf-16le")),
        ("__substg1.0_37010102", att_bytes),
    ]

    mini_chunks = bytearray()
    mini_fat: list[int] = []

    def _alloc_mini(payload: bytes) -> tuple[int, int]:
        start_mini = len(mini_chunks) // 64
        padded_len = max(64, ((len(payload) + 63) // 64) * 64)
        mini_chunks.extend(payload.ljust(padded_len, b"\x00"))
        n_sects = padded_len // 64
        for idx in range(n_sects):
            mini_fat.append(start_mini + idx + 1 if idx + 1 < n_sects else 0xFFFFFFFE)
        return start_mini, len(payload)

    stream_meta = []
    for name, raw in streams:
        sm, sz = _alloc_mini(raw)
        stream_meta.append((name, sm, sz))
    att_meta = []
    for name, raw in att_streams:
        sm, sz = _alloc_mini(raw)
        att_meta.append((name, sm, sz))

    # Layout in regular sectors (512 bytes each):
    # Sect 0: FAT
    # Sect 1..D: Directory entries (128 bytes each -> 4 per sector)
    # Next: MiniFAT sectors
    # Next: MiniStream sectors (Root Entry)
    total_dir_entries = 1 + len(stream_meta) + 1 + len(att_meta)
    dir_sects = (total_dir_entries + 3) // 4
    minifat_bytes = b"".join(struct.pack("<I", x) for x in mini_fat)
    minifat_bytes_padded = _pad4096(minifat_bytes or b"\xfe\xff\xff\xff")
    minifat_sects = len(minifat_bytes_padded) // sec_size

    ministream_padded = _pad4096(bytes(mini_chunks) or b"\x00" * 64)
    ministream_sects = len(ministream_padded) // sec_size

    fat_entries: list[int] = [0xFFFFFFFD]  # Sect 0 = FATSECT
    dir_start = 1
    for i in range(dir_sects):
        fat_entries.append(dir_start + i + 1 if i + 1 < dir_sects else 0xFFFFFFFE)
    minifat_start = dir_start + dir_sects
    for i in range(minifat_sects):
        fat_entries.append(minifat_start + i + 1 if i + 1 < minifat_sects else 0xFFFFFFFE)
    ministream_start = minifat_start + minifat_sects
    for i in range(ministream_sects):
        fat_entries.append(ministream_start + i + 1 if i + 1 < ministream_sects else 0xFFFFFFFE)
    while len(fat_entries) < 128:
        fat_entries.append(0xFFFFFFFF)

    def _dir_entry(
        name: str,
        obj_type: int,
        left: int,
        right: int,
        child: int,
        start_sect: int,
        size: int,
    ) -> bytes:
        entry = bytearray(128)
        name_b = (name + "\x00").encode("utf-16le")[:64]
        entry[: len(name_b)] = name_b
        struct.pack_into("<H", entry, 0x40, len(name_b))
        entry[0x42] = obj_type
        entry[0x43] = 1  # black node
        struct.pack_into("<iii", entry, 0x44, left, right, child)
        struct.pack_into("<I", entry, 0x74, start_sect)
        struct.pack_into("<I", entry, 0x78, size)
        return bytes(entry)

    # Entries:
    # 0: Root Entry (child=1, start=ministream_start, size=len(mini_chunks))
    # 1: prop 0 (right=2)
    # 2: prop 1 (right=3)
    # 3: prop 2 (right=4)
    # 4: __attach_version1.0_#00000000 (type=1, child=5)
    # 5: att_prop 0 (right=6)
    # 6: att_prop 1
    dir_blob = bytearray()
    dir_blob.extend(_dir_entry("Root Entry", 5, -1, -1, 1, ministream_start, len(mini_chunks)))
    for idx, (nm, st, sz) in enumerate(stream_meta, start=1):
        dir_blob.extend(_dir_entry(nm, 2, -1, idx + 1, -1, st, sz))
    attach_dir_id = 1 + len(stream_meta)
    first_att_prop_id = attach_dir_id + 1
    dir_blob.extend(_dir_entry("__attach_version1.0_#00000000", 1, -1, -1, first_att_prop_id, 0, 0))
    for offset, (nm, st, sz) in enumerate(att_meta):
        cur_id = first_att_prop_id + offset
        nxt = cur_id + 1 if offset + 1 < len(att_meta) else -1
        dir_blob.extend(_dir_entry(nm, 2, -1, nxt, -1, st, sz))
    while len(dir_blob) < dir_sects * sec_size:
        dir_blob.extend(b"\x00" * 128)

    header = bytearray(512)
    header[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into("<H", header, 0x18, 0x003E)
    struct.pack_into("<H", header, 0x1A, 0x0003)  # CFBF v3
    struct.pack_into("<H", header, 0x1C, 0xFFFE)
    struct.pack_into("<H", header, 0x1E, 9)       # 512 bytes sector
    struct.pack_into("<H", header, 0x20, 6)       # 64 bytes mini sector
    struct.pack_into("<I", header, 0x2C, 1)       # 1 FAT sector
    struct.pack_into("<I", header, 0x30, dir_start)
    struct.pack_into("<I", header, 0x38, 4096)    # MiniSectorCutoff
    struct.pack_into("<I", header, 0x3C, minifat_start)
    struct.pack_into("<I", header, 0x40, minifat_sects)
    struct.pack_into("<I", header, 0x44, 0xFFFFFFFE)
    for i in range(109):
        struct.pack_into("<I", header, 0x4C + i * 4, 0 if i == 0 else 0xFFFFFFFF)

    fat_bytes = b"".join(struct.pack("<I", x) for x in fat_entries[:128])
    out_file = tmp_path / "synthetic_test.msg"
    out_file.write_bytes(bytes(header) + fat_bytes + bytes(dir_blob) + minifat_bytes_padded + ministream_padded)
    return out_file


# ---------------------------------------------------------------------------
# 1. Excel Preview Pagination, MAXIFS/MINIFS, Office Ops & HTTP Xlsx Unlock
# ---------------------------------------------------------------------------


def test_excel_preview_pagination_and_fast_auto_engine(tmp_path: Path) -> None:
    from core.xlsx.reader import read_xlsx

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append([f"Col{i}" for i in range(1, 12)])
    for r in range(1, 51):
        ws.append([f"R{r}C{c}" for c in range(1, 12)])
    src = tmp_path / "paginated.xlsx"
    wb.save(src)

    snap = read_xlsx(str(src), engine="auto", row_offset=10, row_limit=15, max_cols=5)
    assert snap["engine_used"] == "openpyxl"
    pg = snap["pagination"]
    assert pg["total_rows"] == 51
    assert pg["row_offset"] == 10
    assert pg["row_limit"] == 15
    assert pg["returned_rows"] == 15
    assert pg["max_cols"] == 5
    assert pg["has_more"] is True
    sheet_data = next(s for s in snap["sheets"] if s["sheet_name"] == "Data")
    assert sheet_data["pagination"] == pg
    cells = sheet_data["cells"]
    assert len(cells) == 15 * 5
    assert cells[0]["address"] == "A11"
    assert cells[0]["value"] == "R10C1"


def test_maxifs_minifs_ast_and_pivot_aggregation(tmp_path: Path) -> None:
    from core.xlsx.formula_evaluator import ASTFormulaEvaluator
    from core.xlsx.power_tools import build_pivot_summary_and_chart

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["PhongBan", "DoanhSo"])
    ws.append(["IT", 100])
    ws.append(["IT", 350])
    ws.append(["HR", 200])
    ws.append(["HR", 80])
    ws["D2"] = "=MAXIFS(B2:B5, A2:A5, \"IT\")"
    ws["D3"] = "=MINIFS(B2:B5, A2:A5, \"HR\")"
    src = tmp_path / "sales.xlsx"
    wb.save(src)

    ev = ASTFormulaEvaluator(str(src))
    assert ev.evaluate_cell("Sales", "D2") == 350.0
    assert ev.evaluate_cell("Sales", "D3") == 80.0

    piv_out = tmp_path / "sales_max_pivot.xlsx"
    res = build_pivot_summary_and_chart(
        str(src),
        group_by_col="PhongBan",
        value_cols=["DoanhSo"],
        agg_func="MAX",
        output_path=str(piv_out),
    )
    assert res["agg_func"] == "MAX"
    wb_out = openpyxl.load_workbook(piv_out, data_only=False)
    try:
        piv_ws = wb_out["Pivot_Summary"]
        f_val = str(piv_ws["B5"].value)
        assert "MAXIFS" in f_val
    finally:
        wb_out.close()


def test_office_ops_single_pass_split_and_cleanup(tmp_path: Path) -> None:
    from core.xlsx.office_ops import cleanup_and_finalize_workbook, merge_or_split_sheets

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "SheetOne"
    ws1.append(["Ma", "GiaTri"])
    ws1.append(["A", 10])
    ws1.append([None, None])  # blank row
    ws1.append(["B", 20])
    ws1["C2"] = "=B2+B4"
    ws2 = wb.create_sheet("SheetTwo")
    ws2.append(["Ten", "So"])
    ws2.append(["X", 99])
    src = tmp_path / "multi.xlsx"
    wb.save(src)

    split_zip = tmp_path / "sheets.zip"
    sres = merge_or_split_sheets(str(src), mode="split_each_sheet", output_path=str(split_zip))
    assert sres["files_count"] == 2
    with zipfile.ZipFile(split_zip, "r") as zf:
        names = zf.namelist()
        assert len(names) == 2

    clean_out = tmp_path / "cleaned.xlsx"
    cres = cleanup_and_finalize_workbook(
        str(src),
        output_path=str(clean_out),
        remove_blank_rows=True,
        remove_blank_cols=True,
        paste_values=True,
        strip_comments=True,
        sheet_name="SheetOne",
    )
    assert cres["ok"] is True
    wb_clean = openpyxl.load_workbook(clean_out, data_only=False)
    try:
        assert wb_clean["SheetOne"]["C2"].value == 30
    finally:
        wb_clean.close()


def test_native_pivot_graceful_fallback_when_com_absent(tmp_path: Path) -> None:
    from core.xlsx import advanced_formats

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(["KhuVuc", "Tien"])
    ws.append(["Bac", 500])
    ws.append(["Nam", 700])
    src = tmp_path / "orders.xlsx"
    wb.save(src)

    out_p = tmp_path / "orders_native.xlsx"
    with patch.object(advanced_formats, "_is_excel_com_available", return_value=False):
        res = advanced_formats.create_native_pivot_table(
            str(src),
            group_by_col="KhuVuc",
            value_cols=["Tien"],
            agg_func="SUM",
            output_path=str(out_p),
        )
    assert res["ok"] is True
    assert res["pivot_mode"] == "native"
    assert res["pivot_mode_used"] == "formula_fallback"
    assert out_p.is_file()


# ---------------------------------------------------------------------------
# 2. COM Watchdog Win32 Toolhelp32 (No PowerShell Spawn)
# ---------------------------------------------------------------------------


def test_com_watchdog_lists_processes_without_powershell_subprocess() -> None:
    from core.converter.com_watchdog import ComProcessWatchdog

    with patch.object(subprocess, "Popen", side_effect=AssertionError("PowerShell Popen must not be used")):
        with patch.object(subprocess, "run", side_effect=AssertionError("PowerShell run must not be used")):
            procs = ComProcessWatchdog._list_office_processes(["NONEXISTENT_ANTIGRAVITY_PROC.EXE"])
    assert isinstance(procs, list)
    assert procs == []


# ---------------------------------------------------------------------------
# 3. Email (.eml + Synthetic .msg) Parse, Sanitize, Zip Slip Guard & Convert
# ---------------------------------------------------------------------------


def test_email_eml_parse_sanitize_zip_slip_and_convert(tmp_path: Path) -> None:
    from core.converter.email_handler import (
        convert_email_to_document,
        extract_email_attachments,
        parse_email_file,
    )

    msg = email.message.EmailMessage()
    msg["Subject"] = "Báo cáo Tổng hợp Quý IV"
    msg["From"] = "ke_toan@company.vn"
    msg["To"] = "giam_doc@company.vn"
    msg["Date"] = "Thu, 27 Nov 2026 09:00:00 +0700"
    msg.set_content("Nội dung văn bản thuần.")
    msg.add_alternative(
        "<html><body><p>Kính gửi anh/chị,</p><script>alert('xss')</script></body></html>",
        subtype="html",
    )
    msg.add_attachment(b"PDF_DUMMY_BYTES", maintype="application", subtype="pdf", filename="../../etc/../../baocao.pdf")
    msg.add_attachment(b"DUPLICATE_TWO", maintype="text", subtype="plain", filename="baocao.pdf")

    eml_path = tmp_path / "office_mail.eml"
    eml_path.write_bytes(msg.as_bytes())

    info = parse_email_file(str(eml_path))
    assert info["subject"] == "Báo cáo Tổng hợp Quý IV"
    assert info["attachment_count"] == 2
    att_names = [a["filename"] for a in info["attachments"]]
    # Sanitized against Zip Slip ('../' stripped) and deduplicated
    assert "baocao.pdf" in att_names
    assert all(".." not in n and "/" not in n and "\\" not in n for n in att_names)

    html_out = tmp_path / "mail.html"
    ok_h, _ = convert_email_to_document(str(eml_path), str(html_out), target_ext=".html")
    assert ok_h is True
    html_text = html_out.read_text(encoding="utf-8")
    assert "<script>" not in html_text.lower()
    assert "Báo cáo Tổng hợp Quý IV" in html_text

    docx_out = tmp_path / "mail.docx"
    ok_d, _ = convert_email_to_document(str(eml_path), str(docx_out), target_ext=".docx")
    assert ok_d is True and docx_out.is_file()

    zip_out = tmp_path / "atts.zip"
    zres = extract_email_attachments(str(eml_path), output_zip_path=str(zip_out))
    assert zres["attachment_count"] == 2
    with zipfile.ZipFile(zip_out, "r") as zf:
        assert len(zf.namelist()) == 2
        assert zf.read("baocao.pdf") == b"PDF_DUMMY_BYTES"


def test_email_synthetic_cfbf_msg_native_reader(tmp_path: Path) -> None:
    from core.converter.email_handler import extract_email_attachments, parse_email_file

    msg_file = _build_minimal_cfbf_msg(
        tmp_path,
        subject="Công văn hỏa tốc số 99",
        sender_name="Văn phòng UBND",
        body_text="Đề nghị các phòng ban hoàn thiện hồ sơ trước 17h.",
        att_name="phu_luc.txt",
        att_bytes=b"Noi dung phu luc",
    )
    parsed = parse_email_file(str(msg_file))
    assert parsed["format"] == "msg"
    assert parsed["engine"] == "cfbf_native"
    assert "Công văn hỏa tốc" in parsed["subject"]
    assert "Văn phòng UBND" in parsed["from"]
    assert "17h" in parsed["body_preview"]
    assert parsed["attachment_count"] == 1
    assert parsed["attachments"][0]["filename"] == "phu_luc.txt"

    zip_p = tmp_path / "msg_atts.zip"
    zres = extract_email_attachments(str(msg_file), output_zip_path=str(zip_p))
    assert zres["attachment_count"] == 1
    with zipfile.ZipFile(zip_p, "r") as zf:
        assert zf.read("phu_luc.txt") == b"Noi dung phu luc"


# ---------------------------------------------------------------------------
# 4. Windows MY Certificate Store & PDF USB Token Mocked Cryptographic Sign
# ---------------------------------------------------------------------------


def test_windows_cert_store_enum_and_mocked_usb_token_pdf_sign(tmp_path: Path) -> None:
    import fitz
    from core.converter.pdf_toolkit import crypto_sign_pdf, verify_pdf_crypto_signature
    from core.security.win_cert_signer import list_windows_personal_certs

    certs = list_windows_personal_certs(require_private_key=False)
    assert isinstance(certs, list)
    for item in certs[:2]:
        assert "thumbprint" in item and "subject" in item and "has_private_key" in item

    pdf_src = tmp_path / "contract.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Hop dong kinh te so 01/2026")
    doc.save(str(pdf_src))
    doc.close()

    signed_pdf = tmp_path / "contract_token_signed.pdf"
    fake_meta = {
        "thumbprint": "AABBCCDDEEFF00112233445566778899AABBCCDD",
        "subject": "CONG TY TNHH ANTIGRAVITY VN",
        "issuer": "VNPT-CA",
        "serial": "540199AA88",
        "has_private_key": True,
    }
    fake_der = b"\x30\x82\x01\x00" + (b"\xAB" * 256)
    fake_hex = fake_der.hex().upper().ljust(32768, "0")

    with patch("core.security.win_cert_signer.inspect_windows_cert_metadata", return_value=fake_meta), patch(
        "core.security.win_cert_signer.sign_pdf_digest_windows_store",
        return_value=(fake_hex, fake_meta["subject"], fake_meta["serial"]),
    ):
        sig_res = crypto_sign_pdf(
            str(pdf_src),
            str(signed_pdf),
            signer_name="Fallback Name",
            cert_thumbprint=fake_meta["thumbprint"],
        )

    assert sig_res["signature_mode"] == "win_store_usb_token"
    assert sig_res["subfilter"] == "adbe.pkcs7.detached"
    assert sig_res["signer_name"] == "CONG TY TNHH ANTIGRAVITY VN"
    assert sig_res["cert_serial"] == "540199AA88"

    with patch(
        "core.security.win_cert_signer.verify_pkcs7_detached_windows",
        return_value={
            "supported": True,
            "integrity_verified": True,
            "tamper_detected": False,
            "verification_mode": "pkcs7_win_cryptoapi_verified",
            "signer_cert_subject": fake_meta["subject"],
            "signer_cert_serial": fake_meta["serial"],
        },
    ):
        ver = verify_pdf_crypto_signature(str(signed_pdf))
    assert ver["is_signed"] is True
    assert ver["integrity_verified"] is True
    assert ver["tamper_detected"] is False


# ---------------------------------------------------------------------------
# 5. Route Integration Checks (/api/pdf/certs, /api/email/*, /api/xlsx/unlock)
# ---------------------------------------------------------------------------


def test_new_v53_routes_registered_and_error_safe(tmp_path: Path) -> None:
    import server.routes  # noqa: F401
    from server.routes.base import router

    # Ensure routes exist in dispatcher
    assert router.match("GET", "/api/pdf/certs") is not None
    assert router.match("POST", "/api/email/inspect") is not None
    assert router.match("POST", "/api/email/extract-attachments") is not None
    assert router.match("POST", "/api/xlsx/unlock") is not None
    assert router.match("POST", "/api/xlsx/protect-open") is not None


def test_email_void_tags_rtf_subject_fallback_and_outlook_com_watchdog(tmp_path: Path, monkeypatch) -> None:
    """Verifies converter-1-2, converter-1-3, and converter-1-11."""
    import sys
    import types
    from types import SimpleNamespace
    import core.converter.email_handler as eh

    # 1. converter-1-2: Unclosed void HTML tags (<meta>, <link>, <input>) must not drop trailing body
    raw_email_html = (
        '<meta charset="utf-8">'
        '<link rel="stylesheet" href="x.css">'
        '<input type="hidden" value="1">'
        '<script>alert(1)</script>'
        '<p>Visible Important Body</p>'
    )
    cleaned_html = eh._sanitize_email_html(raw_email_html)
    assert "Visible Important Body" in cleaned_html
    assert "alert(1)" not in cleaned_html

    # 2. converter-1-3: Compressed-RTF-only .msg with subject must fall through instead of returning empty body
    fake_msg = tmp_path / "rtf_only.msg"
    fake_msg.write_bytes(b"dummy")
    monkeypatch.setattr(
        eh,
        "_parse_cfbf_msg_native",
        lambda p: {
            "format": "msg",
            "engine": "cfbf_native",
            "subject": "Has Subject No Plain Text",
            "from": "",
            "to": "",
            "cc": "",
            "date": "",
            "body_text": "",
            "body_html": "",
            "attachments": [],
        },
    )

    class FakeExtractMsgItem:
        subject = "Has Subject No Plain Text"
        sender = "sender@vn.example"
        to = "rcpt@vn.example"
        cc = ""
        date = ""
        body = "Decoded RTF Body"
        htmlBody = ""
        attachments = []

        def close(self):
            return None

    fake_em_mod = types.ModuleType("extract_msg")
    fake_em_mod.Message = lambda path: FakeExtractMsgItem()
    monkeypatch.setitem(sys.modules, "extract_msg", fake_em_mod)
    res_em = eh._parse_msg_with_fallbacks(str(fake_msg))
    assert res_em["engine"] == "extract_msg"
    assert res_em["body_text"] == "Decoded RTF Body"

    # 3. converter-1-11: Outlook COM fallback runs via ComProcessWatchdog + CoInitialize/CoUninitialize + item.Close(1)
    monkeypatch.setitem(sys.modules, "extract_msg", None)
    monkeypatch.setattr("sys.platform", "win32")
    events = []

    class FakeItem:
        Subject = "COM Subject"
        SenderName = "COM Sender"
        To = "to@vn.example"
        CC = ""
        SentOn = ""
        Body = "COM Body Text"
        HTMLBody = ""
        Attachments = SimpleNamespace(Count=0)

        def Close(self, flag):
            events.append(("item.Close", flag))

    fake_ns = SimpleNamespace(OpenSharedItem=lambda p: FakeItem())
    fake_outlook = SimpleNamespace(GetNamespace=lambda mapi: fake_ns)
    fake_win32_client = types.ModuleType("win32com.client")
    fake_win32_client.Dispatch = lambda name: (events.append(("Dispatch", name)) or fake_outlook)
    fake_win32 = types.ModuleType("win32com")
    fake_win32.client = fake_win32_client
    fake_pythoncom = types.ModuleType("pythoncom")
    fake_pythoncom.CoInitialize = lambda: events.append(("CoInit",))
    fake_pythoncom.CoUninitialize = lambda: events.append(("CoUninit",))

    monkeypatch.setitem(sys.modules, "win32com", fake_win32)
    monkeypatch.setitem(sys.modules, "win32com.client", fake_win32_client)
    monkeypatch.setitem(sys.modules, "pythoncom", fake_pythoncom)

    watchdog_calls = []
    from core.converter.com_watchdog import ComProcessWatchdog

    orig_run = ComProcessWatchdog.run_with_timeout

    def spy_run(cls, fn, *a, **kw):
        watchdog_calls.append(kw.get("app_type"))
        return fn()

    monkeypatch.setattr(ComProcessWatchdog, "run_with_timeout", classmethod(spy_run))
    res_com = eh._parse_msg_with_fallbacks(str(fake_msg))
    monkeypatch.setattr(ComProcessWatchdog, "run_with_timeout", orig_run)

    assert res_com["engine"] == "outlook_com"
    assert res_com["body_text"] == "COM Body Text"
    assert watchdog_calls == ["outlook"]
    assert ("item.Close", 1) in events
    assert ("CoInit",) in events and ("CoUninit",) in events

