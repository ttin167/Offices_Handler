# -*- coding: utf-8 -*-
"""
core.converter.email_handler — Office Email (.eml / .msg) Parser, Converter & Extractor (v5.3.0).

Zero-Pip Native First:
1. `.eml` (RFC 5322): Python stdlib `email.parser.BytesParser` + `email.policy.default`.
2. `.msg` (Outlook MAPI CFBF): Optional `extract_msg` -> pure-Python OLE2/CFBF MAPI stream
   reader (no third-party packages required) -> isolated `Outlook.Application` COM fallback.
3. Conversion: Composes clean HTML header + sanitized body, delegating `.docx`/`.pdf`/`.md`
   rendering to `core.converter.html_data`.
4. Attachments: Safe extraction to `.zip` with filename sanitization (`ERR_SEC_005`).
"""

from __future__ import annotations

import email
import email.policy
import html as html_lib
import os
import re
import shutil
import struct
import sys
import tempfile
import zipfile
from email.message import EmailMessage
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


_CFBF_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_FREE_SECT = 0xFFFFFFFF
_END_OF_CHAIN = 0xFFFFFFFE
_FAT_SECT = 0xFFFFFFFD
_DIF_SECT = 0xFFFFFFFC
_MAX_REG_SECT = 0xFFFFFFFA


def _sanitize_attachment_filename(raw_name: Optional[str], index: int) -> str:
    """Prevent Zip Slip / path traversal and illegal Windows path characters (`ERR_SEC_005`)."""
    name = (raw_name or "").replace("\\", "/").split("/")[-1].strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", name).strip(". ")
    if not name:
        name = f"attachment_{index}.bin"
    return name[:180]


def _dedup_filename(name: str, seen: set[str]) -> str:
    stem, ext = os.path.splitext(name)
    candidate = name
    idx = 1
    while candidate.lower() in seen:
        candidate = f"{stem}_{idx}{ext}"
        idx += 1
    seen.add(candidate.lower())
    return candidate


_ALLOWED_HTML_TAGS = frozenset({
    "a", "abbr", "b", "blockquote", "br", "caption", "code", "col", "colgroup",
    "dd", "del", "div", "dl", "dt", "em", "font", "h1", "h2", "h3", "h4",
    "h5", "h6", "hr", "i", "img", "ins", "kbd", "li", "mark", "ol", "p",
    "pre", "q", "s", "small", "span", "strong", "sub", "sup", "table",
    "tbody", "td", "tfoot", "th", "thead", "tr", "u", "ul",
})

_VOID_HTML_TAGS = frozenset({
    "area", "base", "br", "col", "embed", "frame", "hr", "img", "input",
    "link", "meta", "param", "source", "track", "wbr",
})

_BLOCKED_CONTAINER_TAGS = frozenset({
    "applet", "base", "button", "embed", "form", "frame", "frameset",
    "iframe", "input", "link", "math", "meta", "noscript", "object",
    "script", "select", "style", "svg", "textarea", "title", "xmp",
})

_ALLOWED_ATTRS = frozenset({
    "align", "alt", "bgcolor", "border", "cellpadding", "cellspacing",
    "class", "color", "colspan", "dir", "face", "height", "href", "lang",
    "rowspan", "size", "span", "src", "style", "title", "valign", "width",
})

_SAFE_STYLE_PROP_RE = re.compile(r"(?is)(expression|javascript|vbscript|behavior|@import|url\s*\()")


def _is_safe_url(raw_url: str, *, allow_data_image: bool = False) -> bool:
    """Validate URL schemes against XSS vectors (strips control/whitespace obfuscation)."""
    cleaned = re.sub(r"[\x00-\x20]+", "", (raw_url or "")).strip()
    if not cleaned:
        return True
    lower = cleaned.lower()
    if lower.startswith(("javascript:", "vbscript:", "file:", "livescript:", "mocha:")):
        return False
    if lower.startswith("data:"):
        return bool(allow_data_image and re.match(r"^data:image/(png|jpeg|jpg|gif|webp);base64,[a-z0-9+/=]+$", lower))
    if lower.startswith(("http://", "https://", "mailto:", "cid:", "#", "/")):
        return True
    if ":" not in lower.split("/", 1)[0]:
        return True
    return False


class SafeEmailHTMLSanitizer(HTMLParser):
    """
    DOM-style allowlist HTML sanitizer built on Python stdlib `html.parser.HTMLParser`.
    Strips active elements (`<script>`, `<svg>`, `<iframe>`, `<object>`, `<math>`),
    all inline event handlers (`on*`), unsafe URL schemes, and comments.
    """

    def __init__(self) -> None:
        super().__init__(convert_charrefs=False)
        self._out: List[str] = []
        self._blocked_depth: int = 0

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        if t in _BLOCKED_CONTAINER_TAGS:
            if t not in _VOID_HTML_TAGS:
                self._blocked_depth += 1
            return
        if self._blocked_depth > 0 or t not in _ALLOWED_HTML_TAGS:
            return
        attr_str = self._serialize_safe_attrs(t, attrs)
        self._out.append(f"<{t}{attr_str}>")

    def handle_startendtag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        if t in _BLOCKED_CONTAINER_TAGS or self._blocked_depth > 0 or t not in _ALLOWED_HTML_TAGS:
            return
        attr_str = self._serialize_safe_attrs(t, attrs)
        self._out.append(f"<{t}{attr_str} />")

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in _BLOCKED_CONTAINER_TAGS:
            if t not in _VOID_HTML_TAGS and self._blocked_depth > 0:
                self._blocked_depth -= 1
            return
        if self._blocked_depth > 0 or t not in _ALLOWED_HTML_TAGS or t in _VOID_HTML_TAGS:
            return
        self._out.append(f"</{t}>")

    def handle_data(self, data: str) -> None:
        if self._blocked_depth == 0:
            self._out.append(html_lib.escape(data, quote=False))

    def handle_entityref(self, name: str) -> None:
        if self._blocked_depth == 0:
            self._out.append(f"&{name};")

    def handle_charref(self, name: str) -> None:
        if self._blocked_depth == 0:
            self._out.append(f"&#{name};")

    def handle_comment(self, data: str) -> None:
        return  # Drop HTML comments (prevents conditional comment XSS)

    @staticmethod
    def _serialize_safe_attrs(tag: str, attrs: List[Tuple[str, Optional[str]]]) -> str:
        safe_parts: List[str] = []
        for raw_k, raw_v in attrs:
            k = (raw_k or "").strip().lower()
            if not k or k.startswith("on") or k not in _ALLOWED_ATTRS:
                continue
            v = raw_v or ""
            if k in ("href", "src"):
                if not _is_safe_url(v, allow_data_image=(tag == "img" and k == "src")):
                    v = "#"
            elif k == "style":
                if _SAFE_STYLE_PROP_RE.search(v):
                    continue
            safe_parts.append(f' {k}="{html_lib.escape(v, quote=True)}"')
        return "".join(safe_parts)

    def get_sanitized_html(self) -> str:
        return "".join(self._out)


def _sanitize_email_html(raw_html: str) -> str:
    """Parse and sanitize untrusted HTML with strict DOM allowlist before DOCX/PDF rendering."""
    if not raw_html:
        return ""
    parser = SafeEmailHTMLSanitizer()
    parser.feed(raw_html)
    parser.close()
    return parser.get_sanitized_html()


def _html_to_plain_fallback(raw_html: str) -> str:
    text = re.sub(r"(?is)<(style|script)\b[^>]*>.*?</\1>", "", raw_html)
    text = re.sub(r"(?is)<br\s*/?>", "\n", text)
    text = re.sub(r"(?is)</(p|div|tr|li|h[1-6])>", "\n", text)
    text = re.sub(r"(?s)<[^>]+>", "", text)
    lines = [ln.strip() for ln in html_lib.unescape(text).splitlines()]
    return "\n".join(ln for idx, ln in enumerate(lines) if ln or (idx > 0 and lines[idx - 1]))


def _decode_text_bytes(payload: bytes, charset: Optional[str] = None) -> str:
    for enc in [charset, "utf-8", "utf-8-sig", "cp1258", "cp1252", "latin-1"]:
        if not enc:
            continue
        try:
            return payload.decode(enc, errors="strict")
        except Exception:
            continue
    return payload.decode("utf-8", errors="replace")


# ---------------------------------------------------------------------------
# Pure-Python CFBF (.msg MAPI OLE2) Reader (Zero External Dependencies)
# ---------------------------------------------------------------------------


def _read_cfbf_chain(
    start_sect: int,
    fat: List[int],
    buf: bytes,
    sec_size: int,
    header_bytes: int = 512,
    max_len: Optional[int] = None,
) -> bytes:
    """Read a sector chain bounded by FAT/MiniFAT with cycle protection."""
    chunks: List[bytes] = []
    seen: set[int] = set()
    sect = start_sect
    total = 0
    while 0 <= sect <= _MAX_REG_SECT:
        if sect in seen:
            break
        seen.add(sect)
        offset = header_bytes + sect * sec_size
        if offset >= len(buf):
            break
        chunk = buf[offset : offset + sec_size]
        chunks.append(chunk)
        total += len(chunk)
        if max_len is not None and total >= max_len:
            break
        if sect >= len(fat):
            break
        sect = fat[sect]
    raw = b"".join(chunks)
    return raw[:max_len] if max_len is not None else raw


def _parse_cfbf_msg_native(msg_path: str) -> Dict[str, Any]:
    """Minimal, deterministic OLE2 CFBF MAPI property parser for Outlook `.msg` files."""
    data = Path(msg_path).read_bytes()
    if len(data) < 512 or data[:8] != _CFBF_MAGIC:
        raise ValueError("Tệp .msg không đúng định dạng Microsoft OLE2 Compound Binary.")

    u_major_ver = struct.unpack_from("<H", data, 0x1A)[0]
    sec_shift = struct.unpack_from("<H", data, 0x1E)[0]
    mini_shift = struct.unpack_from("<H", data, 0x20)[0]
    sec_size = 1 << sec_shift if sec_shift in (9, 12) else 512
    mini_size = 1 << mini_shift if 4 <= mini_shift <= 10 else 64

    num_fat_sects = struct.unpack_from("<I", data, 0x2C)[0]
    first_dir_sect = struct.unpack_from("<I", data, 0x30)[0]
    mini_cutoff = struct.unpack_from("<I", data, 0x38)[0] or 4096
    first_minifat_sect = struct.unpack_from("<I", data, 0x3C)[0]
    first_difat_sect = struct.unpack_from("<I", data, 0x44)[0]

    fat_sect_ids: List[int] = []
    for i in range(109):
        sid = struct.unpack_from("<I", data, 0x4C + i * 4)[0]
        if sid <= _MAX_REG_SECT:
            fat_sect_ids.append(sid)

    # Extra DIFAT sectors for large `.msg` files with heavy attachments
    dif_sect = first_difat_sect
    seen_dif: set[int] = set()
    entries_per_sect = (sec_size // 4) - 1
    while 0 <= dif_sect <= _MAX_REG_SECT and len(fat_sect_ids) < num_fat_sects:
        if dif_sect in seen_dif:
            break
        seen_dif.add(dif_sect)
        off = 512 + dif_sect * sec_size
        if off + sec_size > len(data):
            break
        for j in range(entries_per_sect):
            sid = struct.unpack_from("<I", data, off + j * 4)[0]
            if sid <= _MAX_REG_SECT:
                fat_sect_ids.append(sid)
        dif_sect = struct.unpack_from("<I", data, off + entries_per_sect * 4)[0]

    fat: List[int] = []
    for fid in fat_sect_ids[:num_fat_sects]:
        off = 512 + fid * sec_size
        if off + sec_size <= len(data):
            fat.extend(struct.unpack_from(f"<{sec_size // 4}I", data, off))

    dir_bytes = _read_cfbf_chain(first_dir_sect, fat, data, sec_size)
    dir_entries: List[Dict[str, Any]] = []
    for pos in range(0, len(dir_bytes) - 127, 128):
        entry = dir_bytes[pos : pos + 128]
        cb_name = struct.unpack_from("<H", entry, 0x40)[0]
        obj_type = entry[0x42]
        raw_name = entry[: max(0, min(64, cb_name - 2))] if cb_name >= 2 else b""
        name = raw_name.decode("utf-16le", errors="ignore").rstrip("\x00")
        left_id, right_id, child_id = struct.unpack_from("<iii", entry, 0x44)
        start_sect = struct.unpack_from("<I", entry, 0x74)[0]
        if u_major_ver >= 4:
            stream_size = struct.unpack_from("<Q", entry, 0x78)[0]
        else:
            stream_size = struct.unpack_from("<I", entry, 0x78)[0]
        dir_entries.append(
            {
                "name": name,
                "type": obj_type,
                "left": left_id,
                "right": right_id,
                "child": child_id,
                "start": start_sect,
                "size": stream_size,
            }
        )

    if not dir_entries:
        raise ValueError("Cấu trúc thư mục OLE2 của tệp .msg bị rỗng.")

    root_entry = dir_entries[0]
    ministream = _read_cfbf_chain(
        root_entry["start"], fat, data, sec_size, max_len=root_entry["size"]
    )
    minifat_bytes = (
        _read_cfbf_chain(first_minifat_sect, fat, data, sec_size)
        if first_minifat_sect <= _MAX_REG_SECT
        else b""
    )
    minifat = (
        list(struct.unpack_from(f"<{len(minifat_bytes) // 4}I", minifat_bytes, 0))
        if len(minifat_bytes) >= 4
        else []
    )

    def _read_entry_bytes(ent: Dict[str, Any]) -> bytes:
        sz = int(ent["size"] or 0)
        if sz <= 0:
            return b""
        if sz < mini_cutoff and ent["type"] == 2 and ministream:
            return _read_cfbf_chain(
                ent["start"], minifat, ministream, mini_size, header_bytes=0, max_len=sz
            )
        return _read_cfbf_chain(ent["start"], fat, data, sec_size, max_len=sz)

    def _walk_storage_children(storage_idx: int) -> List[Tuple[int, Dict[str, Any]]]:
        child_idx = dir_entries[storage_idx]["child"]
        out: List[Tuple[int, Dict[str, Any]]] = []
        seen_ids: set[int] = set()
        stack = [child_idx] if 0 <= child_idx < len(dir_entries) else []
        while stack:
            nid = stack.pop()
            if nid < 0 or nid >= len(dir_entries) or nid in seen_ids:
                continue
            seen_ids.add(nid)
            ent = dir_entries[nid]
            out.append((nid, ent))
            if ent["left"] >= 0:
                stack.append(ent["left"])
            if ent["right"] >= 0:
                stack.append(ent["right"])
        return out

    root_children = _walk_storage_children(0)
    props: Dict[str, bytes] = {}
    attach_storages: List[int] = []
    for nid, ent in root_children:
        lname = ent["name"].lower()
        if ent["type"] == 2 and lname.startswith("__substg1.0_"):
            tag = lname[len("__substg1.0_") :]
            props[tag] = _read_entry_bytes(ent)
        elif ent["type"] == 1 and lname.startswith("__attach_version1.0_"):
            attach_storages.append(nid)

    def _read_prop_text(tag_unicode: str, tag_ansi: str) -> str:
        if tag_unicode in props:
            return props[tag_unicode].decode("utf-16le", errors="replace").rstrip("\x00").strip()
        if tag_ansi in props:
            return _decode_text_bytes(props[tag_ansi].rstrip(b"\x00")).strip()
        return ""

    subject = _read_prop_text("0037001f", "0037001e") or "(Không có tiêu đề)"
    sender_name = _read_prop_text("0c1a001f", "0c1a001e")
    sender_addr = _read_prop_text("0c1f001f", "0c1f001e") or _read_prop_text("0065001f", "0065001e")
    if sender_name and sender_addr and sender_addr.lower() not in sender_name.lower():
        sender = f"{sender_name} <{sender_addr}>"
    else:
        sender = sender_name or sender_addr or ""

    to_str = _read_prop_text("0e04001f", "0e04001e")
    cc_str = _read_prop_text("0e03001f", "0e03001e")
    body_text = _read_prop_text("1000001f", "1000001e")
    body_html = ""
    if "10130102" in props:
        body_html = _decode_text_bytes(props["10130102"])
    elif "1013001f" in props or "1013001e" in props:
        body_html = _read_prop_text("1013001f", "1013001e")

    if not body_text and body_html:
        body_text = _html_to_plain_fallback(body_html)

    date_str = ""
    hdr_text = _read_prop_text("007d001f", "007d001e")
    if hdr_text:
        m_date = re.search(r"(?im)^Date:\s*(.+)$", hdr_text)
        if m_date:
            date_str = m_date.group(1).strip()

    attachments: List[Dict[str, Any]] = []
    seen_names: set[str] = set()
    for att_idx, att_sid in enumerate(attach_storages, start=1):
        att_props: Dict[str, bytes] = {}
        for _, sub_ent in _walk_storage_children(att_sid):
            sub_l = sub_ent["name"].lower()
            if sub_ent["type"] == 2 and sub_l.startswith("__substg1.0_"):
                att_props[sub_l[len("__substg1.0_") :]] = _read_entry_bytes(sub_ent)
        payload = att_props.get("37010102")
        if payload is None:
            continue
        long_fn = (
            att_props["3707001f"].decode("utf-16le", errors="replace").rstrip("\x00").strip()
            if "3707001f" in att_props
            else ""
        )
        short_fn = (
            att_props["3704001f"].decode("utf-16le", errors="replace").rstrip("\x00").strip()
            if "3704001f" in att_props
            else ""
        )
        mime_type = (
            att_props["370e001f"].decode("utf-16le", errors="replace").rstrip("\x00").strip()
            if "370e001f" in att_props
            else "application/octet-stream"
        )
        raw_fn = long_fn or short_fn or f"attachment_{att_idx}.bin"
        safe_fn = _dedup_filename(_sanitize_attachment_filename(raw_fn, att_idx), seen_names)
        attachments.append(
            {
                "filename": safe_fn,
                "size_bytes": len(payload),
                "content_type": mime_type or "application/octet-stream",
                "payload": payload,
            }
        )

    return {
        "format": "msg",
        "engine": "cfbf_native",
        "subject": subject,
        "from": sender,
        "to": to_str,
        "cc": cc_str,
        "date": date_str,
        "body_text": body_text,
        "body_html": body_html,
        "attachments": attachments,
    }


def _parse_msg_with_fallbacks(msg_path: str) -> Dict[str, Any]:
    """Parse Outlook `.msg` using optional `extract_msg`, native CFBF reader, or Outlook COM."""
    abs_path = str(Path(msg_path).resolve())

    # 1. Pure-Python CFBF native parser first (instant, zero pip, zero COM popup)
    native_res: Optional[Dict[str, Any]] = None
    native_err: Optional[Exception] = None
    try:
        native_res = _parse_cfbf_msg_native(abs_path)
        if native_res.get("body_text") or native_res.get("body_html"):
            return native_res
    except Exception as exc:
        native_err = exc

    # 2. Optional `extract_msg` (supports compressed RTF bodies nicely if installed)
    try:
        import extract_msg  # type: ignore

        msg = extract_msg.Message(abs_path)
        try:
            attachments: List[Dict[str, Any]] = []
            seen_names: set[str] = set()
            for idx, att in enumerate(getattr(msg, "attachments", []) or [], start=1):
                raw_data = getattr(att, "data", None)
                if not isinstance(raw_data, (bytes, bytearray)):
                    continue
                fn = getattr(att, "longFilename", None) or getattr(att, "shortFilename", None)
                safe_fn = _dedup_filename(_sanitize_attachment_filename(fn, idx), seen_names)
                attachments.append(
                    {
                        "filename": safe_fn,
                        "size_bytes": len(raw_data),
                        "content_type": getattr(att, "mimetype", None) or "application/octet-stream",
                        "payload": bytes(raw_data),
                    }
                )
            html_body = ""
            raw_html = getattr(msg, "htmlBody", None)
            if isinstance(raw_html, bytes):
                html_body = _decode_text_bytes(raw_html)
            elif isinstance(raw_html, str):
                html_body = raw_html
            return {
                "format": "msg",
                "engine": "extract_msg",
                "subject": str(getattr(msg, "subject", None) or "(Không có tiêu đề)"),
                "from": str(getattr(msg, "sender", None) or ""),
                "to": str(getattr(msg, "to", None) or ""),
                "cc": str(getattr(msg, "cc", None) or ""),
                "date": str(getattr(msg, "date", None) or ""),
                "body_text": str(getattr(msg, "body", None) or ""),
                "body_html": html_body,
                "attachments": attachments,
            }
        finally:
            try:
                msg.close()
            except Exception:
                pass
    except ImportError:
        pass
    except Exception:
        pass

    # 3. Outlook COM fallback on Windows wrapped with ComProcessWatchdog + CoInitialize + item.Close
    if sys.platform == "win32":
        def _outlook_com_read() -> Dict[str, Any]:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore

            pythoncom.CoInitialize()
            outlook = None
            item = None
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                ns = outlook.GetNamespace("MAPI")
                item = ns.OpenSharedItem(abs_path)
                attachments_com: List[Dict[str, Any]] = []
                seen_com: set[str] = set()
                with tempfile.TemporaryDirectory() as tmp_att_dir:
                    att_collection = getattr(item, "Attachments", None)
                    att_count = getattr(att_collection, "Count", 0) if att_collection is not None else 0
                    for idx in range(1, att_count + 1):
                        att = att_collection.Item(idx)
                        safe_fn = _dedup_filename(
                            _sanitize_attachment_filename(getattr(att, "FileName", None), idx),
                            seen_com,
                        )
                        tmp_p = os.path.join(tmp_att_dir, safe_fn)
                        att.SaveAsFile(tmp_p)
                        if os.path.isfile(tmp_p):
                            payload = Path(tmp_p).read_bytes()
                            attachments_com.append(
                                {
                                    "filename": safe_fn,
                                    "size_bytes": len(payload),
                                    "content_type": "application/octet-stream",
                                    "payload": payload,
                                }
                            )
                return {
                    "format": "msg",
                    "engine": "outlook_com",
                    "subject": str(getattr(item, "Subject", "") or "(Không có tiêu đề)"),
                    "from": str(getattr(item, "SenderName", "") or getattr(item, "SenderEmailAddress", "") or ""),
                    "to": str(getattr(item, "To", "") or ""),
                    "cc": str(getattr(item, "CC", "") or ""),
                    "date": str(getattr(item, "SentOn", "") or ""),
                    "body_text": str(getattr(item, "Body", "") or ""),
                    "body_html": str(getattr(item, "HTMLBody", "") or ""),
                    "attachments": attachments_com,
                }
            finally:
                if item is not None:
                    try:
                        # olDiscard = 1 closes item without prompting/saving
                        item.Close(1)
                    except Exception:
                        pass
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

        try:
            try:
                from core.converter.com_watchdog import ComProcessWatchdog
                return ComProcessWatchdog.run_with_timeout(_outlook_com_read, timeout_sec=15.0, app_type="outlook")
            except ImportError:
                return _outlook_com_read()
        except Exception:
            pass

    if native_res is not None:
        return native_res
    raise RuntimeError(f"Không thể phân tích tệp Outlook .msg: {native_err}")


def _parse_eml_native(eml_path: str) -> Dict[str, Any]:
    raw_bytes = Path(eml_path).read_bytes()
    msg: EmailMessage = email.parser.BytesParser(policy=email.policy.default).parsebytes(raw_bytes)  # type: ignore[assignment]

    body_text_parts: List[str] = []
    body_html_parts: List[str] = []
    attachments: List[Dict[str, Any]] = []
    seen_names: set[str] = set()

    if msg.is_multipart():
        for part in msg.walk():
            if part.is_multipart():
                continue
            disp = str(part.get_content_disposition() or "").lower()
            ctype = str(part.get_content_type() or "application/octet-stream").lower()
            raw_fname = part.get_filename()
            payload_bytes = part.get_payload(decode=True) or b""
            if disp == "attachment" or (raw_fname and ctype not in ("text/plain", "text/html")):
                safe_fn = _dedup_filename(
                    _sanitize_attachment_filename(raw_fname, len(attachments) + 1),
                    seen_names,
                )
                attachments.append(
                    {
                        "filename": safe_fn,
                        "size_bytes": len(payload_bytes),
                        "content_type": ctype,
                        "payload": payload_bytes,
                    }
                )
            elif ctype == "text/plain" and disp != "attachment":
                body_text_parts.append(_decode_text_bytes(payload_bytes, part.get_content_charset()))
            elif ctype == "text/html" and disp != "attachment":
                body_html_parts.append(_decode_text_bytes(payload_bytes, part.get_content_charset()))
    else:
        payload_bytes = msg.get_payload(decode=True) or b""
        ctype = str(msg.get_content_type() or "text/plain").lower()
        decoded = _decode_text_bytes(payload_bytes, msg.get_content_charset())
        if ctype == "text/html":
            body_html_parts.append(decoded)
        else:
            body_text_parts.append(decoded)

    body_html = "\n".join(p for p in body_html_parts if p.strip())
    body_text = "\n\n".join(p.strip() for p in body_text_parts if p.strip())
    if not body_text and body_html:
        body_text = _html_to_plain_fallback(body_html)

    return {
        "format": "eml",
        "engine": "stdlib_email",
        "subject": str(msg.get("Subject") or "(Không có tiêu đề)"),
        "from": str(msg.get("From") or ""),
        "to": str(msg.get("To") or ""),
        "cc": str(msg.get("Cc") or ""),
        "date": str(msg.get("Date") or ""),
        "body_text": body_text,
        "body_html": body_html,
        "attachments": attachments,
    }


def _parse_email_full(input_path: str) -> Dict[str, Any]:
    src = Path(input_path)
    if not src.is_file():
        raise FileNotFoundError(f"Email file not found: {input_path}")
    ext = src.suffix.lower()
    if ext == ".eml":
        return _parse_eml_native(str(src))
    if ext == ".msg":
        return _parse_msg_with_fallbacks(str(src))
    raise ValueError(f"Định dạng email không được hỗ trợ: {ext} (hỗ trợ .eml, .msg)")


def parse_email_file(input_path: str) -> Dict[str, Any]:
    """
    Parse `.eml` or `.msg` and return clean JSON-serializable metadata, body previews,
    and attachment descriptors (excluding raw binary blobs).
    """
    full = _parse_email_full(input_path)
    atts = [
        {
            "filename": a["filename"],
            "size_bytes": a["size_bytes"],
            "content_type": a["content_type"],
        }
        for a in full.get("attachments", [])
    ]
    body_text = str(full.get("body_text") or "")
    return {
        "ok": True,
        "format": full["format"],
        "engine": full["engine"],
        "subject": full["subject"],
        "from": full["from"],
        "to": full["to"],
        "cc": full["cc"],
        "date": full["date"],
        "body_preview": body_text[:1500],
        "body_char_count": len(body_text),
        "has_html": bool(full.get("body_html")),
        "attachment_count": len(atts),
        "attachments": atts,
    }


def _build_email_html(parsed: Dict[str, Any]) -> str:
    subj = html_lib.escape(str(parsed.get("subject") or "(Không có tiêu đề)"))
    sender = html_lib.escape(str(parsed.get("from") or "—"))
    to_val = html_lib.escape(str(parsed.get("to") or "—"))
    cc_val = html_lib.escape(str(parsed.get("cc") or ""))
    date_val = html_lib.escape(str(parsed.get("date") or "—"))
    atts = parsed.get("attachments") or []
    att_text = ", ".join(
        f"{html_lib.escape(a['filename'])} ({max(1, round(a['size_bytes'] / 1024))} KB)"
        for a in atts
    )

    body_html = str(parsed.get("body_html") or "").strip()
    if body_html:
        m_body = re.search(r"(?is)<body\b[^>]*>(.*?)</body>", body_html)
        inner_html = _sanitize_email_html(m_body.group(1) if m_body else body_html)
    else:
        paragraphs = [
            f"<p>{html_lib.escape(line)}</p>"
            for line in str(parsed.get("body_text") or "").splitlines()
            if line.strip()
        ]
        inner_html = "\n".join(paragraphs) or "<p>(Email không có nội dung văn bản)</p>"

    cc_row = f"<tr><th>CC</th><td>{cc_val}</td></tr>" if cc_val else ""
    att_row = f"<tr><th>Đính kèm ({len(atts)})</th><td>{att_text}</td></tr>" if atts else ""

    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<title>{subj}</title>
<style>
  body {{ font-family: 'Segoe UI', Tahoma, Arial, sans-serif; color: #111827; margin: 28px; line-height: 1.55; }}
  h1.email-subject {{ font-size: 18pt; margin: 0 0 12px 0; color: #0f172a; border-bottom: 2px solid #cbd5e1; padding-bottom: 8px; }}
  table.email-meta {{ width: 100%; border-collapse: collapse; margin-bottom: 18px; font-size: 10pt; }}
  table.email-meta th {{ width: 130px; text-align: left; padding: 5px 8px; background: #f8fafc; border: 1px solid #cbd5e1; color: #334155; }}
  table.email-meta td {{ padding: 5px 8px; border: 1px solid #cbd5e1; word-break: break-word; }}
  .email-body {{ font-size: 11pt; }}
</style>
</head>
<body>
  <h1 class="email-subject">{subj}</h1>
  <table class="email-meta">
    <tr><th>Từ (From)</th><td>{sender}</td></tr>
    <tr><th>Đến (To)</th><td>{to_val}</td></tr>
    {cc_row}
    <tr><th>Ngày gửi</th><td>{date_val}</td></tr>
    {att_row}
  </table>
  <div class="email-body">
    {inner_html}
  </div>
</body>
</html>
"""


def convert_email_to_document(
    input_path: str,
    output_path: str,
    target_ext: Optional[str] = None,
    theme: Optional[str] = None,
    page_size: Optional[str] = None,
) -> Tuple[bool, str]:
    """
    Convert `.eml` / `.msg` into `.pdf`, `.docx`, `.md`, or `.html`.
    Returns `(ok, output_path_or_error_message)`.
    """
    parsed = _parse_email_full(input_path)
    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    ext = (target_ext or out_p.suffix or ".pdf").lower()
    if not ext.startswith("."):
        ext = f".{ext}"

    if ext in (".html", ".htm"):
        out_p.write_text(_build_email_html(parsed), encoding="utf-8")
        return True, str(out_p)

    if ext in (".md", ".markdown"):
        atts = parsed.get("attachments") or []
        att_list = "\n".join(f"- `{a['filename']}` ({a['size_bytes']} bytes)" for a in atts)
        lines = [
            f"# {parsed['subject']}",
            "",
            f"- **Từ (From):** {parsed['from'] or '—'}",
            f"- **Đến (To):** {parsed['to'] or '—'}",
        ]
        if parsed.get("cc"):
            lines.append(f"- **CC:** {parsed['cc']}")
        lines.append(f"- **Ngày gửi:** {parsed['date'] or '—'}")
        if atts:
            lines.append(f"- **Đính kèm ({len(atts)}):**")
            lines.append(att_list)
        lines.extend(["", "---", "", str(parsed.get("body_text") or "").strip(), ""])
        out_p.write_text("\n".join(lines), encoding="utf-8")
        return True, str(out_p)

    # For DOCX / PDF, compose clean HTML temp file and reuse core.converter.html_data
    from core.converter.html_data import html_to_docx, html_to_pdf

    fd, tmp_html = tempfile.mkstemp(suffix=".html", prefix="antigravity_email_")
    os.close(fd)
    try:
        Path(tmp_html).write_text(_build_email_html(parsed), encoding="utf-8")
        if ext == ".docx":
            return html_to_docx(tmp_html, str(out_p), theme=theme, page_size=page_size)
        if ext == ".pdf":
            return html_to_pdf(tmp_html, str(out_p), theme=theme, page_size=page_size)
        return False, f"Định dạng đích không được hỗ trợ cho Email: {ext}"
    finally:
        if os.path.isfile(tmp_html):
            try:
                os.remove(tmp_html)
            except OSError:
                pass


def extract_email_attachments(
    input_path: str,
    output_zip_path: Optional[str] = None,
    output_dir: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Extract all safe attachments from an `.eml` or `.msg` email into a `.zip` bundle
    or target directory (protected against Zip Slip / path traversal).
    """
    parsed = _parse_email_full(input_path)
    atts: List[Dict[str, Any]] = parsed.get("attachments", [])
    src = Path(input_path)

    extracted: List[Dict[str, Any]] = []
    if output_dir:
        dest_dir = Path(output_dir).resolve()
        dest_dir.mkdir(parents=True, exist_ok=True)
        for att in atts:
            target = (dest_dir / att["filename"]).resolve()
            if dest_dir not in target.parents and target != dest_dir:
                raise ValueError(f"Đường dẫn đính kèm không hợp lệ: {att['filename']}")
            target.write_bytes(att["payload"])
            extracted.append(
                {
                    "filename": att["filename"],
                    "size_bytes": att["size_bytes"],
                    "path": str(target),
                }
            )

    zip_path_str: Optional[str] = None
    if output_zip_path or not output_dir:
        zip_target = (
            Path(output_zip_path)
            if output_zip_path
            else src.with_name(f"{src.stem}_attachments.zip")
        )
        zip_target.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(zip_target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for att in atts:
                zf.writestr(att["filename"], att["payload"])
                if not extracted:
                    extracted.append(
                        {
                            "filename": att["filename"],
                            "size_bytes": att["size_bytes"],
                        }
                    )
        zip_path_str = str(zip_target)

    return {
        "ok": True,
        "format": parsed["format"],
        "subject": parsed["subject"],
        "attachment_count": len(atts),
        "attachments": extracted,
        "zip_path": zip_path_str,
    }
