# -*- coding: utf-8 -*-
"""
core.utils.vn_text — Canonical Vietnamese Diacritic Normalization & ASCII Slug Utilities.
"""

from __future__ import annotations

import re
import unicodedata
from typing import Dict

VIETNAMESE_ACCENT_MAP: Dict[str, str] = {
    "à": "a", "á": "a", "ả": "a", "ã": "a", "ạ": "a",
    "ă": "a", "ằ": "a", "ắ": "a", "ẳ": "a", "ẵ": "a", "ặ": "a",
    "â": "a", "ầ": "a", "ấ": "a", "ẩ": "a", "ẫ": "a", "ậ": "a",
    "đ": "d",
    "è": "e", "é": "e", "ẻ": "e", "ẽ": "e", "ẹ": "e",
    "ê": "e", "ề": "e", "ế": "e", "ể": "e", "ễ": "e", "ệ": "e",
    "ì": "i", "í": "i", "ỉ": "i", "ĩ": "i", "ị": "i",
    "ò": "o", "ó": "o", "ỏ": "o", "õ": "o", "ọ": "o",
    "ô": "o", "ồ": "o", "ố": "o", "ổ": "o", "ỗ": "o", "ộ": "o",
    "ơ": "o", "ờ": "o", "ớ": "o", "ở": "o", "ỡ": "o", "ợ": "o",
    "ù": "u", "ú": "u", "ủ": "u", "ũ": "u", "ụ": "u",
    "ư": "u", "ừ": "u", "ứ": "u", "ử": "u", "ữ": "u", "ự": "u",
    "ỳ": "y", "ý": "y", "ỷ": "y", "ỹ": "y", "ỵ": "y",
}


def strip_vietnamese_diacritics(text: str, ascii_slug: bool = False) -> str:
    """
    Convert Vietnamese accented text into clean non-accented ASCII or URL/column slug.
    Preserves letter casing unless `ascii_slug=True`.
    """
    if not text:
        return ""
    replaced = text.replace("đ", "d").replace("Đ", "D")
    nfd = unicodedata.normalize("NFD", replaced)
    stripped = "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")
    stripped = unicodedata.normalize("NFC", stripped)
    if not ascii_slug:
        return stripped
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", stripped.lower()).strip("_")
    return slug


def remove_vietnamese_accents(text: str) -> str:
    """Backward-compatible alias stripping Vietnamese diacritics while preserving case."""
    return strip_vietnamese_diacritics(text, ascii_slug=False)
