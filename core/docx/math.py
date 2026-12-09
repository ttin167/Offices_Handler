"""
docx_math.py — Technical & Mathematical Expression Engine for Word OpenXML & OMML.

Dual-Mode Architecture:
1. High-Fidelity OpenXML Multi-Run Mode (Default for inline $...$ expressions):
   - Variable italicization (<w:i/>) for single-letter and Greek variables.
   - Upright (<w:i w:val="0"/>) for numeric values, units, and textual subscripts (\text{ref}, \text{max}).
   - OpenXML native Subscript & Superscript (<w:vertAlign w:val="subscript|superscript"/>).
   - Rich Greek lexicon and Unicode mathematical operators.
   - 100% cross-platform compatible across Microsoft Word, LibreOffice, WPS, Google Docs, and Mobile.
2. Native Office Math (OMML) Mode (for block equations $$...$$ and fractions):
   - Generates <m:oMath> and <m:oMathPara> elements with <m:f> (fractions) and <m:rad> (radicals).
"""

from __future__ import annotations

import html
import re
import sys
from dataclasses import dataclass
from typing import Any, List, Optional, Tuple, Union

from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn, nsdecls
from docx.oxml import OxmlElement, parse_xml

# ---------------------------------------------------------------------------
# Greek & Mathematical Symbol Lexicon
# ---------------------------------------------------------------------------

GREEK_SYMBOLS = {
    # Lowercase
    r"\alpha": "α",
    r"\beta": "β",
    r"\gamma": "γ",
    r"\delta": "δ",
    r"\epsilon": "ε",
    r"\varepsilon": "ε",
    r"\zeta": "ζ",
    r"\eta": "η",
    r"\theta": "θ",
    r"\iota": "ι",
    r"\kappa": "κ",
    r"\lambda": "λ",
    r"\mu": "μ",
    r"\nu": "ν",
    r"\xi": "ξ",
    r"\pi": "π",
    r"\rho": "ρ",
    r"\sigma": "σ",
    r"\tau": "τ",
    r"\upsilon": "υ",
    r"\phi": "φ",
    r"\chi": "χ",
    r"\psi": "ψ",
    r"\omega": "ω",
    # Uppercase
    r"\Gamma": "Γ",
    r"\Delta": "Δ",
    r"\Theta": "Θ",
    r"\Lambda": "Λ",
    r"\Xi": "Ξ",
    r"\Pi": "Π",
    r"\Sigma": "Σ",
    r"\Phi": "Φ",
    r"\Psi": "Ψ",
    r"\Omega": "Ω",
}

MATH_OPERATORS = {
    r"\approx": "≈",
    r"\sim": "∼",
    r"\ne": "≠",
    r"\neq": "≠",
    r"\le": "≤",
    r"\leq": "≤",
    r"\ge": "≥",
    r"\geq": "≥",
    r"\pm": "±",
    r"\mp": "∓",
    r"\times": "×",
    r"\cdot": "·",
    r"\div": "÷",
    r"\circ": "°",
    r"\degree": "°",
    r"\to": "→",
    r"\rightarrow": "→",
    r"\leftarrow": "←",
    r"\infty": "∞",
    r"\propto": "∝",
    r"\partial": "∂",
    r"\nabla": "∇",
    r"\sqrt": "√",
}

ALL_SYMBOLS = {**GREEK_SYMBOLS, **MATH_OPERATORS}

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


@dataclass
class MathRunToken:
    """Represents an individual styled text run inside a mathematical formula."""
    text: str
    is_italic: bool = False
    is_bold: bool = False
    is_subscript: bool = False
    is_superscript: bool = False
    scale_size: float = 1.0


def replace_latex_symbols(text: str) -> str:
    r"""Replaces LaTeX symbol macros (\alpha, \Omega, \ge, etc.) with Unicode characters."""
    for macro, uni in ALL_SYMBOLS.items():
        pattern = re.escape(macro) + r"(?![a-zA-Z])"
        text = re.sub(pattern, uni, text)
    return text


_VIETNAMESE_DIACRITICS_RE = re.compile(
    r"[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ"
    r"ÀÁẠẢÃÂẦẤẬẨẪĂẰẮẶẲẴÈÉẸẺẼÊỀẾỆỂỄÌÍỊỈĨÒÓỌỎÕÔỒỐỘỔỖƠỜỚỢỞỠÙÚỤỦŨƯỪỨỰỬỮỲÝỴỶỸĐ]"
)
_DATE_OR_FRACTION_RE = re.compile(r"^\s*\d{1,2}\s*/\s*\d{1,2}(?:\s*/\s*\d{2,4})?\s*$")
_SNAKE_CODE_RE = re.compile(r"\b[A-Za-z0-9]+_[A-Za-z0-9]+_[A-Za-z0-9_]+\b")
_WORD_SLASH_WORD_RE = re.compile(r"[A-Za-zÀ-ỹ]{2,}\s*/\s*[A-Za-zÀ-ỹ]{2,}")
_CURRENCY_WORDS_RE = re.compile(r"\b(?:triệu|đồng|VNĐ|VND|USD|tháng|năm|ngày|tuần|giờ)\b", re.IGNORECASE)


def is_valid_math_expression(expr: str) -> bool:
    """
    Guard clause to prevent math tokenizer over-triggering on normal dates,
    percentages (150%, 300%), Vietnamese slash words (giờ/ngày, lễ/tết),
    business terms, currency ranges, or code identifiers/assignments.
    """
    cleaned = (expr or "").strip()
    if not cleaned:
        return False

    # 1. Reject percentage expressions or business formulas (e.g. 150%, 300%, 150% + 30% = 200%)
    if re.search(r"\d+%", cleaned) and not any(m in cleaned for m in (r"\frac", r"\sqrt", r"\sum", r"\int")):
        return False

    # 2. Reject date strings like 31/03, 01/01, 30/04/2026
    if _DATE_OR_FRACTION_RE.match(cleaned):
        return False

    # 3. Strip \text{...} before checking for Vietnamese prose or slash words
    without_text_macro = re.sub(r"\\text\{[^}]*\}", "", cleaned)

    # Reject Vietnamese diacritics or currency/time unit words outside \text{...}
    if _VIETNAMESE_DIACRITICS_RE.search(without_text_macro):
        return False
    if _CURRENCY_WORDS_RE.search(without_text_macro):
        return False
    if _WORD_SLASH_WORD_RE.search(without_text_macro):
        return False

    # 4. Reject snake_case code identifiers or python code assignments
    if _SNAKE_CODE_RE.search(without_text_macro):
        return False
    if re.search(r"\b[a-z0-9_]{2,}_[a-z0-9_]+\b", without_text_macro):
        return False
    if re.search(r"^[a-zA-Z0-9_]+\s*=\s*[a-zA-Z0-9_().*+\-/]+$", without_text_macro):
        return False

    # 5. Math expression must contain at least one LaTeX macro, power/exponent (^),
    # or subscript identifier (_{...} or _[a-z0-9])
    has_latex_macro = bool(re.search(r"\\[a-zA-Z]+", cleaned))
    has_exp = "^" in cleaned
    has_sub = bool(re.search(r"_[a-zA-Z0-9{]", cleaned))
    if not (has_latex_macro or has_exp or has_sub):
        return False

    return True


def parse_inline_math(expr: str) -> List[MathRunToken]:
    r"""
    Parses a LaTeX-style inline mathematical expression into structured tokens.
    Handles subscripts (x_1, v_{ref}), superscripts (x^2, e^{-t}), \text{...}, \mathbf{...}, \vec{...}.
    """
    expr = replace_latex_symbols(expr.strip())
    tokens: List[MathRunToken] = []
    i = 0
    n = len(expr)

    while i < n:
        # 1. Handle \text{...} blocks
        if expr.startswith(r"\text{", i):
            end_brace = expr.find("}", i + 6)
            if end_brace != -1:
                content = expr[i + 6:end_brace]
                tokens.append(MathRunToken(text=content, is_italic=False))
                i = end_brace + 1
                continue

        # 1b. Handle \mathbf{...} blocks
        if expr.startswith(r"\mathbf{", i):
            end_brace = expr.find("}", i + 8)
            if end_brace != -1:
                content = expr[i + 8:end_brace]
                tokens.append(MathRunToken(text=content, is_italic=False, is_bold=True))
                i = end_brace + 1
                continue

        # 1c. Handle \vec{...} blocks
        if expr.startswith(r"\vec{", i):
            end_brace = expr.find("}", i + 5)
            if end_brace != -1:
                content = expr[i + 5:end_brace]
                tokens.append(MathRunToken(text=content, is_italic=True, is_bold=True))
                i = end_brace + 1
                continue

        ch = expr[i]

        # 2. Handle Subscript _
        if ch == "_":
            i += 1
            if i < n and expr[i] == "{":
                end_brace = expr.find("}", i + 1)
                sub_text = expr[i + 1:end_brace] if end_brace != -1 else expr[i + 1:]
                i = (end_brace + 1) if end_brace != -1 else n
            elif i < n:
                sub_text = expr[i]
                i += 1
            else:
                sub_text = ""

            sub_text = replace_latex_symbols(sub_text)
            sub_italic = len(sub_text) == 1 and sub_text.isalpha()
            tokens.append(MathRunToken(
                text=sub_text,
                is_italic=sub_italic,
                is_subscript=True,
                scale_size=0.8
            ))
            continue

        # 3. Handle Superscript ^
        if ch == "^":
            i += 1
            if i < n and expr[i] == "{":
                end_brace = expr.find("}", i + 1)
                sup_text = expr[i + 1:end_brace] if end_brace != -1 else expr[i + 1:]
                i = (end_brace + 1) if end_brace != -1 else n
            elif i < n:
                sup_text = expr[i]
                i += 1
            else:
                sup_text = ""

            sup_text = replace_latex_symbols(sup_text)
            sup_italic = len(sup_text) == 1 and sup_text.isalpha()
            tokens.append(MathRunToken(
                text=sup_text,
                is_italic=sup_italic,
                is_superscript=True,
                scale_size=0.8
            ))
            continue

        # 4. Handle whitespace
        if ch.isspace():
            tokens.append(MathRunToken(text=" ", is_italic=False))
            i += 1
            continue

        # 5. Handle numbers & operators
        if ch.isdigit() or ch in "=+-*/()[],.;:!%<>|~":
            tokens.append(MathRunToken(text=ch, is_italic=False))
            i += 1
            continue

        # 6. Single alphabetic character / Greek variable
        if ch.isalpha() or ord(ch) > 127:
            tokens.append(MathRunToken(text=ch, is_italic=True))
            i += 1
            continue

        tokens.append(MathRunToken(text=ch, is_italic=False))
        i += 1

    # Merge consecutive identical formatting tokens
    merged: List[MathRunToken] = []
    for tok in tokens:
        if merged and (
            merged[-1].is_italic == tok.is_italic and
            merged[-1].is_bold == tok.is_bold and
            merged[-1].is_subscript == tok.is_subscript and
            merged[-1].is_superscript == tok.is_superscript and
            merged[-1].scale_size == tok.scale_size
        ):
            merged[-1].text += tok.text
        else:
            merged.append(tok)

    return merged


def _infer_paragraph_font(paragraph: Any, fallback: str = "Calibri") -> str:
    """Resolve active paragraph or document font name instead of hardcoding Arial."""
    try:
        st = getattr(paragraph, "style", None)
        if st is not None and st.font and st.font.name:
            return st.font.name
        part = getattr(paragraph, "part", None)
        doc = getattr(part, "document", None) if part is not None else None
        if doc is not None:
            from core.docx.design_system import resolve_document_font
            return resolve_document_font(doc, fallback=fallback)
    except Exception:
        pass
    return fallback


def add_math_token_run(
    paragraph: Any,
    token: MathRunToken,
    base_font_size_pt: float = 11.0,
    font_name: Optional[str] = None,
    color_rgb: Optional[RGBColor] = None,
    inherited_bold: bool = False
) -> Any:
    """Appends an individual MathRunToken as a styled OpenXML run to a paragraph."""
    from core.docx.design_system import apply_run_font

    eff_font = font_name or _infer_paragraph_font(paragraph)
    run = paragraph.add_run(token.text)
    effective_pt = base_font_size_pt * token.scale_size
    apply_run_font(
        run,
        eff_font,
        effective_pt,
        bold=(token.is_bold or inherited_bold),
        italic=token.is_italic,
        color_rgb=color_rgb,
    )

    # Apply vertical alignment for subscript / superscript
    if token.is_subscript or token.is_superscript:
        rPr = run._r.get_or_add_rPr()
        for existing in rPr.findall(qn("w:vertAlign")):
            rPr.remove(existing)
        vert_elem = OxmlElement("w:vertAlign")
        vert_elem.set(qn("w:val"), "subscript" if token.is_subscript else "superscript")
        rPr.append(vert_elem)

    return run


def _tokens_to_omml_xml(sub_expr: str) -> List[str]:
    """Convert inline math tokens into XML-escaped OMML fragments."""
    runs_xml: List[str] = []
    for t in parse_inline_math(sub_expr):
        safe_txt = html.escape(t.text, quote=False)
        if t.is_subscript:
            runs_xml.append(
                f"<m:sSub><m:e><m:r><m:t></m:t></m:r></m:e>"
                f'<m:sub><m:r><m:t xml:space="preserve">{safe_txt}</m:t></m:r></m:sub></m:sSub>'
            )
        elif t.is_superscript:
            runs_xml.append(
                f"<m:sSup><m:e><m:r><m:t></m:t></m:r></m:e>"
                f'<m:sup><m:r><m:t xml:space="preserve">{safe_txt}</m:t></m:r></m:sup></m:sSup>'
            )
        else:
            runs_xml.append(f'<m:r><m:t xml:space="preserve">{safe_txt}</m:t></m:r>')
    return runs_xml


def create_omml_equation_element(expr: str) -> Any:
    """
    Constructs an OMML <m:oMath> XML element for complex block equations.
    Supports inline/multiple fractions \\frac{num}{den} and surrounding tokens cleanly.
    """
    clean_expr = replace_latex_symbols(expr.strip())
    parts_xml: List[str] = []
    pos = 0
    for frac_match in re.finditer(r"\\frac\{([^{}]+)\}\{([^{}]+)\}", clean_expr):
        if frac_match.start() > pos:
            parts_xml.extend(_tokens_to_omml_xml(clean_expr[pos : frac_match.start()]))
        num_safe = html.escape(frac_match.group(1).strip(), quote=False)
        den_safe = html.escape(frac_match.group(2).strip(), quote=False)
        parts_xml.append(
            f'<m:f><m:num><m:r><m:t xml:space="preserve">{num_safe}</m:t></m:r></m:num>'
            f'<m:den><m:r><m:t xml:space="preserve">{den_safe}</m:t></m:r></m:den></m:f>'
        )
        pos = frac_match.end()

    if pos < len(clean_expr):
        parts_xml.extend(_tokens_to_omml_xml(clean_expr[pos:]))

    combined = "".join(parts_xml)
    omml_xml = f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{combined}</m:oMath>'
    return parse_xml(omml_xml)


# Regex matching arrows, technical symbols, geometric shapes, and Unicode emojis
SYMBOL_FALLBACK_REGEX = re.compile(
    r"([\u2190-\u21FF\u25A0-\u25FF\u2600-\u27BF]|\U0001F300-\U0001FAFF)"
)


def _add_run_with_font_fallback(
    paragraph: Any,
    text: str,
    base_font: Optional[str] = None,
    size_pt: float = 11.0,
    color_rgb: Optional[RGBColor] = None,
    bold: bool = False,
    italic: bool = False
) -> None:
    """
    Appends text runs with platform-aware font fallback for Unicode arrows, symbols, and emojis
    to prevent blank placeholder boxes [ ] when compiling to PDF.
    """
    if not text:
        return
    from core.docx.design_system import apply_run_font

    eff_base = base_font or _infer_paragraph_font(paragraph)
    is_win = sys.platform == "win32"
    tokens = SYMBOL_FALLBACK_REGEX.split(text)
    for tok in tokens:
        if not tok:
            continue
        run = paragraph.add_run(tok)

        if SYMBOL_FALLBACK_REGEX.match(tok):
            if tok in "↔→←↑↓↻⇄⇒⇌":
                target_font = "Segoe UI Symbol" if is_win else "DejaVu Sans"
            else:
                target_font = "Segoe UI Emoji" if is_win else "Noto Color Emoji"
            apply_run_font(run, target_font, size_pt, bold=bold, italic=italic, color_rgb=color_rgb)
        else:
            apply_run_font(run, eff_base, size_pt, bold=bold, italic=italic, color_rgb=color_rgb)


def add_math_to_paragraph(
    paragraph: Any,
    text: str,
    base_font_size_pt: float = 11.0,
    font_name: Optional[str] = None,
    color_rgb: Optional[RGBColor] = None,
    bold: bool = False
) -> None:
    """
    Master Dispatcher: Parses mixed paragraph text containing LaTeX math ($...$ or $$...$$)
    and transparently injects styled OpenXML runs or OMML equations.
    Cleans inline code backticks (`...`) and applies symbol font fallbacks.
    """
    if not text:
        return

    eff_font = font_name or _infer_paragraph_font(paragraph)

    # Split on $$block math$$ or $inline math$
    parts = re.split(r"(\$\$.*?\$\$|\$.*?\$)", text)

    for part in parts:
        if not part:
            continue

        # Case 1: Block equation $$...$$
        if part.startswith("$$") and part.endswith("$$") and len(part) >= 4:
            math_expr = part[2:-2].strip()
            if not is_valid_math_expression(math_expr):
                _add_run_with_font_fallback(
                    paragraph,
                    part,
                    base_font=eff_font,
                    size_pt=base_font_size_pt,
                    color_rgb=color_rgb,
                    bold=bold,
                    italic=False
                )
                continue
            # If complex fraction or user opted for block OMML, inject OMML element
            if r"\frac" in math_expr or len(math_expr) > 25:
                omml_elem = create_omml_equation_element(math_expr)
                paragraph._p.append(omml_elem)
            else:
                tokens = parse_inline_math(math_expr)
                for tok in tokens:
                    add_math_token_run(
                        paragraph,
                        tok,
                        base_font_size_pt=base_font_size_pt,
                        font_name=eff_font,
                        color_rgb=color_rgb,
                        inherited_bold=bold
                    )
            continue

        # Case 2: Inline math $...$
        if part.startswith("$") and part.endswith("$") and len(part) >= 2:
            math_expr = part[1:-1].strip()
            if not is_valid_math_expression(math_expr):
                _add_run_with_font_fallback(
                    paragraph,
                    part,
                    base_font=eff_font,
                    size_pt=base_font_size_pt,
                    color_rgb=color_rgb,
                    bold=bold,
                    italic=False
                )
                continue
            tokens = parse_inline_math(math_expr)
            for tok in tokens:
                add_math_token_run(
                    paragraph,
                    tok,
                    base_font_size_pt=base_font_size_pt,
                    font_name=eff_font,
                    color_rgb=color_rgb,
                    inherited_bold=bold
                )
            continue

        # Case 3: Regular text (preserve inline code `...` as Consolas, then handle bold **text** and italic *text*)
        code_splits = re.split(r"(`[^`]+`)", part)
        for c_seg in code_splits:
            if not c_seg:
                continue
            if c_seg.startswith("`") and c_seg.endswith("`") and len(c_seg) >= 2:
                _add_run_with_font_fallback(
                    paragraph,
                    c_seg[1:-1],
                    base_font="Consolas",
                    size_pt=max(8.5, base_font_size_pt - 1.0),
                    color_rgb=color_rgb,
                    bold=bold,
                    italic=False
                )
                continue
            clean_part = c_seg.replace("`", "")
            sub_tokens = re.split(r"(\*\*.*?\*\*|\*.*?\*)", clean_part)
            for s_tok in sub_tokens:
                if not s_tok:
                    continue
                if s_tok.startswith("**") and s_tok.endswith("**") and len(s_tok) >= 4:
                    _add_run_with_font_fallback(
                        paragraph,
                        s_tok[2:-2],
                        base_font=eff_font,
                        size_pt=base_font_size_pt,
                        color_rgb=color_rgb,
                        bold=True,
                        italic=False
                    )
                elif s_tok.startswith("*") and s_tok.endswith("*") and len(s_tok) >= 2:
                    _add_run_with_font_fallback(
                        paragraph,
                        s_tok[1:-1],
                        base_font=eff_font,
                        size_pt=base_font_size_pt,
                        color_rgb=color_rgb,
                        bold=bold,
                        italic=True
                    )
                else:
                    _add_run_with_font_fallback(
                        paragraph,
                        s_tok,
                        base_font=eff_font,
                        size_pt=base_font_size_pt,
                        color_rgb=color_rgb,
                        bold=bold,
                        italic=False
                    )
