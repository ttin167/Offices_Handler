# -*- coding: utf-8 -*-
"""
core.converter.html_data — Zero-Dependency HTML & Tabular Data (CSV/JSON <-> XLSX) Converters (v5.1.0).

Supports:
1. HTML -> Markdown -> DOCX / PDF (pure stdlib HTMLParser preserving headings, lists, tables, links).
2. CSV / JSON -> Enterprise-styled XLSX (UTF-8-SIG Vietnamese, leading-zero `@` protection ERR_XLSX_007).
3. XLSX / XLSM -> CSV (UTF-8-SIG Excel-safe) or JSON (with offline AST cached value fallback ERR_XLSX_015).
"""

from __future__ import annotations

import csv
import json
import os
import re
import shutil
import tempfile
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.xlsx.formula_evaluator import ASTFormulaEvaluator
from core.xlsx.writer import apply_worksheet_print_setup, sanitize_xml_string

_ID_HEADER_HINTS = ("sdt", "sđt", "phone", "cccd", "cmnd", "mst", "stk", "mã", "ma_", "code", "id")

_DANGEROUS_FORMULA_RE = re.compile(
    r"^[=+\-@].*?(cmd|powershell|mshta|cscript|wscript|rundll32|certutil|bitsadmin|"
    r"regsvr32|curl|wget|bash|sh|calc|iex|invoke-|webservice|hyperlink\s*\(.*?://)",
    re.IGNORECASE | re.DOTALL,
)


def _neutralize_spreadsheet_injection(val: Any) -> Any:
    """Neutralize formula/DDE trigger strings per ERR_SEC_002 when serializing CSV/XLSX strings."""
    if not isinstance(val, str) or not val:
        return val
    stripped_l = val.lstrip()
    if val[0] in ("=", "+", "-", "@", "\t", "\r") or _DANGEROUS_FORMULA_RE.match(stripped_l):
        return f"'{val}"
    return val


class _HtmlToMarkdownParser(HTMLParser):
    """Lightweight stdlib HTML-to-GFM-Markdown converter for office reports and web pages."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._skip_depth = 0
        self._lines: List[str] = []
        self._buf: List[str] = []
        self._heading_level = 0
        self._in_li = False
        self._in_table = False
        self._table_rows: List[List[str]] = []
        self._cur_row: List[str] = []
        self._cell_buf: List[str] = []
        self._in_cell = False
        self._link_href: Optional[str] = None
        self._link_buf: List[str] = []

    def _flush_buf(self, prefix: str = "", blank_after: bool = True) -> None:
        text = re.sub(r"\s+", " ", "".join(self._buf)).strip()
        self._buf = []
        if text:
            self._lines.append(f"{prefix}{text}")
            if blank_after:
                self._lines.append("")

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        if t in ("script", "style", "noscript", "svg", "head"):
            self._skip_depth += 1
            return
        if self._skip_depth > 0:
            return

        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if t in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._flush_buf()
            self._heading_level = int(t[1])
        elif t in ("p", "div", "section", "article"):
            if not self._in_cell:
                self._flush_buf()
        elif t == "br":
            if self._in_cell:
                self._cell_buf.append(" ")
            else:
                self._buf.append("\n")
        elif t == "li":
            self._flush_buf(blank_after=False)
            self._in_li = True
        elif t in ("strong", "b"):
            (self._cell_buf if self._in_cell else self._buf).append("**")
        elif t in ("em", "i"):
            (self._cell_buf if self._in_cell else self._buf).append("*")
        elif t == "code":
            (self._cell_buf if self._in_cell else self._buf).append("`")
        elif t == "a":
            self._link_href = attr_map.get("href", "").strip() or None
            self._link_buf = []
        elif t == "table":
            self._flush_buf()
            self._in_table = True
            self._table_rows = []
        elif t == "tr" and self._in_table:
            self._cur_row = []
        elif t in ("td", "th") and self._in_table:
            self._in_cell = True
            self._cell_buf = []

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("script", "style", "noscript", "svg", "head"):
            self._skip_depth = max(0, self._skip_depth - 1)
            return
        if self._skip_depth > 0:
            return

        if t in ("h1", "h2", "h3", "h4", "h5", "h6"):
            lvl = self._heading_level or int(t[1])
            self._flush_buf(prefix="#" * lvl + " ")
            self._heading_level = 0
        elif t in ("p", "div", "section", "article"):
            if not self._in_cell:
                self._flush_buf()
        elif t == "li":
            self._flush_buf(prefix="- ", blank_after=False)
            self._in_li = False
        elif t in ("ul", "ol"):
            self._lines.append("")
        elif t in ("strong", "b"):
            (self._cell_buf if self._in_cell else self._buf).append("**")
        elif t in ("em", "i"):
            (self._cell_buf if self._in_cell else self._buf).append("*")
        elif t == "code":
            (self._cell_buf if self._in_cell else self._buf).append("`")
        elif t == "a":
            label = re.sub(r"\s+", " ", "".join(self._link_buf)).strip()
            target = self._cell_buf if self._in_cell else self._buf
            if label and self._link_href:
                target.append(f"[{label}]({self._link_href})")
            elif label:
                target.append(label)
            self._link_href = None
            self._link_buf = []
        elif t in ("td", "th") and self._in_cell:
            cell_txt = re.sub(r"\s+", " ", "".join(self._cell_buf)).strip().replace("|", "\\|")
            self._cur_row.append(cell_txt)
            self._cell_buf = []
            self._in_cell = False
        elif t == "tr" and self._in_table:
            if self._cur_row:
                self._table_rows.append(self._cur_row)
            self._cur_row = []
        elif t == "table" and self._in_table:
            self._emit_markdown_table()
            self._in_table = False
            self._table_rows = []

    def handle_data(self, data: str) -> None:
        if self._skip_depth > 0:
            return
        if self._link_href is not None:
            self._link_buf.append(data)
        elif self._in_cell:
            self._cell_buf.append(data)
        else:
            self._buf.append(data)

    def _emit_markdown_table(self) -> None:
        if not self._table_rows:
            return
        col_count = max(len(r) for r in self._table_rows)
        if col_count == 0:
            return
        norm_rows = [r + [""] * (col_count - len(r)) for r in self._table_rows]
        self._lines.append("| " + " | ".join(norm_rows[0]) + " |")
        self._lines.append("| " + " | ".join("---" for _ in range(col_count)) + " |")
        for row in norm_rows[1:]:
            self._lines.append("| " + " | ".join(row) + " |")
        self._lines.append("")

    def get_markdown(self) -> str:
        self._flush_buf()
        cleaned = re.sub(r"\n{3,}", "\n\n", "\n".join(self._lines)).strip()
        return cleaned + "\n" if cleaned else ""


def html_to_markdown(html_path: str, md_path: str) -> Tuple[bool, str]:
    """Convert an HTML document into clean GFM Markdown preserving headings and tables."""
    src = Path(html_path)
    if not src.is_file():
        return False, f"HTML file not found: {html_path}"

    raw_html = src.read_text(encoding="utf-8", errors="replace")
    parser = _HtmlToMarkdownParser()
    parser.feed(raw_html)
    parser.close()
    md_text = parser.get_markdown()

    dst = Path(md_path)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(md_text, encoding="utf-8")
    return True, str(dst)


def html_to_docx(
    html_path: str,
    docx_path: str,
    theme: Optional[str] = None,
    page_size: Optional[str] = None,
) -> Tuple[bool, str]:
    """Convert HTML -> clean Markdown -> A4 Enterprise Word DOCX."""
    from core.converter.markdown import markdown_to_docx

    tmp_fd, tmp_md = tempfile.mkstemp(prefix=".ag_html_", suffix=".md")
    os.close(tmp_fd)
    try:
        ok, res = html_to_markdown(html_path, tmp_md)
        if not ok:
            return False, res
        return markdown_to_docx(tmp_md, docx_path, theme=theme or "modern_tech", page_size=page_size or "A4")
    finally:
        if os.path.exists(tmp_md):
            try:
                os.remove(tmp_md)
            except OSError:
                pass


def html_to_pdf(
    html_path: str,
    pdf_path: str,
    theme: Optional[str] = None,
    page_size: Optional[str] = None,
) -> Tuple[bool, str]:
    """Convert HTML -> clean Markdown -> Print-ready A4 PDF."""
    from core.converter.markdown import markdown_to_pdf

    tmp_fd, tmp_md = tempfile.mkstemp(prefix=".ag_html_", suffix=".md")
    os.close(tmp_fd)
    try:
        ok, res = html_to_markdown(html_path, tmp_md)
        if not ok:
            return False, res
        return markdown_to_pdf(tmp_md, pdf_path, theme=theme or "modern_tech", page_size=page_size or "A4")
    finally:
        if os.path.exists(tmp_md):
            try:
                os.remove(tmp_md)
            except OSError:
                pass


def _is_id_column(header: str) -> bool:
    low = header.strip().lower()
    return any(hint in low for hint in _ID_HEADER_HINTS)


def tabular_to_xlsx(input_path: str, output_path: str) -> Tuple[bool, str]:
    """
    Convert `.csv` (UTF-8 / UTF-8-SIG) or `.json` (array of objects or dict of lists)
    into an Enterprise-styled `.xlsx` workbook preserving leading zeros on IDs (`ERR_XLSX_007`).
    """
    src = Path(input_path)
    if not src.is_file():
        return False, f"File not found: {input_path}"

    ext = src.suffix.lower()
    headers: List[str] = []
    rows: List[List[Any]] = []

    if ext == ".csv":
        raw_text = src.read_text(encoding="utf-8-sig", errors="replace")
        sample = raw_text[:4096]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            delim = dialect.delimiter
        except Exception:
            delim = ";" if sample.count(";") > sample.count(",") else ","
        reader = list(csv.reader(raw_text.splitlines(), delimiter=delim))
        if not reader:
            return False, "Tệp CSV rỗng."
        headers = [h.strip() or f"Col_{i+1}" for i, h in enumerate(reader[0])]
        rows = [r for r in reader[1:] if any(c.strip() for c in r)]
    elif ext == ".json":
        payload = json.loads(src.read_text(encoding="utf-8-sig", errors="replace"))
        if isinstance(payload, dict):
            # Support wrapper {"records": [...]} or {"data": [...]} or single record
            for key in ("records", "data", "items", "rows"):
                if isinstance(payload.get(key), list):
                    payload = payload[key]
                    break
            else:
                payload = [payload]
        if not isinstance(payload, list) or not payload:
            return False, "Tệp JSON phải là danh sách bản ghi (array of objects)."
        seen: set[str] = set()
        for item in payload:
            if isinstance(item, dict):
                for k in item.keys():
                    ks = str(k)
                    if ks not in seen:
                        seen.add(ks)
                        headers.append(ks)
        for item in payload:
            if isinstance(item, dict):
                rows.append([item.get(h) for h in headers])
    else:
        return False, f"Không hỗ trợ định dạng nguồn bảng dữ liệu: {ext}"

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(headers)
    ws.row_dimensions[1].height = 24
    id_flags = [_is_id_column(h) for h in headers]

    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_i, row_vals in enumerate(rows, start=2):
        padded = list(row_vals) + [""] * max(0, len(headers) - len(row_vals))
        for c_idx in range(1, len(headers) + 1):
            val = padded[c_idx - 1]
            if isinstance(val, (dict, list)):
                val = json.dumps(val, ensure_ascii=False)
            elif isinstance(val, str):
                val = _neutralize_spreadsheet_injection(sanitize_xml_string(val))

            cell = ws.cell(r_i, c_idx)
            is_id = id_flags[c_idx - 1]
            if is_id or (isinstance(val, str) and len(val) > 1 and val.startswith("0") and val.isdigit()):
                cell.value = str(val) if val is not None else ""
                cell.number_format = "@"
            else:
                cell.value = val

            cell.font = Font(name="Calibri", size=11)
            cell.border = border
            if r_i % 2 == 1:
                cell.fill = zebra_fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(max(1, len(headers)))}{max(1, len(rows) + 1)}"
    ws.views.sheetView[0].showGridLines = True
    for c_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(c_idx)
        max_len = max((len(str(ws.cell(r, c_idx).value or "")) for r in range(1, min(ws.max_row, 200) + 1)), default=10)
        ws.column_dimensions[col_letter].width = min(48.0, max(12.0, max_len + 4.0))
    apply_worksheet_print_setup(ws, print_title_header_row=1)

    dst = Path(output_path)
    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dst))
    return True, str(dst)


def xlsx_to_csv_or_json(
    xlsx_path: str,
    output_path: str,
    target_ext: str,
    sheet_name: Optional[str] = None,
) -> Tuple[bool, str]:
    """Export an Excel worksheet to UTF-8-SIG `.csv` or UTF-8 `.json` with AST cached value fallback."""
    src = Path(xlsx_path)
    if not src.is_file():
        return False, f"Excel file not found: {xlsx_path}"

    # Pre-evaluate cached formula values in temp copy so formula columns never export as empty
    tmp_dir = tempfile.mkdtemp(prefix="ag_xlsx_export_")
    try:
        eval_copy = os.path.join(tmp_dir, src.name)
        shutil.copy2(str(src), eval_copy)
        try:
            ASTFormulaEvaluator.populate_cached_values(eval_copy, output_path=eval_copy)
        except Exception:
            pass

        wb = openpyxl.load_workbook(eval_copy, data_only=True)
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
        assert ws is not None

        all_rows = [list(row) for row in ws.iter_rows(values_only=True)]
        wb.close()
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    # Drop leading empty rows to locate real header
    while all_rows and all(v is None or str(v).strip() == "" for v in all_rows[0]):
        all_rows.pop(0)

    dst = Path(output_path)
    dst.parent.mkdir(parents=True, exist_ok=True)
    ext = target_ext.lower() if target_ext.startswith(".") else f".{target_ext.lower()}"

    if ext == ".csv":
        with open(str(dst), "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            for r in all_rows:
                writer.writerow(["" if v is None else _neutralize_spreadsheet_injection(v) for v in r])
        return True, str(dst)

    if ext == ".json":
        if not all_rows:
            dst.write_text("[]", encoding="utf-8")
            return True, str(dst)
        headers = [str(h).strip() if h is not None and str(h).strip() else f"Col_{i+1}" for i, h in enumerate(all_rows[0])]
        records: List[Dict[str, Any]] = []
        for r in all_rows[1:]:
            if all(v is None or str(v).strip() == "" for v in r):
                continue
            rec: Dict[str, Any] = {}
            for idx, h in enumerate(headers):
                val = r[idx] if idx < len(r) else None
                if hasattr(val, "isoformat"):
                    val = val.isoformat()
                rec[h] = val
            records.append(rec)
        dst.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
        return True, str(dst)

    return False, f"Không hỗ trợ đích bảng dữ liệu: {ext}"
