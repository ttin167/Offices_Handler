# -*- coding: utf-8 -*-
"""
core.xlsx.formula_xml_cache — OpenXML `<v>` Cached Formula Value Injector.

Writes pre-evaluated formula results directly into worksheet XML `<c r="..."><f>...</f><v>...</v></c>`
nodes inside `.xlsx` archives so `openpyxl(..., data_only=True)` and headless viewers
immediately read accurate calculated values without requiring Excel COM recalculation.
"""

from __future__ import annotations

import datetime
import os
import posixpath
import re
import shutil
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict

from .formula_lexer import _EXCEL_EPOCH, _scalar_value

__all__ = [
    "inject_xml_values",
    "patch_workbook_xml_cached_values",
]


def inject_xml_values(sheet_xml: str, cell_values: Dict[str, Any]) -> str:
    """Inject calculated values into OpenXML cell `<c r="COORD">` tags."""
    pattern = r'(<c\s+[^>]*r="([A-Z0-9]+)"[^>]*>)(.*?)(</c>)'

    def repl(m: re.Match) -> str:
        c_open = m.group(1)
        coord = m.group(2)
        inner = m.group(3)
        c_close = m.group(4)

        if "<f" not in inner or coord not in cell_values:
            return m.group(0)

        val = _scalar_value(cell_values[coord])

        if isinstance(val, bool):
            t_val = "b"
            v_str = "1" if val else "0"
        elif isinstance(val, (datetime.datetime, datetime.date)):
            d_val = val.date() if isinstance(val, datetime.datetime) else val
            serial = (d_val - _EXCEL_EPOCH).days
            t_val = "n"
            v_str = str(serial)
        elif isinstance(val, (int, float)):
            t_val = "n"
            v_str = str(int(val) if isinstance(val, float) and val.is_integer() else val)
        elif str(val).startswith("#"):
            t_val = "e"
            v_str = str(val)
        else:
            t_val = "str"
            v_str = (
                str(val)
                .replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
                .replace('"', "&quot;")
            )

        if ' t="' in c_open:
            new_open = re.sub(r' t="[^"]*"', f' t="{t_val}"', c_open)
        else:
            new_open = c_open[:-1] + f' t="{t_val}">'

        clean_inner = re.sub(r"<v>[^<]*</v>", "", inner).strip()
        return f"{new_open}{clean_inner}<v>{v_str}</v>{c_close}"

    return re.sub(pattern, repl, sheet_xml, flags=re.DOTALL)


def patch_workbook_xml_cached_values(
    workbook_path: str,
    evaluated_results: Dict[str, Dict[str, Any]],
    dest_path: str,
) -> str:
    """
    Rewrite worksheet XML streams in `workbook_path` with `<v>` cached values
    and atomically replace `dest_path` using a same-directory temporary folder.
    """
    dest_abs = os.path.abspath(dest_path)
    dest_dir = os.path.dirname(dest_abs) or os.getcwd()
    os.makedirs(dest_dir, exist_ok=True)

    temp_dir = tempfile.mkdtemp(prefix=".ag_eval_", dir=dest_dir)
    temp_out = os.path.join(temp_dir, "patched.xlsx")

    try:
        with zipfile.ZipFile(workbook_path, "r") as zin:
            wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
            rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

            rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels_xml}
            ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

            sheet_file_map: Dict[str, str] = {}
            for s in wb_xml.findall(".//main:sheet", ns):
                s_name = s.attrib["name"]
                r_id = s.attrib.get(f"{{{r_ns}}}id")
                if r_id and r_id in rel_map:
                    target = rel_map[r_id].lstrip("/")
                    if not target.startswith("xl/"):
                        target = posixpath.normpath(posixpath.join("xl", target))
                    sheet_file_map[s_name] = target

            file_to_sheet = {f_path: s_name for s_name, f_path in sheet_file_map.items()}

            with zipfile.ZipFile(temp_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename in file_to_sheet:
                        sheet_name = file_to_sheet[item.filename]
                        sheet_vals = evaluated_results.get(sheet_name, {})
                        if sheet_vals:
                            xml_str = data.decode("utf-8")
                            xml_str = inject_xml_values(xml_str, sheet_vals)
                            data = xml_str.encode("utf-8")
                    zout.writestr(item, data)

        os.replace(temp_out, dest_abs)
        return dest_abs
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)
