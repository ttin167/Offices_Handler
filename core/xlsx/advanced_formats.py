# -*- coding: utf-8 -*-
"""
core.xlsx.advanced_formats — Enterprise Excel Security, XLSB Binary & Native PivotTable Engine (v5.3.0).

Provides:
1. `unlock_encrypted_xlsx`: Decrypt password-protected OOXML workbooks (.xlsx/.xlsm/.xls/.xlsb).
2. `lock_xlsx_with_password`: Encrypt workbooks with an open-file password (AES via Excel COM).
3. `convert_xlsb_to_xlsx`: Convert Excel Binary Workbooks (.xlsb) to standard OpenXML (.xlsx).
4. `create_native_pivot_table`: Build genuine interactive Microsoft Excel PivotCache + PivotTable
   (with graceful fallback to live `SUMIFS/COUNTIFS` formula Pivot when Excel COM is absent).
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter


def _is_excel_com_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        from core.converter.pdf_renderer import is_win32_com_available

        return bool(is_win32_com_available("Excel.Application"))
    except Exception:
        return False


def _run_excel_com(func: Any, timeout_sec: float = 30.0) -> Any:
    try:
        from core.converter.com_watchdog import ComProcessWatchdog

        return ComProcessWatchdog.run_with_timeout(
            func, timeout_sec=timeout_sec, app_type="excel"
        )
    except (ImportError, ValueError):
        return func()


def _open_isolated_excel() -> Any:
    import win32com.client  # type: ignore
    from core.converter.com_watchdog import ComProcessWatchdog

    excel = win32com.client.DispatchEx("Excel.Application")
    try:
        hwnd = getattr(excel, "Hwnd", None) or getattr(excel, "HWND", None)
        if hwnd:
            ComProcessWatchdog.register_pid_from_hwnd(hwnd)
    except Exception:
        pass
    excel.Visible = False
    try:
        excel.DisplayAlerts = False
    except Exception:
        pass
    return excel


def unlock_encrypted_xlsx(
    input_path: str,
    password: str,
    output_path: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Decrypt a password-protected Excel workbook (.xlsx/.xlsm/.xls/.xlsb) into a clean
    unlocked `.xlsx` file.
    Prioritizes isolated Windows Excel COM, falling back to optional `msoffcrypto-tool`.
    """
    src = Path(input_path)
    if not src.is_file():
        raise FileNotFoundError(f"Encrypted Excel file not found: {input_path}")
    if not password:
        raise ValueError("Cần nhập mật khẩu mở file Excel (`password`).")

    dst = (
        Path(output_path)
        if output_path
        else src.with_name(f"{src.stem}_unlocked.xlsx")
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    abs_src = str(src.resolve())
    abs_dst = str(dst.resolve())

    temp_dir = tempfile.mkdtemp(prefix=".ag_unlock_", dir=str(dst.parent))
    staged_dst = os.path.join(temp_dir, dst.name or "unlocked.xlsx")
    try:
        com_err_msg = ""
        if _is_excel_com_available():
            def _do_unlock_com() -> str:
                if os.path.isfile(staged_dst):
                    os.remove(staged_dst)
                excel = _open_isolated_excel()
                wb = None
                try:
                    wb = excel.Workbooks.Open(
                        abs_src,
                        UpdateLinks=0,
                        ReadOnly=True,
                        Password=str(password),
                    )
                    # 51 = xlOpenXMLWorkbook (.xlsx); Password="" removes file-open encryption
                    wb.SaveAs(staged_dst, FileFormat=51, Password="")
                    return staged_dst
                finally:
                    if wb is not None:
                        try:
                            wb.Close(SaveChanges=False)
                        except Exception:
                            pass
                    try:
                        excel.Quit()
                    except Exception:
                        pass

            try:
                _run_excel_com(_do_unlock_com, timeout_sec=30.0)
                os.replace(staged_dst, abs_dst)
                return {
                    "ok": True,
                    "input_path": abs_src,
                    "output_path": abs_dst,
                    "filename": os.path.basename(abs_dst),
                    "engine": "excel_com",
                    "unlocked": True,
                }
            except Exception as exc:
                com_err_msg = str(exc)

        # Headless fallback via optional `msoffcrypto-tool`
        try:
            import msoffcrypto  # type: ignore

            with open(abs_src, "rb") as fin:
                office_file = msoffcrypto.OfficeFile(fin)
                office_file.load_key(password=str(password))
                with open(staged_dst, "wb") as fout:
                    office_file.decrypt(fout)
            os.replace(staged_dst, abs_dst)
            return {
                "ok": True,
                "input_path": abs_src,
                "output_path": abs_dst,
                "filename": os.path.basename(abs_dst),
                "engine": "msoffcrypto",
                "unlocked": True,
            }
        except ImportError:
            if com_err_msg:
                raise ValueError(
                    f"Không thể mở khóa file Excel (sai mật khẩu hoặc file bị hỏng): {com_err_msg}"
                )
            raise RuntimeError(
                "Mở khóa file Excel mã hóa yêu cầu Microsoft Excel trên Windows hoặc gói 'msoffcrypto-tool'."
            )
        except Exception as exc:
            raise ValueError(
                f"Mật khẩu mở file Excel không chính xác hoặc định dạng không hợp lệ: {exc}"
            ) from exc
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def lock_xlsx_with_password(
    input_path: str,
    password: str,
    output_path: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Protect an `.xlsx` / `.xlsm` workbook with an open-file encryption password
    via isolated Windows Microsoft Excel COM (`SaveAs(..., Password=...)`).
    """
    src = Path(input_path)
    if not src.is_file():
        raise FileNotFoundError(f"Workbook not found: {input_path}")
    if not password or not str(password).strip():
        raise ValueError("Mật khẩu khóa mở file không được để trống.")

    dst = (
        Path(output_path)
        if output_path
        else src.with_name(f"{src.stem}_locked.xlsx")
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    abs_src = str(src.resolve())
    abs_dst = str(dst.resolve())

    if not _is_excel_com_available():
        raise RuntimeError(
            "Đặt mật khẩu mã hóa mở file Excel (.xlsx) yêu cầu Microsoft Excel trên Windows."
        )

    temp_dir = tempfile.mkdtemp(prefix=".ag_lock_", dir=str(dst.parent))
    staged_dst = os.path.join(temp_dir, dst.name or "locked.xlsx")
    try:
        def _do_lock_com() -> str:
            if os.path.isfile(staged_dst):
                os.remove(staged_dst)
            excel = _open_isolated_excel()
            wb = None
            try:
                wb = excel.Workbooks.Open(abs_src, UpdateLinks=0, ReadOnly=True)
                wb.SaveAs(staged_dst, FileFormat=51, Password=str(password))
                return staged_dst
            finally:
                if wb is not None:
                    try:
                        wb.Close(SaveChanges=False)
                    except Exception:
                        pass
                try:
                    excel.Quit()
                except Exception:
                    pass

        _run_excel_com(_do_lock_com, timeout_sec=30.0)
        os.replace(staged_dst, abs_dst)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    return {
        "ok": True,
        "input_path": abs_src,
        "output_path": abs_dst,
        "filename": os.path.basename(abs_dst),
        "engine": "excel_com",
        "encrypted": True,
    }


def convert_xlsb_to_xlsx(
    xlsb_path: str,
    output_xlsx_path: Optional[str] = None,
) -> str:
    """
    Convert an Excel Binary Workbook (`.xlsb`) into standard OpenXML `.xlsx`.
    Order: Windows Excel COM -> LibreOffice Headless -> optional `pyxlsb` + openpyxl.
    """
    src = Path(xlsb_path)
    if not src.is_file():
        raise FileNotFoundError(f"Source XLSB not found: {xlsb_path}")

    dst = (
        Path(output_xlsx_path)
        if output_xlsx_path
        else src.with_suffix(".xlsx")
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    abs_src = str(src.resolve())
    abs_dst = str(dst.resolve())

    errors: List[str] = []
    temp_dir = tempfile.mkdtemp(prefix=".ag_xlsb_", dir=str(dst.parent))
    staged_dst = os.path.join(temp_dir, dst.name or "converted.xlsx")

    try:
        if _is_excel_com_available():
            def _do_xlsb_com() -> str:
                if os.path.isfile(staged_dst):
                    os.remove(staged_dst)
                excel = _open_isolated_excel()
                wb = None
                try:
                    wb = excel.Workbooks.Open(abs_src, UpdateLinks=0, ReadOnly=True)
                    wb.SaveAs(staged_dst, FileFormat=51)
                    return staged_dst
                finally:
                    if wb is not None:
                        try:
                            wb.Close(SaveChanges=False)
                        except Exception:
                            pass
                    try:
                        excel.Quit()
                    except Exception:
                        pass

            try:
                _run_excel_com(_do_xlsb_com, timeout_sec=30.0)
                os.replace(staged_dst, abs_dst)
                return abs_dst
            except Exception as exc:
                errors.append(f"Excel COM: {exc}")

        try:
            from core.converter.pdf_renderer import UniversalPdfRenderer

            renderer = UniversalPdfRenderer()
            if renderer.libreoffice_binary:
                lo_out = renderer._convert_via_libreoffice_format(abs_src, staged_dst, "xlsx")
                if lo_out and os.path.isfile(lo_out):
                    os.replace(lo_out, abs_dst)
                    return abs_dst
        except Exception as exc:
            errors.append(f"LibreOffice: {exc}")

        try:
            import pyxlsb  # type: ignore

            wb_out = openpyxl.Workbook(write_only=True)
            try:
                with pyxlsb.open_workbook(abs_src) as wb_in:
                    for s_name in wb_in.sheets:
                        ws_out = wb_out.create_sheet(title=str(s_name)[:31])
                        with wb_in.get_sheet(s_name) as sh:
                            for row in sh.rows():
                                ws_out.append([c.v for c in row])
                wb_out.save(staged_dst)
            finally:
                wb_out.close()
            os.replace(staged_dst, abs_dst)
            return abs_dst
        except ImportError:
            errors.append("pyxlsb not installed")
        except Exception as exc:
            errors.append(f"pyxlsb: {exc}")

        raise RuntimeError(
            "Không thể chuyển đổi tệp .xlsb sang .xlsx (" + "; ".join(errors) + "). "
            "Cần Microsoft Excel, LibreOffice, hoặc gói tùy chọn 'pyxlsb'."
        )
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def _inspect_pivot_metadata(
    src_path: str,
    group_by_col: str,
    value_cols: Optional[Sequence[str]],
    agg_func: str,
    source_sheet: Optional[str],
) -> Tuple[str, int, int, int, str, List[str], str]:
    """Fast read_only header/bounds inspection before generating Native PivotTable."""
    wb = openpyxl.load_workbook(src_path, read_only=True, data_only=True)
    try:
        if source_sheet and source_sheet in wb.sheetnames:
            ws = wb[source_sheet]
        elif source_sheet:
            low_map = {n.strip().lower(): n for n in wb.sheetnames}
            if source_sheet.strip().lower() not in low_map:
                raise ValueError(f"Worksheet '{source_sheet}' not found. Available: {wb.sheetnames}")
            ws = wb[low_map[source_sheet.strip().lower()]]
        else:
            ws = wb.active or wb.worksheets[0]

        header_row = 1
        header_vals: List[Any] = []
        sample_row_vals: List[Any] = []
        reported_max_row = ws.max_row
        reported_max_col = ws.max_column
        max_row = reported_max_row or 1
        max_col = reported_max_col or 1
        need_full_scan = (reported_max_row is None or reported_max_row <= 1)

        row_iter = ws.iter_rows(min_row=1, values_only=True)
        for r_idx, row in enumerate(row_iter, start=1):
            vals = list(row)
            has_content = any(v is not None and str(v).strip() != "" for v in vals)
            if has_content:
                if r_idx > max_row:
                    max_row = r_idx
                if len(vals) > max_col:
                    max_col = len(vals)
            if not header_vals and has_content:
                header_row = r_idx
                header_vals = vals
            elif header_vals and not sample_row_vals and any(v is not None for v in vals):
                sample_row_vals = vals
                if not need_full_scan and r_idx >= 20:
                    break
            elif not need_full_scan and r_idx >= 20:
                break

        max_col = max(max_col, len(header_vals))
        headers = [
            str(header_vals[i]).strip()
            if i < len(header_vals) and header_vals[i] is not None and str(header_vals[i]).strip()
            else get_column_letter(i + 1)
            for i in range(max_col)
        ]
        lookup: Dict[str, int] = {}
        for i, h in enumerate(headers, start=1):
            lookup.setdefault(h.lower(), i)
            lookup.setdefault(get_column_letter(i).lower(), i)

        def _res_col(spec: str) -> int:
            s = str(spec or "").strip()
            if not s:
                raise ValueError("Column specifier cannot be empty.")
            if s.lower() in lookup:
                return lookup[s.lower()]
            if s.isdigit():
                idx = int(s)
                if idx < 1 or idx > max_col:
                    raise ValueError(
                        f"Column index '{spec}' out of valid range 1..{max_col} in sheet '{ws.title}'."
                    )
                return idx
            idx = column_index_from_string(s.upper())
            if idx < 1 or idx > max_col:
                raise ValueError(
                    f"Column '{spec}' out of valid range 1..{max_col} in sheet '{ws.title}'."
                )
            return idx

        g_idx = _res_col(group_by_col)
        group_header = headers[g_idx - 1]
        norm_agg = (agg_func or "SUM").strip().upper()

        val_headers: List[str] = []
        if value_cols:
            for vc in value_cols:
                vi = _res_col(vc)
                val_headers.append(headers[vi - 1])
        elif norm_agg != "COUNT":
            for c_i in range(1, max_col + 1):
                if c_i == g_idx:
                    continue
                sv = sample_row_vals[c_i - 1] if c_i - 1 < len(sample_row_vals) else None
                if isinstance(sv, (int, float)) and not isinstance(sv, bool):
                    val_headers.append(headers[c_i - 1])
                    break
            if not val_headers:
                norm_agg = "COUNT"

        if norm_agg == "COUNT" and not val_headers:
            val_headers = [group_header]

        return ws.title, header_row, max_row, max_col, group_header, val_headers, norm_agg
    finally:
        wb.close()


def create_native_pivot_table(
    input_path: str,
    group_by_col: str,
    value_cols: Optional[Sequence[str]] = None,
    agg_func: str = "SUM",
    chart_type: str = "bar",
    output_path: Optional[str] = None,
    source_sheet: Optional[str] = None,
    summary_sheet_name: str = "Pivot_Native",
) -> Dict[str, Any]:
    """
    Build a genuine native interactive Excel PivotTable + PivotCache (`PivotCaches.Create`)
    using isolated Microsoft Excel COM on Windows. Automatically falls back to live
    `SUMIFS/COUNTIFS` formula Pivot (`build_pivot_summary_and_chart`) when COM is unavailable.
    """
    src = Path(input_path)
    if not src.is_file():
        raise FileNotFoundError(f"Workbook not found: {input_path}")

    norm_agg = (agg_func or "SUM").strip().upper()
    if norm_agg not in {"SUM", "COUNT", "AVERAGE", "MAX", "MIN"}:
        raise ValueError("agg_func must be one of: SUM, COUNT, AVERAGE, MAX, MIN.")

    dst = (
        Path(output_path)
        if output_path
        else src.with_name(f"{src.stem}_native_pivot.xlsx")
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    abs_dst = str(dst.resolve())

    if _is_excel_com_available():
        (
            src_title,
            header_row,
            max_row,
            max_col,
            group_header,
            val_headers,
            eff_agg,
        ) = _inspect_pivot_metadata(
            str(src), group_by_col, value_cols, norm_agg, source_sheet
        )

        pivot_temp_dir = tempfile.mkdtemp(prefix=".ag_piv_", dir=str(dst.parent))
        staged_piv_path = os.path.join(pivot_temp_dir, dst.name or "native_pivot.xlsx")
        shutil.copy2(str(src), staged_piv_path)
        xl_agg_map = {
            "SUM": -4157,      # xlSum
            "COUNT": -4112,    # xlCount
            "AVERAGE": -4106,  # xlAverage
            "MAX": -4136,      # xlMax
            "MIN": -4139,      # xlMin
        }
        xl_chart_map = {
            "bar": 51,   # xlColumnClustered
            "line": 4,   # xlLine
            "pie": 5,    # xlPie
        }
        safe_piv_name = (summary_sheet_name or "Pivot_Native")[:31]
        escaped_src = src_title.replace("'", "''")
        end_col_l = get_column_letter(max(1, max_col))
        src_range_ref = f"'{escaped_src}'!A{header_row}:{end_col_l}{max(header_row + 1, max_row)}"

        def _do_native_pivot() -> Dict[str, Any]:
            excel = _open_isolated_excel()
            wb = None
            try:
                wb = excel.Workbooks.Open(staged_piv_path, UpdateLinks=0)
                # Remove pre-existing target Pivot sheet cleanly
                for sh in list(wb.Worksheets):
                    if str(sh.Name).strip().lower() == safe_piv_name.strip().lower():
                        sh.Delete()
                        break

                piv_ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
                piv_ws.Name = safe_piv_name
                piv_ws.Cells(1, 1).Value = f"NATIVE EXCEL PIVOTTABLE — {group_header.upper()} ({eff_agg})"
                piv_ws.Cells(1, 1).Font.Bold = True
                piv_ws.Cells(1, 1).Font.Size = 13

                pc = wb.PivotCaches().Create(SourceType=1, SourceData=src_range_ref)
                pt = pc.CreatePivotTable(
                    TableDestination=piv_ws.Range("A3"),
                    TableName="AntigravityNativePivot",
                )
                row_field = pt.PivotFields(group_header)
                row_field.Orientation = 1  # xlRowField
                row_field.Position = 1

                xl_fn = xl_agg_map[eff_agg]
                for vh in val_headers:
                    df = pt.AddDataField(pt.PivotFields(vh), f"{eff_agg} - {vh}", xl_fn)
                    if eff_agg != "COUNT":
                        df.NumberFormat = "#,##0.##"

                try:
                    pt.TableStyle2 = "PivotStyleMedium2"
                except Exception:
                    pass

                # Attach live PivotChart bound to PivotTable range
                try:
                    xl_ct = xl_chart_map.get((chart_type or "bar").lower(), 51)
                    shp = piv_ws.Shapes.AddChart2(-1, xl_ct, 360, 45, 460, 290)
                    shp.Chart.SetSourceData(pt.TableRange2)
                    shp.Chart.HasTitle = True
                    shp.Chart.ChartTitle.Text = f"{group_header} ({eff_agg})"
                except Exception:
                    pass

                piv_ws.Columns.AutoFit()
                wb.Save()
                return {
                    "ok": True,
                    "input_path": str(src),
                    "output_path": abs_dst,
                    "source_sheet": src_title,
                    "summary_sheet": safe_piv_name,
                    "agg_func": eff_agg,
                    "chart_type": chart_type,
                    "value_columns": val_headers,
                    "pivot_mode": "native",
                    "pivot_mode_used": "excel_com_native",
                }
            finally:
                if wb is not None:
                    try:
                        wb.Close(SaveChanges=False)
                    except Exception:
                        pass
                try:
                    excel.Quit()
                except Exception:
                    pass

        try:
            piv_res = _run_excel_com(_do_native_pivot, timeout_sec=35.0)
            os.replace(staged_piv_path, abs_dst)
            return piv_res
        except Exception:
            pass
        finally:
            shutil.rmtree(pivot_temp_dir, ignore_errors=True)

    # Headless fallback when Excel COM is absent or fails
    from .power_tools import build_pivot_summary_and_chart

    fb = build_pivot_summary_and_chart(
        input_path=str(src),
        group_by_col=group_by_col,
        value_cols=value_cols,
        agg_func=norm_agg,
        chart_type=chart_type,
        output_path=abs_dst,
        source_sheet=source_sheet,
        summary_sheet_name=summary_sheet_name,
        pivot_mode="formula",
    )
    fb["pivot_mode"] = "native"
    fb["pivot_mode_used"] = "formula_fallback"
    return fb
