"""
core.printing.printer_manager — Enterprise Hardware Printer Discovery & Silent Spooler.

Features:
1. Native Windows Spooler integration via win32print / win32api.
2. Cross-platform discovery (EnumPrinters on Windows, CUPS/lpstat on Linux).
3. 100% Silent printing without user dialog interruption:
   - Priority 1: Headless Microsoft Edge Spooler (--headless --print-to-printer).
   - Priority 2: Native ShellExecute ('printto' verb).
   - Priority 3: Virtual Spool Buffer (Cloud & Container mode).
4. Direct integration with PrintOptimizer (Grayscale, N-Up, Booklet, Watermarking).
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

try:
    import win32api
    import win32con
    import win32gui
    import win32print
    import win32ui
except ImportError:
    win32api = None
    win32con = None
    win32gui = None
    win32print = None
    win32ui = None

try:
    from PIL import Image, ImageWin
except ImportError:
    Image = None
    ImageWin = None

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz  # type: ignore
    except ImportError:
        fitz = None

from .print_optimizer import PrintOptimizer


BLOCKED_PRINT_STATUSES = frozenset({
    "OFFLINE",
    "PAPER_OUT",
    "PAPER_JAM",
    "DOOR_OPEN",
    "ERROR",
    "PAUSED",
    "UNKNOWN",
})

IMAGE_PRINT_EXTENSIONS = frozenset({".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"})


class PrinterUnavailableError(RuntimeError):
    """Raised when a target printer cannot accept a silent print job due to hardware/port state."""

    def __init__(
        self,
        message: str,
        *,
        status: str = "UNKNOWN",
        printer: str = "",
        port: str = "",
        hardware_warning: Optional[str] = None,
    ) -> None:
        super().__init__(message)
        self.status = status
        self.printer = printer
        self.port = port
        self.hardware_warning = hardware_warning


class PrinterManager:
    """Manages system hardware printers, discovery, and silent job spooling."""

    @staticmethod
    def _is_virtual_printer_name(name: str) -> bool:
        low = (name or "").lower()
        return any(v in low for v in ("virtual", "buffer", "pdf", "xps", "onenote", "fax"))

    @staticmethod
    def _is_prompt_port(port_name: str) -> bool:
        low = (port_name or "").strip().lower()
        return low.startswith("portprompt:") or low.startswith("file:")

    @classmethod
    def _decode_printer_status(
        cls,
        raw_status: int,
        c_jobs: int = 0,
        port_name: str = "",
    ) -> Tuple[str, str, Optional[str]]:
        """Decode Win32 PRINTER_INFO_2 Status bitmask into status code, message, and warning."""
        if win32print is None:
            return "READY", "Máy in sẵn sàng tiếp nhận lệnh in", None

        paper_out_val = getattr(win32print, "PRINTER_STATUS_PAPER_OUT", 0x00000010)
        paper_jam_val = getattr(win32print, "PRINTER_STATUS_PAPER_JAM", 0x00000008)
        offline_val = getattr(win32print, "PRINTER_STATUS_OFFLINE", 0x00000080)
        door_open_val = getattr(win32print, "PRINTER_STATUS_DOOR_OPEN", 0x00400000)
        error_val = getattr(win32print, "PRINTER_STATUS_ERROR", 0x00000002)
        paused_val = getattr(win32print, "PRINTER_STATUS_PAUSED", 0x00000001)

        if raw_status & paper_out_val:
            return (
                "PAPER_OUT",
                "Máy in hết giấy (JOB_STATUS_PAPEROUT)",
                "Khay giấy của máy in đang rỗng. Vui lòng nạp thêm giấy vào khay.",
            )
        if raw_status & paper_jam_val:
            return (
                "PAPER_JAM",
                "Máy in bị kẹt giấy (JOB_STATUS_PAPER_JAM)",
                "Phát hiện kẹt giấy trong cơ cấu cuốn giấy của máy in.",
            )
        if raw_status & offline_val:
            port_hint = (
                f" (cổng hiện tại: {port_name} — hãy kiểm tra nguồn/Wi-Fi hoặc cập nhật lại IP cổng máy in trong Windows)"
                if port_name
                else ""
            )
            return (
                "OFFLINE",
                "Máy in đang ngoại tuyến (Printer Offline)",
                f"Máy in chưa kết nối hoặc chưa bật nguồn{port_hint}.",
            )
        if raw_status & door_open_val:
            return (
                "DOOR_OPEN",
                "Nắp máy in đang mở (Door Open)",
                "Nắp khoang mực hoặc khay đảo mặt đang mở.",
            )
        if raw_status & error_val:
            return (
                "ERROR",
                "Máy in đang báo lỗi phần cứng",
                "Máy in gặp sự cố kỹ thuật hoặc lỗi driver.",
            )
        if raw_status & paused_val:
            return (
                "PAUSED",
                "Hàng đợi in đang tạm dừng (Spooler Paused)",
                "Hàng đợi máy in đang tạm dừng. Vui lòng chọn Resume Printing trong Windows.",
            )

        status_desc = (
            f"Máy in đang xử lý {c_jobs} lệnh in trong hàng đợi"
            if c_jobs > 0
            else "Máy in sẵn sàng tiếp nhận lệnh in"
        )
        return "READY", status_desc, None

    @classmethod
    def list_printers(cls) -> List[Dict[str, Any]]:
        """Discovers all available physical, network, and virtual printers."""
        printers: List[Dict[str, Any]] = []
        default_printer = cls.get_default_printer()

        # 1. Windows Spooler Discovery (prefer Level 2 for real Status / Port / cJobs)
        if sys.platform == "win32" and win32print is not None:
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            enum_level2: Optional[List[Dict[str, Any]]] = None
            try:
                raw_lvl2 = win32print.EnumPrinters(flags, None, 2)
                if isinstance(raw_lvl2, (list, tuple)) and all(isinstance(x, dict) for x in raw_lvl2):
                    enum_level2 = list(raw_lvl2)
            except Exception:
                enum_level2 = None

            if enum_level2 is not None:
                for item in enum_level2:
                    p_name = str(item.get("pPrinterName") or "")
                    if not p_name:
                        continue
                    p_port = str(item.get("pPortName") or "")
                    p_driver = str(item.get("pDriverName") or "")
                    p_comment = str(item.get("pComment") or "")
                    p_desc = ", ".join(part for part in (p_name, p_driver, p_port) if part)
                    raw_status = int(item.get("Status") or 0)
                    c_jobs = int(item.get("cJobs") or 0)
                    is_virtual = cls._is_virtual_printer_name(p_name)
                    is_def = p_name.strip().lower() == (default_printer or "").strip().lower()

                    if is_virtual:
                        status_code = "READY"
                        status_desc = "Máy in ảo sẵn sàng tiếp nhận lệnh in"
                        warning_msg = None
                    else:
                        status_code, status_desc, warning_msg = cls._decode_printer_status(
                            raw_status, c_jobs, port_name=p_port
                        )

                    printers.append({
                        "name": p_name,
                        "description": p_desc,
                        "comment": p_comment,
                        "port": p_port,
                        "is_default": is_def,
                        "is_virtual": is_virtual,
                        "status": status_code,
                        "message": status_desc,
                        "c_jobs": c_jobs,
                        "hardware_warning": warning_msg,
                    })
            else:
                try:
                    enum_list = win32print.EnumPrinters(flags)
                    for item in enum_list:
                        # item: (flags, description, name, comment)
                        p_name = item[2]
                        p_desc = item[1]
                        p_comment = item[3] if len(item) > 3 else ""

                        is_def = (p_name.strip().lower() == (default_printer or "").strip().lower())
                        printers.append({
                            "name": p_name,
                            "description": p_desc,
                            "comment": p_comment,
                            "is_default": is_def,
                            "is_virtual": cls._is_virtual_printer_name(p_name),
                            "status": "READY",
                        })
                except Exception:
                    pass

        # 2. Linux / macOS CUPS Discovery
        elif sys.platform != "win32":
            try:
                res = subprocess.run(["lpstat", "-p"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=5)
                if res.returncode == 0:
                    for line in res.stdout.splitlines():
                        line = line.strip()
                        if line.startswith("printer "):
                            parts = line.split()
                            p_name = parts[1]
                            printers.append({
                                "name": p_name,
                                "description": line,
                                "is_default": (p_name == default_printer),
                                "is_virtual": "pdf" in p_name.lower(),
                                "status": "READY" if "idle" in line or "enabled" in line else "UNKNOWN"
                            })
            except Exception:
                pass

        # 3. Always ensure Virtual Spooler (PDF Buffer) is available as a silent non-blocking buffer
        has_virtual_spooler = any("virtual" in str(p.get("name", "")).lower() or "buffer" in str(p.get("name", "")).lower() for p in printers)
        if not has_virtual_spooler:
            printers.append({
                "name": "Virtual Spooler (PDF Buffer)",
                "description": "Antigravity Cloud & Virtual Spool Container",
                "comment": "Lưu trữ tệp in ra thư mục output/spool/",
                "port": "output/spool/",
                "is_default": not printers,
                "is_virtual": True,
                "status": "READY",
                "message": "Bộ đệm in PDF nội bộ sẵn sàng",
                "c_jobs": 0,
                "hardware_warning": None,
            })

        return printers

    @classmethod
    def get_default_printer(cls) -> Optional[str]:
        """Gets default system printer name."""
        if sys.platform == "win32" and win32print is not None:
            try:
                return win32print.GetDefaultPrinter()
            except Exception:
                pass
        elif sys.platform != "win32":
            try:
                res = subprocess.run(["lpstat", "-d"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=5)
                if res.returncode == 0:
                    for line in res.stdout.splitlines():
                        if "system default destination:" in line:
                            return line.split(":", 1)[1].strip()
            except Exception:
                pass
        return None

    @classmethod
    def _find_edge_binary(cls) -> Optional[str]:
        """Locates Microsoft Edge executable for silent headless PDF printing."""
        candidates = [
            os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
            os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"),
            os.path.expandvars(r"%LocalAppData%\Microsoft\Edge\Application\msedge.exe"),
        ]
        for p in candidates:
            if os.path.isfile(p):
                return p
        return None

    @classmethod
    def _spool_via_gdi(
        cls,
        pdf_path: str,
        printer_name: str,
        job_name: str = "Antigravity Print Job",
        copies: int = 1,
        target_dpi: int = 600,
        devmode: Any = None,
        grayscale: bool = False,
    ) -> bool:
        """
        Natively spools PDF pages directly into Windows GDI printer DC with optional
        per-job DEVMODE (tray/duplex without global SetPrinter mutation) and 1-channel
        grayscale optimization for 3x lighter monochrome spooler payloads.
        """
        if sys.platform != "win32" or win32ui is None or win32con is None or Image is None or ImageWin is None or fitz is None:
            return False

        if not os.path.isfile(pdf_path):
            return False

        doc = fitz.open(pdf_path)
        if len(doc) == 0:
            doc.close()
            return False

        hdc = None
        doc_started = False
        try:
            if devmode is not None and win32gui is not None:
                raw_hdc = win32gui.CreateDC("WINSPOOL", printer_name, devmode)
                if not raw_hdc:
                    return False
                hdc = win32ui.CreateDCFromHandle(raw_hdc)
            else:
                hdc = win32ui.CreateDC()
                hdc.CreatePrinterDC(printer_name)

            horz_res = hdc.GetDeviceCaps(win32con.HORZRES)
            vert_res = hdc.GetDeviceCaps(win32con.VERTRES)
            log_x = hdc.GetDeviceCaps(win32con.LOGPIXELSX) or 300
            render_dpi = min(max(log_x, 150), target_dpi)

            colorspace = fitz.csGRAY if grayscale else fitz.csRGB
            img_mode = "L" if grayscale else "RGB"
            total_copies = max(1, int(copies or 1))
            dc_is_landscape = horz_res > vert_res if (horz_res > 0 and vert_res > 0) else False

            for copy_idx in range(total_copies):
                copy_job_name = (
                    job_name if total_copies == 1 else f"{job_name} [{copy_idx + 1}/{total_copies}]"
                )
                hdc.StartDoc(copy_job_name)
                doc_started = True

                for pno in range(len(doc)):
                    page = doc[pno]
                    pix = page.get_pixmap(dpi=render_dpi, colorspace=colorspace, alpha=False)
                    img = Image.frombytes(img_mode, [pix.width, pix.height], pix.samples)

                    # Rotate rendered bitmap 90 deg when page orientation mismatches DC orientation
                    page_is_landscape = pix.width > pix.height
                    if horz_res > 0 and vert_res > 0 and page_is_landscape != dc_is_landscape:
                        rotate_const = getattr(getattr(Image, "Transpose", Image), "ROTATE_90")
                        img = img.transpose(rotate_const)

                    draw_w, draw_h = img.size
                    dib = ImageWin.Dib(img)

                    hdc.StartPage()
                    scale = min(horz_res / draw_w, vert_res / draw_h)
                    dest_w = int(draw_w * scale)
                    dest_h = int(draw_h * scale)
                    off_x = max(0, (horz_res - dest_w) // 2)
                    off_y = max(0, (vert_res - dest_h) // 2)

                    dib.draw(hdc.GetHandleOutput(), (off_x, off_y, off_x + dest_w, off_y + dest_h))
                    hdc.EndPage()
                    del dib, img, pix

                hdc.EndDoc()
                doc_started = False

            return True
        except Exception:
            if doc_started and hdc is not None:
                try:
                    hdc.AbortDoc()
                except Exception:
                    pass
            return False
        finally:
            doc.close()
            if hdc is not None:
                try:
                    hdc.DeleteDC()
                except Exception:
                    pass

    @classmethod
    def get_device_capabilities(cls, printer_name: Optional[str] = None) -> Dict[str, Any]:
        """
        Inspects printer hardware capabilities (DC_BINS, DC_DUPLEX, DC_PAPERS)
        with Guard G2 to prevent crashing on virtual printers or generic drivers.
        """
        target = printer_name or cls.get_default_printer()
        if not target or sys.platform != "win32" or win32print is None or win32con is None:
            return {
                "printer": target,
                "supported_bins": (),
                "supports_duplex": False,
                "is_virtual": True,
            }

        is_virtual = cls._is_virtual_printer_name(target)
        if is_virtual:
            return {
                "printer": target,
                "supported_bins": (),
                "supports_duplex": False,
                "is_virtual": True,
            }

        try:
            try:
                raw_bins = win32print.DeviceCapabilities(target, "", win32con.DC_BINS)
            except Exception:
                raw_bins = ()
            bins: Tuple[int, ...] = (
                tuple(int(b) for b in raw_bins if isinstance(b, int))
                if isinstance(raw_bins, (list, tuple, set))
                else ()
            )

            try:
                duplex_flag = win32print.DeviceCapabilities(target, "", win32con.DC_DUPLEX)
                supports_duplex = bool(duplex_flag == 1)
            except Exception:
                supports_duplex = False

            return {
                "printer": target,
                "supported_bins": bins,
                "supports_duplex": supports_duplex,
                "is_virtual": False,
            }
        except Exception:
            return {
                "printer": target,
                "supported_bins": (),
                "supports_duplex": False,
                "is_virtual": True,
            }

    @classmethod
    def _validate_devmode_options(
        cls,
        printer_name: str,
        tray_id: Optional[int] = None,
        duplex: Optional[str] = None,
    ) -> Optional[Tuple[Optional[int], Optional[int]]]:
        """Validate tray and duplex settings against Guard G2 device capabilities."""
        if sys.platform != "win32" or win32print is None or win32con is None:
            return None

        caps = cls.get_device_capabilities(printer_name)

        valid_tray: Optional[int] = None
        if tray_id is not None:
            raw_supported_bins = caps.get("supported_bins")
            supported_bins = raw_supported_bins if isinstance(raw_supported_bins, (list, tuple, set)) else ()
            if tray_id not in supported_bins:
                return None
            valid_tray = tray_id

        valid_duplex: Optional[int] = None
        if duplex:
            if not caps.get("supports_duplex", False):
                return None
            dup_lower = duplex.lower()
            if dup_lower in ("vertical", "long", "long-edge", "2-sided-long", "duplex_long"):
                valid_duplex = win32con.DMDUP_VERTICAL
            elif dup_lower in ("horizontal", "short", "short-edge", "2-sided-short", "duplex_short"):
                valid_duplex = win32con.DMDUP_HORIZONTAL
            elif dup_lower in ("simplex", "none", "single", "1-sided", "1-page"):
                valid_duplex = win32con.DMDUP_SIMPLEX
            else:
                return None

        if valid_tray is None and valid_duplex is None:
            return None
        return valid_tray, valid_duplex

    @classmethod
    def build_devmode(
        cls,
        printer_name: str,
        tray_id: Optional[int] = None,
        duplex: Optional[str] = None,
    ) -> Optional[Any]:
        """
        Build a per-job local PyDEVMODE via DocumentProperties without requiring
        PRINTER_ALL_ACCESS or mutating system-wide default printer settings via SetPrinter.
        """
        validated = cls._validate_devmode_options(printer_name, tray_id=tray_id, duplex=duplex)
        if validated is None:
            return None
        valid_tray, valid_duplex = validated

        try:
            h_printer = win32print.OpenPrinter(printer_name)
            try:
                p_info = win32print.GetPrinter(h_printer, 2)
                devmode = p_info.get("pDevMode")
                if devmode is None:
                    return None
                if valid_tray is not None:
                    devmode.DefaultSource = valid_tray
                    devmode.Fields |= getattr(win32con, "DM_DEFAULTSOURCE", 0x00000200)
                if valid_duplex is not None:
                    devmode.Duplex = valid_duplex
                    devmode.Fields |= getattr(win32con, "DM_DUPLEX", 0x00001000)

                dm_in_out = getattr(win32con, "DM_IN_BUFFER", 8) | getattr(win32con, "DM_OUT_BUFFER", 2)
                win32print.DocumentProperties(0, h_printer, printer_name, devmode, devmode, dm_in_out)
                return devmode
            finally:
                win32print.ClosePrinter(h_printer)
        except Exception:
            return None

    @classmethod
    def apply_devmode(
        cls,
        printer_name: str,
        tray_id: Optional[int] = None,
        duplex: Optional[str] = None,
    ) -> bool:
        """
        Safely validates and prepares local printer DEVMODE with Guard G2 capabilities check
        (non-privileged, per-job safe without global SetPrinter mutation).
        """
        return cls.build_devmode(printer_name, tray_id=tray_id, duplex=duplex) is not None

    @classmethod
    def get_printer_status(cls, printer_name: Optional[str] = None) -> Dict[str, Any]:
        """
        Queries printer hardware status, paper availability, and spooler job queue.
        Detects JOB_STATUS_PAPEROUT, PRINTER_STATUS_PAPER_JAM, OFFLINE, and DOOR_OPEN.
        """
        target = printer_name or cls.get_default_printer() or "Virtual Spooler (PDF Buffer)"
        is_buffer = "virtual" in target.lower() or "buffer" in target.lower()
        is_virtual = cls._is_virtual_printer_name(target)

        if is_buffer:
            return {
                "printer": target,
                "status": "READY",
                "message": "Bộ đệm in PDF nội bộ sẵn sàng",
                "is_virtual": True,
                "port": "output/spool/",
                "c_jobs": 0,
                "jobs": [],
                "hardware_warning": None,
                "supports_duplex": False,
            }

        if sys.platform != "win32":
            if is_virtual:
                return {
                    "printer": target,
                    "status": "READY",
                    "message": "Máy in ảo sẵn sàng tiếp nhận lệnh in",
                    "is_virtual": True,
                    "port": "",
                    "c_jobs": 0,
                    "jobs": [],
                    "hardware_warning": None,
                    "supports_duplex": False,
                }
            status_code = "UNKNOWN"
            status_msg = f"Không tìm thấy máy in '{target}' trên CUPS"
            hw_warn: Optional[str] = f"Không thể xác nhận máy in '{target}' qua lpstat."
            supports_duplex = False
            try:
                lp_res = subprocess.run(
                    ["lpstat", "-p", target],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    timeout=5,
                )
                combined_lp = f"{lp_res.stdout}\n{lp_res.stderr}".lower()
                if lp_res.returncode == 0 and lp_res.stdout.strip():
                    if "disabled" in combined_lp or "paused" in combined_lp:
                        status_code = "PAUSED"
                        status_msg = f"Máy in CUPS '{target}' đang tạm dừng"
                        hw_warn = status_msg
                    else:
                        status_code = "READY"
                        status_msg = "Máy in CUPS sẵn sàng tiếp nhận lệnh in"
                        hw_warn = None
                    try:
                        opt_res = subprocess.run(
                            ["lpoptions", "-p", target, "-l"],
                            stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE,
                            text=True,
                            timeout=5,
                        )
                        if opt_res.returncode == 0:
                            supports_duplex = "duplex" in opt_res.stdout.lower()
                    except Exception:
                        supports_duplex = False
            except Exception:
                pass
            return {
                "printer": target,
                "status": status_code,
                "message": status_msg,
                "is_virtual": False,
                "port": "cups",
                "c_jobs": 0,
                "jobs": [],
                "hardware_warning": hw_warn,
                "supports_duplex": supports_duplex,
            }

        if win32print is None:
            if is_virtual:
                return {
                    "printer": target,
                    "status": "READY",
                    "message": "Máy in ảo sẵn sàng tiếp nhận lệnh in",
                    "is_virtual": True,
                    "port": "",
                    "c_jobs": 0,
                    "jobs": [],
                    "hardware_warning": None,
                    "supports_duplex": False,
                }
            return {
                "printer": target,
                "status": "UNKNOWN",
                "message": "Windows Spooler (pywin32) chưa được cài đặt",
                "is_virtual": False,
                "port": "",
                "c_jobs": 0,
                "jobs": [],
                "hardware_warning": "Thiếu thư viện pywin32 để kiểm tra máy in vật lý.",
                "supports_duplex": False,
            }

        try:
            h_printer = win32print.OpenPrinter(target)
            try:
                p_info = win32print.GetPrinter(h_printer, 2)
                raw_status = int(p_info.get("Status", 0) or 0)
                c_jobs = int(p_info.get("cJobs", 0) or 0)
                port_name = str(p_info.get("pPortName") or "")

                jobs_list: List[Dict[str, Any]] = []
                try:
                    raw_jobs = win32print.EnumJobs(h_printer, 0, 10, 2)
                    for j in raw_jobs:
                        jobs_list.append({
                            "job_id": j.get("JobId"),
                            "document": j.get("pDocument", "Document"),
                            "status": j.get("Status", 0),
                            "total_pages": j.get("TotalPages", 0),
                            "pages_printed": j.get("PagesPrinted", 0),
                        })
                except Exception:
                    pass

                if is_virtual:
                    prompt_warn = (
                        f"Máy in ảo '{target}' dùng cổng {port_name} yêu cầu hộp thoại lưu tệp thủ công; hãy chọn 'Virtual Spooler (PDF Buffer)' để xuất PDF không cần hộp thoại."
                        if cls._is_prompt_port(port_name)
                        else None
                    )
                    return {
                        "printer": target,
                        "status": "READY",
                        "message": "Máy in ảo sẵn sàng tiếp nhận lệnh in",
                        "is_virtual": True,
                        "port": port_name,
                        "c_jobs": c_jobs,
                        "jobs": jobs_list,
                        "hardware_warning": prompt_warn,
                        "supports_duplex": False,
                    }

                caps = cls.get_device_capabilities(target)
                status_code, status_desc, warning_msg = cls._decode_printer_status(
                    raw_status, c_jobs, port_name=port_name
                )

                return {
                    "printer": target,
                    "status": status_code,
                    "message": status_desc,
                    "is_virtual": False,
                    "port": port_name,
                    "c_jobs": c_jobs,
                    "jobs": jobs_list,
                    "hardware_warning": warning_msg,
                    "supports_duplex": caps.get("supports_duplex", False),
                    "supported_bins": caps.get("supported_bins", ()),
                }
            finally:
                win32print.ClosePrinter(h_printer)
        except Exception as e:
            if is_virtual:
                return {
                    "printer": target,
                    "status": "READY",
                    "message": "Máy in ảo sẵn sàng tiếp nhận lệnh in",
                    "is_virtual": True,
                    "port": "",
                    "c_jobs": 0,
                    "jobs": [],
                    "hardware_warning": None,
                    "supports_duplex": False,
                }
            return {
                "printer": target,
                "status": "UNKNOWN",
                "message": f"Không thể kết nối máy in: {e}",
                "is_virtual": False,
                "port": "",
                "c_jobs": 0,
                "jobs": [],
                "hardware_warning": f"Lỗi đọc trạng thái spooler: {e}",
                "supports_duplex": False,
            }

    @staticmethod
    def _cleanup_stale_spool_temps(max_age_sec: float = 3600.0) -> None:
        """Best-effort cleanup of stale deferred ShellExecute temp PDFs left behind on exit."""
        tmp_dir = tempfile.gettempdir()
        now = time.time()
        try:
            with os.scandir(tmp_dir) as it:
                for entry in it:
                    name = entry.name
                    if not (name.startswith("JOB-") and (name.endswith("_converted.pdf") or name.endswith("_optimized.pdf"))):
                        continue
                    try:
                        if entry.is_file(follow_symlinks=False):
                            age = now - entry.stat(follow_symlinks=False).st_mtime
                            if age >= max_age_sec:
                                os.remove(entry.path)
                    except OSError:
                        pass
        except OSError:
            pass

    @staticmethod
    def _schedule_deferred_temp_cleanup(file_path: str, delay_sec: float = 60.0) -> None:
        """Delete an async ShellExecute spool temp PDF after the OS spooler picks it up."""
        def _remove() -> None:
            try:
                if os.path.isfile(file_path):
                    os.remove(file_path)
            except OSError:
                pass

        timer = threading.Timer(delay_sec, _remove)
        timer.daemon = True
        timer.start()

    @classmethod
    def print_file(
        cls,
        file_path: str,
        printer_name: Optional[str] = None,
        copies: int = 1,
        job_title: Optional[str] = None,
        silent: bool = True,
        optimizer_options: Optional[Dict[str, Any]] = None,
        tray_id: Optional[int] = None,
        duplex: Optional[str] = None,
        page_range: Optional[Union[str, List[int]]] = None,
        page_size: Optional[str] = None,
        scaling: Optional[str] = "fit",
        allow_offline: bool = False,
    ) -> Dict[str, Any]:
        """
        Submits a document to the specified printer or system default printer.
        Automatically converts DOCX/XLSX/PPTX/images to PDF and applies print optimizations if requested.
        """
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"Tệp in không tồn tại: {file_path}")

        target_printer = printer_name or cls.get_default_printer() or "Virtual Spooler (PDF Buffer)"
        job_id = f"JOB-{int(time.time())}-{uuid.uuid4().hex[:6]}"
        job_name = job_title or os.path.basename(file_path)

        # Pre-check printer status for hardware warnings & offline/prompt-port guard
        pre_status = cls.get_printer_status(target_printer)
        hardware_warning = pre_status.get("hardware_warning")
        printer_status = str(pre_status.get("status") or "READY")
        printer_port = str(pre_status.get("port") or "")

        if (
            not pre_status.get("is_virtual")
            and printer_status in BLOCKED_PRINT_STATUSES
            and not allow_offline
        ):
            detail = hardware_warning or pre_status.get("message") or printer_status
            raise PrinterUnavailableError(
                f"Không thể in tới '{target_printer}' ({printer_status}): {detail}",
                status=printer_status,
                printer=target_printer,
                port=printer_port,
                hardware_warning=hardware_warning or detail,
            )

        if silent and cls._is_prompt_port(printer_port) and not (
            "virtual" in target_printer.lower() or "buffer" in target_printer.lower()
        ):
            raise PrinterUnavailableError(
                f"Máy in '{target_printer}' dùng cổng tương tác ({printer_port}) mở hộp thoại lưu tệp thủ công nên không thể in im lặng. Vui lòng chọn máy in vật lý hoặc 'Virtual Spooler (PDF Buffer)'.",
                status="INTERACTIVE_PORT",
                printer=target_printer,
                port=printer_port,
                hardware_warning=hardware_warning,
            )

        # Step 0: Build per-job local DEVMODE settings if physical printer on Windows (Guard G2)
        local_devmode = None
        if sys.platform == "win32" and (tray_id is not None or duplex is not None):
            local_devmode = cls.build_devmode(target_printer, tray_id=tray_id, duplex=duplex)
        devmode_applied = local_devmode is not None

        cls._cleanup_stale_spool_temps()

        temp_files_to_clean: List[str] = []
        async_spool = False
        printable_pdf = file_path

        try:
            # Step 1: Ensure PDF format for printing
            ext = os.path.splitext(file_path)[1].lower()
            printable_pdf = file_path

            if ext != ".pdf":
                temp_pdf = os.path.join(tempfile.gettempdir(), f"{job_id}_converted.pdf")
                temp_files_to_clean.append(temp_pdf)
                converted_ok = False
                if ext in IMAGE_PRINT_EXTENSIONS:
                    try:
                        from core.converter.pdf_toolkit import convert_images_to_pdf
                        img_res = convert_images_to_pdf(
                            [file_path],
                            temp_pdf,
                            page_size=(page_size or "A4").upper(),
                        )
                        out_img_pdf = str(img_res.get("output_path") or temp_pdf)
                        if os.path.isfile(out_img_pdf) and os.path.getsize(out_img_pdf) > 0:
                            printable_pdf = out_img_pdf
                            converted_ok = True
                    except Exception:
                        converted_ok = False
                elif ext in (".docx", ".pptx", ".xlsx", ".xls", ".xlsm"):
                    try:
                        from core.converter.pdf_renderer import UniversalPdfRenderer
                        rendered = UniversalPdfRenderer().convert_to_pdf(file_path, temp_pdf)
                        if os.path.isfile(rendered) and os.path.getsize(rendered) > 0:
                            printable_pdf = rendered
                            converted_ok = True
                    except Exception:
                        converted_ok = False

                if not converted_ok:
                    try:
                        from core.converter.engine import convert_universal
                        ok_conv, out_conv, _elap = convert_universal(file_path, temp_pdf)
                        if not ok_conv or not os.path.isfile(out_conv):
                            raise RuntimeError(out_conv)
                        printable_pdf = out_conv
                    except Exception as ce:
                        raise RuntimeError(f"Không thể chuyển đổi {ext} sang PDF để in: {ce}")

            # Step 2: Apply Print Optimizer (Vector Grayscale, N-Up, Booklet Creep, Watermark, Margin Guard, Page Range, Page Size)
            opt_dict = dict(optimizer_options or {})
            if page_range:
                opt_dict["page_range"] = page_range
            if page_size:
                opt_dict["page_size"] = page_size
            if scaling is None:
                opt_dict.setdefault("scaling", None)
            elif "scaling" not in opt_dict or scaling != "fit":
                opt_dict["scaling"] = scaling

            opt_stats: Dict[str, Any] = {}
            if opt_dict:
                optimized_pdf = os.path.join(tempfile.gettempdir(), f"{job_id}_optimized.pdf")
                temp_files_to_clean.append(optimized_pdf)
                opt_stats = PrintOptimizer.optimize_pdf(
                    input_pdf_path=printable_pdf,
                    output_pdf_path=optimized_pdf,
                    grayscale=opt_dict.get("grayscale", False),
                    vector_grayscale=opt_dict.get("vector_grayscale", True),
                    dpi=opt_dict.get("dpi", 300),
                    n_up=opt_dict.get("n_up", 1),
                    booklet=opt_dict.get("booklet", False),
                    creep_compensation=opt_dict.get("creep_compensation", True),
                    paper_thickness_pt=opt_dict.get("paper_thickness_pt", 0.28),
                    watermark_text=opt_dict.get("watermark"),
                    margin_guard_mm=opt_dict.get("margin_guard_mm", 5.0),
                    page_range=opt_dict.get("page_range"),
                    page_size=opt_dict.get("page_size"),
                    scaling=opt_dict.get("scaling", "fit"),
                )
                printable_pdf = optimized_pdf

            resolved_page_size = opt_stats.get("page_size") or opt_dict.get("page_size") or "original"
            resolved_scaling = opt_stats.get("scaling") or (opt_dict.get("scaling") if opt_dict.get("scaling") is not None else "none")
            requested_duplex = str(duplex).strip().lower() if duplex else None

            # Base response payload
            base_res: Dict[str, Any] = {
                "success": True,
                "job_id": job_id,
                "printer": target_printer,
                "copies": copies,
                "hardware_warning": hardware_warning,
                "printer_status": pre_status.get("status", "READY"),
                "devmode_applied": False,
                "duplex": "simplex",
                "page_range": opt_dict.get("page_range", "all"),
                "page_size": resolved_page_size,
                "scaling": resolved_scaling,
                "optimization": opt_stats,
            }

            # Step 3: Check if Virtual Spooler is requested or if printer is Virtual Spooler
            if "virtual" in target_printer.lower() or "buffer" in target_printer.lower():
                spool_dir = os.path.abspath(os.path.join(os.getcwd(), "output", "spool"))
                os.makedirs(spool_dir, exist_ok=True)
                spool_file = os.path.join(spool_dir, f"{job_id}_{os.path.basename(file_path)}.pdf")
                shutil.copy2(printable_pdf, spool_file)
                return {
                    **base_res,
                    "devmode_applied": False,
                    "duplex": requested_duplex or "simplex",
                    "spooled_file": spool_file,
                    "mode": "VIRTUAL_SPOOL",
                    "status": "QUEUED",
                }

            # Step 4: Physical Spooling on Windows
            if sys.platform == "win32":
                # Priority 1: Native Windows GDI Spooler (per-job DEVMODE + adaptive 600 DPI / csGRAY)
                try:
                    gdi_ok = cls._spool_via_gdi(
                        printable_pdf,
                        target_printer,
                        job_name=job_name,
                        copies=copies,
                        devmode=local_devmode,
                        grayscale=bool(opt_dict.get("grayscale", False)),
                    )
                    if gdi_ok:
                        return {
                            **base_res,
                            "devmode_applied": devmode_applied,
                            "duplex": (requested_duplex or "simplex") if devmode_applied else "simplex",
                            "mode": "WIN32_GDI_DIRECT",
                            "status": "SENT_TO_PRINTER",
                        }
                except Exception:
                    pass

                # Priority 2: ShellExecute printto (async handoff; clean non-final temps & defer printable_pdf)
                if win32api is not None:
                    try:
                        for _ in range(copies):
                            win32api.ShellExecute(0, "printto", printable_pdf, f'"{target_printer}"', ".", 0)
                        async_spool = True
                        return {
                            **base_res,
                            "devmode_applied": False,
                            "duplex": "simplex",
                            "mode": "SHELLEXECUTE_PRINTTO",
                            "status": "SENT_TO_PRINTER",
                        }
                    except Exception:
                        pass

                # Priority 3: Headless Edge (validate exit code so failures fall through to Virtual Spool)
                edge_bin = cls._find_edge_binary()
                if edge_bin and silent:
                    try:
                        cmd = [
                            edge_bin,
                            "--headless",
                            "--disable-gpu",
                            f"--print-to-printer={target_printer}",
                            printable_pdf,
                        ]
                        for _ in range(copies):
                            edge_res = subprocess.run(
                                cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=10
                            )
                            if edge_res.returncode != 0:
                                raise RuntimeError(
                                    f"Edge headless print exited with {edge_res.returncode}: {edge_res.stderr}"
                                )
                        return {
                            **base_res,
                            "devmode_applied": False,
                            "duplex": "simplex",
                            "mode": "EDGE_HEADLESS_SPOOL",
                            "status": "SENT_TO_PRINTER",
                        }
                    except Exception:
                        pass

                # Priority 4: Graceful Virtual Spool fallback if hardware driver blocks execution
                spool_dir = os.path.abspath(os.path.join(os.getcwd(), "output", "spool"))
                os.makedirs(spool_dir, exist_ok=True)
                spool_file = os.path.join(spool_dir, f"{job_id}_{os.path.basename(file_path)}.pdf")
                shutil.copy2(printable_pdf, spool_file)
                return {
                    **base_res,
                    "devmode_applied": False,
                    "duplex": "simplex",
                    "spooled_file": spool_file,
                    "mode": "VIRTUAL_SPOOL_FALLBACK",
                    "status": "QUEUED",
                    "hardware_warning": f"Không thể gửi lệnh in trực tiếp đến driver '{target_printer}'. Tệp in đã được đệm an toàn tại output/spool/.",
                }

            # Step 5: Physical Spooling on Linux / CUPS
            else:
                cmd = ["lp", "-d", target_printer, "-n", str(copies), "-t", job_name]
                cups_duplex = "simplex"
                cups_opts_applied = False
                if requested_duplex in ("vertical", "long", "long-edge", "2-sided-long", "duplex_long"):
                    if pre_status.get("supports_duplex", False):
                        cmd.extend(["-o", "sides=two-sided-long-edge"])
                        cups_duplex = requested_duplex
                        cups_opts_applied = True
                elif requested_duplex in ("horizontal", "short", "short-edge", "2-sided-short", "duplex_short"):
                    if pre_status.get("supports_duplex", False):
                        cmd.extend(["-o", "sides=two-sided-short-edge"])
                        cups_duplex = requested_duplex
                        cups_opts_applied = True
                elif requested_duplex in ("simplex", "none", "single", "1-sided", "1-page"):
                    cmd.extend(["-o", "sides=one-sided"])
                    cups_duplex = "simplex"
                    cups_opts_applied = True
                cmd.append(printable_pdf)
                res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=15)
                if res.returncode != 0:
                    raise RuntimeError(f"Lỗi gửi lệnh in CUPS (lp): {res.stderr}")
                return {
                    **base_res,
                    "devmode_applied": cups_opts_applied,
                    "duplex": cups_duplex,
                    "mode": "CUPS_LP",
                    "status": "SENT_TO_PRINTER",
                }
        finally:
            abs_printable = os.path.abspath(printable_pdf)
            for tmp_p in temp_files_to_clean:
                if not tmp_p:
                    continue
                if async_spool and os.path.abspath(tmp_p) == abs_printable:
                    cls._schedule_deferred_temp_cleanup(tmp_p)
                    continue
                if os.path.isfile(tmp_p):
                    try:
                        os.remove(tmp_p)
                    except OSError:
                        pass
