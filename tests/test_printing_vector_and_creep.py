# -*- coding: utf-8 -*-
"""
tests/test_printing_vector_and_creep.py — Test Suite for Industrial Printing Enhancements.
"""

import os
import tempfile
import pytest

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore

from core.printing.print_optimizer import PrintOptimizer
from core.printing.printer_manager import PrinterManager


def create_sample_color_pdf(path: str, pages: int = 8) -> str:
    doc = fitz.open()
    for i in range(pages):
        p = doc.new_page(width=595.28, height=841.89)
        # Vector text with RGB color
        p.insert_text(fitz.Point(100, 100), f"Page {i + 1} Vector Text", fontsize=24, color=(1, 0, 0))
        # Vector rectangle with RGB stroke and fill
        p.draw_rect(fitz.Rect(100, 150, 400, 250), color=(0, 0, 1), fill=(0, 0.8, 0.2))
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    doc.save(path)
    doc.close()
    return path


def test_vector_grayscale_preservation():
    with tempfile.TemporaryDirectory() as tmp:
        src_pdf = os.path.join(tmp, "src_vector.pdf")
        opt_pdf = os.path.join(tmp, "opt_vector.pdf")
        create_sample_color_pdf(src_pdf, pages=2)

        res = PrintOptimizer.optimize_pdf(
            input_pdf_path=src_pdf,
            output_pdf_path=opt_pdf,
            grayscale=True,
            vector_grayscale=True,
        )
        assert res["success"] is True
        assert res["vector_grayscale"] is True
        assert os.path.isfile(opt_pdf)

        # Verify that text is still vector text and was NOT rasterized
        doc = fitz.open(opt_pdf)
        assert len(doc) == 2
        text_p1 = doc[0].get_text()
        assert "Page 1 Vector Text" in text_p1
        # Embedded images should remain 0 because it was kept as vector!
        assert len(doc[0].get_images()) == 0
        doc.close()


def test_booklet_creep_shingling():
    with tempfile.TemporaryDirectory() as tmp:
        src_pdf = os.path.join(tmp, "src_booklet.pdf")
        opt_pdf = os.path.join(tmp, "opt_booklet.pdf")
        create_sample_color_pdf(src_pdf, pages=8)

        res = PrintOptimizer.optimize_pdf(
            input_pdf_path=src_pdf,
            output_pdf_path=opt_pdf,
            booklet=True,
            creep_compensation=True,
            paper_thickness_pt=0.5,
        )
        assert res["success"] is True
        assert res["booklet"] is True
        assert res["creep_compensation"] is True
        assert res["optimized_pages"] == 4  # 8 pages -> 4 landscape sheets (2-up pairs)
        assert os.path.isfile(opt_pdf)


def test_guard_g2_device_capabilities():
    # Test on default or virtual printer
    caps = PrinterManager.get_device_capabilities()
    assert isinstance(caps, dict)
    assert "supported_bins" in caps
    assert "supports_duplex" in caps

    # Safe apply_devmode with invalid tray should not raise exception (Guard G2)
    applied = PrinterManager.apply_devmode(
        printer_name=caps.get("printer") or "Virtual Spooler",
        tray_id=99999,  # Non-existent tray
        duplex="vertical",
    )
    # Should safely return False without exception
    assert applied is False


def test_build_devmode_non_privileged_no_setprinter(monkeypatch):
    import sys
    if sys.platform != "win32":
        pytest.skip("Windows-only DEVMODE test")

    import types
    import core.printing.printer_manager as pm_mod

    fake_dm = types.SimpleNamespace(DefaultSource=0, Duplex=1, Fields=0)
    open_calls = []

    monkeypatch.setattr(
        PrinterManager,
        "get_device_capabilities",
        classmethod(lambda cls, name=None: {"printer": "HP Laser", "supported_bins": (1, 7), "supports_duplex": True, "is_virtual": False}),
    )
    monkeypatch.setattr(
        pm_mod.win32print,
        "OpenPrinter",
        lambda name, defaults=None: (open_calls.append((name, defaults)) or 123),
    )
    monkeypatch.setattr(pm_mod.win32print, "GetPrinter", lambda h, lvl: {"pDevMode": fake_dm})
    monkeypatch.setattr(pm_mod.win32print, "DocumentProperties", lambda *args: 1)
    monkeypatch.setattr(pm_mod.win32print, "ClosePrinter", lambda h: None)

    def forbid_set_printer(*args, **kwargs):
        raise AssertionError("SetPrinter should never be called for per-job DEVMODE")

    monkeypatch.setattr(pm_mod.win32print, "SetPrinter", forbid_set_printer)

    dm = PrinterManager.build_devmode("HP Laser", tray_id=7, duplex="vertical")
    assert dm is fake_dm
    assert dm.DefaultSource == 7
    assert dm.Duplex == pm_mod.win32con.DMDUP_VERTICAL
    assert open_calls == [("HP Laser", None)]
    assert PrinterManager.apply_devmode("HP Laser", tray_id=7, duplex="vertical") is True


def test_vector_grayscale_form_xobjects_and_embedded_images_with_alpha():
    import io
    import re
    from PIL import Image

    with tempfile.TemporaryDirectory() as tmp:
        src_pdf = os.path.join(tmp, "src_rich.pdf")
        opt_pdf = os.path.join(tmp, "opt_rich.pdf")
        doc = fitz.open()
        for idx in range(2):
            p = doc.new_page(width=612, height=792)  # Letter
            p.draw_rect(fitz.Rect(50, 50, 220, 120), color=(1, 0, 0), fill=(0, 0.8, 0.2))
            rgb_buf = io.BytesIO()
            Image.new("RGB", (24, 24), (255, 0, 0)).save(rgb_buf, "PNG")
            p.insert_image(fitz.Rect(60, 150, 120, 210), stream=rgb_buf.getvalue())
            rgba_buf = io.BytesIO()
            Image.new("RGBA", (24, 24), (0, 0, 255, 128)).save(rgba_buf, "PNG")
            p.insert_image(fitz.Rect(140, 150, 200, 210), stream=rgba_buf.getvalue())
            p.insert_text(fitz.Point(60, 260), f"Doc Page {idx + 1}", fontsize=16, color=(0.2, 0.4, 0.9))
        doc.save(src_pdf)
        doc.close()

        res = PrintOptimizer.optimize_pdf(
            input_pdf_path=src_pdf,
            output_pdf_path=opt_pdf,
            grayscale=True,
            vector_grayscale=True,
            n_up=2,
            page_size="letter",
        )
        assert res["success"] is True
        assert res["optimized_pages"] == 1

        out_doc = fitz.open(opt_pdf)
        try:
            p0 = out_doc[0]
            assert abs(p0.rect.width - 792.0) < 1.0
            assert abs(p0.rect.height - 612.0) < 1.0
            # Verify no un-converted RGB rg/RG operators remain in page or nested Form XObject streams
            stream_xrefs = list(p0.get_contents()) + [xo[0] for xo in p0.get_xobjects()]
            nested = set()
            PrintOptimizer._collect_nested_form_xobjects(out_doc, p0.xref, nested)
            stream_xrefs.extend(nested)
            for xref in set(stream_xrefs):
                raw = out_doc.xref_stream(xref)
                if raw:
                    txt = raw.decode("latin1", errors="replace")
                    assert not re.search(r"(?<![\w.\-])\d+(?:\.\d+)?\s+\d+(?:\.\d+)?\s+\d+(?:\.\d+)?\s+(?:rg|RG)\b", txt)

            # Verify embedded images are valid single-channel grayscale and render identically across RGB channels
            imgs = p0.get_images(full=True)
            assert len(imgs) >= 2
            for info in imgs:
                pix = fitz.Pixmap(out_doc, info[0])
                assert (pix.n - pix.alpha) == 1
            rendered = p0.get_pixmap(dpi=72)
            sample_px = rendered.pixel(rendered.width // 4, rendered.height // 4)
            assert sample_px[0] == sample_px[1] == sample_px[2]
        finally:
            out_doc.close()


def test_raster_grayscale_margin_guard_letter_booklet_creep_and_range_clamp():
    import time

    t0 = time.perf_counter()
    clamped = PrintOptimizer.parse_page_ranges("1-100000000", max_pages=3)
    assert clamped == [0, 1, 2]
    assert (time.perf_counter() - t0) < 0.5

    with tempfile.TemporaryDirectory() as tmp:
        src_letter = os.path.join(tmp, "letter.pdf")
        out_mg = os.path.join(tmp, "letter_mg.pdf")
        out_raster = os.path.join(tmp, "letter_raster.pdf")
        out_bkl = os.path.join(tmp, "letter_booklet.pdf")

        doc = fitz.open()
        for i in range(12):
            p = doc.new_page(width=612.0, height=792.0)  # Letter
            p.draw_rect(fitz.Rect(2, 2, 610, 790), color=(0.9, 0.1, 0.1), width=1)
            p.insert_text(fitz.Point(60, 100), f"Letter Page {i + 1}", fontsize=14, color=(0.1, 0.2, 0.8))
        doc.save(src_letter)
        doc.close()

        # scaling=None reaches _apply_margin_guard and preserves original Letter dimensions
        res_mg = PrintOptimizer.optimize_pdf(
            input_pdf_path=src_letter,
            output_pdf_path=out_mg,
            page_size=None,
            scaling=None,
            margin_guard_mm=10.0,
        )
        assert res_mg["scaling"] == "none"
        assert res_mg["page_size"] == "original"
        doc_mg = fitz.open(out_mg)
        assert abs(doc_mg[0].rect.width - 612.0) < 1.0
        assert abs(doc_mg[0].rect.height - 792.0) < 1.0
        xo_box = doc_mg[0].get_xobjects()[0][3]
        assert xo_box[0] >= 10.0 * PrintOptimizer.MM_TO_POINTS - 1.0
        doc_mg.close()

        # Raster grayscale mode renders single-channel grayscale page images
        res_ras = PrintOptimizer.optimize_pdf(
            input_pdf_path=src_letter,
            output_pdf_path=out_raster,
            grayscale=True,
            vector_grayscale=False,
            dpi=120,
            page_range="1-2",
        )
        assert res_ras["vector_grayscale"] is False
        doc_ras = fitz.open(out_raster)
        assert len(doc_ras[0].get_images()) == 1
        img_pix = fitz.Pixmap(doc_ras, doc_ras[0].get_images()[0][0])
        assert (img_pix.n - img_pix.alpha) == 1
        doc_ras.close()

        # Thick booklet with large paper_thickness_pt never overlaps across spine col_w
        res_bkl = PrintOptimizer.optimize_pdf(
            input_pdf_path=src_letter,
            output_pdf_path=out_bkl,
            booklet=True,
            creep_compensation=True,
            paper_thickness_pt=10.0,
            page_size="letter",
        )
        assert res_bkl["booklet"] is True
        doc_bkl = fitz.open(out_bkl)
        sheet_w = 792.0
        col_w = sheet_w / 2.0
        for page in doc_bkl:
            top_xobjects = [xo for xo in page.get_xobjects() if xo[2] == 0]
            assert abs(page.rect.width - sheet_w) < 1.0
            if len(top_xobjects) == 2:
                boxes = sorted([xo[3] for xo in top_xobjects], key=lambda b: b[0])
                assert boxes[0][2] <= col_w + 0.5
                assert boxes[1][0] >= col_w - 0.5
        doc_bkl.close()


def test_printing_gdi_duplex_rotation_devmode_bins_and_spool_fallbacks(monkeypatch, tmp_path):
    import sys
    from types import SimpleNamespace
    import core.printing.printer_manager as pm_mod
    from core.printing.printer_manager import PrinterUnavailableError

    pdf_3p = str(tmp_path / "odd_landscape.pdf")
    doc = fitz.open()
    for i in range(3):
        p = doc.new_page(width=792, height=612)  # Landscape
        p.insert_text(fitz.Point(60, 100), f"Landscape {i + 1}", fontsize=16)
    doc.save(pdf_3p)
    doc.close()

    # 1. Unknown/non-existent physical printer is blocked unless allow_offline=True
    monkeypatch.setattr(
        PrinterManager,
        "get_printer_status",
        classmethod(
            lambda cls, name=None: {
                "printer": str(name or "Missing"),
                "status": "UNKNOWN",
                "message": "Not found",
                "is_virtual": False,
                "port": "",
                "c_jobs": 0,
                "jobs": [],
                "hardware_warning": "Not found",
                "supports_duplex": False,
            }
        ),
    )
    with pytest.raises(PrinterUnavailableError) as exc:
        PrinterManager.print_file(pdf_3p, printer_name="GhostPrinter")
    assert exc.value.status == "UNKNOWN"

    # 2. Windows-specific GDI copies StartDoc split, landscape rotation, and DeviceCapabilities int/None sentinel
    if sys.platform == "win32" and pm_mod.win32print is not None:
        monkeypatch.setattr(pm_mod.win32print, "DeviceCapabilities", lambda *a, **kw: -1)
        caps = PrinterManager.get_device_capabilities("PhysicalLaser")
        assert caps["supported_bins"] == ()
        assert PrinterManager._validate_devmode_options("PhysicalLaser", tray_id=1) is None

        drawn_rects = []
        dc_events = []

        class PortraitDC:
            def GetDeviceCaps(self, idx):
                if idx == pm_mod.win32con.HORZRES:
                    return 2400
                if idx == pm_mod.win32con.VERTRES:
                    return 3200
                return 300

            def StartDoc(self, name):
                dc_events.append(("StartDoc", name))

            def StartPage(self):
                dc_events.append(("StartPage",))

            def GetHandleOutput(self):
                return 101

            def EndPage(self):
                dc_events.append(("EndPage",))

            def EndDoc(self):
                dc_events.append(("EndDoc",))

            def DeleteDC(self):
                dc_events.append(("DeleteDC",))

        monkeypatch.setattr(pm_mod.win32gui, "CreateDC", lambda d, p, dm: 202)
        monkeypatch.setattr(pm_mod.win32ui, "CreateDCFromHandle", lambda h: PortraitDC())
        monkeypatch.setattr(
            pm_mod.ImageWin.Dib,
            "draw",
            lambda self, h, rect: drawn_rects.append((self.size, rect)),
        )
        ok_gdi = PrinterManager._spool_via_gdi(pdf_3p, "PhysicalLaser", copies=2, devmode=object(), grayscale=True)
        assert ok_gdi is True
        assert [e[0] for e in dc_events].count("StartDoc") == 2
        assert [e[0] for e in dc_events].count("EndDoc") == 2
        # Landscape image rotated 90 degrees -> portrait width < height to match portrait DC
        assert all(sz[0] < sz[1] for sz, _rect in drawn_rects)

        # Edge failure falls through cleanly to VIRTUAL_SPOOL_FALLBACK with accurate devmode_applied/duplex
        monkeypatch.setattr(
            PrinterManager,
            "get_printer_status",
            classmethod(
                lambda cls, name=None: {
                    "printer": "ReadyLaser",
                    "status": "READY",
                    "message": "OK",
                    "is_virtual": False,
                    "port": "USB001",
                    "c_jobs": 0,
                    "jobs": [],
                    "hardware_warning": None,
                    "supports_duplex": True,
                }
            ),
        )
        monkeypatch.setattr(PrinterManager, "_spool_via_gdi", classmethod(lambda cls, *a, **kw: False))
        monkeypatch.setattr(pm_mod, "win32api", None)
        monkeypatch.setattr(PrinterManager, "_find_edge_binary", classmethod(lambda cls: "C:/msedge.exe"))
        monkeypatch.setattr(
            pm_mod.subprocess,
            "run",
            lambda *a, **kw: SimpleNamespace(returncode=1, stdout="", stderr="Edge failed"),
        )
        fb = PrinterManager.print_file(
            pdf_3p, printer_name="ReadyLaser", duplex="vertical", optimizer_options={"grayscale": True}
        )
        assert fb["mode"] == "VIRTUAL_SPOOL_FALLBACK"
        assert fb["devmode_applied"] is False
        assert fb["duplex"] == "simplex"

        # ShellExecute async_spool preserves printable_pdf for deferred Timer cleanup while deleting _converted.pdf
        png_path = str(tmp_path / "img.png")
        Image = __import__("PIL.Image", fromlist=["Image"])
        Image.new("RGB", (60, 40), (10, 20, 30)).save(png_path)
        scheduled = []
        monkeypatch.setattr(pm_mod, "win32api", SimpleNamespace(ShellExecute=lambda *a: 42))
        monkeypatch.setattr(PrinterManager, "_schedule_deferred_temp_cleanup", staticmethod(lambda p: scheduled.append(p)))
        sh_res = PrinterManager.print_file(
            png_path, printer_name="ReadyLaser", duplex="vertical", optimizer_options={"grayscale": True}
        )
        assert sh_res["mode"] == "SHELLEXECUTE_PRINTTO"
        assert sh_res["devmode_applied"] is False
        assert sh_res["duplex"] == "simplex"
        assert len(scheduled) == 1
        assert scheduled[0].endswith("_optimized.pdf")
        conv_sibling = scheduled[0].replace("_optimized.pdf", "_converted.pdf")
        assert not os.path.exists(conv_sibling)

    # 3. Non-Windows CUPS status + -o sides mapping
    cups_cmds = []

    def fake_cups_run(cmd, **kw):
        cups_cmds.append(list(cmd))
        if cmd[:2] == ["lpstat", "-p"]:
            return SimpleNamespace(returncode=0, stdout="printer CupsLaser is idle. enabled since now", stderr="")
        if cmd[:2] == ["lpoptions", "-p"]:
            return SimpleNamespace(returncode=0, stdout="Duplex/2-Sided Printing: *None DuplexNoTumble", stderr="")
        return SimpleNamespace(returncode=0, stdout="request id is CupsLaser-1", stderr="")

    monkeypatch.setattr(pm_mod.sys, "platform", "linux")
    monkeypatch.setattr(pm_mod.subprocess, "run", fake_cups_run)
    # Restore real get_printer_status to exercise Linux/CUPS branch cleanly
    monkeypatch.setattr(PrinterManager, "get_printer_status", PrinterManager.__dict__["get_printer_status"])
    st = PrinterManager.get_printer_status("CupsLaser")
    assert st["status"] == "READY"
    assert st["supports_duplex"] is True

    cups_res = PrinterManager.print_file(pdf_3p, printer_name="CupsLaser", duplex="vertical")
    assert cups_res["mode"] == "CUPS_LP"
    assert cups_res["devmode_applied"] is True
    assert cups_res["duplex"] == "vertical"
    lp_cmd = next(c for c in cups_cmds if c[0] == "lp")
    assert "sides=two-sided-long-edge" in lp_cmd


