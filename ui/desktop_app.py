"""
Modern Desktop GUI for Universal Document Studio (PDF <-> DOCX <-> Markdown)
Supports drag-and-drop, full 6-way matrix conversions, page range selection,
CSS/YAML style metadata, and live logs.
"""

from __future__ import annotations
import os
import sys
import threading
import time
from typing import List, Optional

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False

try:
    from core.converter.engine import convert_universal, get_pdf_page_count
except (ImportError, ValueError):
    from core.converter.engine import convert_universal, get_pdf_page_count  # type: ignore


def _enable_windows_dpi_awareness() -> bool:
    """Enable Windows system DPI awareness before Tk initialization to avoid blurry font scaling."""
    if sys.platform != "win32":
        return False
    try:
        import ctypes

        shcore = getattr(ctypes.windll, "shcore", None)
        if shcore is not None and hasattr(shcore, "SetProcessDpiAwareness"):
            shcore.SetProcessDpiAwareness(1)
            return True
        user32 = getattr(ctypes.windll, "user32", None)
        if user32 is not None and hasattr(user32, "SetProcessDPIAware"):
            user32.SetProcessDPIAware()
            return True
    except Exception:
        pass
    return False


class UniversalDocStudioApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Universal Document Studio v5.0 — PDF ↔ DOCX ↔ Markdown")
        self.root.geometry("940x760")
        self.root.minsize(880, 680)

        self.is_converting = False
        self.last_output_path = ""
        self.batch_files: List[str] = []

        self._setup_style()
        self._build_ui()
        self._setup_dnd()

    def _setup_style(self) -> None:
        style = ttk.Style(self.root)
        available_themes = style.theme_names()
        if "vista" in available_themes:
            style.theme_use("vista")
        elif "clam" in available_themes:
            style.theme_use("clam")

        style.configure(".", font=("Segoe UI", 9))
        style.configure("TButton", padding=(10, 5), font=("Segoe UI", 9))
        style.configure("TLabelframe.Label", font=("Segoe UI", 9, "bold"), foreground="#1e293b")
        style.configure("TNotebook.Tab", padding=(12, 6), font=("Segoe UI", 9))

        self.root.configure(bg="#f8fafc")

    def _build_ui(self) -> None:
        # Header banner
        header_frame = tk.Frame(self.root, bg="#0f172a", height=78)
        header_frame.pack(fill=tk.X, side=tk.TOP)
        header_frame.pack_propagate(False)

        btn_web_app = tk.Button(
            master=header_frame,
            text="🚀 Mở Full Web Studio (App Mode)",
            font=("Segoe UI", 9, "bold"),
            fg="#ffffff",
            bg="#2563eb",
            activebackground="#1d4ed8",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2",
            command=self._launch_native_web_app,
        )
        btn_web_app.pack(side=tk.RIGHT, padx=18, pady=18)

        title_label = tk.Label(
            master=header_frame,
            text="🔄 Universal Document Studio (PDF ↔ DOCX ↔ MD ↔ XLSX)",
            font=("Segoe UI", 15, "bold"),
            fg="#f8fafc",
            bg="#0f172a"
        )
        title_label.pack(anchor=tk.W, padx=20, pady=(8, 0))

        sub_label = tk.Label(
            master=header_frame,
            text="Bộ công cụ tin học văn phòng chuẩn xác (Word ↔ Excel ↔ PDF)",
            font=("Segoe UI", 9),
            fg="#94a3b8",
            bg="#0f172a"
        )
        sub_label.pack(anchor=tk.W, padx=22, pady=(2, 0))

        # Main Notebook
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=16, pady=(10, 4))

        self.tab_single = ttk.Frame(self.notebook, padding=12)
        self.tab_pptx = ttk.Frame(self.notebook, padding=12)
        self.tab_batch = ttk.Frame(self.notebook, padding=12)
        self.tab_enterprise = ttk.Frame(self.notebook, padding=12)

        self.notebook.add(self.tab_single, text="  Chuyển đổi File đơn lẻ  ")
        # self.notebook.add(self.tab_pptx, text="  Tạo Slide Thuyết Trình (Word ➔ PPTX)  ")
        self.notebook.add(self.tab_batch, text="  Chuyển đổi Hàng loạt (Batch)  ")
        self.notebook.add(self.tab_enterprise, text="  🛡️ Bảo Mật CDR, Excel-to-Brief & PDF/A  ")

        self._build_single_tab()
        self._build_pptx_tab()
        self._build_batch_tab()
        self._build_enterprise_tab()
        self._build_bottom_panel()

    def _build_single_tab(self) -> None:
        # Source File Section
        file_box = ttk.LabelFrame(self.tab_single, text=" Tệp Nguồn đầu vào (PDF / DOCX / MD / XLSX / XLS) ", padding=10)
        file_box.pack(fill=tk.X, pady=(0, 10))

        f_row = ttk.Frame(file_box)
        f_row.pack(fill=tk.X)

        self.single_src_var = tk.StringVar()
        self.single_src_entry = ttk.Entry(f_row, textvariable=self.single_src_var, font=("Segoe UI", 9))
        self.single_src_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        btn_browse_src = ttk.Button(f_row, text="Chọn Tệp...", command=self._browse_single_src)
        btn_browse_src.pack(side=tk.RIGHT)

        dnd_text = "💡 Kéo & thả file (.pdf, .docx, .md, .xlsx, .xls) trực tiếp vào ô trên hoặc bấm 'Chọn Tệp...'" if HAS_DND else "💡 Bấm 'Chọn Tệp...' để duyệt tệp"
        lbl_hint = tk.Label(master=file_box, text=dnd_text, font=("Segoe UI", 9), fg="#64748b", bg=self.root["bg"])
        lbl_hint.pack(anchor=tk.W, pady=(4, 0))

        # Target Format & Output Path Section
        target_box = ttk.LabelFrame(self.tab_single, text=" Tùy chọn Định dạng & Tệp đầu ra ", padding=10)
        target_box.pack(fill=tk.X, pady=(0, 10))

        fmt_row = ttk.Frame(target_box)
        fmt_row.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(fmt_row, text="Định dạng đích cần chuyển sang:").pack(side=tk.LEFT, padx=(0, 10))
        self.target_fmt_var = tk.StringVar(value=".docx")
        self.combo_target_fmt = ttk.Combobox(
            fmt_row,
            textvariable=self.target_fmt_var,
            values=[
                "Word Document (.docx)",
                "Markdown Document (.md - kèm CSS Meta)",
                "PDF Document (.pdf)",
                "PowerPoint Presentation (.pptx - Tự động tạo slide từ Word)",
                "Excel Spreadsheet (.xlsx - Bảng tính / Nâng cấp .xls)"
            ],
            state="readonly",
            width=52
        )
        self.combo_target_fmt.pack(side=tk.LEFT)
        self.combo_target_fmt.current(0)
        self.combo_target_fmt.bind("<<ComboboxSelected>>", self._on_target_fmt_changed)

        out_row = ttk.Frame(target_box)
        out_row.pack(fill=tk.X)

        self.single_out_var = tk.StringVar()
        self.single_out_entry = ttk.Entry(out_row, textvariable=self.single_out_var, font=("Segoe UI", 9))
        self.single_out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        btn_browse_out = ttk.Button(out_row, text="Đổi nơi lưu...", command=self._browse_single_out)
        btn_browse_out.pack(side=tk.RIGHT)

        # Advanced Settings
        cfg_box = ttk.LabelFrame(self.tab_single, text=" Tùy chọn bổ trợ & Bố cục ", padding=10)
        cfg_box.pack(fill=tk.X, pady=(0, 10))

        e_row = ttk.Frame(cfg_box)
        e_row.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(e_row, text="Chế độ xử lý:").pack(side=tk.LEFT, padx=(0, 8))
        lbl_badge = tk.Label(
            master=e_row,
            text=" v5.0.0 — Chuẩn A4 & Khóa Phông OpenXML 4 Kênh ",
            bg="#ecfdf5",
            fg="#047857",
            font=("Segoe UI", 9, "bold"),
            relief="groove",
            bd=1,
            padx=6,
            pady=2
        )
        lbl_badge.pack(side=tk.LEFT)

        p_row = ttk.Frame(cfg_box)
        p_row.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(p_row, text="Khoảng trang (nếu tệp nguồn là PDF):").pack(side=tk.LEFT, padx=(0, 8))
        self.page_range_var = tk.StringVar(value="Tất cả")
        self.entry_pages = ttk.Entry(p_row, textvariable=self.page_range_var, width=18, font=("Segoe UI", 9))
        self.entry_pages.pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(p_row, text="(VD: 'Tất cả' hoặc '1-5, 8, 11-15')", font=("Segoe UI", 8), foreground="#64748b").pack(side=tk.LEFT)

        chk_row = ttk.Frame(cfg_box)
        chk_row.pack(fill=tk.X, pady=(4, 0))

        self.auto_open_doc_var = tk.BooleanVar(value=True)
        chk_open_doc = ttk.Checkbutton(chk_row, text="Tự động mở file kết quả sau khi hoàn tất", variable=self.auto_open_doc_var)
        chk_open_doc.pack(side=tk.LEFT, padx=(0, 16))

        self.auto_open_folder_var = tk.BooleanVar(value=False)
        chk_open_folder = ttk.Checkbutton(chk_row, text="Mở thư mục chứa kết quả", variable=self.auto_open_folder_var)
        chk_open_folder.pack(side=tk.LEFT)

    def _build_pptx_tab(self) -> None:
        # Word Input Section
        file_box = ttk.LabelFrame(self.tab_pptx, text=" Tệp Tài Liệu Word Nguồn (.docx) ", padding=10)
        file_box.pack(fill=tk.X, pady=(0, 10))

        f_row = ttk.Frame(file_box)
        f_row.pack(fill=tk.X)

        self.pptx_src_var = tk.StringVar()
        self.pptx_src_entry = ttk.Entry(f_row, textvariable=self.pptx_src_var, font=("Segoe UI", 9))
        self.pptx_src_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        btn_browse_src = ttk.Button(f_row, text="Chọn Tệp Word...", command=self._browse_pptx_src)
        btn_browse_src.pack(side=tk.RIGHT)

        dnd_text = "💡 Kéo & thả file Word (.docx) trực tiếp vào ô trên hoặc bấm 'Chọn Tệp Word...'" if HAS_DND else "💡 Bấm 'Chọn Tệp Word...' để duyệt tệp"
        lbl_hint = tk.Label(master=file_box, text=dnd_text, font=("Segoe UI", 9), fg="#64748b", bg=self.root["bg"])
        lbl_hint.pack(anchor=tk.W, pady=(4, 0))

        # Presentation Settings Section
        cfg_box = ttk.LabelFrame(self.tab_pptx, text=" Cấu Hình Slide Thuyết Trình (16:9 Widescreen) ", padding=10)
        cfg_box.pack(fill=tk.X, pady=(0, 10))

        # Theme row
        t_row = ttk.Frame(cfg_box)
        t_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(t_row, text="Chủ đề thiết kế (Theme):").pack(side=tk.LEFT, padx=(0, 10))

        self.pptx_theme_var = tk.StringVar(value="thesis_blue")
        self.combo_pptx_theme = ttk.Combobox(
            t_row,
            textvariable=self.pptx_theme_var,
            values=[
                "thesis_blue (Banner Hoàng Gia Tahoma - Chuẩn Luận Văn / Báo Cáo)",
                "corporate_blue (Calibri Xanh Doanh Nghiệp)",
                "modern_dark (Slate-900 Cyan Neon Đậm Chất Công Nghệ)",
                "academic_light (Times New Roman Viện Hàn Lâm)"
            ],
            state="readonly",
            width=55
        )
        self.combo_pptx_theme.pack(side=tk.LEFT)
        self.combo_pptx_theme.current(0)

        # Template row (Optional)
        tpl_row = ttk.Frame(cfg_box)
        tpl_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(tpl_row, text="Mẫu Master Slide (.pptx/.potx - tùy chọn):").pack(side=tk.LEFT, padx=(0, 10))
        self.pptx_template_var = tk.StringVar()
        self.pptx_template_entry = ttk.Entry(tpl_row, textvariable=self.pptx_template_var, font=("Segoe UI", 9))
        self.pptx_template_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        btn_browse_tpl = ttk.Button(tpl_row, text="Chọn Mẫu...", command=self._browse_pptx_template)
        btn_browse_tpl.pack(side=tk.RIGHT)

        # Output Path Section
        out_box = ttk.LabelFrame(self.tab_pptx, text=" Tệp PowerPoint Đầu Ra (.pptx) ", padding=10)
        out_box.pack(fill=tk.X, pady=(0, 10))

        out_row = ttk.Frame(out_box)
        out_row.pack(fill=tk.X, pady=(0, 6))
        self.pptx_out_var = tk.StringVar()
        self.pptx_out_entry = ttk.Entry(out_row, textvariable=self.pptx_out_var, font=("Segoe UI", 9))
        self.pptx_out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        btn_browse_out = ttk.Button(out_row, text="Đổi nơi lưu...", command=self._browse_pptx_out)
        btn_browse_out.pack(side=tk.RIGHT)

        chk_row = ttk.Frame(out_box)
        chk_row.pack(fill=tk.X, pady=(4, 0))
        self.pptx_export_spec_var = tk.BooleanVar(value=True)
        chk_spec = ttk.Checkbutton(chk_row, text="Xuất tệp slide_spec.json trung gian để chỉnh sửa nếu cần", variable=self.pptx_export_spec_var)
        chk_spec.pack(side=tk.LEFT, padx=(0, 16))

        self.pptx_auto_open_var = tk.BooleanVar(value=True)
        chk_open = ttk.Checkbutton(chk_row, text="Tự động mở file PowerPoint (.pptx) khi tạo xong", variable=self.pptx_auto_open_var)
        chk_open.pack(side=tk.LEFT)

    def _build_batch_tab(self) -> None:
        batch_top = ttk.Frame(self.tab_batch)
        batch_top.pack(fill=tk.X, pady=(0, 8))

        btn_add_files = ttk.Button(batch_top, text="Thêm Tệp (.pdf / .docx / .md)...", command=self._batch_add_files)
        btn_add_files.pack(side=tk.LEFT, padx=(0, 8))

        btn_add_folder = ttk.Button(batch_top, text="Quét cả thư mục...", command=self._batch_add_folder)
        btn_add_folder.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(batch_top, text="Chuyển tất cả sang:").pack(side=tk.LEFT, padx=(16, 6))
        self.batch_target_fmt_var = tk.StringVar(value=".docx")
        combo_batch_fmt = ttk.Combobox(
            batch_top,
            textvariable=self.batch_target_fmt_var,
            values=[".docx", ".md", ".pdf"],
            state="readonly",
            width=8
        )
        combo_batch_fmt.pack(side=tk.LEFT)
        combo_batch_fmt.current(0)

        btn_clear = ttk.Button(batch_top, text="Xóa danh sách", command=self._batch_clear)
        btn_clear.pack(side=tk.RIGHT)

        # Listbox
        list_frame = ttk.Frame(self.tab_batch)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        self.batch_listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            font=("Consolas", 9),
            bg="#ffffff",
            relief=tk.SOLID,
            borderwidth=1
        )
        sb = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.batch_listbox.yview)
        self.batch_listbox.configure(yscrollcommand=sb.set)

        self.batch_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.lbl_batch_count = ttk.Label(self.tab_batch, text="Tổng số file: 0")
        self.lbl_batch_count.pack(anchor=tk.W)

    def _build_bottom_panel(self) -> None:
        bottom_frame = ttk.Frame(self.root, padding=(16, 0, 16, 10))
        bottom_frame.pack(fill=tk.BOTH, expand=True, side=tk.BOTTOM)

        btn_row = ttk.Frame(bottom_frame)
        btn_row.pack(fill=tk.X, pady=(0, 8))

        self.btn_convert = tk.Button(
            master=btn_row,
            text="🚀 BẮT ĐẦU CHUYỂN ĐỔI",
            command=self._start_conversion,
            bg="#2563eb",
            fg="#ffffff",
            activebackground="#1d4ed8",
            activeforeground="#ffffff",
            font=("Segoe UI", 10, "bold"),
            relief=tk.FLAT,
            padx=16,
            pady=8,
            cursor="hand2"
        )
        self.btn_convert.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_open_file = ttk.Button(btn_row, text="Mở File Kết Quả", command=self._open_last_file, state=tk.DISABLED)
        self.btn_open_file.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_open_dir = ttk.Button(btn_row, text="Mở Thư Mục Chứa", command=self._open_last_dir, state=tk.DISABLED)
        self.btn_open_dir.pack(side=tk.LEFT)

        self.btn_diagram_editor = tk.Button(
            master=btn_row,
            text="📐 Canvas Diagram Editor",
            command=self._open_diagram_editor,
            bg="#0f172a",
            fg="#f8fafc",
            activebackground="#1e293b",
            activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2"
        )
        # self.btn_diagram_editor.pack(side=tk.RIGHT)

        prog_row = ttk.Frame(bottom_frame)
        prog_row.pack(fill=tk.X, pady=(0, 4))

        self.progress_bar = ttk.Progressbar(prog_row, orient=tk.HORIZONTAL, mode="determinate")
        self.progress_bar.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        self.lbl_percent = ttk.Label(prog_row, text="0%", width=5, anchor=tk.E, font=("Segoe UI", 9, "bold"))
        self.lbl_percent.pack(side=tk.RIGHT)

        self.lbl_status = ttk.Label(bottom_frame, text="Sẵn sàng", font=("Segoe UI", 9), foreground="#475569")
        self.lbl_status.pack(anchor=tk.W, pady=(0, 6))

        # Log box
        log_box = ttk.LabelFrame(bottom_frame, text=" Nhật ký hoạt động ", padding=6)
        log_box.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(
            log_box,
            height=6,
            font=("Consolas", 9),
            bg="#0f172a",
            fg="#e2e8f0",
            relief=tk.FLAT,
            state=tk.NORMAL
        )
        log_sb = ttk.Scrollbar(log_box, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_sb.set)

        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        log_sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.log("Khởi động Universal Document Studio thành công. Hỗ trợ đầy đủ PDF ↔ DOCX ↔ Markdown.")

    def _setup_dnd(self) -> None:
        if not HAS_DND:
            return
        try:
            register_fn = getattr(self.root, "drop_target_register", None)
            bind_fn = getattr(self.root, "dnd_bind", None)
            if callable(register_fn):
                register_fn(DND_FILES)
            if callable(bind_fn):
                bind_fn("<<Drop>>", self._handle_drop)
        except Exception as err:
            self.log(f"[WARN] DND Warning: {err}")

    @staticmethod
    def _parse_dropped_paths(raw_data: str, tcl_splitlist=None) -> List[str]:
        """Parse TkDND dropped path payload safely without breaking paths containing spaces."""
        text = (raw_data or "").strip()
        if not text:
            return []
        valid_exts = (".pdf", ".docx", ".md", ".xlsx", ".xlsm", ".xls")
        candidates: List[str] = []
        if callable(tcl_splitlist):
            try:
                candidates = [str(item).strip() for item in tcl_splitlist(text) if str(item).strip()]
            except Exception:
                candidates = []
        if not candidates:
            if text.startswith("{") and text.endswith("}"):
                text = text[1:-1]
            candidates = [text] if text.lower().endswith(valid_exts) else text.split()
        return [os.path.normpath(p) for p in candidates if p.lower().endswith(valid_exts)]

    def _handle_drop(self, event) -> None:
        files = self._parse_dropped_paths(
            getattr(event, "data", ""),
            tcl_splitlist=getattr(self.root.tk, "splitlist", None),
        )
        if not files:
            return

        current_tab = self.notebook.index(self.notebook.select())
        if current_tab == 0:
            self.set_single_file(files[0])
        elif current_tab == 1:
            if files[0].lower().endswith(".docx"):
                self.set_pptx_file(files[0])
            else:
                self.log(f"[CẢNH BÁO] Tab Tạo Slide yêu cầu file Word (.docx), nhận được: {os.path.basename(files[0])}")
        elif current_tab == 3:
            self.ent_src_var.set(files[0])
            self.log(f"[PURE OFFICE] Đã nạp tệp mục tiêu: {os.path.basename(files[0])}")
        else:
            for f in files:
                if f not in self.batch_files and os.path.isfile(f):
                    self.batch_files.append(f)
                    self.batch_listbox.insert(tk.END, f)
            self.lbl_batch_count.config(text=f"Tổng số file: {len(self.batch_files)}")
            self.log(f"[INFO] Đã thêm {len(files)} file qua kéo thả.")

    def set_single_file(self, file_path: str) -> None:
        self.single_src_var.set(file_path)
        src_ext = os.path.splitext(file_path)[1].lower()

        # Suggest default target format based on input
        if src_ext == ".pdf":
            self.combo_target_fmt.current(0)  # Word (.docx)
            self.entry_pages.config(state=tk.NORMAL)
            p_count = get_pdf_page_count(file_path)
            self.log(f"[FILE] Đã chọn PDF: {os.path.basename(file_path)} ({p_count} trang)")
        elif src_ext == ".docx":
            self.combo_target_fmt.current(1)  # Markdown (.md)
            self.entry_pages.config(state=tk.DISABLED)
            self.log(f"[FILE] Đã chọn Word DOCX: {os.path.basename(file_path)}")
            # Also auto-populate pptx tab
            self.set_pptx_file(file_path)
        elif src_ext == ".md":
            self.combo_target_fmt.current(0)  # Word (.docx)
            self.entry_pages.config(state=tk.DISABLED)
            self.log(f"[FILE] Đã chọn Markdown: {os.path.basename(file_path)}")
        elif src_ext == ".xls":
            self.combo_target_fmt.current(4)  # Excel (.xlsx)
            self.entry_pages.config(state=tk.DISABLED)
            self.log(f"[FILE] Đã chọn Excel Legacy (.xls): {os.path.basename(file_path)}")
        elif src_ext in (".xlsx", ".xlsm"):
            self.combo_target_fmt.current(2)  # PDF (.pdf)
            self.entry_pages.config(state=tk.DISABLED)
            self.log(f"[FILE] Đã chọn Excel: {os.path.basename(file_path)}")

        self._update_output_path()

    def set_pptx_file(self, file_path: str) -> None:
        self.pptx_src_var.set(file_path)
        base = os.path.splitext(file_path)[0]
        self.pptx_out_var.set(f"{base}_presentation.pptx")
        self.log(f"[WORD ➔ PPTX] Đã nạp file Word: {os.path.basename(file_path)}")

    def _browse_pptx_src(self) -> None:
        selected = filedialog.askopenfilename(
            title="Chọn tệp Word (.docx) để tạo slide",
            filetypes=[("Word Documents (*.docx)", "*.docx"), ("All Files (*.*)", "*.*")]
        )
        if selected:
            self.set_pptx_file(os.path.normpath(selected))

    def _browse_pptx_template(self) -> None:
        selected = filedialog.askopenfilename(
            title="Chọn tệp mẫu PowerPoint Master (.pptx / .potx)",
            filetypes=[("PowerPoint Templates (*.pptx;*.potx)", "*.pptx;*.potx"), ("All Files (*.*)", "*.*")]
        )
        if selected:
            self.pptx_template_var.set(os.path.normpath(selected))

    def _browse_pptx_out(self) -> None:
        selected = filedialog.asksaveasfilename(
            title="Chọn nơi lưu file PowerPoint",
            defaultextension=".pptx",
            filetypes=[("PowerPoint Presentation (*.pptx)", "*.pptx")]
        )
        if selected:
            self.pptx_out_var.set(os.path.normpath(selected))

    def _get_selected_target_ext(self) -> str:
        val = self.combo_target_fmt.get().lower()
        if "powerpoint" in val or ".pptx" in val:
            return ".pptx"
        elif "excel" in val or ".xlsx" in val:
            return ".xlsx"
        elif "word" in val or ".docx" in val:
            return ".docx"
        elif "markdown" in val or ".md" in val:
            return ".md"
        elif "pdf" in val or ".pdf" in val:
            return ".pdf"
        return ".docx"

    def _on_target_fmt_changed(self, event=None) -> None:
        self._update_output_path()

    def _update_output_path(self) -> None:
        src = self.single_src_var.get().strip()
        if not src:
            return
        base = os.path.splitext(src)[0]
        ext = self._get_selected_target_ext()
        self.single_out_var.set(f"{base}{ext}")

    def _browse_single_src(self) -> None:
        selected = filedialog.askopenfilename(
            title="Chọn tệp nguồn cần chuyển đổi",
            filetypes=[
                ("Supported Office Documents", "*.pdf;*.docx;*.md;*.xlsx;*.xlsm;*.xls"),
                ("PDF Documents (*.pdf)", "*.pdf"),
                ("Word Documents (*.docx)", "*.docx"),
                ("Excel Spreadsheets (*.xlsx, *.xls)", "*.xlsx;*.xlsm;*.xls"),
                ("Markdown Documents (*.md)", "*.md"),
                ("All Files (*.*)", "*.*")
            ]
        )
        if selected:
            self.set_single_file(os.path.normpath(selected))

    def _browse_single_out(self) -> None:
        ext = self._get_selected_target_ext()
        ext_label = ext.lstrip(".").upper()
        selected = filedialog.asksaveasfilename(
            title=f"Chọn nơi lưu file {ext_label}",
            defaultextension=ext,
            filetypes=[(f"{ext_label} Document", f"*{ext}")]
        )
        if selected:
            self.single_out_var.set(os.path.normpath(selected))

    def _batch_add_files(self) -> None:
        selected = filedialog.askopenfilenames(
            title="Chọn một hoặc nhiều tệp",
            filetypes=[("Documents (*.pdf, *.docx, *.md)", "*.pdf;*.docx;*.md")]
        )
        for f in selected:
            norm = os.path.normpath(f)
            if norm not in self.batch_files:
                self.batch_files.append(norm)
                self.batch_listbox.insert(tk.END, norm)
        self.lbl_batch_count.config(text=f"Tổng số file: {len(self.batch_files)}")

    def _batch_add_folder(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục chứa tài liệu")
        if not folder:
            return
        count = 0
        valid_exts = (".pdf", ".docx", ".md")
        for root_dir, _, files in os.walk(folder):
            for file in files:
                if file.lower().endswith(valid_exts):
                    full_path = os.path.normpath(os.path.join(root_dir, file))
                    if full_path not in self.batch_files:
                        self.batch_files.append(full_path)
                        self.batch_listbox.insert(tk.END, full_path)
                        count += 1
        self.lbl_batch_count.config(text=f"Tổng số file: {len(self.batch_files)}")
        self.log(f"[BATCH] Đã quét thư mục, thêm {count} file.")

    def _batch_clear(self) -> None:
        self.batch_files.clear()
        self.batch_listbox.delete(0, tk.END)
        self.lbl_batch_count.config(text="Tổng số file: 0")

    def log(self, message: str) -> None:
        timestamp = time.strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.see(tk.END)

    def _start_conversion(self) -> None:
        if self.is_converting:
            return

        selected_tab = str(self.notebook.select())
        if selected_tab == str(self.tab_single):
            src_path = self.single_src_var.get().strip()
            if not src_path or not os.path.isfile(src_path):
                messagebox.showerror("Lỗi", "Vui lòng chọn một tệp nguồn hợp lệ trước khi chuyển đổi.")
                return

            out_path = self.single_out_var.get().strip()
            target_ext = self._get_selected_target_ext()
            page_range = self.page_range_var.get().strip()

            self._set_converting_state(True)
            threading.Thread(
                target=self._run_single_thread,
                args=(src_path, out_path, target_ext, page_range),
                daemon=True
            ).start()
        elif selected_tab == str(self.tab_pptx):
            self._start_pptx_synthesis()
        elif selected_tab == str(self.tab_batch):
            if not self.batch_files:
                messagebox.showerror("Lỗi", "Danh sách batch đang trống. Vui lòng thêm ít nhất một tệp.")
                return

            target_ext = self.batch_target_fmt_var.get().strip()
            self._set_converting_state(True)
            threading.Thread(
                target=self._run_batch_thread,
                args=(list(self.batch_files), target_ext),
                daemon=True
            ).start()
        else:
            messagebox.showinfo(
                "Tác Vụ Pure Office",
                "Vui lòng chọn tệp mục tiêu và bấm nút chức năng tương ứng ngay trong tab, hoặc mở Web Studio đầy đủ.",
            )

    def _start_pptx_synthesis(self) -> None:
        src_path = self.pptx_src_var.get().strip()
        if not src_path or not os.path.isfile(src_path):
            messagebox.showerror("Lỗi", "Vui lòng chọn một tệp Word (.docx) hợp lệ.")
            return

        out_path = self.pptx_out_var.get().strip()
        theme_val = self.pptx_theme_var.get()
        theme_code = "thesis_blue"
        if "corporate_blue" in theme_val:
            theme_code = "corporate_blue"
        elif "modern_dark" in theme_val:
            theme_code = "modern_dark"
        elif "academic_light" in theme_val:
            theme_code = "academic_light"

        tpl_path = self.pptx_template_var.get().strip() or None
        spec_out = None
        if self.pptx_export_spec_var.get():
            base = os.path.splitext(out_path or src_path)[0]
            spec_out = f"{base}_slide_spec.json"

        self._set_converting_state(True)
        threading.Thread(
            target=self._run_pptx_thread,
            args=(src_path, out_path, spec_out, theme_code, tpl_path),
            daemon=True
        ).start()

    def _run_pptx_thread(self, src: str, out: str, spec_out: Optional[str], theme: str, tpl: Optional[str]) -> None:
        try:
            try:
                from core.pptx.docx_to_pptx import convert_docx_to_pptx
            except (ImportError, ValueError):
                from core.pptx.docx_to_pptx import convert_docx_to_pptx

            self._update_progress(20.0, "Đang trích xuất cấu trúc văn bản & ảnh từ file Word...")
            time.sleep(0.1)

            self._update_progress(50.0, f"Đang tổng hợp kịch bản slide theo theme '{theme}'...")
            final_pptx, final_spec = convert_docx_to_pptx(
                docx_path=src,
                output_pptx=out,
                spec_out=spec_out,
                theme=theme,
                template_path=tpl
            )

            def on_complete():
                self._set_converting_state(False)
                self.last_output_path = final_pptx
                self._update_progress(100.0, f"Hoàn tất tạo slide: {os.path.basename(final_pptx)}")
                self.log(f"[THÀNH CÔNG] Đã tạo bài thuyết trình PowerPoint: {final_pptx}")
                if final_spec:
                    self.log(f"[SPEC JSON] Đã lưu kịch bản slide: {final_spec}")
                if self.pptx_auto_open_var.get():
                    self._open_last_file()

            self.root.after(0, on_complete)
        except Exception as exc:
            def on_error():
                self._set_converting_state(False)
                self.lbl_status.config(text="Tạo slide thất bại")
                self.log(f"[LỖI TẠO SLIDE] {exc}")
                messagebox.showerror("Thất bại", f"Lỗi trong quá trình tạo slide PowerPoint:\n\n{exc}")

            self.root.after(0, on_error)

    def _set_converting_state(self, converting: bool) -> None:
        self.is_converting = converting
        if converting:
            self.btn_convert.config(text="⏳ ĐANG CHUYỂN ĐỔI...", state=tk.DISABLED, bg="#64748b")
            self.btn_open_file.config(state=tk.DISABLED)
            self.btn_open_dir.config(state=tk.DISABLED)
            self.progress_bar["value"] = 0
            self.lbl_percent.config(text="0%")
        else:
            self.btn_convert.config(text="🚀 BẮT ĐẦU CHUYỂN ĐỔI", state=tk.NORMAL, bg="#2563eb")
            if self.last_output_path and os.path.isfile(self.last_output_path):
                self.btn_open_file.config(state=tk.NORMAL)
                self.btn_open_dir.config(state=tk.NORMAL)

    def _update_progress(self, percent: float, status_msg: str) -> None:
        self.root.after(0, lambda: self._apply_progress(percent, status_msg))

    def _apply_progress(self, percent: float, status_msg: str) -> None:
        self.progress_bar["value"] = percent
        self.lbl_percent.config(text=f"{int(percent)}%")
        self.lbl_status.config(text=status_msg)
        self.log(status_msg)

    def _run_single_thread(self, src: str, out: str, target_ext: str, page_range: str) -> None:
        engine_code = "pdf2docx"

        success, result, elapsed = convert_universal(
            source_path=src,
            target_path=out,
            target_ext=target_ext,
            page_range=page_range,
            engine=engine_code,
            progress_callback=self._update_progress
        )

        def on_complete():
            self._set_converting_state(False)
            if success:
                self.last_output_path = result
                self.lbl_status.config(text=f"Hoàn thành ({elapsed:.2f}s): {os.path.basename(result)}")
                self.log(f"[THÀNH CÔNG] Đã tạo file: {result} ({elapsed:.2f}s)")
                if self.auto_open_doc_var.get():
                    self._open_last_file()
                if self.auto_open_folder_var.get():
                    self._open_last_dir()
            else:
                self.lbl_status.config(text="Chuyển đổi thất bại")
                self.log(f"[LỖI] {result}")
                messagebox.showerror("Thất bại", f"Lỗi trong quá trình chuyển đổi:\n\n{result}")

        self.root.after(0, on_complete)

    def _run_batch_thread(self, files: List[str], target_ext: str) -> None:
        total = len(files)
        success_count = 0
        self.log(f"[BATCH] Bắt đầu chuyển đổi hàng loạt {total} file sang {target_ext.upper()}...")

        for idx, src in enumerate(files, 1):
            base_percent = ((idx - 1) / total) * 100
            file_name = os.path.basename(src)
            self._update_progress(base_percent, f"Đang xử lý ({idx}/{total}): {file_name}")

            base_no_ext = os.path.splitext(src)[0]
            out_file = f"{base_no_ext}{target_ext}"

            ok, res, elapsed = convert_universal(
                source_path=src,
                target_path=out_file,
                target_ext=target_ext
            )
            if ok:
                success_count += 1
                self.last_output_path = res
                self.log(f"[BATCH {idx}/{total}] Xong {file_name} ({elapsed:.2f}s)")
            else:
                self.log(f"[BATCH {idx}/{total} LỖI] {file_name}: {res}")

        def on_batch_done():
            self._set_converting_state(False)
            self.progress_bar["value"] = 100
            self.lbl_percent.config(text="100%")
            msg = f"Hoàn tất chuyển đổi hàng loạt: {success_count}/{total} file thành công."
            self.lbl_status.config(text=msg)
            self.log(f"[BATCH HOÀN TẤT] {msg}")
            messagebox.showinfo("Hoàn tất Batch", msg)

        self.root.after(0, on_batch_done)

    def _open_last_file(self) -> None:
        if self.last_output_path and os.path.isfile(self.last_output_path):
            try:
                os.startfile(self.last_output_path)
            except Exception as err:
                self.log(f"[LỖI] Không thể mở file: {err}")

    def _open_last_dir(self) -> None:
        if self.last_output_path:
            folder = os.path.dirname(os.path.abspath(self.last_output_path))
            if os.path.isdir(folder):
                try:
                    os.startfile(folder)
                except Exception as err:
                    self.log(f"[LỖI] Không thể mở thư mục: {err}")

    def _open_diagram_editor(self) -> None:
        """Launch the Precision Diagram Canvas Editor in a child window."""
        try:
            try:
                from core.diagrams.editor import DiagramEditorApp
            except (ImportError, ValueError):
                from diagram_editor import DiagramEditorApp  # type: ignore

            spec_path = filedialog.askopenfilename(
                parent=self.root,
                title="Chọn tệp JSON Spec Diagram để chỉnh sửa (hoặc Huỷ để tạo sơ đồ trống)",
                filetypes=[("JSON Spec Diagram", "*.json"), ("All Files", "*.*")]
            )
            DiagramEditorApp(master=self.root, spec_path=spec_path or None)
        except Exception as err:
            messagebox.showerror("Lỗi khởi động Editor", f"Không thể mở Diagram Canvas Editor:\n{err}")

    def _launch_native_web_app(self) -> None:
        """Launches the Native App Mode Web Studio in a background thread."""
        from .webview_launcher import launch_native_web_studio

        self.log("[WEB STUDIO] Đang khởi động Native App Mode (Edge/Chrome --app)...")
        threading.Thread(target=launch_native_web_studio, daemon=True).start()

    def _build_enterprise_tab(self) -> None:
        """Builds the Pure Office & Enterprise Quick Actions Tab (CDR, Word NĐ30, Excel AST/Brief, PDF/A, Print)."""
        box = ttk.LabelFrame(
            self.tab_enterprise,
            text=" Tác Vụ Văn Phòng Pure Office & Doanh Nghiệp Nhanh ",
            padding=12,
        )
        box.pack(fill=tk.BOTH, expand=True)

        row1 = ttk.Frame(box)
        row1.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(row1, text="Tệp mục tiêu:").pack(side=tk.LEFT, padx=(0, 8))
        self.ent_src_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.ent_src_var, font=("Segoe UI", 9)).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        ttk.Button(
            row1,
            text="Chọn Tệp...",
            command=lambda: self.ent_src_var.set(
                filedialog.askopenfilename(
                    title="Chọn tài liệu cần xử lý",
                    filetypes=[
                        ("Office & PDF Files", "*.pdf;*.docx;*.xlsx;*.xlsm;*.xls"),
                        ("All Files (*.*)", "*.*"),
                    ],
                )
                or self.ent_src_var.get()
            ),
        ).pack(side=tk.RIGHT)

        opt_row = ttk.Frame(box)
        opt_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(opt_row, text="Preset Word:").pack(side=tk.LEFT, padx=(0, 6))
        self.ent_word_preset_var = tk.StringVar(value="nd30")
        ttk.Combobox(
            opt_row,
            textvariable=self.ent_word_preset_var,
            values=["nd30", "modern_tech", "corporate_report", "executive_classic", "academic_thesis"],
            state="readonly",
            width=18,
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(opt_row, text="Excel Brief:").pack(side=tk.LEFT, padx=(0, 6))
        self.ent_brief_fmt_var = tk.StringVar(value="docx")
        ttk.Combobox(
            opt_row,
            textvariable=self.ent_brief_fmt_var,
            values=["docx", "pdf", "md"],
            state="readonly",
            width=7,
        ).pack(side=tk.LEFT, padx=(0, 8))

        self.ent_brief_theme_var = tk.StringVar(value="modern_tech")
        ttk.Combobox(
            opt_row,
            textvariable=self.ent_brief_theme_var,
            values=["modern_tech", "nghidinh30", "executive_classic"],
            state="readonly",
            width=17,
        ).pack(side=tk.LEFT)

        btn_grid = ttk.Frame(box)
        btn_grid.pack(fill=tk.X, pady=(4, 4))
        for col in range(3):
            btn_grid.columnconfigure(col, weight=1, uniform="ent_btn")

        ttk.Button(
            btn_grid,
            text="🛡️ Deep CDR & Che Mờ PII",
            command=self._run_quick_cdr_pii,
        ).grid(row=0, column=0, sticky="ew", padx=4, pady=4)

        ttk.Button(
            btn_grid,
            text="📊 Excel ➔ Brief (Word/PDF)",
            command=self._run_quick_excel_brief,
        ).grid(row=0, column=1, sticky="ew", padx=4, pady=4)

        ttk.Button(
            btn_grid,
            text="🔏 Ký Số PAdES & PDF/A-2b",
            command=self._run_quick_pdfa_sign,
        ).grid(row=0, column=2, sticky="ew", padx=4, pady=4)

        ttk.Button(
            btn_grid,
            text="📝 Chuẩn hóa Word (Preset)",
            command=self._run_quick_word_polish,
        ).grid(row=1, column=0, sticky="ew", padx=4, pady=4)

        ttk.Button(
            btn_grid,
            text="🧮 Excel Tính Cache (<v>)",
            command=self._run_quick_excel_eval,
        ).grid(row=1, column=1, sticky="ew", padx=4, pady=4)

        ttk.Button(
            btn_grid,
            text="🖨️ In Tài Liệu Nhanh",
            command=self._run_quick_print,
        ).grid(row=1, column=2, sticky="ew", padx=4, pady=4)

    def _run_quick_cdr_pii(self) -> None:
        src = self.ent_src_var.get().strip()
        if not src or not os.path.isfile(src):
            messagebox.showwarning("Thiếu tệp", "Vui lòng chọn tệp cần tẩy rửa Deep CDR & PII.")
            return
        from core.security.sanitizer import sanitize_document

        res = sanitize_document(src, deep_cdr=True, redact_pii=True)
        if res.get("success"):
            self.last_output_path = res["output_file"]
            self.log(f"[DEEP CDR] Đã tạo tệp sạch: {res['output_file']}")
            messagebox.showinfo("Hoàn tất Deep CDR", f"Tệp sạch đã lưu tại:\n{res['output_file']}")

    def _run_quick_excel_brief(self) -> None:
        src = self.ent_src_var.get().strip()
        ext = os.path.splitext(src)[1].lower()
        if not src or not os.path.isfile(src) or ext not in (".xlsx", ".xlsm", ".xls"):
            messagebox.showwarning("Thiếu tệp Excel", "Vui lòng chọn tệp .xlsx / .xlsm / .xls để xuất báo cáo Brief.")
            return

        brief_fmt = (getattr(self, "ent_brief_fmt_var", None).get() if hasattr(self, "ent_brief_fmt_var") else "docx") or "docx"
        brief_theme = (getattr(self, "ent_brief_theme_var", None).get() if hasattr(self, "ent_brief_theme_var") else "modern_tech") or "modern_tech"

        if ext == ".xls":
            out_brief = f"{os.path.splitext(src)[0]}_brief.{brief_fmt}"
            ok, out_path, _elap = convert_universal(src, out_brief)
            if not ok:
                messagebox.showerror("Thất bại", f"Không thể xuất Brief từ .xls:\n{out_path}")
                return
            self.last_output_path = out_path
        else:
            from core.xlsx.reporting import excel_to_brief
            res = excel_to_brief(src, target_format=brief_fmt, theme=brief_theme)
            self.last_output_path = res["output_path"]

        self.log(f"[EXCEL-TO-BRIEF] Hoàn tất ({brief_fmt.upper()} / {brief_theme}): {self.last_output_path}")
        messagebox.showinfo("Hoàn tất Excel-to-Brief", f"Báo cáo đã lưu tại:\n{self.last_output_path}")

    def _run_quick_pdfa_sign(self) -> None:
        src = self.ent_src_var.get().strip()
        if not src or not os.path.isfile(src) or not src.lower().endswith(".pdf"):
            messagebox.showwarning("Thiếu tệp PDF", "Vui lòng chọn tệp .pdf để ký số PAdES và chuẩn hóa PDF/A-2b.")
            return
        from core.converter.pdf_toolkit import convert_to_pdfa, crypto_sign_pdf

        signed_path = f"{os.path.splitext(src)[0]}_signed.pdf"
        pdfa_path = f"{os.path.splitext(src)[0]}_signed_pdfa2b.pdf"
        crypto_sign_pdf(src, signed_path)
        res = convert_to_pdfa(signed_path, pdfa_path, part=2, conformance="B")
        self.last_output_path = res["output_path"]
        self.log(f"[PDF/A-2b & PAdES] Hoàn tất: {res['output_path']}")
        messagebox.showinfo("Hoàn tất Ký Số & PDF/A-2b", f"Tệp lưu trữ đã lưu tại:\n{res['output_path']}")

    def _run_quick_word_polish(self) -> None:
        src = self.ent_src_var.get().strip()
        if not src or not os.path.isfile(src) or not src.lower().endswith(".docx"):
            messagebox.showwarning("Thiếu tệp Word", "Vui lòng chọn tệp .docx để chuẩn hóa bố cục & phông chữ.")
            return
        from core.docx.toolkit import polish_docx_document

        preset = (getattr(self, "ent_word_preset_var", None).get() if hasattr(self, "ent_word_preset_var") else "nd30") or "nd30"
        out_path = f"{os.path.splitext(src)[0]}_{preset}.docx"
        res = polish_docx_document(src, out_path, preset=preset)
        final_out = res.get("output_path") or out_path
        self.last_output_path = final_out
        self.log(f"[WORD POLISH] Đã chuẩn hóa ({preset}): {final_out}")
        messagebox.showinfo("Hoàn tất Word Polish", f"Tệp chuẩn ({preset}) đã lưu tại:\n{final_out}")

    def _run_quick_excel_eval(self) -> None:
        src = self.ent_src_var.get().strip()
        if not src or not os.path.isfile(src) or not src.lower().endswith((".xlsx", ".xlsm")):
            messagebox.showwarning("Thiếu tệp Excel", "Vui lòng chọn tệp .xlsx hoặc .xlsm để tính cache công thức <v>.")
            return
        import openpyxl
        from core.xlsx.formula_evaluator import ASTFormulaEvaluator

        out_path = f"{os.path.splitext(src)[0]}_evaluated.xlsx"
        wb = openpyxl.load_workbook(src, data_only=False)
        try:
            eval_map = ASTFormulaEvaluator(wb).evaluate_all()
        finally:
            wb.close()
        count = sum(len(cells) for cells in eval_map.values())
        final_out = ASTFormulaEvaluator.populate_cached_values(src, out_path)
        self.last_output_path = final_out
        self.log(f"[AST EVAL] Đã tính {count} công thức -> {self.last_output_path}")
        messagebox.showinfo(
            "Hoàn tất AST Formula Evaluator",
            f"Đã nạp giá trị <v> cho {count} công thức:\n{self.last_output_path}",
        )

    def _run_quick_print(self) -> None:
        src = self.ent_src_var.get().strip()
        if not src or not os.path.isfile(src):
            messagebox.showwarning("Thiếu tệp", "Vui lòng chọn tệp (.pdf, .docx, .xlsx) cần gửi in.")
            return
        from core.printing.printer_manager import PrinterManager

        printer = PrinterManager.get_default_printer() or "Virtual Spooler (PDF Buffer)"
        confirmed = messagebox.askyesno(
            "Xác nhận in tài liệu",
            f"Gửi lệnh in tệp:\n{os.path.basename(src)}\n\nMáy in mặc định: {printer}\n\nTiếp tục?",
        )
        if not confirmed:
            return
        try:
            res = PrinterManager.print_file(src, printer_name=printer)
        except Exception as exc:
            self.log(f"[PRINT ERROR] {exc}")
            messagebox.showerror("Không thể in tài liệu", str(exc))
            return

        self.log(f"[PRINT] {res.get('mode')} -> {res.get('printer')} ({res.get('status')})")
        detail = (
            f"Trạng thái: {res.get('status')} ({res.get('mode')})\n"
            f"Máy in: {res.get('printer')}"
        )
        if res.get("hardware_warning"):
            detail += f"\n\nCảnh báo: {res.get('hardware_warning')}"
            messagebox.showwarning("Hoàn tất gửi lệnh in (Có cảnh báo)", detail)
            return
        messagebox.showinfo("Hoàn tất gửi lệnh in", detail)


def launch_gui(initial_file: Optional[str] = None) -> None:
    _enable_windows_dpi_awareness()
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    app = UniversalDocStudioApp(root)
    if initial_file and os.path.isfile(initial_file):
        app.set_single_file(os.path.abspath(initial_file))

    root.mainloop()
