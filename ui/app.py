"""
Main application window composing ExportTab and ImportTab inside a ttk.Notebook.
"""
import tkinter as tk
from tkinter import ttk

from ui.theme import COLORS, apply_theme
from ui.export_tab import ExportTab
from ui.import_tab import ImportTab
from ui.congvan_tab import CongVanTab


class AppGUI(tk.Tk):
    """Root Tkinter application window."""

    def __init__(self):
        super().__init__()
        self.title("Hệ Thống Tự Động Xử Lý Chứng Từ Xuất / Nhập Khẩu - Antigravity")
        self.geometry("1120x860")
        self.minsize(980, 750)

        self.style = apply_theme(self)
        self._build_layout()

    def _build_layout(self):
        # Top Header Banner
        header_frame = tk.Frame(self, bg=COLORS['PRIMARY'], height=65)
        header_frame.pack(fill='x', side='top')
        header_frame.pack_propagate(False)

        tk.Label(
            header_frame,
            text="HỆ THỐNG XỬ LÝ CHỨNG TỪ XUẤT NHẬP KHẨU & TỰ ĐỘNG HÓA HẢI QUAN",
            font=('Segoe UI', 13, 'bold'),
            fg='white',
            bg=COLORS['PRIMARY']
        ).pack(anchor='w', padx=20, pady=(8, 2))

        tk.Label(
            header_frame,
            text="Xuất Khẩu: DO & Booking | Nhập Khẩu: Tờ Khai HQ -> CV Chia Tách & Nhập Kho | Cắt Công Văn: Tách CongVan.pdf tự động",
            font=('Segoe UI', 9),
            fg='#94A3B8',
            bg=COLORS['PRIMARY']
        ).pack(anchor='w', padx=20)

        main_container = tk.Frame(self, bg=COLORS['BG_LIGHT'])
        main_container.pack(fill='both', expand=True, padx=15, pady=(8, 10))

        self.notebook = ttk.Notebook(main_container)
        self.notebook.pack(fill='both', expand=True)

        self.export_tab = ExportTab(self.notebook)
        self.notebook.add(self.export_tab, text="   📦   XUẤT KHẨU (DO & BOOKING)   ")

        self.import_tab = ImportTab(self.notebook)
        self.notebook.add(self.import_tab, text="   📥   NHẬP KHẨU (TỜ KHAI HQ)   ")

        self.congvan_tab = CongVanTab(self.notebook)
        self.notebook.add(self.congvan_tab, text="   ✂️   CẮT PDF (CÔNG VĂN & TỜ KHAI)   ")

    # Backward-compatible attribute forwarding for callers expecting flat AppGUI attributes
    def __getattr__(self, name):
        for tab_attr in ('export_tab', 'import_tab', 'congvan_tab'):
            tab = self.__dict__.get(tab_attr)
            if tab is not None and hasattr(tab, name):
                return getattr(tab, name)
        raise AttributeError(f"'{type(self).__name__}' object has no attribute '{name}'")
