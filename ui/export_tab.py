"""
Tab 1: Export workflow UI (DO + Booking/AWB + Invoice + PL -> BK, Mau 25 NQ, MaXuat, CV Dong Ghep, fillScript.ahk).
"""
import os
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from config import EXPORT_SAMPLES_DIR
from services import detect_export_files, analyze_export_shipment, generate_export_documents
from ui.theme import COLORS
from ui.widgets import CalendarDialog


def _default_export_date():
    return (datetime.now() + timedelta(days=1)).strftime('%d/%m/%Y')


class ExportTab(tk.Frame):
    """Self-contained UI and controller for the Export document workflow."""

    def __init__(self, parent):
        super().__init__(parent, bg=COLORS['BG_LIGHT'])

        self.delivery_info = None
        self.booking_info = None
        self.invoice_info = None
        self.pl_info = None
        self.val_report = None

        self.last_bk_file = None
        self.last_m25_file = None
        self.last_cv_file = None
        self.last_ahk_file = None

        self._build_ui()
        self.detect_default_samples()

    def _build_ui(self):
        card_bg = COLORS['CARD_BG']
        primary = COLORS['PRIMARY']
        text_main = COLORS['TEXT_MAIN']

        # 1. Top Card: Controls & File Pickers
        top_card = tk.LabelFrame(
            self,
            text=" 1. Chọn Tệp Đầu Vào & Thư Mục Xuất ",
            font=('Segoe UI', 10, 'bold'),
            fg=primary,
            bg=card_bg,
            padx=12,
            pady=8,
            relief='groove'
        )
        top_card.pack(fill='x', pady=(0, 8))

        r0 = tk.Frame(top_card, bg=card_bg)
        r0.pack(fill='x', pady=(0, 8))

        ttk.Button(
            r0, text="📁 Chọn Thư Mục Lô Hàng...", style='Primary.TButton',
            command=self.browse_shipment_folder
        ).pack(side='left', padx=(0, 6))

        ttk.Button(
            r0, text="🔄 Xóa Trắng / Nhập Mới", style='Outline.TButton',
            command=self.reset_inputs
        ).pack(side='left', padx=(0, 15))

        tk.Label(r0, text="Hoặc chọn mẫu ví dụ:", font=('Segoe UI', 9), bg=card_bg, fg=COLORS['TEXT_MUTED']).pack(side='left', padx=(5, 5))
        self.sample_combo = ttk.Combobox(r0, state='readonly', font=('Segoe UI', 9), width=32)
        self.sample_combo.pack(side='left', padx=(0, 6))
        self.sample_combo.bind("<<ComboboxSelected>>", self.on_sample_selected)
        ttk.Button(r0, text="Nạp Mẫu", style='Outline.TButton', width=9, command=self.load_selected_sample).pack(side='left')

        # File rows
        self.do_path_var = self._add_file_row(top_card, "Phiếu xuất kho (DO):", "📄 Chọn Tệp DO...", self.browse_do_file)
        self.bk_path_var = self._add_file_row(top_card, "Booking / AWB:", "📄 Chọn Tệp Booking...", self.browse_bk_file)
        self.inv_path_var = self._add_file_row(top_card, "Invoice (PDF):", "📄 Chọn Invoice...", self.browse_inv_file)
        self.pl_path_var = self._add_file_row(top_card, "Packing List (PDF):", "📄 Chọn Packing List...", self.browse_pl_file)
        self.out_dir_var = self._add_file_row(top_card, "Thư mục xuất:", "📁 Chọn Thư Mục Xuất...", self.browse_out_dir)

        # Row 4: Date & Analyze button
        r4 = tk.Frame(top_card, bg=card_bg)
        r4.pack(fill='x', pady=(6, 2))
        tk.Label(r4, text="Ngày làm chứng từ:", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=text_main, width=18, anchor='w').pack(side='left')
        self.date_var = tk.StringVar(value=_default_export_date())
        self.date_entry = ttk.Entry(r4, textvariable=self.date_var, font=('Segoe UI', 9, 'bold'), width=14)
        self.date_entry.pack(side='left', padx=(5, 5))
        ttk.Button(r4, text="📅 Lịch", style='Outline.TButton', width=6, command=self.open_calendar).pack(side='left', padx=2)
        ttk.Button(r4, text="Hôm nay", style='Outline.TButton', width=8, command=self.set_today).pack(side='left', padx=2)

        self.analyze_btn = ttk.Button(
            r4, text="  🔍  Phân Tích Dữ Liệu & Kiểm Tra Trùng Lặp  ",
            style='Primary.TButton', command=self.analyze_data
        )
        self.analyze_btn.pack(side='right')

        # 2. Mid Card: Validation & Quality Control Banner
        self.qc_card = tk.LabelFrame(
            self,
            text=" 2. Kết Quả Kiểm Tra Dữ Liệu & Thông Tin Trích Xuất ",
            font=('Segoe UI', 11, 'bold'),
            fg=primary,
            bg=card_bg,
            padx=15,
            pady=10,
            relief='groove'
        )
        self.qc_card.pack(fill='x', pady=(0, 10))

        summary_frame = tk.Frame(self.qc_card, bg=card_bg)
        summary_frame.pack(fill='x', pady=(0, 8))

        do_box = tk.LabelFrame(summary_frame, text=" Phiếu Xuất Kho (DO) ", font=('Segoe UI', 9, 'bold'), bg='#F8FAFC', padx=10, pady=6)
        do_box.pack(side='left', fill='both', expand=True, padx=(0, 6))
        self.lbl_do_code = tk.Label(do_box, text="Mã DO: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_do_code.pack(anchor='w')
        self.lbl_consignee = tk.Label(do_box, text="Người nhận: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_consignee.pack(anchor='w')
        self.lbl_pkg_gw = tk.Label(do_box, text="Số kiện: - | GW: - | Tổng PCS: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_pkg_gw.pack(anchor='w')

        bk_box = tk.LabelFrame(summary_frame, text=" Vận Đơn / Booking ", font=('Segoe UI', 9, 'bold'), bg='#F8FAFC', padx=10, pady=6)
        bk_box.pack(side='left', fill='both', expand=True, padx=6)
        self.lbl_carrier = tk.Label(bk_box, text="Hãng VC: - | Số BK/AWB: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_carrier.pack(anchor='w')
        self.lbl_flight = tk.Label(bk_box, text="Số hiệu PTVC: - | Chuyến bay/Ngày: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_flight.pack(anchor='w')
        self.lbl_wh = tk.Label(bk_box, text="Cửa khẩu xuất / Kho: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_wh.pack(anchor='w')

        qc_box = tk.LabelFrame(summary_frame, text=" Tình Trạng Dữ Liệu ", font=('Segoe UI', 9, 'bold'), bg='#F8FAFC', padx=10, pady=6)
        qc_box.pack(side='left', fill='both', expand=True, padx=(6, 0))
        self.lbl_qc_status = tk.Label(qc_box, text="Chưa nạp tệp", font=('Segoe UI', 10, 'bold'), fg=COLORS['TEXT_MUTED'], bg='#F8FAFC')
        self.lbl_qc_status.pack(anchor='w')
        self.lbl_qc_dup = tk.Label(qc_box, text="Trùng lặp: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_qc_dup.pack(anchor='w')
        self.lbl_qc_notes = tk.Label(qc_box, text="Ghi chú: Sẵn sàng phân tích", bg='#F8FAFC', font=('Segoe UI', 9), fg='#475569')
        self.lbl_qc_notes.pack(anchor='w')

        # Editable parameters bar
        edit_bar = tk.Frame(self.qc_card, bg=card_bg)
        edit_bar.pack(fill='x', pady=(4, 6))
        tk.Label(edit_bar, text="Hiệu chỉnh thông tin BK & Mẫu 25 trước khi xuất:", font=('Segoe UI', 9, 'bold'), fg=primary, bg=card_bg).pack(anchor='w', pady=(0, 4))

        eb_grid = tk.Frame(edit_bar, bg=card_bg)
        eb_grid.pack(fill='x')

        tk.Label(eb_grid, text="Số BK:", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=0, sticky='w')
        self.edit_bk_no = ttk.Entry(eb_grid, width=20, font=('Segoe UI', 9))
        self.edit_bk_no.grid(row=0, column=1, padx=(4, 10), sticky='w')

        tk.Label(eb_grid, text="HAWB:", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=2, sticky='w')
        self.edit_hawb = ttk.Entry(eb_grid, width=16, font=('Segoe UI', 9))
        self.edit_hawb.grid(row=0, column=3, padx=(4, 10), sticky='w')

        tk.Label(eb_grid, text="Số PTVC (BK):", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=4, sticky='w')
        self.edit_flight = ttk.Entry(eb_grid, width=13, font=('Segoe UI', 9))
        self.edit_flight.grid(row=0, column=5, padx=(4, 10), sticky='w')

        tk.Label(eb_grid, text="PTVC / Ngày (M25):", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=6, sticky='w')
        self.edit_flight_date = ttk.Entry(eb_grid, width=16, font=('Segoe UI', 9))
        self.edit_flight_date.grid(row=0, column=7, padx=(4, 10), sticky='w')

        tk.Label(eb_grid, text="Cửa khẩu xuất:", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=8, sticky='w')
        self.edit_wh = ttk.Entry(eb_grid, width=12, font=('Segoe UI', 9))
        self.edit_wh.grid(row=0, column=9, padx=(4, 0), sticky='w')

        # 3. Bottom Card: Items Table & Action Bar
        bottom_card = tk.LabelFrame(
            self,
            text=" 3. Danh Sách Hàng Hóa Sau Khi Gộp Trùng Lặp & Tạo Tệp ",
            font=('Segoe UI', 10, 'bold'),
            fg=primary,
            bg=card_bg,
            padx=12,
            pady=6,
            relief='groove'
        )
        bottom_card.pack(fill='both', expand=True)

        # Pack bottom action bar FIRST so it is never cut off
        act_bar = tk.Frame(bottom_card, bg=card_bg)
        act_bar.pack(side='bottom', fill='x', pady=(6, 2))

        self.lbl_result_status = tk.Label(act_bar, text="", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=COLORS['SUCCESS'])
        self.lbl_result_status.pack(side='left')

        self.open_ahk_btn = ttk.Button(act_bar, text="Mở fillScript.ahk", style='Outline.TButton', command=self.open_generated_ahk, state='disabled')
        self.open_ahk_btn.pack(side='right', padx=(4, 0), pady=2)

        self.open_cv_btn = ttk.Button(act_bar, text="Mở CV Đóng Ghép", style='Outline.TButton', command=self.open_generated_cv, state='disabled')
        self.open_cv_btn.pack(side='right', padx=(4, 0), pady=2)

        self.open_m25_btn = ttk.Button(act_bar, text="Mở Mẫu 25 NQ", style='Outline.TButton', command=self.open_generated_m25, state='disabled')
        self.open_m25_btn.pack(side='right', padx=(4, 0), pady=2)

        self.open_bk_btn = ttk.Button(act_bar, text="Mở BK.xlsx", style='Outline.TButton', command=self.open_generated_bk, state='disabled')
        self.open_bk_btn.pack(side='right', padx=(4, 0), pady=2)

        self.open_dir_btn = ttk.Button(act_bar, text="Mở Thư Mục", style='Outline.TButton', command=self.open_output_dir, state='disabled')
        self.open_dir_btn.pack(side='right', padx=(4, 0), pady=2)

        self.gen_btn = ttk.Button(
            act_bar, text="  ⚡  TẠO TÀI LIỆU  ",
            style='Success.TButton', command=self.generate_files, state='disabled'
        )
        self.gen_btn.pack(side='right', padx=(8, 10), pady=2)

        tree_frame = tk.Frame(bottom_card, bg=card_bg)
        tree_frame.pack(side='top', fill='both', expand=True, pady=(0, 4))

        cols = ("stt", "tk_nhap", "ten_hang", "so_luong", "don_vi", "mo_ta")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=6)
        self.tree.heading("stt", text="STT")
        self.tree.heading("tk_nhap", text="Số TK Nhập")
        self.tree.heading("ten_hang", text="Tên Hàng (Tiếng Việt)")
        self.tree.heading("so_luong", text="Số Lượng (PCS)")
        self.tree.heading("don_vi", text="Đơn Vị")
        self.tree.heading("mo_ta", text="Mô Tả Gốc / Mã Liệu")

        self.tree.column("stt", width=50, anchor='center')
        self.tree.column("tk_nhap", width=140, anchor='center')
        self.tree.column("ten_hang", width=160, anchor='center')
        self.tree.column("so_luong", width=120, anchor='center')
        self.tree.column("don_vi", width=80, anchor='center')
        self.tree.column("mo_ta", width=420, anchor='w')

        scroll_y = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side='left', fill='both', expand=True)
        scroll_y.pack(side='right', fill='y')

    def _add_file_row(self, parent, label_text, btn_text, command):
        row = tk.Frame(parent, bg=COLORS['CARD_BG'])
        row.pack(fill='x', pady=3)
        tk.Label(row, text=label_text, font=('Segoe UI', 9, 'bold'), bg=COLORS['CARD_BG'], fg=COLORS['TEXT_MAIN'], width=18, anchor='w').pack(side='left')
        var = tk.StringVar()
        ttk.Entry(row, textvariable=var, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=(5, 8))
        ttk.Button(row, text=btn_text, style='Outline.TButton', width=18, command=command).pack(side='left')
        return var

    def detect_default_samples(self):
        samples = []
        if os.path.exists(EXPORT_SAMPLES_DIR):
            for entry in sorted(os.listdir(EXPORT_SAMPLES_DIR)):
                if os.path.isdir(os.path.join(EXPORT_SAMPLES_DIR, entry)):
                    samples.append(entry)
        if samples:
            self.sample_combo['values'] = samples
            self.sample_combo.current(0)
            self.load_selected_sample()

    def on_sample_selected(self, event=None):
        self.load_selected_sample()

    def load_selected_sample(self):
        chosen = self.sample_combo.get()
        if not chosen:
            return
        sample_dir = os.path.join(EXPORT_SAMPLES_DIR, chosen)
        if not os.path.exists(sample_dir):
            return

        do_file, bk_file, inv_file, pl_file = detect_export_files(sample_dir)
        self.out_dir_var.set(os.path.abspath(sample_dir))
        self.do_path_var.set(os.path.abspath(do_file) if do_file else "")
        self.bk_path_var.set(os.path.abspath(bk_file) if bk_file else "")
        self.inv_path_var.set(os.path.abspath(inv_file) if inv_file else "")
        self.pl_path_var.set(os.path.abspath(pl_file) if pl_file else "")
        self.date_var.set(_default_export_date())
        self.analyze_data()

    def reset_inputs(self):
        self.do_path_var.set("")
        self.bk_path_var.set("")
        self.inv_path_var.set("")
        self.pl_path_var.set("")
        self.out_dir_var.set("")
        self.sample_combo.set("")
        self.date_var.set(_default_export_date())

        self.lbl_do_code.config(text="Mã DO: -")
        self.lbl_consignee.config(text="Người nhận: -")
        self.lbl_pkg_gw.config(text="Số kiện: - | GW: - | Tổng PCS: -")
        self.lbl_carrier.config(text="Hãng VC: - | Số BK/AWB: -")
        self.lbl_flight.config(text="Số hiệu PTVC: - | Chuyến bay/Ngày: -")
        self.lbl_wh.config(text="Cửa khẩu xuất / Kho: -")
        self.lbl_qc_status.config(text="Chưa nạp tệp", fg=COLORS['TEXT_MUTED'])
        self.lbl_qc_dup.config(text="Trùng lặp: -", fg='#475569')
        self.lbl_qc_notes.config(text="Ghi chú: Vui lòng chọn tệp DO, Booking và Thư mục xuất", fg='#475569')

        for entry in (self.edit_bk_no, self.edit_hawb, self.edit_flight, self.edit_flight_date, self.edit_wh):
            entry.delete(0, tk.END)
        for row in self.tree.get_children():
            self.tree.delete(row)

        for btn in (self.gen_btn, self.open_bk_btn, self.open_m25_btn, self.open_cv_btn, self.open_ahk_btn, self.open_dir_btn):
            btn.config(state='disabled')
        self.lbl_result_status.config(text="")

        self.delivery_info = None
        self.booking_info = None
        self.invoice_info = None
        self.pl_info = None
        self.val_report = None

    def browse_shipment_folder(self):
        path = filedialog.askdirectory(title="Chọn Thư Mục Lô Hàng (Chứa file DO, Booking, Invoice, PL)")
        if not path:
            return
        folder_path = os.path.abspath(path)
        self.out_dir_var.set(folder_path)
        self.sample_combo.set("")

        do_file, bk_file, inv_file, pl_file = detect_export_files(folder_path)
        self.do_path_var.set(do_file or "")
        self.bk_path_var.set(bk_file or "")
        self.inv_path_var.set(inv_file or "")
        self.pl_path_var.set(pl_file or "")

        if do_file and bk_file:
            self.analyze_data()
        elif not do_file and not bk_file:
            messagebox.showinfo(
                "Thông Báo",
                f"Đã chọn thư mục xuất:\n{folder_path}\n\nKhông tìm thấy file DO (.xlsx) hoặc Booking (.pdf/.xlsx) trong thư mục này.\nVui lòng tự chọn file DO và Booking bằng các nút bên dưới."
            )
        elif not do_file:
            messagebox.showinfo("Thông Báo", f"Đã tìm thấy Booking: {os.path.basename(bk_file)}\n\nChưa tìm thấy file Phiếu xuất kho (DO). Vui lòng chọn file DO.")
        elif not bk_file:
            messagebox.showinfo("Thông Báo", f"Đã tìm thấy DO: {os.path.basename(do_file)}\n\nChưa tìm thấy file Booking/AWB. Vui lòng chọn file Booking.")

    def browse_inv_file(self):
        path = filedialog.askopenfilename(title="Chọn Tệp Invoice (PDF)", filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")])
        if path:
            self.inv_path_var.set(os.path.abspath(path))
            self.sample_combo.set("")

    def browse_pl_file(self):
        path = filedialog.askopenfilename(title="Chọn Tệp Packing List (PDF)", filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")])
        if path:
            self.pl_path_var.set(os.path.abspath(path))
            self.sample_combo.set("")

    def browse_do_file(self):
        path = filedialog.askopenfilename(title="Chọn Phiếu Xuất Kho (Delivery Order)", filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")])
        if not path:
            return
        abs_p = os.path.abspath(path)
        self.do_path_var.set(abs_p)
        self.sample_combo.set("")
        parent_dir = os.path.dirname(abs_p)

        current_out = self.out_dir_var.get().strip()
        if not current_out or 'resultexample' in current_out.lower():
            self.out_dir_var.set(parent_dir)

        _, detected_bk, detected_inv, detected_pl = detect_export_files(parent_dir)
        for var, detected in ((self.bk_path_var, detected_bk), (self.inv_path_var, detected_inv), (self.pl_path_var, detected_pl)):
            cur = var.get().strip()
            if (not cur or 'resultexample' in cur.lower()) and detected:
                var.set(detected)

        if self.do_path_var.get() and self.bk_path_var.get() and os.path.exists(self.bk_path_var.get()):
            self.analyze_data()

    def browse_bk_file(self):
        path = filedialog.askopenfilename(
            title="Chọn Booking Confirmation hoặc AWB",
            filetypes=[("Tất cả tệp hợp lệ", "*.pdf *.xlsx *.xls"), ("PDF Files", "*.pdf"), ("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
        )
        if not path:
            return
        abs_p = os.path.abspath(path)
        self.bk_path_var.set(abs_p)
        self.sample_combo.set("")
        parent_dir = os.path.dirname(abs_p)

        current_out = self.out_dir_var.get().strip()
        if not current_out or 'resultexample' in current_out.lower():
            self.out_dir_var.set(parent_dir)

        detected_do, _, detected_inv, detected_pl = detect_export_files(parent_dir)
        for var, detected in ((self.do_path_var, detected_do), (self.inv_path_var, detected_inv), (self.pl_path_var, detected_pl)):
            cur = var.get().strip()
            if (not cur or 'resultexample' in cur.lower()) and detected:
                var.set(detected)

        if self.do_path_var.get() and os.path.exists(self.do_path_var.get()) and self.bk_path_var.get():
            self.analyze_data()

    def browse_out_dir(self):
        path = filedialog.askdirectory(title="Chọn Thư Mục Lưu Tệp Xuất (BK, Mẫu 25, CV)")
        if path:
            self.out_dir_var.set(os.path.abspath(path))

    def open_calendar(self):
        CalendarDialog(self.winfo_toplevel(), initial_date=self.date_var.get(), callback=self.on_date_selected)

    def on_date_selected(self, selected_date):
        self.date_var.set(selected_date.strftime('%d/%m/%Y'))

    def set_today(self):
        self.date_var.set(datetime.now().strftime('%d/%m/%Y'))

    def analyze_data(self):
        do_path = self.do_path_var.get().strip()
        bk_path = self.bk_path_var.get().strip()
        inv_path = self.inv_path_var.get().strip()
        pl_path = self.pl_path_var.get().strip()

        if not do_path or not os.path.exists(do_path):
            messagebox.showerror("Thiếu tệp", "Vui lòng chọn tệp Delivery Order (.xlsx) hợp lệ!")
            return
        if not bk_path or not os.path.exists(bk_path):
            messagebox.showerror("Thiếu tệp", "Vui lòng chọn tệp Booking Confirmation / AWB (.pdf hoặc .xlsx) hợp lệ!")
            return

        try:
            res = analyze_export_shipment(do_path, bk_path, inv_path=inv_path, pl_path=pl_path)
            self.delivery_info = res['delivery_info']
            self.booking_info = res['booking_info']
            self.val_report = res['val_report']
            self.invoice_info = res['invoice_info']
            self.pl_info = res['pl_info']
        except Exception as e:
            messagebox.showerror("Lỗi đọc tệp", f"Đã xảy ra lỗi khi phân tích dữ liệu:\n{str(e)}")
            return

        self.lbl_do_code.config(text=f"Mã DO: {self.delivery_info['do_code'] or 'Không rõ'}")
        self.lbl_consignee.config(text=f"Người nhận: {self.delivery_info['consignee'][:38]}")
        self.lbl_pkg_gw.config(text=f"Số kiện: {self.delivery_info['package_str']} | GW: {self.delivery_info['total_gw']} kg | PCS: {self.delivery_info['total_pcs']}")

        self.lbl_carrier.config(text=f"Hãng VC: {self.booking_info['carrier']} | Số BK: {self.booking_info['bk_no']}")
        self.lbl_flight.config(text=f"Số PTVC: {self.booking_info['flight']} | PTVC/Ngày: {self.booking_info['flight_date']}")
        self.lbl_wh.config(text=f"Cửa khẩu xuất / Kho: {self.booking_info['warehouse']}")

        for entry, val in (
            (self.edit_bk_no, self.booking_info.get('bk_no', '')),
            (self.edit_hawb, self.booking_info.get('hawb', '')),
            (self.edit_flight, self.booking_info.get('flight', '')),
            (self.edit_flight_date, self.booking_info.get('flight_date', '')),
            (self.edit_wh, self.booking_info.get('warehouse', '')),
        ):
            entry.delete(0, tk.END)
            entry.insert(0, val)

        status = self.val_report['status']
        if status == 'OK':
            self.lbl_qc_status.config(text="✓ DỮ LIỆU ĐẦY ĐỦ & HỢP LỆ", fg=COLORS['SUCCESS'])
        elif status == 'WARNING':
            self.lbl_qc_status.config(text="⚠ CÓ CẢNH BÁO (HỢP LỆ ĐỂ TẠO)", fg=COLORS['WARNING'])
        else:
            self.lbl_qc_status.config(text="✕ THIẾU THÔNG TIN BẮT BUỘC", fg=COLORS['DANGER'])

        dup_count = self.delivery_info['duplicates_count']
        if dup_count > 0:
            self.lbl_qc_dup.config(text=f"Trùng lặp: Phát hiện {dup_count} dòng trùng TK nhập (Đã gộp & cộng dồn)", fg=COLORS['WARNING'])
        else:
            self.lbl_qc_dup.config(text="Trùng lặp: Không có dòng trùng lặp", fg='#475569')

        if self.val_report['warnings']:
            self.lbl_qc_notes.config(text="Ghi chú: " + self.val_report['warnings'][0][:55] + "...", fg=COLORS['TEXT_MUTED'])
        elif self.val_report['issues']:
            self.lbl_qc_notes.config(text="Lỗi: " + self.val_report['issues'][0], fg=COLORS['DANGER'])
        else:
            self.lbl_qc_notes.config(text="Ghi chú: Tất cả trường dữ liệu sẵn sàng để xuất.", fg=COLORS['SUCCESS'])

        for row in self.tree.get_children():
            self.tree.delete(row)
        for idx, item in enumerate(self.delivery_info['grouped_items'], 1):
            self.tree.insert("", "end", values=(idx, item['tk_nhap'], item['short_name'], item['quantity'], item['unit'], item['description'][:65]))

        self.gen_btn.config(state='normal')
        self.lbl_result_status.config(text="Dữ liệu đã sẵn sàng! Nhấn 'Tạo Tài Liệu' để xuất.", fg=COLORS['ACCENT'])

    def generate_files(self):
        if not self.delivery_info or not self.booking_info:
            messagebox.showwarning("Chưa phân tích", "Vui lòng nhấn Phân Tích Dữ Liệu trước!")
            return

        out_dir = self.out_dir_var.get().strip() or os.path.dirname(self.do_path_var.get())
        chosen_date = self.date_var.get().strip() or _default_export_date()

        if self.edit_bk_no.get().strip():
            self.booking_info['bk_no'] = self.edit_bk_no.get().strip()
        # HAWB: always sync from entry (if user clears it, nothing will be filled)
        self.booking_info['hawb'] = self.edit_hawb.get().strip()
        if self.edit_flight.get().strip():
            self.booking_info['flight'] = self.edit_flight.get().strip()
        if self.edit_flight_date.get().strip():
            self.booking_info['flight_date'] = self.edit_flight_date.get().strip()
        if self.edit_wh.get().strip():
            self.booking_info['warehouse'] = self.edit_wh.get().strip()

        try:
            res = generate_export_documents(
                self.delivery_info,
                self.booking_info,
                chosen_date,
                out_dir,
                invoice_info=self.invoice_info,
                pl_info=self.pl_info,
            )

            self.last_bk_file = res['bk']
            self.last_m25_file = res['mau25']
            self.last_cv_file = res['cv']
            self.last_ahk_file = res['ahk']

            self.open_bk_btn.config(state='normal')
            self.open_m25_btn.config(state='normal')
            self.open_dir_btn.config(state='normal')
            self.open_cv_btn.config(state='normal' if res['cv'] else 'disabled')
            self.open_ahk_btn.config(state='normal' if res['ahk'] else 'disabled')

            created_files = [
                os.path.basename(res['bk']),
                os.path.basename(res['mau25']),
                os.path.basename(res['maxuat']),
            ]
            if res['cv']:
                created_files.append(os.path.basename(res['cv']))
            if res['ahk']:
                created_files.append(os.path.basename(res['ahk']))

            files_list_str = "\n".join(f"{i}. {fn}" for i, fn in enumerate(created_files, 1))
            extra_note = ""
            if not res['cv']:
                extra_note += "\n(Lô hàng chỉ có 1 số TK nhập, không cần tạo CV đóng ghép)"
            if not res['ahk']:
                extra_note += "\n(Chưa chọn Invoice / Packing List nên bỏ qua fillScript.ahk)"

            msg = f"ĐÃ TẠO THÀNH CÔNG {len(created_files)} TỆP TẠI:\n{out_dir}\n\n{files_list_str}{extra_note}"
            self.lbl_result_status.config(text=f"✓ Đã tạo thành công {len(created_files)} tệp!", fg=COLORS['SUCCESS'])
            messagebox.showinfo("Thành Công", msg)
        except Exception as e:
            messagebox.showerror("Lỗi Tạo Tệp", f"Đã xảy ra lỗi khi tạo tệp:\n{str(e)}")

    def open_generated_ahk(self):
        if self.last_ahk_file and os.path.exists(self.last_ahk_file):
            os.startfile(self.last_ahk_file)

    def open_generated_cv(self):
        if self.last_cv_file and os.path.exists(self.last_cv_file):
            os.startfile(self.last_cv_file)

    def open_generated_bk(self):
        if self.last_bk_file and os.path.exists(self.last_bk_file):
            os.startfile(self.last_bk_file)

    def open_generated_m25(self):
        if self.last_m25_file and os.path.exists(self.last_m25_file):
            os.startfile(self.last_m25_file)

    def open_output_dir(self):
        out_dir = self.out_dir_var.get().strip()
        if out_dir and os.path.exists(out_dir):
            os.startfile(out_dir)
