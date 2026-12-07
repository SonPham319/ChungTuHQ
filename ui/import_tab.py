"""
Tab 2: Import workflow UI (ToKhaiHQ*.xls -> CV CHIA TÁCH & NhapKho.xlsx).
"""
import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from config import IMPORT_SAMPLES_DIR
from services import (
    detect_import_tokhai,
    extract_plhd_from_folder,
    analyze_import_tokhai,
    apply_import_overrides,
    generate_import_documents,
)
from ui.theme import COLORS
from ui.widgets import CalendarDialog


class ImportTab(tk.Frame):
    """Self-contained UI and controller for the Import document workflow."""

    def __init__(self, parent):
        super().__init__(parent, bg=COLORS['BG_LIGHT'])

        self.tokhai_info = None
        self.last_import_cv_file = None
        self.last_import_nk_file = None

        self._build_ui()
        self.detect_default_import_samples()

    def _build_ui(self):
        card_bg = COLORS['CARD_BG']
        primary = COLORS['PRIMARY']
        text_main = COLORS['TEXT_MAIN']

        # 1. Top Card
        top_card = tk.LabelFrame(
            self,
            text=" 1. Chọn Tệp Tờ Khai Hải Quan & Thư Mục Xuất ",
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

        ttk.Button(r0, text="📁 Chọn Thư Mục Lô Hàng...", style='Primary.TButton', command=self.browse_import_folder).pack(side='left', padx=(0, 6))
        ttk.Button(r0, text="🔄 Xóa Trắng / Nhập Mới", style='Outline.TButton', command=self.reset_import_inputs).pack(side='left', padx=(0, 15))

        tk.Label(r0, text="Hoặc chọn mẫu ví dụ:", font=('Segoe UI', 9), bg=card_bg, fg=COLORS['TEXT_MUTED']).pack(side='left', padx=(5, 5))
        self.import_sample_combo = ttk.Combobox(r0, state='readonly', font=('Segoe UI', 9), width=36)
        self.import_sample_combo.pack(side='left', padx=(0, 6))
        self.import_sample_combo.bind("<<ComboboxSelected>>", self.on_import_sample_selected)
        ttk.Button(r0, text="Nạp Mẫu", style='Outline.TButton', width=9, command=self.load_selected_import_sample).pack(side='left')

        r1 = tk.Frame(top_card, bg=card_bg)
        r1.pack(fill='x', pady=3)
        tk.Label(r1, text="Tờ khai HQ (Excel):", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=text_main, width=18, anchor='w').pack(side='left')
        self.tokhai_path_var = tk.StringVar()
        ttk.Entry(r1, textvariable=self.tokhai_path_var, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=(5, 8))
        ttk.Button(r1, text="📄 Chọn Tệp Tờ Khai...", style='Outline.TButton', width=18, command=self.browse_tokhai_file).pack(side='left')

        r2 = tk.Frame(top_card, bg=card_bg)
        r2.pack(fill='x', pady=3)
        tk.Label(r2, text="Số PLHĐ (Phụ lục):", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=text_main, width=18, anchor='w').pack(side='left')
        self.plhd_var = tk.StringVar(value="359")
        ttk.Entry(r2, textvariable=self.plhd_var, font=('Segoe UI', 9, 'bold'), width=12).pack(side='left', padx=(5, 15))

        tk.Label(r2, text="Ngày nhập kho Vidifi:", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=text_main).pack(side='left', padx=(5, 5))
        self.import_date_var = tk.StringVar(value=datetime.now().strftime('%d/%m/%Y'))
        ttk.Entry(r2, textvariable=self.import_date_var, font=('Segoe UI', 9, 'bold'), width=12).pack(side='left', padx=(0, 5))
        ttk.Button(r2, text="📅 Lịch", style='Outline.TButton', width=6, command=self.open_import_calendar).pack(side='left', padx=2)
        ttk.Button(r2, text="Hôm nay", style='Outline.TButton', width=8, command=self.set_import_today).pack(side='left', padx=2)

        r3 = tk.Frame(top_card, bg=card_bg)
        r3.pack(fill='x', pady=3)
        tk.Label(r3, text="Thư mục xuất:", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=text_main, width=18, anchor='w').pack(side='left')
        self.import_out_dir_var = tk.StringVar()
        ttk.Entry(r3, textvariable=self.import_out_dir_var, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=(5, 8))
        ttk.Button(r3, text="📁 Chọn Thư Mục Xuất...", style='Outline.TButton', width=18, command=self.browse_import_out_dir).pack(side='left')

        r4 = tk.Frame(top_card, bg=card_bg)
        r4.pack(fill='x', pady=(6, 2))
        self.import_analyze_btn = ttk.Button(
            r4, text="  🔍  Phân Tích Tờ Khai Hải Quan & Trích Xuất Hàng Hóa  ",
            style='Primary.TButton', command=self.analyze_import_data
        )
        self.import_analyze_btn.pack(side='right')

        # 2. Mid Card: QC & Overrides
        self.import_qc_card = tk.LabelFrame(
            self,
            text=" 2. Kết Quả Trích Xuất Tờ Khai Hải Quan & Tùy Chỉnh ",
            font=('Segoe UI', 11, 'bold'),
            fg=primary,
            bg=card_bg,
            padx=15,
            pady=10,
            relief='groove'
        )
        self.import_qc_card.pack(fill='x', pady=(0, 10))

        summary_frame = tk.Frame(self.import_qc_card, bg=card_bg)
        summary_frame.pack(fill='x', pady=(0, 8))

        box1 = tk.LabelFrame(summary_frame, text=" Thông Tin Tờ Khai ", font=('Segoe UI', 9, 'bold'), bg='#F8FAFC', padx=10, pady=6)
        box1.pack(side='left', fill='both', expand=True, padx=(0, 6))
        self.lbl_import_tk = tk.Label(box1, text="Số tờ khai: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_import_tk.pack(anchor='w')
        self.lbl_import_lh_ngay = tk.Label(box1, text="Loại hình: - | Ngày ĐK: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_import_lh_ngay.pack(anchor='w')
        self.lbl_import_vandon = tk.Label(box1, text="Vận đơn số: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_import_vandon.pack(anchor='w')

        box2 = tk.LabelFrame(summary_frame, text=" Kiện Hàng & Trọng Lượng ", font=('Segoe UI', 9, 'bold'), bg='#F8FAFC', padx=10, pady=6)
        box2.pack(side='left', fill='both', expand=True, padx=6)
        self.lbl_import_kien = tk.Label(box2, text="Số lượng kiện: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_import_kien.pack(anchor='w')
        self.lbl_import_weight = tk.Label(box2, text="Trọng lượng: - KG", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_import_weight.pack(anchor='w')
        self.lbl_import_total_pcs = tk.Label(box2, text="Tổng số lượng: - PCE", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_import_total_pcs.pack(anchor='w')

        box3 = tk.LabelFrame(summary_frame, text=" Tình Trạng Dữ Liệu ", font=('Segoe UI', 9, 'bold'), bg='#F8FAFC', padx=10, pady=6)
        box3.pack(side='left', fill='both', expand=True, padx=(6, 0))
        self.lbl_import_qc_status = tk.Label(box3, text="Chưa nạp tờ khai", font=('Segoe UI', 10, 'bold'), fg=COLORS['TEXT_MUTED'], bg='#F8FAFC')
        self.lbl_import_qc_status.pack(anchor='w')
        self.lbl_import_ten_hang = tk.Label(box3, text="Tên hàng: -", bg='#F8FAFC', font=('Segoe UI', 9))
        self.lbl_import_ten_hang.pack(anchor='w')
        self.lbl_import_item_count = tk.Label(box3, text="Số dòng hàng: -", bg='#F8FAFC', font=('Segoe UI', 9), fg='#475569')
        self.lbl_import_item_count.pack(anchor='w')

        edit_bar = tk.Frame(self.import_qc_card, bg=card_bg)
        edit_bar.pack(fill='x', pady=(4, 6))
        tk.Label(edit_bar, text="Hiệu chỉnh thông tin CV Chia Tách trước khi xuất:", font=('Segoe UI', 9, 'bold'), fg=primary, bg=card_bg).pack(anchor='w', pady=(0, 4))

        eb_grid = tk.Frame(edit_bar, bg=card_bg)
        eb_grid.pack(fill='x')

        tk.Label(eb_grid, text="Tên hàng hóa (CV):", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=0, sticky='w')
        self.edit_import_ten_hang = ttk.Entry(eb_grid, width=22, font=('Segoe UI', 9))
        self.edit_import_ten_hang.grid(row=0, column=1, padx=(4, 15), sticky='w')

        tk.Label(eb_grid, text="Số kiện (CV & NK):", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=2, sticky='w')
        self.edit_import_so_kien = ttk.Entry(eb_grid, width=15, font=('Segoe UI', 9))
        self.edit_import_so_kien.grid(row=0, column=3, padx=(4, 15), sticky='w')

        tk.Label(eb_grid, text="Trọng lượng KG (CV & NK):", font=('Segoe UI', 9), bg=card_bg).grid(row=0, column=4, sticky='w')
        self.edit_import_weight = ttk.Entry(eb_grid, width=18, font=('Segoe UI', 9))
        self.edit_import_weight.grid(row=0, column=5, padx=(4, 0), sticky='w')

        # 3. Bottom Card: Items Table & Actions
        bottom_card = tk.LabelFrame(
            self,
            text=" 3. Danh Sách Hàng Hóa Chi Tiết & Tạo Tệp ",
            font=('Segoe UI', 10, 'bold'),
            fg=primary,
            bg=card_bg,
            padx=12,
            pady=6,
            relief='groove'
        )
        bottom_card.pack(fill='both', expand=True)

        act_bar = tk.Frame(bottom_card, bg=card_bg)
        act_bar.pack(side='bottom', fill='x', pady=(6, 2))

        self.lbl_import_result_status = tk.Label(act_bar, text="", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=COLORS['SUCCESS'])
        self.lbl_import_result_status.pack(side='left')

        self.open_import_cv_btn = ttk.Button(act_bar, text="Mở CV Chia Tách", style='Outline.TButton', command=self.open_import_cv, state='disabled')
        self.open_import_cv_btn.pack(side='right', padx=(4, 0), pady=2)

        self.open_import_nk_btn = ttk.Button(act_bar, text="Mở NhapKho.xlsx", style='Outline.TButton', command=self.open_import_nhapkho, state='disabled')
        self.open_import_nk_btn.pack(side='right', padx=(4, 0), pady=2)

        self.open_import_dir_btn = ttk.Button(act_bar, text="Mở Thư Mục", style='Outline.TButton', command=self.open_import_dir, state='disabled')
        self.open_import_dir_btn.pack(side='right', padx=(4, 0), pady=2)

        self.gen_import_btn = ttk.Button(
            act_bar, text="  ⚡  TẠO CV CHIA TÁCH & NHẬP KHO  ",
            style='Success.TButton', command=self.generate_import_files, state='disabled'
        )
        self.gen_import_btn.pack(side='right', padx=(8, 10), pady=2)

        tree_frame = tk.Frame(bottom_card, bg=card_bg)
        tree_frame.pack(side='top', fill='both', expand=True, pady=(0, 4))

        cols = ("stt", "item_code", "so_luong", "don_vi", "ma_hs", "mo_ta")
        self.import_tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=6)
        self.import_tree.heading("stt", text="STT")
        self.import_tree.heading("item_code", text="Mã Hàng (Item Code)")
        self.import_tree.heading("so_luong", text="Số Lượng")
        self.import_tree.heading("don_vi", text="ĐVT")
        self.import_tree.heading("ma_hs", text="Mã HS")
        self.import_tree.heading("mo_ta", text="Mô Tả Hàng Hóa Trên Tờ Khai")

        self.import_tree.column("stt", width=50, anchor='center')
        self.import_tree.column("item_code", width=220, anchor='w')
        self.import_tree.column("so_luong", width=120, anchor='center')
        self.import_tree.column("don_vi", width=80, anchor='center')
        self.import_tree.column("ma_hs", width=110, anchor='center')
        self.import_tree.column("mo_ta", width=420, anchor='w')

        scroll_y = ttk.Scrollbar(tree_frame, orient='vertical', command=self.import_tree.yview)
        self.import_tree.configure(yscrollcommand=scroll_y.set)
        self.import_tree.pack(side='left', fill='both', expand=True)
        scroll_y.pack(side='right', fill='y')

    def detect_default_import_samples(self):
        samples = []
        if os.path.exists(IMPORT_SAMPLES_DIR):
            for entry in sorted(os.listdir(IMPORT_SAMPLES_DIR)):
                if os.path.isdir(os.path.join(IMPORT_SAMPLES_DIR, entry)):
                    samples.append(entry)
        if samples:
            self.import_sample_combo['values'] = samples
            self.import_sample_combo.current(0)
            self.load_selected_import_sample()

    def on_import_sample_selected(self, event=None):
        self.load_selected_import_sample()

    def load_selected_import_sample(self):
        chosen = self.import_sample_combo.get()
        if not chosen:
            return
        sample_dir = os.path.join(IMPORT_SAMPLES_DIR, chosen)
        if not os.path.exists(sample_dir):
            return

        tokhai_file = detect_import_tokhai(sample_dir)
        self.import_out_dir_var.set(os.path.abspath(sample_dir))
        self.tokhai_path_var.set(os.path.abspath(tokhai_file) if tokhai_file else "")

        plhd = extract_plhd_from_folder(chosen)
        if plhd:
            self.plhd_var.set(plhd)

        self.import_date_var.set(datetime.now().strftime('%d/%m/%Y'))
        self.analyze_import_data()

    def browse_import_folder(self):
        folder = filedialog.askdirectory(title="Chọn Thư Mục Lô Hàng Nhập Khẩu")
        if not folder:
            return
        folder_path = os.path.abspath(folder)
        self.import_out_dir_var.set(folder_path)
        self.import_sample_combo.set("")

        tokhai_file = detect_import_tokhai(folder_path)
        self.tokhai_path_var.set(tokhai_file or "")

        plhd = extract_plhd_from_folder(os.path.basename(folder_path))
        if plhd:
            self.plhd_var.set(plhd)

        if tokhai_file:
            self.analyze_import_data()
        else:
            messagebox.showinfo(
                "Thông Báo",
                f"Đã chọn thư mục:\n{folder_path}\n\nKhông tìm thấy file Tờ khai HQ (.xls/.xlsx).\nVui lòng tự chọn file Tờ khai bằng nút 'Chọn Tệp Tờ Khai'."
            )

    def browse_tokhai_file(self):
        path = filedialog.askopenfilename(
            title="Chọn Tệp Tờ Khai Hải Quan (.xls / .xlsx)",
            filetypes=[("Excel Files", "*.xls *.xlsx"), ("All Files", "*.*")]
        )
        if not path:
            return
        abs_p = os.path.abspath(path)
        self.tokhai_path_var.set(abs_p)
        self.import_sample_combo.set("")
        parent_dir = os.path.dirname(abs_p)

        current_out = self.import_out_dir_var.get().strip()
        if not current_out or 'resultexampleimport' in current_out.lower():
            self.import_out_dir_var.set(parent_dir)

        plhd = extract_plhd_from_folder(os.path.basename(parent_dir))
        if plhd:
            self.plhd_var.set(plhd)

        self.analyze_import_data()

    def browse_import_out_dir(self):
        path = filedialog.askdirectory(title="Chọn Thư Mục Lưu Tệp Xuất Nhập Khẩu")
        if path:
            self.import_out_dir_var.set(os.path.abspath(path))

    def open_import_calendar(self):
        CalendarDialog(self.winfo_toplevel(), initial_date=self.import_date_var.get(), callback=self.on_import_date_selected)

    def on_import_date_selected(self, selected_date):
        self.import_date_var.set(selected_date.strftime('%d/%m/%Y'))

    def set_import_today(self):
        self.import_date_var.set(datetime.now().strftime('%d/%m/%Y'))

    def reset_import_inputs(self):
        self.tokhai_path_var.set("")
        self.plhd_var.set("")
        self.import_out_dir_var.set("")
        self.import_sample_combo.set("")

        self.lbl_import_tk.config(text="Số tờ khai: -")
        self.lbl_import_lh_ngay.config(text="Loại hình: - | Ngày ĐK: -")
        self.lbl_import_vandon.config(text="Vận đơn số: -")
        self.lbl_import_kien.config(text="Số lượng kiện: -")
        self.lbl_import_weight.config(text="Trọng lượng: - KG")
        self.lbl_import_total_pcs.config(text="Tổng số lượng: - PCE")
        self.lbl_import_qc_status.config(text="Chưa nạp tờ khai", fg=COLORS['TEXT_MUTED'])
        self.lbl_import_ten_hang.config(text="Tên hàng: -")
        self.lbl_import_item_count.config(text="Số dòng hàng: -", fg='#475569')

        for entry in (self.edit_import_ten_hang, self.edit_import_so_kien, self.edit_import_weight):
            entry.delete(0, tk.END)
        for row in self.import_tree.get_children():
            self.import_tree.delete(row)

        for btn in (self.gen_import_btn, self.open_import_cv_btn, self.open_import_nk_btn, self.open_import_dir_btn):
            btn.config(state='disabled')
        self.lbl_import_result_status.config(text="")
        self.tokhai_info = None

    def analyze_import_data(self):
        tokhai_path = self.tokhai_path_var.get().strip()
        if not tokhai_path or not os.path.exists(tokhai_path):
            messagebox.showerror("Thiếu tệp", "Vui lòng chọn tệp Tờ Khai Hải Quan (.xls) hợp lệ!")
            return

        try:
            self.tokhai_info = analyze_import_tokhai(tokhai_path)
        except Exception as e:
            messagebox.showerror("Lỗi đọc tệp", f"Đã xảy ra lỗi khi phân tích tờ khai hải quan:\n{str(e)}")
            return

        self.lbl_import_tk.config(text=f"Số tờ khai: {self.tokhai_info['so_tk']}")
        self.lbl_import_lh_ngay.config(text=f"Loại hình: {self.tokhai_info['loai_hinh']} | Ngày ĐK: {self.tokhai_info['ngay_dk']}")
        self.lbl_import_vandon.config(text=f"Vận đơn số: {self.tokhai_info['so_van_don']}")
        self.lbl_import_kien.config(text=f"Số lượng kiện: {self.tokhai_info['so_luong_kien']}")
        self.lbl_import_weight.config(text=f"Trọng lượng: {self.tokhai_info['trong_luong_str']} KG")
        self.lbl_import_total_pcs.config(text=f"Tổng số lượng: {self.tokhai_info['total_pcs']:,} PCE".replace(',', '.'))

        self.lbl_import_qc_status.config(text="✓ DỮ LIỆU TỜ KHAI HỢP LỆ", fg=COLORS['SUCCESS'])
        self.lbl_import_ten_hang.config(text=f"Tên hàng: {self.tokhai_info['ten_hang']}")
        self.lbl_import_item_count.config(text=f"Số dòng hàng: {len(self.tokhai_info['items'])} items", fg=COLORS['SUCCESS'])

        for entry, val in (
            (self.edit_import_ten_hang, self.tokhai_info.get('ten_hang', '')),
            (self.edit_import_so_kien, self.tokhai_info.get('so_luong_kien', '')),
            (self.edit_import_weight, str(self.tokhai_info.get('trong_luong_str', ''))),
        ):
            entry.delete(0, tk.END)
            entry.insert(0, val)

        for row in self.import_tree.get_children():
            self.import_tree.delete(row)
        for item in self.tokhai_info['items']:
            self.import_tree.insert(
                "", "end",
                values=(
                    item['stt'],
                    item['item_code'],
                    f"{item['quantity']:,}".replace(',', '.'),
                    item['unit'],
                    item['hs_code'],
                    item['description'][:65],
                )
            )

        self.gen_import_btn.config(state='normal')
        self.lbl_import_result_status.config(text="Dữ liệu đã sẵn sàng! Nhấn 'Tạo CV Chia Tách & Nhập Kho' để xuất.", fg=COLORS['ACCENT'])

    def generate_import_files(self):
        if not self.tokhai_info:
            messagebox.showwarning("Chưa phân tích", "Vui lòng nhấn Phân Tích Tờ Khai trước!")
            return

        out_dir = self.import_out_dir_var.get().strip() or os.path.dirname(self.tokhai_path_var.get())
        chosen_date = self.import_date_var.get().strip() or datetime.now().strftime('%d/%m/%Y')
        plhd_num = self.plhd_var.get().strip() or "100"

        apply_import_overrides(
            self.tokhai_info,
            ten_hang=self.edit_import_ten_hang.get().strip(),
            so_luong_kien=self.edit_import_so_kien.get().strip(),
            weight_str=self.edit_import_weight.get().strip(),
        )

        try:
            res = generate_import_documents(self.tokhai_info, plhd_num, chosen_date, out_dir)
            self.last_import_cv_file = res['cv']
            self.last_import_nk_file = res['nhapkho']

            self.open_import_cv_btn.config(state='normal')
            self.open_import_nk_btn.config(state='normal')
            self.open_import_dir_btn.config(state='normal')

            created_files = [os.path.basename(res['cv']), os.path.basename(res['nhapkho'])]
            files_list_str = "\n".join(f"{i}. {fn}" for i, fn in enumerate(created_files, 1))
            msg = f"ĐÃ TẠO THÀNH CÔNG {len(created_files)} TỆP TẠI:\n{out_dir}\n\n{files_list_str}"
            self.lbl_import_result_status.config(text=f"✓ Đã tạo thành công {len(created_files)} tệp!", fg=COLORS['SUCCESS'])
            messagebox.showinfo("Thành Công", msg)
        except Exception as e:
            messagebox.showerror("Lỗi Tạo Tệp", f"Đã xảy ra lỗi khi tạo tệp:\n{str(e)}")

    def open_import_cv(self):
        if self.last_import_cv_file and os.path.exists(self.last_import_cv_file):
            os.startfile(self.last_import_cv_file)

    def open_import_nhapkho(self):
        if self.last_import_nk_file and os.path.exists(self.last_import_nk_file):
            os.startfile(self.last_import_nk_file)

    def open_import_dir(self):
        out_dir = self.import_out_dir_var.get().strip()
        if out_dir and os.path.exists(out_dir):
            os.startfile(out_dir)
