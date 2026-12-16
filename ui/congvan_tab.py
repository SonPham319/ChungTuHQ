"""
Tab 3: CongVan PDF Splitter UI (CongVan.pdf -> CV ĐÓNG GHÉP *.pdf & CV CHIA TÁCH *.pdf).
"""
import os
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from config import CONGVAN_SAMPLES_DIR, TOKHAI_SAMPLES_DIR
from services import analyze_congvan_file, split_congvan_documents
from ui.theme import COLORS


def _format_pages(pages):
    return ", ".join(str(p) for p in pages)


def _parse_pages_str(pages_str):
    """Parse user-edited pages string like '3, 4' or '3-4' into sorted list of 1-based ints."""
    result = []
    for part in re.split(r'[,\s;]+', str(pages_str or '').strip()):
        if not part:
            continue
        if '-' in part:
            bounds = part.split('-', 1)
            if bounds[0].isdigit() and bounds[1].isdigit():
                a, b = int(bounds[0]), int(bounds[1])
                if a <= b:
                    result.extend(range(a, b + 1))
        elif part.isdigit():
            result.append(int(part))
    return sorted(set(result))


class CongVanTab(tk.Frame):
    """Self-contained UI and controller for splitting scanned CongVan PDF files."""

    def __init__(self, parent):
        super().__init__(parent, bg=COLORS['BG_LIGHT'])

        self.analysis_result = None
        self.documents = []
        self.selected_doc_idx = None

        self._build_ui()

    def _build_ui(self):
        card_bg = COLORS['CARD_BG']
        primary = COLORS['PRIMARY']
        text_main = COLORS['TEXT_MAIN']

        # 1. Top Card: Input PDF & Output Directory
        top_card = tk.LabelFrame(
            self,
            text=" 1. Chọn Tệp PDF (Công Văn / Tờ Khai) & Thư Mục Xuất ",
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
            r0, text="📄 Chọn Tệp PDF...", style='Primary.TButton',
            command=self.browse_pdf_file
        ).pack(side='left', padx=(0, 6))

        ttk.Button(
            r0, text="🔄 Xóa Trắng / Nhập Mới", style='Outline.TButton',
            command=self.reset_inputs
        ).pack(side='left', padx=(0, 12))

        if os.path.exists(os.path.join(CONGVAN_SAMPLES_DIR, "CongVan.pdf")):
            ttk.Button(
                r0, text="📌 Nạp Mẫu CongVan.pdf", style='Outline.TButton',
                command=self.load_sample_pdf
            ).pack(side='left', padx=(0, 6))

        if os.path.exists(os.path.join(TOKHAI_SAMPLES_DIR, "ToKhai.pdf")):
            ttk.Button(
                r0, text="📌 Nạp Mẫu ToKhai.pdf", style='Outline.TButton',
                command=self.load_sample_tokhai_pdf
            ).pack(side='left')

        # Row 1: PDF file path
        r1 = tk.Frame(top_card, bg=card_bg)
        r1.pack(fill='x', pady=3)
        tk.Label(r1, text="Tệp PDF nguồn:", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=text_main, width=18, anchor='w').pack(side='left')
        self.pdf_path_var = tk.StringVar()
        ttk.Entry(r1, textvariable=self.pdf_path_var, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=(5, 8))
        ttk.Button(r1, text="📄 Chọn PDF...", style='Outline.TButton', width=18, command=self.browse_pdf_file).pack(side='left')

        # Row 2: Output directory
        r2 = tk.Frame(top_card, bg=card_bg)
        r2.pack(fill='x', pady=3)
        tk.Label(r2, text="Thư mục xuất:", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=text_main, width=18, anchor='w').pack(side='left')
        self.out_dir_var = tk.StringVar()
        ttk.Entry(r2, textvariable=self.out_dir_var, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=(5, 8))
        ttk.Button(r2, text="📁 Chọn Thư Mục Xuất...", style='Outline.TButton', width=18, command=self.browse_out_dir).pack(side='left')

        # Row 3: Options & Analyze button
        r3 = tk.Frame(top_card, bg=card_bg)
        r3.pack(fill='x', pady=(6, 2))

        self.skip_blank_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            r3,
            text="Tự động bỏ qua trang trắng (khi scan 2 mặt)",
            variable=self.skip_blank_var,
            font=('Segoe UI', 9),
            bg=card_bg,
            activebackground=card_bg,
            fg=text_main,
        ).pack(side='left')

        self.analyze_btn = ttk.Button(
            r3,
            text="  🔍  Phân Tích & Nhận Diện Công Văn (OCR)  ",
            style='Primary.TButton',
            command=self.analyze_pdf
        )
        self.analyze_btn.pack(side='right')

        # 2. Mid Card: Summary & Quick Edit Selected Row
        mid_card = tk.LabelFrame(
            self,
            text=" 2. Kết Quả Nhận Diện & Hiệu Chỉnh Nhanh ",
            font=('Segoe UI', 10, 'bold'),
            fg=primary,
            bg=card_bg,
            padx=12,
            pady=8,
            relief='groove'
        )
        mid_card.pack(fill='x', pady=(0, 8))

        self.lbl_summary = tk.Label(
            mid_card,
            text="Chưa phân tích tệp PDF. Chọn tệp CongVan.pdf và nhấn 'Phân Tích & Nhận Diện Công Văn'.",
            font=('Segoe UI', 9, 'bold'),
            bg=card_bg,
            fg=COLORS['TEXT_MUTED'],
            anchor='w'
        )
        self.lbl_summary.pack(fill='x', pady=(0, 6))

        edit_row = tk.Frame(mid_card, bg=card_bg)
        edit_row.pack(fill='x')

        tk.Label(edit_row, text="Tên tệp xuất:", font=('Segoe UI', 9), bg=card_bg).pack(side='left')
        self.edit_filename = ttk.Entry(edit_row, width=42, font=('Segoe UI', 9))
        self.edit_filename.pack(side='left', padx=(4, 12))

        tk.Label(edit_row, text="Các trang (vd: 3, 4):", font=('Segoe UI', 9), bg=card_bg).pack(side='left')
        self.edit_pages = ttk.Entry(edit_row, width=14, font=('Segoe UI', 9))
        self.edit_pages.pack(side='left', padx=(4, 10))

        self.apply_edit_btn = ttk.Button(
            edit_row, text="Cập Nhật Dòng", style='Outline.TButton',
            command=self.apply_row_edit, state='disabled'
        )
        self.apply_edit_btn.pack(side='left', padx=(0, 6))

        self.delete_row_btn = ttk.Button(
            edit_row, text="Xóa Dòng", style='Outline.TButton',
            command=self.delete_selected_row, state='disabled'
        )
        self.delete_row_btn.pack(side='left')

        # 3. Bottom Card: Detected Documents Table & Action Bar
        bottom_card = tk.LabelFrame(
            self,
            text=" 3. Danh Sách Công Văn Dự Kiến Cắt ",
            font=('Segoe UI', 10, 'bold'),
            fg=primary,
            bg=card_bg,
            padx=12,
            pady=6,
            relief='groove'
        )
        bottom_card.pack(fill='both', expand=True)

        # Bottom action bar packed FIRST
        act_bar = tk.Frame(bottom_card, bg=card_bg)
        act_bar.pack(side='bottom', fill='x', pady=(6, 2))

        self.lbl_result_status = tk.Label(act_bar, text="", font=('Segoe UI', 9, 'bold'), bg=card_bg, fg=COLORS['SUCCESS'])
        self.lbl_result_status.pack(side='left')

        self.open_dir_btn = ttk.Button(act_bar, text="Mở Thư Mục", style='Outline.TButton', command=self.open_output_dir, state='disabled')
        self.open_dir_btn.pack(side='right', padx=(4, 0), pady=2)

        self.split_btn = ttk.Button(
            act_bar,
            text="  ✂️  CẮT & XUẤT CÁC TỆP PDF  ",
            style='Success.TButton',
            command=self.split_pdf,
            state='disabled'
        )
        self.split_btn.pack(side='right', padx=(8, 10), pady=2)

        # Treeview
        tree_frame = tk.Frame(bottom_card, bg=card_bg)
        tree_frame.pack(side='top', fill='both', expand=True, pady=(0, 4))

        cols = ("stt", "doc_type", "so_cv", "pages", "page_count", "filename")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=8)
        self.tree.heading("stt", text="STT")
        self.tree.heading("doc_type", text="Loại Công Văn")
        self.tree.heading("so_cv", text="Số Công Văn")
        self.tree.heading("pages", text="Các Trang")
        self.tree.heading("page_count", text="Số Trang")
        self.tree.heading("filename", text="Tên Tệp Xuất (.pdf)")

        self.tree.column("stt", width=50, anchor='center')
        self.tree.column("doc_type", width=150, anchor='center')
        self.tree.column("so_cv", width=170, anchor='center')
        self.tree.column("pages", width=110, anchor='center')
        self.tree.column("page_count", width=85, anchor='center')
        self.tree.column("filename", width=360, anchor='w')

        self.tree.bind("<<TreeviewSelect>>", self.on_row_selected)

        scroll_y = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side='left', fill='both', expand=True)
        scroll_y.pack(side='right', fill='y')

    def load_sample_pdf(self):
        sample_pdf = os.path.join(CONGVAN_SAMPLES_DIR, "CongVan.pdf")
        if not os.path.exists(sample_pdf):
            messagebox.showwarning("Không tìm thấy mẫu", f"Không tìm thấy tệp mẫu:\n{sample_pdf}")
            return
        self.pdf_path_var.set(os.path.abspath(sample_pdf))
        self.out_dir_var.set(os.path.abspath(CONGVAN_SAMPLES_DIR))
        self.analyze_pdf()

    def load_sample_tokhai_pdf(self):
        sample_pdf = os.path.join(TOKHAI_SAMPLES_DIR, "ToKhai.pdf")
        if not os.path.exists(sample_pdf):
            messagebox.showwarning("Không tìm thấy mẫu", f"Không tìm thấy tệp mẫu:\n{sample_pdf}")
            return
        self.pdf_path_var.set(os.path.abspath(sample_pdf))
        self.out_dir_var.set(os.path.abspath(TOKHAI_SAMPLES_DIR))
        self.analyze_pdf()

    def browse_pdf_file(self):
        path = filedialog.askopenfilename(
            title="Chọn Tệp PDF Công Văn (CongVan.pdf)",
            filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")]
        )
        if not path:
            return
        abs_p = os.path.abspath(path)
        self.pdf_path_var.set(abs_p)
        if not self.out_dir_var.get().strip():
            self.out_dir_var.set(os.path.dirname(abs_p))
        self.analyze_pdf()

    def browse_out_dir(self):
        path = filedialog.askdirectory(title="Chọn Thư Mục Xuất Các Tệp Công Văn PDF")
        if path:
            self.out_dir_var.set(os.path.abspath(path))

    def reset_inputs(self):
        self.pdf_path_var.set("")
        self.out_dir_var.set("")
        self.analysis_result = None
        self.documents = []
        self.selected_doc_idx = None
        self.lbl_summary.config(
            text="Chưa phân tích tệp PDF. Chọn tệp CongVan.pdf và nhấn 'Phân Tích & Nhận Diện Công Văn'.",
            fg=COLORS['TEXT_MUTED']
        )
        self.edit_filename.delete(0, tk.END)
        self.edit_pages.delete(0, tk.END)
        self.apply_edit_btn.config(state='disabled')
        self.delete_row_btn.config(state='disabled')
        self.split_btn.config(state='disabled')
        self.open_dir_btn.config(state='disabled')
        self.lbl_result_status.config(text="")
        for row in self.tree.get_children():
            self.tree.delete(row)

    def _refresh_tree(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        for idx, doc in enumerate(self.documents, 1):
            doc['index'] = idx
            self.tree.insert(
                "", "end", iid=str(idx - 1),
                values=(
                    idx,
                    doc.get('doc_type', ''),
                    doc.get('so_cv', '') or '(Chưa rõ)',
                    _format_pages(doc.get('pages', [])),
                    len(doc.get('pages', [])),
                    doc.get('output_filename', ''),
                )
            )
        self.split_btn.config(state='normal' if self.documents else 'disabled')

    def analyze_pdf(self):
        pdf_path = self.pdf_path_var.get().strip()
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showerror("Thiếu tệp", "Vui lòng chọn tệp PDF Công văn hợp lệ!")
            return

        self.lbl_summary.config(text="Đang phân tích & nhận diện OCR tiêu đề các trang... vui lòng chờ.", fg=COLORS['ACCENT'])
        self.update_idletasks()

        try:
            self.analysis_result = analyze_congvan_file(pdf_path, skip_blank=self.skip_blank_var.get())
            self.documents = list(self.analysis_result['documents'])
        except Exception as e:
            self.lbl_summary.config(text="Lỗi khi phân tích tệp PDF.", fg=COLORS['DANGER'])
            messagebox.showerror("Lỗi Phân Tích PDF", f"Đã xảy ra lỗi khi đọc/OCR PDF:\n{str(e)}")
            return

        total = self.analysis_result['total_pages']
        blanks = self.analysis_result['blank_pages']
        blank_txt = f"Trang trắng đã loại: {_format_pages(blanks)} ({len(blanks)} trang)" if blanks else "Không có trang trắng"
        self.lbl_summary.config(
            text=f"✓ Tổng {total} trang | Phát hiện {len(self.documents)} công văn | {blank_txt}",
            fg=COLORS['SUCCESS']
        )

        self.selected_doc_idx = None
        self.edit_filename.delete(0, tk.END)
        self.edit_pages.delete(0, tk.END)
        self.apply_edit_btn.config(state='disabled')
        self.delete_row_btn.config(state='disabled')
        self._refresh_tree()
        self.lbl_result_status.config(text="Sẵn sàng! Kiểm tra danh sách và nhấn 'Cắt & Xuất Các Tệp PDF'.", fg=COLORS['ACCENT'])

    def on_row_selected(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.documents):
            self.selected_doc_idx = idx
            doc = self.documents[idx]
            self.edit_filename.delete(0, tk.END)
            self.edit_filename.insert(0, doc.get('output_filename', ''))
            self.edit_pages.delete(0, tk.END)
            self.edit_pages.insert(0, _format_pages(doc.get('pages', [])))
            self.apply_edit_btn.config(state='normal')
            self.delete_row_btn.config(state='normal')

    def apply_row_edit(self):
        if self.selected_doc_idx is None or not (0 <= self.selected_doc_idx < len(self.documents)):
            return
        new_name = self.edit_filename.get().strip()
        new_pages = _parse_pages_str(self.edit_pages.get())
        if not new_name:
            messagebox.showwarning("Thiếu tên tệp", "Tên tệp xuất không được để trống.")
            return
        if not new_name.lower().endswith('.pdf'):
            new_name += '.pdf'
        if not new_pages:
            messagebox.showwarning("Sai định dạng trang", "Vui lòng nhập số trang hợp lệ (ví dụ: 3, 4 hoặc 3-4).")
            return

        doc = self.documents[self.selected_doc_idx]
        doc['output_filename'] = new_name
        doc['pages'] = new_pages
        self._refresh_tree()
        self.lbl_result_status.config(text=f"Đã cập nhật dòng #{self.selected_doc_idx + 1}.", fg=COLORS['ACCENT'])

    def delete_selected_row(self):
        if self.selected_doc_idx is None or not (0 <= self.selected_doc_idx < len(self.documents)):
            return
        self.documents.pop(self.selected_doc_idx)
        self.selected_doc_idx = None
        self.edit_filename.delete(0, tk.END)
        self.edit_pages.delete(0, tk.END)
        self.apply_edit_btn.config(state='disabled')
        self.delete_row_btn.config(state='disabled')
        self._refresh_tree()

    def split_pdf(self):
        pdf_path = self.pdf_path_var.get().strip()
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showwarning("Chưa chọn tệp", "Vui lòng chọn và phân tích tệp PDF trước!")
            return
        if not self.documents:
            messagebox.showwarning("Danh sách trống", "Không có công văn nào để cắt.")
            return

        out_dir = self.out_dir_var.get().strip() or os.path.dirname(pdf_path)

        try:
            created = split_congvan_documents(pdf_path, self.documents, out_dir)
            self.open_dir_btn.config(state='normal')

            files_list_str = "\n".join(f"{i}. {os.path.basename(p)}" for i, p in enumerate(created, 1))
            msg = f"ĐÃ CẮT & XUẤT THÀNH CÔNG {len(created)} TỆP PDF TẠI:\n{out_dir}\n\n{files_list_str}"
            self.lbl_result_status.config(text=f"✓ Đã cắt thành công {len(created)} tệp PDF!", fg=COLORS['SUCCESS'])
            messagebox.showinfo("Thành Công", msg)
        except Exception as e:
            messagebox.showerror("Lỗi Cắt PDF", f"Đã xảy ra lỗi khi cắt tệp PDF:\n{str(e)}")

    def open_output_dir(self):
        out_dir = self.out_dir_var.get().strip()
        if out_dir and os.path.exists(out_dir):
            os.startfile(out_dir)
