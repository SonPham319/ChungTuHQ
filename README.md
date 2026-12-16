# Hệ Thống Tự Động Xử Lý Chứng Từ Xuất / Nhập Khẩu

Ứng dụng Python tự động hóa quy trình trích xuất dữ liệu và tạo bộ chứng từ hải quan cho cả **Xuất Khẩu** và **Nhập Khẩu**.

## Tính Năng Chính

### 1. Luồng Xuất Khẩu (Tab **Xuất Khẩu**)
- **Đầu vào**: Phiếu xuất kho (`Delivery Order .xlsx`), `Booking Confirmation / AWB (.pdf / .xlsx)`, `Invoice (.pdf)`, `Packing List (.pdf)`.
- **Kiểm tra chất lượng (QC)**: Phát hiện thiếu trường, lệch số kiện / trọng lượng giữa DO và Booking, tự động gộp dòng trùng `Số TK nhập` (cho BK / Mẫu 25) và gộp theo `(TK nhập, Mã liệu)` (cho MaXuat).
- **Đầu ra tự động**:
  - `BK.xlsx`: Bảng kê tờ khai vận chuyển độc lập.
  - `mẫu 25 NQ.xlsx`: Danh mục hàng hóa xuất khẩu (sheet `2026`).
  - `MaXuat.xlsx`: Bảng mã xuất gộp theo `(TK nhập, Mã liệu)`.
  - `CV ĐÓNG GHÉP 2026BT-VHD.docx`: Tự động sinh khi có từ 2 số TK nhập khác nhau trở lên.
  - `fillScript.ahk`: Kịch bản AutoHotkey v2.0 tự điền tờ khai vận chuyển (khi có Invoice / Packing List).

### 2. Luồng Nhập Khẩu (Tab **Nhập Khẩu**)
- **Đầu vào**: Tờ khai Hải quan (`ToKhaiHQ*.xls`), Số PLHĐ (tự trích từ tên thư mục `IMP26-xxx`), Ngày nhập kho Vidifi.
- **Đầu ra tự động**:
  - `CV CHIA TÁCH 2026BT-VHD.docx`: Công văn chia tách hàng hóa gửi Hải quan Đình Vũ.
  - `NhapKho.xlsx`: Báo cáo tồn kho nhập kho Vidifi kèm công thức tự động `=F{r}-I{r}`.

### 3. Luồng Cắt PDF (Tab **Cắt PDF - Công Văn & Tờ Khai**)
- **Đầu vào**: Tệp PDF scan gộp nhiều bản (`CongVan.pdf` hoặc `ToKhai.pdf`).
- **Xử lý tự động**:
  - Tự động loại bỏ trang trắng (khi scan 2 mặt).
  - Nhận diện tiêu đề (`CV ĐÓNG GHÉP`, `CV CHIA TÁCH`, hoặc `TỜ KHAI VC` - *Thông tin phê duyệt khai báo vận chuyển*) cùng số công văn / số tờ khai 12 chữ số bằng OCR offline (`rapidocr-onnxruntime`), tự gộp các trang tiếp nối hoặc cùng số tờ khai.
  - Cắt tệp PDF gốc giữ nguyên chất lượng ảnh qua `pypdfium2`.

---

## Cấu Trúc Dự Án

```text
PythonApp/
├── main.py                         # Khởi chạy giao diện GUI
├── cli.py                          # Công cụ dòng lệnh (hỗ trợ cả Xuất & Nhập khẩu)
├── config.py                       # Đường dẫn template, thư mục mẫu & hằng số dùng chung
├── gui.py                          # Shim tương thích ngược -> ui/
├── requirements.txt                # Thư viện phụ thuộc
│
├── core/
│   ├── utils.py                    # Hàm ngày tháng, style Excel chuẩn
│   ├── validator.py                # Kiểm tra dữ liệu & cảnh báo sai lệch
│   ├── extractors/                 # Bộ trích xuất tách theo từng loại chứng từ
│   │   ├── delivery_order.py
│   │   ├── booking_awb.py
│   │   ├── invoice_pl.py
│   │   └── tokhai_hq.py
│   └── generators/                 # Bộ sinh tài liệu tách theo từng loại tệp
│       ├── bk_excel.py
│       ├── mau25_excel.py
│       ├── maxuat_excel.py
│       ├── nhapkho_excel.py
│       ├── cv_word.py
│       └── ahk_script.py
│
├── services/                       # Tầng điều phối nghiệp vụ (dùng chung cho GUI & CLI)
│   ├── file_detector.py
│   ├── export_service.py
│   └── import_service.py
│
├── ui/                             # Giao diện Tkinter tách module
│   ├── theme.py
│   ├── widgets.py
│   ├── export_tab.py
│   ├── import_tab.py
│   └── app.py
│
├── data/                           # Từ điển mã ISO quốc gia & mã HS
├── templates/                      # 6 file template chuẩn (.xlsx / .docx)
└── tests/                          # Bộ kiểm thử hồi quy tự động
    ├── test_export_samples.py
    ├── test_import_samples.py
    └── test_gui_smoke.py
```

---

## Cài Đặt & Sử Dụng

### 1. Cài đặt thư viện
```bash
pip install -r requirements.txt
```

### 2. Chạy Giao Diện (GUI)
```bash
python main.py
```
*(hoặc chạy `run.bat` / `run.ps1`)*

### 3. Chạy Dòng Lệnh (CLI)
**Xuất khẩu:**
```bash
python cli.py --do "path/to/DO.xlsx" --bk "path/to/Booking.pdf" --inv "path/to/Invoice.pdf" --pl "path/to/PL.pdf" --date "04/11/2026" --out "output"
```

**Nhập khẩu:**
```bash
python cli.py --tokhai "path/to/ToKhaiHQ.xls" --plhd 359 --date "12/11/2026" --out "output"
```

**Cắt PDF Công văn:**
```bash
python cli.py --congvan "path/to/CongVan.pdf" --out "output"
```

### 4. Chạy Kiểm Thử Tự Động
```bash
python tests/test_export_samples.py
python tests/test_import_samples.py
python tests/test_congvan_split.py
python tests/test_gui_smoke.py
```
