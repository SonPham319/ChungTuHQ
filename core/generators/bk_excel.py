"""
BK.xlsx (Bảng kê tờ khai vận chuyển độc lập) generator.
"""
import os
import openpyxl

from config import BK_TEMPLATE_PATH
from core.utils import THIN_BORDER, FONT_TIMES_13, ALIGN_CENTER, to_date_obj


def generate_bk_excel(delivery_info, booking_info, chosen_date, output_path, base_template_path=None):
    """
    Generates BK.xlsx by loading BK_template.xlsx and injecting dynamic data.
    """
    dt = to_date_obj(chosen_date)

    if not base_template_path:
        base_template_path = BK_TEMPLATE_PATH

    if not os.path.exists(base_template_path):
        raise FileNotFoundError(f"BK template not found at {base_template_path}")

    wb = openpyxl.load_workbook(base_template_path)
    ws = wb.active

    day_str = f"{dt.day:02d}"
    month_str = f"{dt.month:02d}"
    year_str = f"{dt.year}"

    ws.cell(2, 1).value = f"2. Số {dt.strftime('%d%m%Y')}"
    ws.cell(3, 7).value = f"Hải Phòng, ngày {day_str} tháng {month_str} năm {year_str}"
    ws.cell(5, 1).value = (
        f"3. Kèm theo Tờ khai vận chuyển số: . Ngày {day_str}/{month_str}/{year_str}"
        f" đăng kí tại  Hải quan Cửa khẩu Cảng Đình Vũ"
    )

    pkg_str = delivery_info.get('package_str', '1 PP')
    ws.cell(6, 1).value = f"4. Số lượng hàng hóa vận chuyển thuộc tờ khai: {pkg_str}"

    items = delivery_info.get('grouped_items', [])
    num_items = len(items)
    DATA_START = 9
    SPACER_ROW = 10
    SIG_ROW1 = 11
    SIG_ROW2 = 12

    extra_rows = num_items - 1
    if extra_rows > 0:
        ws.insert_rows(SPACER_ROW, extra_rows)
        new_sig1 = SIG_ROW1 + extra_rows
        new_sig2 = SIG_ROW2 + extra_rows
        old_sig_merges = [
            m for m in list(ws.merged_cells.ranges)
            if m.min_row >= SIG_ROW1
        ]
        for m in old_sig_merges:
            ws.merged_cells.remove(m)
        ws.merge_cells(start_row=new_sig1, start_column=2, end_row=new_sig1, end_column=3)
        ws.merge_cells(start_row=new_sig1, start_column=5, end_row=new_sig1, end_column=6)
        ws.merge_cells(start_row=new_sig2, start_column=2, end_row=new_sig2, end_column=3)
        ws.merge_cells(start_row=new_sig2, start_column=5, end_row=new_sig2, end_column=6)

    flight_code = booking_info.get('flight', '')
    end_data_row = DATA_START + num_items - 1

    for idx, item in enumerate(items):
        r = DATA_START + idx
        ws.row_dimensions[r].height = 27.0
        for c in range(1, 10):
            ws.cell(r, c).border = THIN_BORDER

        c1 = ws.cell(r, 1, idx + 1)
        c1.font = FONT_TIMES_13
        c1.alignment = ALIGN_CENTER

        c2 = ws.cell(r, 2, item.get('tk_nhap', ''))
        c2.font = FONT_TIMES_13
        c2.alignment = ALIGN_CENTER

        c3 = ws.cell(r, 3, item.get('short_name', ''))
        c3.font = FONT_TIMES_13
        c3.alignment = ALIGN_CENTER

    if items:
        ws.cell(DATA_START, 5).value = 'NA'
        ws.cell(DATA_START, 5).font = FONT_TIMES_13
        ws.cell(DATA_START, 5).alignment = ALIGN_CENTER

        ws.cell(DATA_START, 9).value = flight_code
        ws.cell(DATA_START, 9).font = FONT_TIMES_13
        ws.cell(DATA_START, 9).alignment = ALIGN_CENTER

        if end_data_row > DATA_START:
            stale = [m for m in list(ws.merged_cells.ranges)
                     if m.min_row == DATA_START and m.min_col in (4, 5, 6, 9)]
            for m in stale:
                ws.merged_cells.remove(m)
            ws.merge_cells(start_row=DATA_START, start_column=4, end_row=end_data_row, end_column=4)
            ws.merge_cells(start_row=DATA_START, start_column=5, end_row=end_data_row, end_column=5)
            ws.merge_cells(start_row=DATA_START, start_column=6, end_row=end_data_row, end_column=6)
            ws.merge_cells(start_row=DATA_START, start_column=9, end_row=end_data_row, end_column=9)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path
