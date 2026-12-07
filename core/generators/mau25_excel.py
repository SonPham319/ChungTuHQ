"""
mẫu 25 NQ.xlsx generator.
"""
import os
from datetime import datetime
import openpyxl

from config import MAU25_TEMPLATE_PATH, DEFAULT_AGENT_NAME
from core.utils import (
    THIN_BORDER, FONT_TIMES_12, FONT_TIMES_12_BOLD, ALIGN_CENTER,
    to_date_obj, find_last_data_row
)


def generate_mau25_excel(delivery_info, booking_info, chosen_date, output_path, base_template_path=None):
    """
    Appends shipment rows and sets header date and BK No in mẫu 25 NQ sheet '2026'.
    """
    dt = to_date_obj(chosen_date)

    if not base_template_path:
        base_template_path = MAU25_TEMPLATE_PATH

    if not os.path.exists(base_template_path):
        raise FileNotFoundError(f"Base template not found at {base_template_path}")

    wb = openpyxl.load_workbook(base_template_path)
    sheet_name = '2026' if '2026' in wb.sheetnames else wb.sheetnames[-1]
    ws = wb[sheet_name]

    # Update header date (Row 4 Col 10) & BK No (Row 5 Col 10)
    ws.cell(4, 10).value = datetime(dt.year, dt.month, dt.day)
    ws.cell(4, 10).number_format = 'mm-dd-yy'

    bk_num = booking_info.get('bk_no', '')
    ws.cell(5, 10).value = str(bk_num)
    ws.cell(5, 10).number_format = '@'

    last_row = find_last_data_row(ws)
    start_row = last_row + 1

    lingering = [m for m in ws.merged_cells.ranges if m.min_row >= start_row or m.max_row >= start_row]
    for m in lingering:
        ws.merged_cells.remove(m)

    items = delivery_info.get('grouped_items', [])
    num_items = len(items)

    pkg_str = delivery_info.get('package_str', '1 PP')
    flight_date_str = booking_info.get('flight_date') or booking_info.get('flight', '')
    warehouse_str = booking_info.get('warehouse', '')

    for idx, item in enumerate(items):
        r = start_row + idx
        for c in range(1, 17):
            ws.cell(r, c).border = THIN_BORDER

        c1 = ws.cell(r, 1, idx + 1)
        c1.font = FONT_TIMES_12
        c1.alignment = ALIGN_CENTER

        if idx == 0:
            c2 = ws.cell(r, 2, pkg_str)
            c2.font = FONT_TIMES_12
            c2.alignment = ALIGN_CENTER

        c3 = ws.cell(r, 3, item.get('quantity', 0))
        c3.font = FONT_TIMES_12
        c3.alignment = ALIGN_CENTER

        c4 = ws.cell(r, 4, item.get('short_name', ''))
        c4.font = FONT_TIMES_12
        c4.alignment = ALIGN_CENTER

        c5 = ws.cell(r, 5, item.get('tk_nhap', ''))
        c5.font = FONT_TIMES_12
        c5.alignment = ALIGN_CENTER

        if idx == 0:
            c6 = ws.cell(r, 6, flight_date_str)
            c6.font = FONT_TIMES_12
            c6.alignment = ALIGN_CENTER

            c7 = ws.cell(r, 7, warehouse_str)
            c7.font = FONT_TIMES_12
            c7.alignment = ALIGN_CENTER

            c9 = ws.cell(r, 9, 'NA')
            c9.font = FONT_TIMES_12
            c9.alignment = ALIGN_CENTER

            c8 = ws.cell(r, 8, '')
            c8.font = FONT_TIMES_12
            c8.alignment = ALIGN_CENTER

            c10 = ws.cell(r, 10, '')
            c10.font = FONT_TIMES_12
            c10.alignment = ALIGN_CENTER

            c15 = ws.cell(r, 15, ws.cell(4, 10).value)
            c15.font = FONT_TIMES_12
            c15.alignment = ALIGN_CENTER
            c15.number_format = '[$-409]d\\-mmm\\-yyyy;@'

            c16 = ws.cell(r, 16, DEFAULT_AGENT_NAME)
            c16.font = FONT_TIMES_12
            c16.alignment = ALIGN_CENTER

    end_row = start_row + num_items - 1

    if num_items > 1:
        ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=2)
        ws.merge_cells(start_row=start_row, start_column=6, end_row=end_row, end_column=6)
        ws.merge_cells(start_row=start_row, start_column=7, end_row=end_row, end_column=7)
        ws.merge_cells(start_row=start_row, start_column=8, end_row=end_row, end_column=8)
        ws.merge_cells(start_row=start_row, start_column=9, end_row=end_row, end_column=9)
        ws.merge_cells(start_row=start_row, start_column=10, end_row=end_row, end_column=10)

    sum_row = end_row + 1
    for c in range(1, 17):
        ws.cell(sum_row, c).border = THIN_BORDER

    c_sum_1 = ws.cell(sum_row, 1, 'TT')
    c_sum_1.font = FONT_TIMES_12_BOLD
    c_sum_1.alignment = ALIGN_CENTER

    total_pcs = delivery_info.get('total_pcs', sum(it['quantity'] for it in items))
    c_sum_2 = ws.cell(sum_row, 2, f"{pkg_str} = {total_pcs} PCS")
    c_sum_2.font = FONT_TIMES_12_BOLD
    c_sum_2.alignment = ALIGN_CENTER

    ws.merge_cells(start_row=sum_row, start_column=2, end_row=sum_row, end_column=3)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path
