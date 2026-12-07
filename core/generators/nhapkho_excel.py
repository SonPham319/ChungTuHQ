"""
NhapKho.xlsx (Inbound Inventory Report) generator.
"""
import os
from datetime import datetime
import openpyxl

from config import NHAPKHO_TEMPLATE_PATH
from core.utils import (
    THIN_BORDER, FONT_TIMES_11,
    ALIGN_CENTER_NOWRAP, ALIGN_LEFT_NOWRAP, ALIGN_RIGHT_NOWRAP,
    to_date_obj
)


def generate_nhapkho_excel(tokhai_info, plhd_num, import_date, output_path, base_template_path=None):
    """
    Generates 'NhapKho.xlsx' inventory file based on customs declaration items.
    """
    if not base_template_path:
        base_template_path = NHAPKHO_TEMPLATE_PATH

    if not os.path.exists(base_template_path):
        raise FileNotFoundError(f"NhapKho template not found at {base_template_path}")

    wb = openpyxl.load_workbook(base_template_path)
    ws = wb['Inventory']

    items = tokhai_info.get('items', [])
    if not items:
        raise ValueError("Không có danh sách hàng hóa trong tờ khai")

    start_row = 4
    end_row = start_row + len(items) - 1

    dt = to_date_obj(import_date)
    date_val = datetime(dt.year, dt.month, dt.day, 0, 0)

    try:
        plhd_val = int(plhd_num)
    except (ValueError, TypeError):
        plhd_val = plhd_num

    so_tk = str(tokhai_info.get('so_tk', ''))
    pkg_str = f"{tokhai_info.get('pkg_count', 0)}{tokhai_info.get('pkg_unit', 'PP')}".strip()

    weight_val = tokhai_info.get('trong_luong_kg', 0.0)
    if isinstance(weight_val, (int, float)) and weight_val == int(weight_val):
        weight_val = int(weight_val)

    for idx, item in enumerate(items):
        r = start_row + idx
        for c in range(1, 14):
            cell = ws.cell(r, c)
            cell.font = FONT_TIMES_11
            cell.border = THIN_BORDER

        ws.cell(r, 4).value = so_tk
        ws.cell(r, 4).number_format = '@'
        ws.cell(r, 4).alignment = ALIGN_CENTER_NOWRAP

        ws.cell(r, 5).value = item.get('item_code', '')
        ws.cell(r, 5).alignment = ALIGN_LEFT_NOWRAP

        ws.cell(r, 6).value = item.get('quantity', 0)
        ws.cell(r, 6).number_format = r'_(* #,##0_);_(* \(#,##0\);_(* "-"??_);_(@_)'
        ws.cell(r, 6).alignment = ALIGN_RIGHT_NOWRAP

        ws.cell(r, 7).number_format = '[$-1010000]d/m/yyyy;@'
        ws.cell(r, 7).alignment = ALIGN_CENTER_NOWRAP

        ws.cell(r, 8).number_format = '0'
        ws.cell(r, 8).alignment = ALIGN_CENTER_NOWRAP

        ws.cell(r, 10).value = f"=F{r}-I{r}"
        ws.cell(r, 10).number_format = r'_(* #,##0_);_(* \(#,##0\);_(* "-"??_);_(@_)'
        ws.cell(r, 10).alignment = ALIGN_RIGHT_NOWRAP

    ws.cell(start_row, 1).value = 1
    ws.cell(start_row, 1).alignment = ALIGN_CENTER_NOWRAP

    ws.cell(start_row, 2).value = date_val
    ws.cell(start_row, 2).number_format = '[$-1010000]d/m/yyyy;@'
    ws.cell(start_row, 2).alignment = ALIGN_CENTER_NOWRAP

    ws.cell(start_row, 3).value = plhd_val
    ws.cell(start_row, 3).alignment = ALIGN_CENTER_NOWRAP

    ws.cell(start_row, 12).value = pkg_str
    ws.cell(start_row, 12).alignment = ALIGN_CENTER_NOWRAP

    ws.cell(start_row, 13).value = weight_val
    ws.cell(start_row, 13).number_format = '0.00' if isinstance(weight_val, float) else '0'
    ws.cell(start_row, 13).alignment = ALIGN_CENTER_NOWRAP

    if end_row > start_row:
        ws.merge_cells(start_row=start_row, start_column=1, end_row=end_row, end_column=1)
        ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=2)
        ws.merge_cells(start_row=start_row, start_column=3, end_row=end_row, end_column=3)
        ws.merge_cells(start_row=start_row, start_column=12, end_row=end_row, end_column=12)
        ws.merge_cells(start_row=start_row, start_column=13, end_row=end_row, end_column=13)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path
