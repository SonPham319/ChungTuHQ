"""
Delivery Order (Phiếu xuất kho - DO) Excel extractor.
"""
import os
import re
import openpyxl

from core.utils import clean_desc


def get_short_product_name(desc):
    """Map full product description to standard Vietnamese customs summary name."""
    d = clean_desc(desc).lower()
    if d.startswith('ăng-ten') or d.startswith('ăng ten') or d.startswith('antenna'):
        return 'Ăng ten'
    elif 'cáp đồng trục' in d or 'dây cáp đồng trục' in d:
        return 'Cáp đồng trục'
    elif 'pallet' in d:
        return 'Pallet gỗ'
    elif 'biến áp' in d:
        return 'Biến áp'
    elif 'đầu nối' in d:
        return 'Đầu nối'
    elif 'bộ lọc' in d:
        return 'Bộ lọc'
    elif 'ăng ten' in d or 'ăng-ten' in d:
        return 'Ăng ten'
    else:
        part = d.split(',')[0].strip()
        return part[:30] if part else 'Linh kiện điện tử'


def parse_delivery_order(filepath):
    """
    Reads information from existing Delivery Order Excel file.
    Extracts header info, items, checks duplicates, groups by TK nhập (for BK/M25),
    and groups by (TK nhập, item_code) (for MaXuat.xlsx).
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")

    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb['Sheet1'] if 'Sheet1' in wb.sheetnames else wb.active

    do_code = ""
    for r in range(1, 7):
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or '')
            m = re.search(r'EXP\d+-\d+', val)
            if m:
                do_code = m.group(0)
                break
        if do_code:
            break

    header_row = -1
    for r in range(1, 15):
        val = str(ws.cell(r, 2).value or '')
        if 'IMPORT' in val.upper() or 'TK NHẬP' in val.upper():
            header_row = r
            break

    if header_row == -1:
        raise ValueError("Could not find table header in Delivery Order (Row with IMPORT CD / TK nhập)")

    items = []
    consignee = ""
    total_packages = 0
    package_unit = ""
    total_gw = 0.0
    total_pcs = 0

    for r in range(header_row + 1, ws.max_row + 1):
        col1 = str(ws.cell(r, 1).value or '').strip()
        col2 = ws.cell(r, 2).value

        # Match TOTAL: row first (contains weight and package unit like 10.4KGM/3CT)
        if col1.upper().startswith('TOTAL:'):
            val2 = str(ws.cell(r, 2).value or '')
            m = re.search(r'(\d+(?:\.\d+)?)\s*KGM\s*/\s*(\d+)\s*([A-Za-z]+)', val2, re.IGNORECASE)
            if m:
                if not total_gw:
                    total_gw = float(m.group(1))
                if not total_packages:
                    total_packages = int(m.group(2))
                if not package_unit:
                    package_unit = m.group(3).upper()

            if not package_unit:
                for c in range(3, ws.max_column + 1):
                    cval = str(ws.cell(r, c).value or '').strip().upper()
                    if cval in ('PAL', 'CT', 'PKG', 'BOX', 'PP'):
                        package_unit = cval
                        break
            continue

        # Match TỔNG row
        if col1.upper() == 'TỔNG' or col1.upper() == 'TOTAL':
            pcs = ws.cell(r, 5).value
            if pcs is not None:
                try:
                    total_pcs = int(float(pcs))
                except (ValueError, TypeError):
                    pass
            pkgs = ws.cell(r, 7).value
            if pkgs is not None:
                try:
                    total_packages = int(float(pkgs))
                except (ValueError, TypeError):
                    pass
            gw = ws.cell(r, 8).value
            if gw is not None:
                try:
                    total_gw = float(gw)
                except (ValueError, TypeError):
                    pass
            continue

        if 'Người nhận:' in col1 or 'Consignee:' in col1:
            consignee = str(ws.cell(r, 2).value or '').strip()
            continue

        # Item row
        if col2 is not None:
            tk_nhap = str(col2).strip()
            if tk_nhap and tk_nhap.isdigit() and len(tk_nhap) >= 10:
                item_code = str(ws.cell(r, 3).value or '').strip()
                desc = str(ws.cell(r, 4).value or '').strip()
                qty = ws.cell(r, 5).value or 0
                try:
                    qty = int(float(qty))
                except (ValueError, TypeError):
                    qty = 0
                unit = str(ws.cell(r, 6).value or 'PCS').strip()

                row_pkgs = ws.cell(r, 7).value
                row_gw = ws.cell(r, 8).value
                if row_pkgs and not total_packages:
                    try:
                        total_packages = int(float(row_pkgs))
                    except (ValueError, TypeError):
                        pass
                if row_gw and not total_gw:
                    try:
                        total_gw = float(row_gw)
                    except (ValueError, TypeError):
                        pass

                items.append({
                    'tk_nhap': tk_nhap,
                    'item_code': item_code,
                    'description': desc,
                    'quantity': qty,
                    'unit': unit,
                    'row': r
                })

    # If package unit wasn't found in TOTAL: line, check columns or default
    if not package_unit:
        for r in range(header_row + 1, min(header_row + 10, ws.max_row + 1)):
            for c in range(1, ws.max_column + 1):
                val = str(ws.cell(r, c).value or '')
                m = re.search(r'\d+\s*(PAL|CT|PKG|BOX)', val, re.IGNORECASE)
                if m:
                    package_unit = m.group(1).upper()
                    break
            if package_unit:
                break

    display_unit = 'PP' if package_unit == 'PAL' else ('CT' if package_unit == 'CT' else (package_unit or 'PP'))

    # Deduplicate and aggregate by TK nhập
    grouped = {}
    duplicates = []

    for it in items:
        tk = it['tk_nhap']
        if tk in grouped:
            duplicates.append(it)
            grouped[tk]['quantity'] += it['quantity']
            existing_short = grouped[tk]['short_name']
            new_short = get_short_product_name(it['description'])
            if existing_short == 'Bộ lọc' and new_short != 'Bộ lọc':
                grouped[tk]['short_name'] = new_short
                grouped[tk]['description'] = it['description']
        else:
            short_name = get_short_product_name(it['description'])
            grouped[tk] = {
                'tk_nhap': tk,
                'item_code': it['item_code'],
                'description': it['description'],
                'short_name': short_name,
                'quantity': it['quantity'],
                'unit': it['unit']
            }

    # Deduplicate and aggregate by (TK nhập, mã liệu) for MaXuat.xlsx
    ma_xuat_grouped = {}
    for it in items:
        key = (it['tk_nhap'], it['item_code'])
        if key in ma_xuat_grouped:
            ma_xuat_grouped[key]['quantity'] += it['quantity']
        else:
            ma_xuat_grouped[key] = {
                'tk_nhap': it['tk_nhap'],
                'item_code': it['item_code'],
                'quantity': it['quantity'],
            }

    calculated_pcs = sum(it['quantity'] for it in grouped.values())
    if not total_pcs:
        total_pcs = calculated_pcs

    return {
        'filepath': filepath,
        'filename': os.path.basename(filepath),
        'do_code': do_code,
        'consignee': consignee,
        'total_packages': total_packages,
        'package_unit': package_unit,
        'display_unit': display_unit,
        'package_str': f"{total_packages} {display_unit}",
        'total_gw': total_gw,
        'total_pcs': total_pcs,
        'raw_items_count': len(items),
        'raw_items': items,
        'grouped_items': list(grouped.values()),
        'ma_xuat_items': list(ma_xuat_grouped.values()),
        'duplicates_count': len(duplicates),
        'duplicates': duplicates
    }
