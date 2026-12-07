"""
Customs Declaration (Tờ khai Hải quan - ToKhaiHQ*.xls) extractor.
"""
import re
import xlrd


def extract_tokhai_item_code(desc):
    """
    Extract item code / model from customs goods description:
      1. Model: ...
      2. P/N: ...
      3. Code before #& (e.g. MA284.LBIC.001#&...)
    """
    desc = str(desc or '').strip()
    m = re.search(r'Model:\s*([A-Za-z0-9\._\-]+)', desc, re.I)
    if m:
        return m.group(1).strip(' ,;')
    m = re.search(r'P/N\s*:\s*([A-Za-z0-9\._\-]+)', desc, re.I)
    if m:
        return m.group(1).strip(' ,;')
    m = re.match(r'^([A-Za-z0-9\._\-]+)#&', desc)
    if m:
        return m.group(1).strip()
    return desc.split(',')[0].strip()


def parse_tokhai_hq_xls(filepath):
    """
    Parses an export customs declaration Excel file (ToKhaiHQ...xls)
    for bonded warehouse import:
      - Declaration header (so_tk, loai_hinh, ngay_dk, hai_quan, so_van_don, so_luong_kien, trong_luong)
      - Line items (item_code, hs_code, quantity, unit, description)
    """
    wb = xlrd.open_workbook(filepath)
    sheet_name = 'TKX' if 'TKX' in wb.sheet_names() else wb.sheet_names()[0]
    s = wb.sheet_by_name(sheet_name)

    info = {
        'filepath': filepath,
        'so_tk': '',
        'loai_hinh': '',
        'ngay_dk': '',
        'ngay_dk_raw': '',
        'hai_quan': '',
        'nguoi_xk_ma': '',
        'nguoi_xk_ten': '',
        'so_van_don': '',
        'so_luong_kien': '',
        'pkg_count': 1,
        'pkg_unit': 'PP',
        'trong_luong_str': '',
        'trong_luong_kg': 0.0,
        'items': [],
        'total_pcs': 0,
        'ten_hang': 'Ăng ten'
    }

    # 1. Header scan
    for r in range(min(s.nrows, 60)):
        for c in range(s.ncols):
            val = str(s.cell_value(r, c)).strip()
            if val == 'Số tờ khai' and not info['so_tk']:
                for c2 in range(c + 1, min(c + 10, s.ncols)):
                    v = s.cell_value(r, c2)
                    if str(v).strip():
                        info['so_tk'] = str(int(v)) if isinstance(v, float) else str(v).strip()
                        break
            elif 'Mã loại hình' in val and not info['loai_hinh']:
                for c2 in range(c + 1, min(c + 10, s.ncols)):
                    v = str(s.cell_value(r, c2)).strip()
                    if v:
                        m = re.match(r'^([A-Za-z0-9]+)', v)
                        if m:
                            info['loai_hinh'] = m.group(1)
                        break
            elif val == 'Ngày đăng ký' and not info['ngay_dk']:
                for c2 in range(c + 1, min(c + 10, s.ncols)):
                    v = str(s.cell_value(r, c2)).strip()
                    if v:
                        info['ngay_dk_raw'] = v
                        m = re.search(r'(\d{2}/\d{2}/\d{4})', v)
                        if m:
                            info['ngay_dk'] = m.group(1)
                        break
            elif val == 'Tên cơ quan Hải quan tiếp nhận tờ khai' and not info['hai_quan']:
                for c2 in range(c + 1, min(c + 10, s.ncols)):
                    v = str(s.cell_value(r, c2)).strip()
                    if v:
                        info['hai_quan'] = v
                        break
            elif val == 'Số vận đơn' and not info['so_van_don']:
                for c2 in range(c + 1, min(c + 10, s.ncols)):
                    v = s.cell_value(r, c2)
                    if str(v).strip():
                        info['so_van_don'] = str(int(v)) if isinstance(v, float) else str(v).strip()
                        break
            elif val == 'Số lượng' and not info['so_luong_kien'] and r < 45:
                v_cnt = s.cell_value(r, c + 1) or s.cell_value(r, c + 5) or ''
                cnt_str = str(int(v_cnt)) if isinstance(v_cnt, (int, float)) else str(v_cnt).strip()
                v_u = ''
                for c_u in range(c + 2, min(c + 12, s.ncols)):
                    cand = str(s.cell_value(r, c_u)).strip()
                    if cand in ('PP', 'PK', 'CT', 'PLT', 'PCE', 'KGM'):
                        v_u = cand
                        break
                info['pkg_count'] = int(cnt_str) if cnt_str.isdigit() else 1
                info['pkg_unit'] = v_u or 'PP'
                info['so_luong_kien'] = f"{cnt_str} {v_u}".strip()
            elif 'Tổng trọng lượng hàng' in val and not info['trong_luong_str']:
                for c2 in range(c + 1, min(c + 10, s.ncols)):
                    v = str(s.cell_value(r, c2)).strip()
                    if v and not v.startswith('-'):
                        info['trong_luong_str'] = v
                        clean_w = v.replace('.', '').replace(',', '.')
                        try:
                            info['trong_luong_kg'] = float(clean_w)
                        except Exception:
                            info['trong_luong_kg'] = 0.0
                        break

    # 2. Line items scan
    r = 0
    stt = 1
    while r < s.nrows:
        for c in range(min(s.ncols, 5)):
            if str(s.cell_value(r, c)).strip() == 'Mã số hàng hóa':
                hs_code = ''
                for c_hs in range(c + 1, min(c + 10, s.ncols)):
                    cand = str(s.cell_value(r, c_hs)).strip()
                    if cand.isdigit() and len(cand) >= 4:
                        hs_code = cand
                        break
                desc = ''
                qty = 0
                unit = 'PCE'
                for r2 in range(r + 1, min(r + 15, s.nrows)):
                    for c_d in range(min(s.ncols, 5)):
                        if str(s.cell_value(r2, c_d)).strip() == 'Mô tả hàng hóa':
                            desc = str(s.cell_value(r2, c_d + 3) or s.cell_value(r2, c_d + 5) or '').strip()
                    for c_q in range(s.ncols):
                        if str(s.cell_value(r2, c_q)).strip() == 'Số lượng (1)':
                            q_val = s.cell_value(r2, c_q + 2)
                            u_val = str(s.cell_value(r2, c_q + 10) or s.cell_value(r2, c_q + 8) or 'PCE').strip()
                            if isinstance(q_val, (int, float)):
                                qty = float(q_val)
                            else:
                                clean_q = str(q_val).replace('.', '').replace(',', '.')
                                qty = float(clean_q) if clean_q else 0
                            unit = u_val
                item_code = extract_tokhai_item_code(desc)
                info['items'].append({
                    'stt': stt,
                    'item_code': item_code,
                    'hs_code': hs_code,
                    'description': desc,
                    'quantity': int(qty) if qty.is_integer() else qty,
                    'unit': unit
                })
                stt += 1
                r = r2
                break
        r += 1

    info['total_pcs'] = sum(it['quantity'] for it in info['items'])

    # Determine main product name
    hs_counts = {}
    for it in info['items']:
        prefix = it['hs_code'][:4]
        hs_counts[prefix] = hs_counts.get(prefix, 0) + it['quantity']
    if hs_counts:
        top_hs = max(hs_counts.items(), key=lambda x: x[1])[0]
        if top_hs == '8517':
            info['ten_hang'] = 'Ăng ten'
        elif top_hs == '8544':
            info['ten_hang'] = 'Cáp đồng trục'
        elif top_hs == '8536':
            info['ten_hang'] = 'Đầu nối'
        else:
            info['ten_hang'] = 'Ăng ten'

    return info
