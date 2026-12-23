"""
AutoHotkey v2.0 fillScript.ahk generator.
"""
import os
import re
from datetime import datetime, timedelta

from config import EXPORTER_NAME, EXPORTER_ADDRESS
from core.utils import to_date_obj
from data import get_hs_code


def _ahk_escape(val):
    """Escape double quotes for AutoHotkey v2 string literals."""
    return str(val or '').replace('"', '`"')


def generate_fill_script_ahk(delivery_info, booking_info, invoice_info, pl_info, chosen_date, output_path):
    """
    Generates fillScript.ahk (AutoHotkey v2.0) combining data from:
      - delivery_info (DO)
      - booking_info (Booking/AWB)
      - invoice_info (Invoice PDF: importer name/address, ship_to_iso)
      - pl_info (Packing List PDF: total_volume_m3)
      - chosen_date (document date)
    """
    dt_start = to_date_obj(chosen_date)
    carrier = str(booking_info.get('carrier', '')).upper()

    start_date_str = dt_start.strftime('%d%m%Y')
    if 'FEDEX' in carrier:
        start_hour = '12'
        end_date_str = start_date_str
        end_hour = '17'
    else:
        start_hour = '08'
        end_date_str = (dt_start + timedelta(days=1)).strftime('%d%m%Y')
        end_hour = '12'

    bk_no = str(booking_info.get('bk_no', '')).strip()
    hawb = str(booking_info.get('hawb', '') or '').strip()

    qty_by_name = {}
    for it in delivery_info.get('grouped_items', []):
        sname = str(it.get('short_name', '')).strip()
        if not sname or 'pallet' in sname.lower():
            continue
        qty_by_name[sname] = qty_by_name.get(sname, 0) + (it.get('quantity', 0) or 0)

    if qty_by_name:
        ten_hang = max(qty_by_name.items(), key=lambda x: x[1])[0].upper()
    else:
        items = delivery_info.get('grouped_items', [])
        ten_hang = str(items[0].get('short_name', '')).upper() if items else ''

    ma_hs = get_hs_code(ten_hang, default='') or ''
    iso_code = str((invoice_info or {}).get('ship_to_iso', '')).strip().upper()

    flight_date = str(booking_info.get('flight_date', '')).strip()
    flight = str(booking_info.get('flight', '')).strip()
    if '/' in flight_date:
        ptvc_ngay = flight_date
    else:
        base_fl = flight_date or flight
        next_day_tag = (dt_start + timedelta(days=1)).strftime('%d%b').upper()
        ptvc_ngay = f"{base_fl}/{next_day_tag}" if base_fl else next_day_tag

    ngay_ptvc_di = (dt_start + timedelta(days=1)).strftime('%d%m%Y')
    if '/' in ptvc_ngay:
        day_part = ptvc_ngay.split('/')[-1].strip()
        m_dt = re.match(r'^(\d{1,2})([A-Za-z]{3})', day_part)
        if m_dt:
            try:
                parsed_dep = datetime.strptime(f"{m_dt.group(1).zfill(2)}{m_dt.group(2)}{dt_start.year}", "%d%b%Y")
                ngay_ptvc_di = parsed_dep.strftime('%d%m%Y')
            except ValueError:
                pass

    importer_name = str((invoice_info or {}).get('importer_name', '')).strip()
    importer_address = str((invoice_info or {}).get('importer_address', '')).strip()

    pkg_str = str(delivery_info.get('package_str', '1 PP')).strip()
    m_pkg = re.search(r'(\d+)\s*([A-Za-z]+)', pkg_str)
    pkg_cnt = m_pkg.group(1) if m_pkg else '1'
    pkg_unit = m_pkg.group(2).lower() if m_pkg else 'pp'

    gw = float(delivery_info.get('total_gw', 0) or 0)
    gw_str = str(int(gw)) if gw.is_integer() else str(round(gw, 2))

    vol = float((pl_info or {}).get('total_volume_m3', 0) or 0)
    vol_str = str(round(vol, 2))

    if hawb:
        hawb_block = (
            '\tsend "{tab}"\n\n'
            f'\tsend "HAWB: {_ahk_escape(hawb)}"\n\n'
            '\tsend "{tab}{tab}{tab}{tab}{tab}{tab}{tab}"'
        )
    else:
        hawb_block = '\tsend "{tab}{delete}{tab}{tab}{tab}{tab}{tab}{tab}{tab}"'

    script_content = f'''#Requires AutoHotkey v2.0
#SingleInstance Force
SendMode "Input"
SetTitleMatchMode 2

DetectHiddenWindows true
myTitle := A_ScriptFullPath " ahk_class AutoHotkey"

for hwnd in WinGetList("ahk_class AutoHotkey") {{
    if (hwnd != WinExist(myTitle))
        WinClose(hwnd)
}}

F4::{{
\t; ngày bắt đầu vận chuyển (ngày làm chứng từ)
\tsend "{_ahk_escape(start_date_str)}"

\tsend "{{tab}}^a{{Delete}}"

\t; giờ bắt đầu vận chuyển
\tsend "{_ahk_escape(start_hour)}"

\tsend "{{tab}}"

\t; ngày kết thúc vận chuyển
\tsend "{_ahk_escape(end_date_str)}"

\tsend "{{tab}}^a{{Delete}}"

\t; giờ kết thúc vận chuyển
\tsend "{_ahk_escape(end_hour)}"

\tsend "{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}^a{{Delete}}"
\tsend "DINH KEM BANG KE SO . DONG CHUNG XE VOI TO KHAI"
\tsend "{{tab}}^a{{Delete}}"

\t; số bk
\tsend "{_ahk_escape(bk_no)}"

\tsend "{{tab}}{{tab}}^a{{Delete}}"

\t; tên hàng
\tsend "{_ahk_escape(ten_hang)}"

\tsend "{{tab}}^a{{Delete}}"

\t; mã hs
\tsend "{_ahk_escape(ma_hs)}"

{hawb_block}

\t; mã iso của nước ship đến
\tsend "{_ahk_escape(iso_code)}"

\tsend "ZZZ"
\tsend "{{tab}}{{tab}}{{tab}}^a{{Delete}}"

\t; ptvc / ngày
\tsend "{_ahk_escape(ptvc_ngay)}"

\tsend "{{tab}}{{tab}}"

\t; ngày ptvc đi
\tsend "{_ahk_escape(ngay_ptvc_di)}"

\tsend "{{tab}}{{tab}}"

\t; tên người nhập khẩu
\tsend "{_ahk_escape(importer_name)}"

\tsend "{{tab}}"

\t; địa chỉ người nhập khẩu
\tsend "{_ahk_escape(importer_address)}"

\tsend "{{tab}}{{tab}}"
\tsend "{_ahk_escape(EXPORTER_NAME)}"
\tsend "{{tab}}"
\tsend "{_ahk_escape(EXPORTER_ADDRESS)}"
\tsend "{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}{{tab}}"

\t; số lượng kiện
\tsend "{_ahk_escape(pkg_cnt)}"

\tsend "{{tab}}"

\t; đơn vị kiện ct / pp
\tsend "{_ahk_escape(pkg_unit)}"

\tsend "{{tab}}"

\t; gw (kgs)
\tsend "{_ahk_escape(gw_str)}"

\tsend "{{tab}}"
\tsend "kgm"
\tsend "{{tab}}"

\t; thể tích
\tsend "{_ahk_escape(vol_str)}"

\tsend "{{tab}}"
\tsend "mtq"
\tsend "{{tab}}"
}}
'''

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8-sig') as f:
        f.write(script_content)

    return output_path
