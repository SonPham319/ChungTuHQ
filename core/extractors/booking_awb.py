"""
Booking Confirmation & Air Waybill (AWB) extractor (PDF & Excel, with UPS 1Z barcode support).
"""
import os
import re
from datetime import datetime
import openpyxl
import pdfplumber

from core.utils import to_date_obj

try:
    import pypdfium2 as pdfium
    from pyzbar.pyzbar import decode as decode_barcode
    HAS_BARCODE = True
except ImportError:
    HAS_BARCODE = False


def parse_booking_awb(filepath, ref_date=None):
    """
    Reads tables and text from PDF or Excel Booking Confirmation / AWB files.
    Extracts carrier, SỐ BK (MAWB/Tracking/Waybill), flight, warehouse, GW, PKG.
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")

    fl = filepath.lower()
    info = {
        'filepath': filepath,
        'filename': os.path.basename(filepath),
        'file_type': 'excel' if fl.endswith(('.xlsx', '.xls')) else 'pdf',
        'carrier': 'AIR',
        'bk_no': '',
        'hawb': '',
        'flight': '',
        'flight_date': '',
        'warehouse': '',
        'pkg': None,
        'gw': None
    }

    if info['file_type'] == 'excel':
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
        for r in range(1, min(ws.max_row + 1, 30)):
            for c in range(1, min(ws.max_column + 1, 25)):
                val = str(ws.cell(r, c).value or '').strip()
                val_u = val.upper()
                if 'MAWB' in val_u and not info['bk_no']:
                    below = str(ws.cell(r + 1, c).value or '').strip()
                    if below and (re.search(r'\d{3}-\d+', below) or len(below) >= 8):
                        info['bk_no'] = below
                if 'HAWB' in val_u and not info['hawb']:
                    below = str(ws.cell(r + 1, c).value or '').strip()
                    if below and len(below) >= 4:
                        info['hawb'] = below
                if 'FLIGHT' in val_u and not info['flight']:
                    below = str(ws.cell(r + 1, c).value or '').strip()
                    if below:
                        info['flight_date'] = below
                        info['flight'] = below.split('/')[0].strip()
                if val_u == 'WAREHOUSE' and not info['warehouse']:
                    below = str(ws.cell(r + 1, c).value or '').strip()
                    if below.upper() == 'ACS':
                        info['warehouse'] = 'ACSV'
                    else:
                        info['warehouse'] = below
                if val_u == 'PKG' and info['pkg'] is None:
                    info['pkg'] = ws.cell(r + 1, c).value
                if (val_u == 'GW' or val_u == 'G.W') and info['gw'] is None:
                    info['gw'] = ws.cell(r + 1, c).value

        if info['flight_date'] and not re.search(r'[A-Za-z]', info['flight_date'].split('/')[-1]):
            dt_ref = to_date_obj(ref_date) if ref_date else datetime.now()
            ref_month = dt_ref.strftime('%b').upper()
            info['flight_date'] = f"{info['flight_date']}{ref_month}"

        info['carrier'] = 'AIR'
        return info

    # PDF Parsing
    full_text = ""
    with pdfplumber.open(filepath) as pdf:
        for p in pdf.pages:
            t = p.extract_text()
            if t:
                full_text += "\n" + t

    ft_upper = full_text.upper()

    if 'FEDEX' in ft_upper or 'FEDERAL EXPRESS' in ft_upper:
        info['carrier'] = 'FEDEX'
        info['warehouse'] = 'FEDEX'
        info['flight'] = 'FX6002'
        info['flight_date'] = 'FX6002'
        m = re.search(r'TRK#?\s*([\d\s]{12,18})', full_text)
        if m:
            info['bk_no'] = m.group(1).replace(' ', '').strip()
        else:
            m = re.search(r'(\d{4}\s+\d{4}\s+\d{4})', full_text)
            if m:
                info['bk_no'] = m.group(1).replace(' ', '').strip()

        m_wgt = re.search(r'TOTWGT:\s*([\d\.]+)\s*KG', full_text, re.IGNORECASE)
        if m_wgt:
            info['gw'] = float(m_wgt.group(1))

    elif 'MYDHL+' in ft_upper or 'DHL' in ft_upper:
        info['carrier'] = 'DHL'
        info['warehouse'] = 'DHL'
        info['flight'] = '8K0525'
        info['flight_date'] = '8K0525'
        m = re.search(r'WAYBILL\s*([\d\s]{10,15})', full_text, re.IGNORECASE)
        if m:
            info['bk_no'] = m.group(1).replace(' ', '').strip()

        m_wgt = re.search(r'([\d\.]+)\s*kg\s+(\d+/\d+|\d+)', full_text)
        if m_wgt:
            info['gw'] = float(m_wgt.group(1))

    elif 'UPS' in ft_upper:
        info['carrier'] = 'UPS'
        if 'AIR SHIPMENT - BOOKING CONFIRMATION' in ft_upper or 'AIR EXPORT BOOKING' in ft_upper:
            info['carrier'] = 'AIR'
            m_mawb = re.search(r'MAWB:\s*([\d\s\-]+)', full_text)
            if m_mawb:
                info['bk_no'] = m_mawb.group(1).replace(' ', '').strip()
            m_hawb = re.search(r'HAWB(?:\s*No\.?)?\s*[:#]\s*([A-Za-z0-9\-]+)', full_text, re.IGNORECASE)
            if m_hawb:
                info['hawb'] = m_hawb.group(1).strip()
            m_fl = re.search(r'Flight\s*(?:\(estimated\))?:\s*([A-Za-z0-9]+)(?:\s*/\s*([0-9A-Za-z\s]+))?', full_text, re.IGNORECASE)
            if m_fl:
                info['flight'] = m_fl.group(1).strip()
                date_part = m_fl.group(2).strip().split('Connecting')[0].replace(' ', '') if m_fl.group(2) else ''
                info['flight_date'] = f"{info['flight']}/{date_part}" if date_part else info['flight']
            m_term = re.search(r'Loading terminal:\s*([A-Za-z0-9]+)', full_text, re.IGNORECASE)
            if m_term:
                info['warehouse'] = m_term.group(1).strip()
            m_qty = re.search(r'Quantity:\s*(\d+)\s*PACKAGES\s*([\d\.]+)\s*kgs', full_text, re.IGNORECASE)
            if m_qty:
                info['pkg'] = int(m_qty.group(1))
                info['gw'] = float(m_qty.group(2))
        else:
            info['warehouse'] = 'UPS'
            info['flight'] = '5X0074'
            info['flight_date'] = '5X0074'
            m_1z = re.search(r'\b(1Z[0-9A-Z]{16})\b', full_text)
            if m_1z:
                info['bk_no'] = m_1z.group(1)
            elif HAS_BARCODE:
                try:
                    pdf_doc = pdfium.PdfDocument(filepath)
                    for page_idx in range(len(pdf_doc)):
                        page = pdf_doc[page_idx]
                        img = page.render(scale=2).to_pil()
                        barcodes = decode_barcode(img)
                        for b in barcodes:
                            b_str = b.data.decode('utf-8', errors='ignore')
                            if b_str.startswith('1Z') and len(b_str) == 18:
                                info['bk_no'] = b_str
                                break
                        if info['bk_no']:
                            break
                except Exception:
                    pass

    # Generic fallback for HAWB in any PDF booking/AWB
    if not info['hawb']:
        m_hawb = re.search(r'HAWB(?:\s*No\.?)?\s*[:#]\s*([A-Za-z0-9\-]+)', full_text, re.IGNORECASE)
        if m_hawb:
            info['hawb'] = m_hawb.group(1).strip()

    return info
