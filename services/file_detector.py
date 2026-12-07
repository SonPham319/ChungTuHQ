"""
Auto-detection utilities for Export and Import shipment folders.
"""
import os
import re


def detect_export_files(directory):
    """
    Detect DO, Booking/AWB, Invoice, and Packing List files in a directory.
    Returns (do_path, bk_path, inv_path, pl_path).
    """
    if not directory or not os.path.isdir(directory):
        return None, None, None, None
    try:
        files = sorted([f for f in os.listdir(directory) if not f.startswith('~') and not f.startswith('.')])
    except Exception:
        return None, None, None, None

    do_path = None
    bk_path = None
    inv_path = None
    pl_path = None

    # Look for DO excel
    for f in files:
        fl = f.lower()
        if fl.endswith(('.xlsx', '.xls')):
            if 'delivery' in fl or 'phiếu' in fl or 'phieu' in fl or 'do' in fl:
                do_path = os.path.join(directory, f)
                break
    if not do_path:
        for f in files:
            fl = f.lower()
            if (fl.endswith(('.xlsx', '.xls'))
                    and 'bk' not in fl
                    and 'mẫu 25' not in fl
                    and 'mau 25' not in fl
                    and 'booking' not in fl
                    and 'maxuat' not in fl):
                do_path = os.path.join(directory, f)
                break

    # Look for Booking / AWB
    for f in files:
        fl = f.lower()
        if fl.endswith(('.pdf', '.xlsx', '.xls')):
            if 'booking' in fl or 'awb' in fl or 'bkg' in fl:
                bk_path = os.path.join(directory, f)
                break

    # Look for Packing List (PL ...pdf)
    for f in files:
        fl = f.lower()
        if fl.endswith('.pdf') and (fl.startswith(('pl ', 'pl_', 'pl-')) or 'packing' in fl):
            pl_path = os.path.join(directory, f)
            break

    # Look for Invoice PDF (PDF that is not Booking/AWB and not Packing List)
    for f in files:
        fl = f.lower()
        if fl.endswith('.pdf'):
            if ('booking' in fl or 'awb' in fl or 'bkg' in fl
                    or fl.startswith(('pl ', 'pl_', 'pl-')) or 'packing' in fl):
                continue
            inv_path = os.path.join(directory, f)
            break

    return do_path, bk_path, inv_path, pl_path


def detect_import_tokhai(directory):
    """Find customs declaration Excel file in an import shipment directory."""
    if not directory or not os.path.isdir(directory):
        return None
    try:
        files = sorted([f for f in os.listdir(directory) if not f.startswith('~') and not f.startswith('.')])
    except Exception:
        return None

    for f in files:
        fl = f.lower()
        if fl.endswith(('.xls', '.xlsx')) and ('tokhai' in fl or 'tờ khai' in fl or 'to khai' in fl):
            return os.path.join(directory, f)

    for f in files:
        fl = f.lower()
        if fl.endswith(('.xls', '.xlsx')) and not fl.startswith('nhapkho') and not fl.startswith('bk'):
            return os.path.join(directory, f)

    return None


def extract_plhd_from_folder(folder_name):
    """Extract PLHĐ number from folder name (e.g. IMP26-359-... -> '359')."""
    if not folder_name:
        return None
    m = re.search(r'IMP26-(\d+)', str(folder_name))
    return m.group(1) if m else None
