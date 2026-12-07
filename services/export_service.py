"""
Export workflow orchestration service (DO + Booking/AWB + Invoice + PL -> BK, Mau25, MaXuat, CV, AHK).
"""
import os

from config import (
    OUT_BK_FILENAME,
    OUT_MAU25_FILENAME,
    OUT_MAXUAT_FILENAME,
    OUT_CV_DONG_GHEP_FILENAME,
    OUT_AHK_FILENAME,
)
from core.extractors import (
    parse_delivery_order,
    parse_booking_awb,
    parse_invoice_pdf,
    parse_packing_list_pdf,
)
from core.validator import validate_shipment_data
from core.generators import (
    generate_bk_excel,
    generate_mau25_excel,
    generate_ma_xuat_excel,
    generate_cv_dong_ghep_docx,
    generate_fill_script_ahk,
)


def analyze_export_shipment(do_path, bk_path, inv_path=None, pl_path=None, ref_date=None):
    """Parse all export input files and run quality-control validation."""
    delivery_info = parse_delivery_order(do_path)
    booking_info = parse_booking_awb(bk_path, ref_date=ref_date)
    val_report = validate_shipment_data(delivery_info, booking_info)
    invoice_info = parse_invoice_pdf(inv_path) if (inv_path and os.path.exists(inv_path)) else None
    pl_info = parse_packing_list_pdf(pl_path) if (pl_path and os.path.exists(pl_path)) else None

    return {
        'delivery_info': delivery_info,
        'booking_info': booking_info,
        'val_report': val_report,
        'invoice_info': invoice_info,
        'pl_info': pl_info,
    }


def generate_export_documents(
    delivery_info,
    booking_info,
    chosen_date,
    output_dir,
    invoice_info=None,
    pl_info=None,
    bk_template_path=None,
    mau25_template_path=None,
    maxuat_template_path=None,
    cv_template_path=None,
):
    """
    Generate all export documents into output_dir and return a dict of generated file paths.
    """
    os.makedirs(output_dir, exist_ok=True)

    bk_out = os.path.join(output_dir, OUT_BK_FILENAME)
    m25_out = os.path.join(output_dir, OUT_MAU25_FILENAME)
    maxuat_out = os.path.join(output_dir, OUT_MAXUAT_FILENAME)
    cv_out = os.path.join(output_dir, OUT_CV_DONG_GHEP_FILENAME)
    ahk_out = os.path.join(output_dir, OUT_AHK_FILENAME)

    generate_bk_excel(delivery_info, booking_info, chosen_date, bk_out, base_template_path=bk_template_path)
    generate_mau25_excel(delivery_info, booking_info, chosen_date, m25_out, base_template_path=mau25_template_path)
    generate_ma_xuat_excel(delivery_info, chosen_date, maxuat_out, base_template_path=maxuat_template_path)
    cv_res = generate_cv_dong_ghep_docx(delivery_info, cv_out, base_template_path=cv_template_path)

    ahk_res = None
    if invoice_info or pl_info:
        ahk_res = generate_fill_script_ahk(
            delivery_info,
            booking_info,
            invoice_info,
            pl_info,
            chosen_date,
            ahk_out,
        )

    return {
        'bk': bk_out,
        'mau25': m25_out,
        'maxuat': maxuat_out,
        'cv': cv_res,
        'ahk': ahk_res,
    }
