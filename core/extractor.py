"""
Backward-compatible shim re-exporting all extractors from core.extractors.
"""
from core.extractors import (
    clean_desc,
    get_short_product_name,
    parse_delivery_order,
    parse_booking_awb,
    parse_invoice_pdf,
    parse_packing_list_pdf,
    extract_tokhai_item_code,
    parse_tokhai_hq_xls,
    is_blank_page,
    analyze_congvan_pdf,
)

__all__ = [
    'clean_desc',
    'get_short_product_name',
    'parse_delivery_order',
    'parse_booking_awb',
    'parse_invoice_pdf',
    'parse_packing_list_pdf',
    'extract_tokhai_item_code',
    'parse_tokhai_hq_xls',
    'is_blank_page',
    'analyze_congvan_pdf',
]
