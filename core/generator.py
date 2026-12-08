"""
Backward-compatible shim re-exporting all generators from core.generators.
"""
from core.generators import (
    to_date_obj,
    find_last_data_row,
    generate_bk_excel,
    generate_mau25_excel,
    generate_ma_xuat_excel,
    generate_nhapkho_excel,
    generate_cv_dong_ghep_docx,
    generate_cv_chia_tach_docx,
    generate_fill_script_ahk,
    split_congvan_pdf,
)

__all__ = [
    'to_date_obj',
    'find_last_data_row',
    'generate_bk_excel',
    'generate_mau25_excel',
    'generate_ma_xuat_excel',
    'generate_nhapkho_excel',
    'generate_cv_dong_ghep_docx',
    'generate_cv_chia_tach_docx',
    'generate_fill_script_ahk',
    'split_congvan_pdf',
]
