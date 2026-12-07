"""
Import workflow orchestration service (ToKhaiHQ*.xls -> CV CHIA TÁCH & NhapKho.xlsx).
"""
import os
import re

from config import OUT_CV_CHIA_TACH_FILENAME, OUT_NHAPKHO_FILENAME
from core.extractors import parse_tokhai_hq_xls
from core.generators import generate_cv_chia_tach_docx, generate_nhapkho_excel


def analyze_import_tokhai(tokhai_path):
    """Parse customs declaration Excel file."""
    return parse_tokhai_hq_xls(tokhai_path)


def apply_import_overrides(tokhai_info, ten_hang=None, so_luong_kien=None, weight_str=None):
    """Apply optional manual user edits to tokhai_info in place."""
    if ten_hang:
        tokhai_info['ten_hang'] = ten_hang
    if so_luong_kien:
        tokhai_info['so_luong_kien'] = so_luong_kien
        m_pkg = re.match(r'(\d+)\s*([A-Za-z]+)?', so_luong_kien)
        if m_pkg:
            tokhai_info['pkg_count'] = int(m_pkg.group(1))
            if m_pkg.group(2):
                tokhai_info['pkg_unit'] = m_pkg.group(2).upper()
    if weight_str:
        tokhai_info['trong_luong_str'] = weight_str
        clean_w = weight_str.replace('.', '').replace(',', '.')
        try:
            tokhai_info['trong_luong_kg'] = float(clean_w)
        except ValueError:
            pass
    return tokhai_info


def generate_import_documents(
    tokhai_info,
    plhd_num,
    import_date,
    output_dir,
    cv_template_path=None,
    nhapkho_template_path=None,
):
    """Generate CV CHIA TÁCH and NhapKho.xlsx into output_dir."""
    os.makedirs(output_dir, exist_ok=True)

    cv_out = os.path.join(output_dir, OUT_CV_CHIA_TACH_FILENAME)
    nk_out = os.path.join(output_dir, OUT_NHAPKHO_FILENAME)

    generate_cv_chia_tach_docx(tokhai_info, import_date, cv_out, base_template_path=cv_template_path)
    generate_nhapkho_excel(tokhai_info, plhd_num, import_date, nk_out, base_template_path=nhapkho_template_path)

    return {
        'cv': cv_out,
        'nhapkho': nk_out,
    }
