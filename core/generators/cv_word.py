"""
Word document generators:
  - CV ĐÓNG GHÉP 2026BT-VHD.docx (Export consolidation notice)
  - CV CHIA TÁCH 2026BT-VHD.docx (Import split goods notice)
"""
import os
import re
import unicodedata
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_CELL_VERTICAL_ALIGNMENT

from config import CV_DONG_GHEP_TEMPLATE_PATH, CV_CHIA_TACH_TEMPLATE_PATH
from core.utils import to_date_obj


def generate_cv_dong_ghep_docx(delivery_info, output_path, base_template_path=None):
    """
    Generates 'CV ĐÓNG GHÉP 2026BT-VHD.docx' if there are 2 or more distinct
    import declaration numbers (Số TK nhập).
    Returns output_path if generated, or None if skipped (only 1 TK nhập).
    """
    items = delivery_info.get('grouped_items', [])
    distinct_tk = set(it.get('tk_nhap') for it in items if it.get('tk_nhap'))
    if len(distinct_tk) < 2:
        return None

    if not base_template_path:
        base_template_path = CV_DONG_GHEP_TEMPLATE_PATH

    if not os.path.exists(base_template_path):
        raise FileNotFoundError(f"CV template not found at {base_template_path}")

    doc = docx.Document(base_template_path)
    t = doc.tables[1]

    for _ in range(len(t.rows) - 1):
        t._tbl.remove(t.rows[1]._tr)

    total_pcs = sum(it.get('quantity', 0) for it in items)

    for it in items:
        row = t.add_row()
        row.height = Cm(0.9)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        qty_str = f"{it.get('quantity', 0):,}".replace(',', '.')
        vals = [
            str(it.get('tk_nhap', '')),
            str(it.get('short_name', '')),
            qty_str,
            str(it.get('unit', 'PCS'))
        ]
        for ci, v in enumerate(vals):
            cell = row.cells[ci]
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            run = p.add_run(v)
            run.font.name = 'Times New Roman'
            run.font.size = Pt(13)

    sum_row = t.add_row()
    sum_row.height = Cm(0.9)
    sum_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    tot_str = f"{total_pcs:,}".replace(',', '.')
    sum_vals = ['', 'Tổng', tot_str, 'PCS']
    for ci, v in enumerate(sum_vals):
        cell = sum_row.cells[ci]
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        if v:
            run = p.add_run(v)
            run.font.name = 'Times New Roman'
            run.font.size = Pt(13)
            run.bold = True

    for row in t.rows:
        row.height = Cm(0.9)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    pkg_str = delivery_info.get('package_str', '1 PP')
    m = re.search(r'(\d+)\s*([A-Za-z]+)', pkg_str)
    pkg_cnt = m.group(1) if m else '1'
    pkg_raw_unit = m.group(2).upper() if m else 'PP'
    if 'PP' in pkg_raw_unit or 'PL' in pkg_raw_unit:
        pkg_unit = 'Pallet'
    elif 'CT' in pkg_raw_unit:
        pkg_unit = 'Carton'
    else:
        pkg_unit = pkg_raw_unit

    non_pallet = [it for it in items if 'pallet' not in str(it.get('short_name', '')).lower()]
    prod_pcs = sum(it.get('quantity', 0) for it in non_pallet) if non_pallet else total_pcs
    prod_str = f"{prod_pcs:,}".replace(',', '.')

    for p in doc.paragraphs:
        if 'Yêu cầu đóng ghép' in p.text:
            p.text = f"- Yêu cầu đóng ghép: {prod_str} PCS đóng trong: {pkg_cnt} {pkg_unit}"
            for r in p.runs:
                r.font.name = 'Times New Roman'
                r.font.size = Pt(13)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    return output_path


def _replace_para_text(para, new_text, italic=False):
    para.text = ""
    r = para.add_run(new_text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(13)
    if italic:
        r.font.italic = True


def generate_cv_chia_tach_docx(tokhai_info, chosen_date, output_path, base_template_path=None):
    """
    Generates 'CV CHIA TÁCH 2026BT-VHD.docx' for Vidifi Duyen Hai bonded warehouse.
    Matches paragraphs by semantic label (resilient to template layout changes).
    """
    if not base_template_path:
        base_template_path = CV_CHIA_TACH_TEMPLATE_PATH

    if not os.path.exists(base_template_path):
        raise FileNotFoundError(f"CV chia tách template not found at {base_template_path}")

    doc = docx.Document(base_template_path)
    dt = to_date_obj(chosen_date)
    month_str = f"{dt.month:02d}"
    year_str = f"{dt.year}"

    # Update date/number in header table (if present)
    if doc.tables:
        for row in doc.tables[0].rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    txt = p.text
                    if 'Hải Phòng, ngày' in txt:
                        new_txt = re.sub(
                            r'tháng\s+\d+\s+năm\s+\d{4}',
                            f'tháng {month_str} năm {year_str}',
                            txt,
                        )
                        _replace_para_text(p, new_txt, italic=True)
                    elif '/BT-VHD' in txt:
                        new_txt = re.sub(r'/\d{4}/BT-VHD', f'/{year_str}/BT-VHD', txt)
                        _replace_para_text(p, new_txt)

    total_pcs = tokhai_info.get('total_pcs', 0)
    total_pcs_str = f"{total_pcs:,}".replace(',', '.')

    for p in doc.paragraphs:
        norm = unicodedata.normalize('NFC', p.text).strip()
        if 'Hải Phòng, ngày' in norm and '/BT-VHD' in norm:
            p.text = ""
            r1 = p.add_run(f"    Số: /{year_str}/BT-VHD\t\t              ")
            r1.font.name = 'Times New Roman'
            r1.font.size = Pt(13)
            r2 = p.add_run(f"Hải Phòng, ngày      tháng {month_str} năm {year_str}")
            r2.font.name = 'Times New Roman'
            r2.font.size = Pt(13)
            r2.font.italic = True
        elif norm.startswith('a)') and 'Số tờ khai' in norm:
            _replace_para_text(
                p,
                f"a) Số tờ khai hải quan: {tokhai_info.get('so_tk', '')} "
                f"loại hình {tokhai_info.get('loai_hinh', '')} "
                f"ngày {tokhai_info.get('ngay_dk', '')} đăng ký tại Hải quan Đình Vũ"
            )
        elif norm.startswith('b)') and 'Vận đơn' in norm:
            _replace_para_text(p, f"b) Vận đơn số: {tokhai_info.get('so_van_don', '')}")
        elif norm.startswith('c)') and 'Số lượng kiện' in norm:
            _replace_para_text(p, f"c) Số lượng kiện: {tokhai_info.get('so_luong_kien', '')}")
        elif norm.startswith('d)') and 'Trọng lượng' in norm:
            _replace_para_text(p, f"d)  Trọng lượng hàng hóa: {tokhai_info.get('trong_luong_str', '')} KG")
        elif norm.startswith('e)') and 'Tên hàng' in norm:
            _replace_para_text(p, f"e)  Tên hàng hóa: {tokhai_info.get('ten_hang', '')}")
        elif 'bóc tách kiện hàng' in norm.lower():
            _replace_para_text(p, f"Bóc tách kiện hàng:  {tokhai_info.get('so_luong_kien', '')} = {total_pcs_str} PCE")

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    return output_path
