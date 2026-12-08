"""
Smoke tests for GUI initialization, default dates, backward-compatible imports, and end-to-end generation.
"""
import os
import sys
from datetime import datetime, timedelta
from unittest.mock import patch

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

# Verify backward-compatible imports
import gui
from core.extractor import parse_delivery_order, parse_tokhai_hq_xls
from core.generator import generate_bk_excel, generate_ma_xuat_excel, generate_nhapkho_excel


def run_gui_smoke_tests():
    app = gui.AppGUI()
    tomorrow = (datetime.now() + timedelta(days=1)).strftime('%d/%m/%Y')
    today = datetime.now().strftime('%d/%m/%Y')

    # Verify independent tab default dates
    assert app.export_tab.date_var.get() == tomorrow, f"Export date should be {tomorrow}, got {app.export_tab.date_var.get()}"
    assert app.import_tab.import_date_var.get() == today, f"Import date should be {today}, got {app.import_tab.import_date_var.get()}"

    # Verify backward-compatible attribute forwarding
    assert app.date_var.get() == tomorrow
    assert app.import_date_var.get() == today

    out_root = os.path.join(ROOT_DIR, 'test_outputs', 'gui_smoke')
    with patch('tkinter.messagebox.showinfo'):
        # Test Export generation via GUI
        exp_out = os.path.join(out_root, 'export')
        app.export_tab.out_dir_var.set(exp_out)
        app.export_tab.generate_files()
        for fn in ('BK.xlsx', 'mẫu 25 NQ.xlsx', 'MaXuat.xlsx'):
            assert os.path.exists(os.path.join(exp_out, fn)), f"Missing {fn}"

        # Test Import generation via GUI
        imp_out = os.path.join(out_root, 'import')
        app.import_tab.import_out_dir_var.set(imp_out)
        app.import_tab.generate_import_files()
        for fn in ('CV CHIA TÁCH 2026BT-VHD.docx', 'NhapKho.xlsx'):
            assert os.path.exists(os.path.join(imp_out, fn)), f"Missing {fn}"

        # Test CongVan PDF split via GUI
        cv_out = os.path.join(out_root, 'congvan')
        app.congvan_tab.load_sample_pdf()
        app.congvan_tab.out_dir_var.set(cv_out)
        app.congvan_tab.split_pdf()
        for fn in (
            'CV ĐÓNG GHÉP 10342026BT-VHD.pdf',
            'CV ĐÓNG GHÉP 10332026BT-VHD.pdf',
            'CV CHIA TÁCH 10282026BT-VHD.pdf',
            'CV CHIA TÁCH 10272026BT-VHD.pdf',
        ):
            assert os.path.exists(os.path.join(cv_out, fn)), f"Missing {fn}"

    app.destroy()
    print("GUI SMOKE TESTS PASSED 100%!")


if __name__ == '__main__':
    run_gui_smoke_tests()
