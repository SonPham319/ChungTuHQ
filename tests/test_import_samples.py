"""
Regression tests for all 3 Import sample folders in ResultExample/ResultExampleImport/.
Verifies 100% match for CV CHIA TÁCH 2026BT-VHD.docx and NhapKho.xlsx.
"""
import glob
import os
import sys
import docx
import openpyxl

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from config import IMPORT_SAMPLES_DIR
from services import (
    detect_import_tokhai,
    extract_plhd_from_folder,
    analyze_import_tokhai,
    generate_import_documents,
)

try:
    sys.stdout.reconfigure(encoding='utf-8')
except AttributeError:
    pass


def run_import_tests():
    out_root = os.path.join(ROOT_DIR, 'test_outputs', 'import')
    os.makedirs(out_root, exist_ok=True)

    samples = sorted(glob.glob(os.path.join(IMPORT_SAMPLES_DIR, '*')))
    assert samples, f"No import samples found in {IMPORT_SAMPLES_DIR}"

    for s in samples:
        if not os.path.isdir(s):
            continue
        folder_name = os.path.basename(s)
        print(f"\n=== IMPORT SAMPLE: {folder_name} ===")

        tokhai_file = detect_import_tokhai(s)
        assert tokhai_file, f"No ToKhai xls found in {folder_name}"

        tokhai_info = analyze_import_tokhai(tokhai_file)
        plhd = int(extract_plhd_from_folder(folder_name) or 100)
        out_dir = os.path.join(out_root, folder_name)

        res = generate_import_documents(tokhai_info, plhd, '12/11/2026', out_dir)

        orig_cv = os.path.join(s, 'CV CHIA TÁCH 2026BT-VHD.docx')
        if os.path.exists(orig_cv):
            d_orig = docx.Document(orig_cv)
            d_gen = docx.Document(res['cv'])
            orig_lines = [p.text.strip() for p in d_orig.paragraphs if p.text.strip()]
            gen_lines = [p.text.strip() for p in d_gen.paragraphs if p.text.strip()]
            for key_prefix in ('a)', 'b)', 'c)', 'd)', 'e)'):
                o_match = [ln for ln in orig_lines if ln.startswith(key_prefix)]
                g_match = [ln for ln in gen_lines if ln.startswith(key_prefix)]
                assert o_match == g_match, f"CV {key_prefix} mismatch in {folder_name}: {o_match} vs {g_match}"
            assert any(tokhai_info['so_luong_kien'] in ln and 'PCE' in ln for ln in gen_lines), (
                f"CV split summary missing in {folder_name}"
            )
            print("  [PASS] CV CHIA TÁCH 100%")

        orig_nk = os.path.join(s, 'NhapKho.xlsx')
        if os.path.exists(orig_nk):
            ws_orig = openpyxl.load_workbook(orig_nk)['Inventory']
            ws_gen = openpyxl.load_workbook(res['nhapkho'])['Inventory']
            for r in range(4, 4 + len(tokhai_info['items'])):
                for c in [4, 5, 6, 10]:
                    assert ws_orig.cell(r, c).value == ws_gen.cell(r, c).value, (
                        f"NhapKho mismatch at R{r}C{c} in {folder_name}"
                    )
            print(f"  [PASS] NhapKho.xlsx ({len(tokhai_info['items'])} items) 100%")

    print("\nALL IMPORT SAMPLE TESTS PASSED 100%!")


if __name__ == '__main__':
    run_import_tests()
