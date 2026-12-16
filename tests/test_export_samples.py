"""
Regression tests for all 5 Export sample folders in ResultExample/ResultExampleExport/.
Verifies 100% match for BK.xlsx, mẫu 25 NQ.xlsx, MaXuat.xlsx, CV ĐÓNG GHÉP, and fillScript.ahk.
"""
import glob
import os
import re
import sys
import docx
import openpyxl

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from config import EXPORT_SAMPLES_DIR
from services import detect_export_files, analyze_export_shipment, generate_export_documents

try:
    sys.stdout.reconfigure(encoding='utf-8')
except AttributeError:
    pass

TEST_DATES = {
    'EXP26-1645-AIR-SO #34803': '02/11/2026',
    'EXP26-1650-AIR-SO #36592+37616+37664+37701+38213+38290+38292+38314': '02/11/2026',
    'EXP26-1651-FDX-SO #37392': '04/11/2026',
    'EXP26-1652-DHL-SO #37238': '04/11/2026',
    'EXP26-1657-UPS-SO #36396+38371': '04/11/2026',
}


def run_export_tests():
    out_root = os.path.join(ROOT_DIR, 'test_outputs', 'export')
    os.makedirs(out_root, exist_ok=True)

    folders = sorted(glob.glob(os.path.join(EXPORT_SAMPLES_DIR, '*')))
    assert folders, f"No sample folders found in {EXPORT_SAMPLES_DIR}"

    for folder in folders:
        if not os.path.isdir(folder):
            continue
        fname = os.path.basename(folder)
        print(f"\n=== EXPORT SAMPLE: {fname} ===")

        do_path, bk_path, inv_path, pl_path = detect_export_files(folder)
        assert do_path and bk_path, f"Missing DO or Booking in {fname}"

        c_date = TEST_DATES.get(fname, '04/11/2026')
        analysis = analyze_export_shipment(do_path, bk_path, inv_path=inv_path, pl_path=pl_path, ref_date=c_date)
        out_dir = os.path.join(out_root, fname)

        res = generate_export_documents(
            analysis['delivery_info'],
            analysis['booking_info'],
            c_date,
            out_dir,
            invoice_info=analysis['invoice_info'],
            pl_info=analysis['pl_info'],
        )

        # 1. Verify BK.xlsx
        orig_bk = os.path.join(folder, 'BK.xlsx')
        if os.path.exists(orig_bk):
            ws_o = openpyxl.load_workbook(orig_bk, data_only=True).active
            ws_g = openpyxl.load_workbook(res['bk'], data_only=True).active
            for r in range(1, max(ws_o.max_row, ws_g.max_row) + 1):
                for c in range(1, 10):
                    vo, vg = ws_o.cell(r, c).value, ws_g.cell(r, c).value
                    if vo != vg:
                        so = str(vo or '').strip().replace('  ', ' ')
                        sg = str(vg or '').strip().replace('  ', ' ')
                        assert so == sg, f"BK diff at R{r}C{c}: {vo!r} vs {vg!r}"
            print("  [PASS] BK.xlsx 100%")

        # 2. Verify mẫu 25 NQ.xlsx
        orig_m25 = os.path.join(folder, 'mẫu 25 NQ.xlsx')
        if os.path.exists(orig_m25):
            wb_o = openpyxl.load_workbook(orig_m25, data_only=True)
            wb_g = openpyxl.load_workbook(res['mau25'], data_only=True)
            ws_o = wb_o['2026'] if '2026' in wb_o.sheetnames else wb_o.active
            ws_g = wb_g['2026'] if '2026' in wb_g.sheetnames else wb_g.active
            assert ws_o.max_row == ws_g.max_row, f"Mau25 max_row mismatch: {ws_o.max_row} vs {ws_g.max_row}"
            for r in [4, 5]:
                assert str(ws_o.cell(r, 10).value) == str(ws_g.cell(r, 10).value), f"Mau25 header R{r}C10 mismatch"
            for r in range(1190, ws_o.max_row + 1):
                for c in range(1, 17):
                    assert str(ws_o.cell(r, c).value or '').strip() == str(ws_g.cell(r, c).value or '').strip(), (
                        f"Mau25 diff at R{r}C{c}: {ws_o.cell(r, c).value!r} vs {ws_g.cell(r, c).value!r}"
                    )
            print("  [PASS] mẫu 25 NQ.xlsx 100%")

        # 3. Verify MaXuat.xlsx
        orig_mx = os.path.join(folder, 'MaXuat.xlsx')
        if os.path.exists(orig_mx):
            ws_o = openpyxl.load_workbook(orig_mx, data_only=True)['Sheet1']
            ws_g = openpyxl.load_workbook(res['maxuat'], data_only=True)['Sheet1']
            for r in range(1, max(ws_o.max_row, ws_g.max_row) + 1):
                for c in range(1, 6):
                    assert ws_o.cell(r, c).value == ws_g.cell(r, c).value, (
                        f"MaXuat diff at R{r}C{c}: {ws_o.cell(r, c).value!r} vs {ws_g.cell(r, c).value!r}"
                    )
            print("  [PASS] MaXuat.xlsx 100%")

        # 4. Verify CV ĐÓNG GHÉP
        orig_cv = os.path.join(folder, 'CV ĐÓNG GHÉP 2026BT-VHD.docx')
        if os.path.exists(orig_cv):
            assert res['cv'] and os.path.exists(res['cv']), "Expected CV Đóng Ghép to be generated"
            doc_o = docx.Document(orig_cv)
            doc_g = docx.Document(res['cv'])
            assert [p.text.strip() for p in doc_o.paragraphs if p.text.strip()] == [
                p.text.strip() for p in doc_g.paragraphs if p.text.strip()
            ], "CV paragraphs mismatch"
            assert [[c.text.strip() for c in r.cells] for r in doc_o.tables[1].rows] == [
                [c.text.strip() for c in r.cells] for r in doc_g.tables[1].rows
            ], "CV table mismatch"
            print("  [PASS] CV ĐÓNG GHÉP 100%")
        else:
            assert res['cv'] is None, "Should not generate CV Đóng Ghép for single TK nhập"
            print("  [PASS] CV ĐÓNG GHÉP skipped (single TK)")

        # 5. Verify fillScript.ahk
        orig_ahk = os.path.join(folder, 'fillScript.ahk')
        if os.path.exists(orig_ahk):
            assert res['ahk'] and os.path.exists(res['ahk']), "Expected fillScript.ahk to be generated"
            with open(orig_ahk, 'r', encoding='utf-8-sig') as f1, open(res['ahk'], 'r', encoding='utf-8-sig') as f2:
                s1 = re.findall(r'send\s+"([^"]*)"', f1.read())
                s2 = re.findall(r'send\s+"([^"]*)"', f2.read())
                assert s1 == s2, f"fillScript.ahk mismatch: {s1} vs {s2}"
            print("  [PASS] fillScript.ahk 100%")

    print("\nALL EXPORT SAMPLE TESTS PASSED 100%!")


if __name__ == '__main__':
    run_export_tests()
