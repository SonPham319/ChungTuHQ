"""
Automated tests for CongVan PDF analyzer and splitter using ResultExample/ResultExampleCongVan/CongVan.pdf.
Verifies exact blank-page filtering, document grouping, filenames, and page counts.
"""
import os
import sys
import pypdfium2 as pdfium

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from config import CONGVAN_SAMPLES_DIR, TOKHAI_SAMPLES_DIR
from services import analyze_congvan_file, split_congvan_documents

try:
    sys.stdout.reconfigure(encoding='utf-8')
except AttributeError:
    pass


EXPECTED_BLANKS = [2, 6, 8]
EXPECTED_DOCS = [
    ('CV ĐÓNG GHÉP 10342026BT-VHD.pdf', [1]),
    ('CV ĐÓNG GHÉP 10332026BT-VHD.pdf', [3, 4]),
    ('CV CHIA TÁCH 10282026BT-VHD.pdf', [5]),
    ('CV CHIA TÁCH 10272026BT-VHD.pdf', [7]),
]


def run_congvan_tests():
    src_pdf = os.path.join(CONGVAN_SAMPLES_DIR, 'CongVan.pdf')
    assert os.path.exists(src_pdf), f"Sample CongVan.pdf not found at {src_pdf}"

    print(f"=== TESTING CONGVAN SPLITTER: {src_pdf} ===")
    analysis = analyze_congvan_file(src_pdf, skip_blank=True)

    print(f"  Total pages : {analysis['total_pages']}")
    print(f"  Blank pages : {analysis['blank_pages']}")
    for d in analysis['documents']:
        print(f"  Doc #{d['index']}: {d['output_filename']} | pages={d['pages']} | so_cv={d['so_cv']}")

    assert analysis['total_pages'] == 8, f"Expected 8 total pages, got {analysis['total_pages']}"
    assert analysis['blank_pages'] == EXPECTED_BLANKS, (
        f"Blank pages mismatch: expected {EXPECTED_BLANKS}, got {analysis['blank_pages']}"
    )

    actual_summary = [(d['output_filename'], d['pages']) for d in analysis['documents']]
    assert actual_summary == EXPECTED_DOCS, (
        f"Detected documents mismatch:\n  Expected: {EXPECTED_DOCS}\n  Actual  : {actual_summary}"
    )

    out_dir = os.path.join(ROOT_DIR, 'test_outputs', 'congvan')
    created = split_congvan_documents(src_pdf, analysis['documents'], out_dir)
    assert len(created) == len(EXPECTED_DOCS), f"Expected {len(EXPECTED_DOCS)} files, got {len(created)}"

    for path, (exp_name, exp_pages) in zip(created, EXPECTED_DOCS):
        assert os.path.basename(path) == exp_name, f"Filename mismatch: {os.path.basename(path)} vs {exp_name}"
        assert os.path.exists(path) and os.path.getsize(path) > 0, f"Empty/missing file: {path}"
        doc = pdfium.PdfDocument(path)
        try:
            assert len(doc) == len(exp_pages), f"Page count mismatch for {exp_name}: {len(doc)} vs {len(exp_pages)}"
        finally:
            doc.close()

        # Also compare page count against reference sample file in ResultExampleCongVan/
        ref_path = os.path.join(CONGVAN_SAMPLES_DIR, exp_name)
        assert os.path.exists(ref_path), f"Reference file not found: {ref_path}"
        ref_doc = pdfium.PdfDocument(ref_path)
        try:
            assert len(ref_doc) == len(exp_pages), f"Reference page count mismatch for {exp_name}"
        finally:
            ref_doc.close()

        print(f"  [PASS] {exp_name} ({len(exp_pages)} trang)")

    print("\nALL CONGVAN PDF SPLIT TESTS PASSED 100%!")


def run_tokhai_split_tests():
    src_pdf = os.path.join(TOKHAI_SAMPLES_DIR, 'ToKhai.pdf')
    assert os.path.exists(src_pdf), f"Sample ToKhai.pdf not found at {src_pdf}"

    expected_blanks = [4, 8, 12, 16, 20]
    expected_docs = [
        ('500680947030.pdf', [1, 2, 3]),
        ('500680947360.pdf', [5, 6, 7]),
        ('500680947840.pdf', [9, 10, 11]),
        ('500680948430.pdf', [13, 14, 15]),
        ('500680948540.pdf', [17, 18, 19]),
    ]

    print(f"\n=== TESTING TOKHAI PDF SPLITTER: {src_pdf} ===")
    analysis = analyze_congvan_file(src_pdf, skip_blank=True)

    print(f"  Total pages : {analysis['total_pages']}")
    print(f"  Blank pages : {analysis['blank_pages']}")
    for d in analysis['documents']:
        print(f"  Doc #{d['index']}: {d['output_filename']} | pages={d['pages']} | id={d['so_cv']}")

    assert analysis['total_pages'] == 20, f"Expected 20 pages, got {analysis['total_pages']}"
    assert analysis['blank_pages'] == expected_blanks, (
        f"Blank pages mismatch: expected {expected_blanks}, got {analysis['blank_pages']}"
    )

    actual_summary = [(d['output_filename'], d['pages']) for d in analysis['documents']]
    assert actual_summary == expected_docs, (
        f"Detected ToKhai documents mismatch:\n  Expected: {expected_docs}\n  Actual  : {actual_summary}"
    )

    out_dir = os.path.join(ROOT_DIR, 'test_outputs', 'tokhai_split')
    created = split_congvan_documents(src_pdf, analysis['documents'], out_dir)
    assert len(created) == len(expected_docs)

    for path, (exp_name, exp_pages) in zip(created, expected_docs):
        assert os.path.basename(path) == exp_name
        doc = pdfium.PdfDocument(path)
        try:
            assert len(doc) == len(exp_pages), f"Page count mismatch for {exp_name}"
        finally:
            doc.close()

        ref_path = os.path.join(TOKHAI_SAMPLES_DIR, exp_name)
        assert os.path.exists(ref_path), f"Reference file not found: {ref_path}"
        ref_doc = pdfium.PdfDocument(ref_path)
        try:
            assert len(ref_doc) == len(exp_pages)
        finally:
            ref_doc.close()

        print(f"  [PASS] {exp_name} ({len(exp_pages)} trang)")

    print("\nALL TOKHAI PDF SPLIT TESTS PASSED 100%!")


if __name__ == '__main__':
    run_congvan_tests()
    run_tokhai_split_tests()
