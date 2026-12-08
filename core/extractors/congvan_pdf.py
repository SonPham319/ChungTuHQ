"""
PDF Cong Van (CV ĐÓNG GHÉP / CV CHIA TÁCH) analyzer.
Detects blank pages, reads header text (text layer or offline RapidOCR),
and groups pages into individual documents.
"""
import os
import re
import unicodedata
import numpy as np
import pdfplumber
import pypdfium2 as pdfium

_OCR_ENGINE = None


def _get_ocr_engine():
    """Lazy-initialize RapidOCR engine singleton."""
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        from rapidocr_onnxruntime import RapidOCR
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


def _strip_accents(text):
    """Remove Vietnamese diacritics for accent-tolerant keyword matching."""
    if not text:
        return ""
    s = unicodedata.normalize('NFD', str(text))
    s = ''.join(ch for ch in s if unicodedata.category(ch) != 'Mn')
    return s.replace('đ', 'd').replace('Đ', 'D')


def is_blank_page(pil_img, dark_pixel_cutoff=200, ratio_threshold=0.15):
    """
    Determine whether a rendered page image is blank (e.g. duplex scan back side).
    Ignores a 3% border around edges to filter scanner edge shadows.
    Returns True if dark pixel percentage is below ratio_threshold (%).
    """
    gray = pil_img.convert('L')
    arr = np.array(gray)
    h, w = arr.shape
    y0, y1 = int(h * 0.03), int(h * 0.97)
    x0, x1 = int(w * 0.03), int(w * 0.97)
    inner = arr[y0:y1, x0:x1]
    dark_ratio = float((inner < dark_pixel_cutoff).mean() * 100.0)
    return dark_ratio < ratio_threshold


def ocr_header_text(pil_img, header_ratio=0.28):
    """
    Run RapidOCR on the top header region of a rendered page image.
    Returns recognized text joined by newlines.
    """
    w, h = pil_img.size
    crop = pil_img.crop((0, 0, w, int(h * header_ratio)))
    engine = _get_ocr_engine()
    result, _ = engine(np.array(crop))
    if not result:
        return ""
    return "\n".join(str(item[1]) for item in result if len(item) >= 2 and item[1])


def _parse_header_metadata(text):
    """
    Parse document type ('CV ĐÓNG GHÉP' or 'CV CHIA TÁCH') and document number
    (e.g. '1034/2026/BT-VHD') from header text.
    Returns (doc_type, raw_so_cv, clean_so_cv) or (None, '', '') if continuation page.
    """
    if not text or not text.strip():
        return None, '', ''

    norm_upper = _strip_accents(text).upper()

    # Detect official header cues (prevents body continuation text like "việc đóng ghép hàng hóa"
    # from being mistaken for a new document header)
    has_header_cue = any(
        cue in norm_upper
        for cue in ('THONG BAO', 'CONG HOA', 'DOC LAP', 'KINH GUI', 'VIDIFI DUYEN HAI')
    )

    # Detect document number: e.g. 1034/2026/BT-VHD (tolerate OCR '/' as '|' or '\')
    raw_so_cv = ''
    clean_so_cv = ''

    m = re.search(
        r'(\d{2,6})\s*[/\\|]\s*(20\d{2})\s*[/\\|]\s*([A-Z0-9]{1,5}\s*-\s*[A-Z0-9]{1,5})',
        norm_upper
    )
    if m:
        num = m.group(1)
        year = m.group(2)
        suffix = re.sub(r'\s+', '', m.group(3))
        raw_so_cv = f"{num}/{year}/{suffix}"
        clean_so_cv = f"{num}{year}{suffix}"
    else:
        m2 = re.search(r'(\d{2,6})\s*[/\\|]\s*(20\d{2})', norm_upper)
        if m2 and (has_header_cue or 'BT' in norm_upper or 'VHD' in norm_upper):
            num = m2.group(1)
            year = m2.group(2)
            raw_so_cv = f"{num}/{year}/BT-VHD"
            clean_so_cv = f"{num}{year}BT-VHD"

    # Only classify document type when this page actually has an official header or document number
    doc_type = None
    if has_header_cue or raw_so_cv:
        if ('THONG BAO DONG GHEP' in norm_upper
                or ('THONG BAO' in norm_upper and 'GHEP' in norm_upper)
                or (raw_so_cv and ('DONG GHEP' in norm_upper or 'GHEP' in norm_upper))):
            doc_type = 'CV ĐÓNG GHÉP'
        elif ('THONG BAO CHIA TACH' in norm_upper
              or ('THONG BAO' in norm_upper and 'TACH' in norm_upper)
              or (raw_so_cv and ('CHIA TACH' in norm_upper or 'TACH' in norm_upper))):
            doc_type = 'CV CHIA TÁCH'

    return doc_type, raw_so_cv, clean_so_cv


def analyze_congvan_pdf(filepath, skip_blank=True):
    """
    Analyze a multi-page CongVan PDF (scanned or text-based) and group pages into documents.

    Returns dict:
      - filepath: str
      - total_pages: int
      - blank_pages: list[int] (1-based page numbers)
      - documents: list[dict]:
          - index: int (1-based)
          - doc_type: str ('CV ĐÓNG GHÉP', 'CV CHIA TÁCH', or 'CV')
          - so_cv: str (e.g. '1034/2026/BT-VHD')
          - pages: list[int] (1-based page numbers)
          - output_filename: str (e.g. 'CV ĐÓNG GHÉP 10342026BT-VHD.pdf')
          - header_text: str
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")

    # First check text layer with pdfplumber (fast, no OCR needed if PDF has embedded text)
    embedded_texts = []
    with pdfplumber.open(filepath) as pdf:
        for p in pdf.pages:
            embedded_texts.append((p.extract_text() or '').strip())

    pdf_doc = pdfium.PdfDocument(filepath)
    total_pages = len(pdf_doc)

    blank_pages = []
    documents = []
    current_doc = None

    try:
        for idx in range(total_pages):
            page_num = idx + 1
            text_layer = embedded_texts[idx] if idx < len(embedded_texts) else ''

            if text_layer:
                # Text PDF: take top ~10 lines as header
                header_text = "\n".join(text_layer.splitlines()[:12])
            else:
                # Scanned image PDF: render page
                low_img = pdf_doc[idx].render(scale=1.0).to_pil()
                if skip_blank and is_blank_page(low_img):
                    blank_pages.append(page_num)
                    continue
                hi_img = pdf_doc[idx].render(scale=2.0).to_pil()
                header_text = ocr_header_text(hi_img)

            doc_type, raw_so_cv, clean_so_cv = _parse_header_metadata(header_text)
            is_new_doc = bool(doc_type or raw_so_cv)

            if is_new_doc:
                effective_type = doc_type or 'CV'
                if clean_so_cv:
                    filename = f"{effective_type} {clean_so_cv}.pdf"
                else:
                    filename = f"{effective_type}_trang_{page_num}.pdf"

                current_doc = {
                    'index': len(documents) + 1,
                    'doc_type': effective_type,
                    'so_cv': raw_so_cv,
                    'pages': [page_num],
                    'output_filename': filename,
                    'header_text': header_text,
                }
                documents.append(current_doc)
            else:
                if current_doc is not None:
                    current_doc['pages'].append(page_num)
                else:
                    # First non-blank page has no recognized header
                    current_doc = {
                        'index': len(documents) + 1,
                        'doc_type': 'CV',
                        'so_cv': '',
                        'pages': [page_num],
                        'output_filename': f"CV_trang_{page_num}.pdf",
                        'header_text': header_text,
                    }
                    documents.append(current_doc)
    finally:
        pdf_doc.close()

    return {
        'filepath': filepath,
        'total_pages': total_pages,
        'blank_pages': blank_pages,
        'documents': documents,
    }
