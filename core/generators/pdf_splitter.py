"""
Lossless PDF splitter using pypdfium2 (import_pages preserves original scanned image quality).
"""
import os
import pypdfium2 as pdfium


def split_congvan_pdf(source_pdf_path, documents, output_dir):
    """
    Split source_pdf_path into multiple PDF files according to `documents` plan.
    Each item in `documents` must contain:
      - 'pages': list[int] (1-based page numbers)
      - 'output_filename': str (target filename, e.g. 'CV ĐÓNG GHÉP 10342026BT-VHD.pdf')
    Returns list of created absolute file paths.
    """
    if not os.path.exists(source_pdf_path):
        raise FileNotFoundError(f"Source PDF not found: {source_pdf_path}")
    if not documents:
        raise ValueError("Không có công văn nào để cắt.")

    os.makedirs(output_dir, exist_ok=True)
    src_doc = pdfium.PdfDocument(source_pdf_path)
    total_pages = len(src_doc)
    created_paths = []
    used_names = {}

    try:
        for doc_item in documents:
            pages_1based = doc_item.get('pages', [])
            if not pages_1based:
                continue

            page_indices = [p - 1 for p in pages_1based if 1 <= p <= total_pages]
            if not page_indices:
                continue

            raw_name = str(doc_item.get('output_filename', '')).strip()
            if not raw_name:
                raw_name = f"CV_trang_{pages_1based[0]}.pdf"
            if not raw_name.lower().endswith('.pdf'):
                raw_name += '.pdf'

            # Avoid accidental filename collision if two docs have identical name
            base_key = raw_name.lower()
            if base_key in used_names:
                used_names[base_key] += 1
                stem, ext = os.path.splitext(raw_name)
                final_name = f"{stem}_{used_names[base_key]}{ext}"
            else:
                used_names[base_key] = 1
                final_name = raw_name

            out_path = os.path.abspath(os.path.join(output_dir, final_name))
            dst_doc = pdfium.PdfDocument.new()
            try:
                dst_doc.import_pages(src_doc, page_indices)
                dst_doc.save(out_path)
            finally:
                dst_doc.close()

            created_paths.append(out_path)
    finally:
        src_doc.close()

    return created_paths
