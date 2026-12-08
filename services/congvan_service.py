"""
CongVan PDF splitting service shared by GUI and CLI.
"""
from core.extractors.congvan_pdf import analyze_congvan_pdf
from core.generators.pdf_splitter import split_congvan_pdf


def analyze_congvan_file(pdf_path, skip_blank=True):
    """Analyze a multi-page CongVan PDF and return detected documents + blank pages."""
    return analyze_congvan_pdf(pdf_path, skip_blank=skip_blank)


def split_congvan_documents(pdf_path, documents, output_dir):
    """Split CongVan PDF into individual PDF files."""
    return split_congvan_pdf(pdf_path, documents, output_dir)
