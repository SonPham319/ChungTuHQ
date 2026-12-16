"""
Central configuration, paths, and domain constants for the Customs Document Automation app.
"""
import os

# Project root directory
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Directories
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
SAMPLES_ROOT_DIR = os.path.join(BASE_DIR, "ResultExample")
EXPORT_SAMPLES_DIR = os.path.join(SAMPLES_ROOT_DIR, "ResultExampleExport")
IMPORT_SAMPLES_DIR = os.path.join(SAMPLES_ROOT_DIR, "ResultExampleImport")
CONGVAN_SAMPLES_DIR = os.path.join(SAMPLES_ROOT_DIR, "ResultExampleCongVan")
TOKHAI_SAMPLES_DIR = os.path.join(SAMPLES_ROOT_DIR, "ResultExampleToKhai")

# Template file paths
BK_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, "BK_template.xlsx")
MAU25_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, "mau_25_NQ_template.xlsx")
MAXUAT_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, "MaXuat_template.xlsx")
CV_DONG_GHEP_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, "CV_dong_ghep_template.docx")
CV_CHIA_TACH_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, "CV_chia_tach_template.docx")
NHAPKHO_TEMPLATE_PATH = os.path.join(TEMPLATES_DIR, "NhapKho_template.xlsx")

# Standard output filenames
OUT_BK_FILENAME = "BK.xlsx"
OUT_MAU25_FILENAME = "mẫu 25 NQ.xlsx"
OUT_MAXUAT_FILENAME = "MaXuat.xlsx"
OUT_CV_DONG_GHEP_FILENAME = "CV ĐÓNG GHÉP 2026BT-VHD.docx"
OUT_AHK_FILENAME = "fillScript.ahk"
OUT_CV_CHIA_TACH_FILENAME = "CV CHIA TÁCH 2026BT-VHD.docx"
OUT_NHAPKHO_FILENAME = "NhapKho.xlsx"

# Company / exporter constants
DEFAULT_AGENT_NAME = "TAOGLAS"
EXPORTER_NAME = "TAOGLAS LIMITED (IRELAND)"
EXPORTER_ADDRESS = "U5 Kilcannon Business Park,Old Dublin Road,Enniscorthy Co. Wexford Y21 XW56 IRELAND"
