"""
Shared utilities and styling constants for core extractors and generators.
"""
import re
from datetime import datetime, date
from openpyxl.styles import Font, Alignment, Border, Side


THIN_BORDER = Border(
    left=Side(style='thin', color='000000'),
    right=Side(style='thin', color='000000'),
    top=Side(style='thin', color='000000'),
    bottom=Side(style='thin', color='000000')
)

FONT_TIMES_11 = Font(name='Times New Roman', size=11, bold=False)
FONT_TIMES_12 = Font(name='Times New Roman', size=12, bold=False)
FONT_TIMES_12_BOLD = Font(name='Times New Roman', size=12, bold=True)
FONT_TIMES_13 = Font(name='Times New Roman', size=13, bold=False)
FONT_TIMES_13_BOLD = Font(name='Times New Roman', size=13, bold=True)

ALIGN_CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
ALIGN_LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
ALIGN_CENTER_NOWRAP = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT_NOWRAP = Alignment(horizontal='left', vertical='center')
ALIGN_RIGHT_NOWRAP = Alignment(horizontal='right', vertical='center')


def to_date_obj(dt_input):
    """Parse string/date/datetime into a date or datetime object."""
    if isinstance(dt_input, (datetime, date)):
        return dt_input
    if isinstance(dt_input, str):
        for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%y'):
            try:
                return datetime.strptime(dt_input.strip(), fmt).date()
            except ValueError:
                pass
    return datetime.now().date()


def clean_desc(desc):
    """Clean model prefix and country suffix from product descriptions."""
    d = re.sub(r'^[A-Za-z0-9\.\-]+\#\&', '', str(desc).strip())
    d = re.sub(r'\#\&[A-Za-z0-9]+$', '', d.strip())
    return d.strip()


def find_last_data_row(ws):
    """Find the last row in worksheet that actually contains non-empty data in col 1 or col 5."""
    for r in range(ws.max_row, 6, -1):
        v1 = ws.cell(r, 1).value
        v5 = ws.cell(r, 5).value
        if v1 is not None or v5 is not None:
            return r
    return 7
