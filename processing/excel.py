from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", start_color="bfbfbf")
HEADER_FONT = Font(name="Calibri", bold=True, color="000000", size=11)

SUBHEADER_FILL = PatternFill("solid", start_color="048A81")
ALT_ROW_FILL = PatternFill("solid", start_color="F0F4F8")
ERROR_FILL = PatternFill("solid", start_color="FFD6D6")
WARN_FILL = PatternFill("solid", start_color="FFF4CC")
WHITE_FILL = PatternFill("solid", start_color="FFFFFF")

BODY_FONT = Font(name="Calibri", size=10)
BOLD_FONT = Font(name="Calibri", bold=True, size=10)
ERROR_FONT = Font(name="Calibri", color="CC0000", size=10)
THIN_BORDER = Border(
    left=Side(style="thin", color="D0D0D0"),
    right=Side(style="thin", color="D0D0D0"),
    top=Side(style="thin", color="D0D0D0"),
    bottom=Side(style="thin", color="D0D0D0"),
)

def style_header(cell, align="center"):
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
 
def style_cell(cell, bold=False, alt=False, number_format=None, align="left"):
    cell.font = BOLD_FONT if bold else BODY_FONT
    cell.fill = ALT_ROW_FILL if alt else WHITE_FILL
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    if number_format:
        cell.number_format = number_format
 
def autofit(ws, min_w=10, max_w=50):
    for col in ws.columns:
        length = max((len(str(c.value or "")) for c in col), default=min_w)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(length + 2, min_w), max_w)