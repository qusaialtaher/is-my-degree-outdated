"""Shared formatting for the three project workbooks."""
import re
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter as L

FONT = "Calibri"
BODY = Font(name=FONT, size=11)
BOLD = Font(name=FONT, size=11, bold=True)
TITLE = Font(name=FONT, size=14, bold=True)
SUB = Font(name=FONT, size=11, color="595959")
NOTE = Font(name=FONT, size=10, color="595959")
LINK = Font(name=FONT, size=11, color="0563C1", underline="single")
SETTING = Font(name=FONT, size=11, bold=True, color="000000")
LINE = Side(style="thin", color="808080")
HLINE = Border(bottom=LINE)
WRAP = Alignment(wrap_text=True, vertical="top")
TOP = Alignment(vertical="top")
RIGHT = Alignment(horizontal="right", vertical="top")
ACCENT = "4F6D8A"          # the one accent color (muted blue)
ACCENT_LIGHT = "DCE4EC"    # light version for a highlight fill
HEAT_END = "8FA7BF"        # end of the single heatmap scale
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")   # light yellow: a setting you can change
HIGHLIGHT = PatternFill("solid", fgColor=ACCENT_LIGHT)


def title(ws, text, sub=None):
    ws["A1"] = text; ws["A1"].font = TITLE
    if sub:
        ws["A2"] = sub; ws["A2"].font = SUB


def header(ws, row, cols, widths=None, wrap=True):
    for j, c in enumerate(cols, 1):
        x = ws.cell(row=row, column=j, value=c)
        x.font = BOLD; x.border = HLINE
        x.alignment = Alignment(wrap_text=wrap, vertical="bottom")
        if widths and j <= len(widths) and widths[j - 1]:
            ws.column_dimensions[L(j)].width = widths[j - 1]


def cell(ws, row, col, v, fmt=None, font=None, align=None, fill=None):
    x = ws.cell(row=row, column=col, value=v)
    x.font = font or BODY
    if align is not None: x.alignment = align
    elif isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("=")): x.alignment = RIGHT
    else: x.alignment = TOP
    if fmt: x.number_format = fmt
    if fill: x.fill = fill
    return x


def as_table(ws, name, first_row, last_row, ncols, stripes=False):
    """Turn a block into a real Excel table with filter buttons."""
    ref = f"A{first_row}:{L(ncols)}{last_row}"
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=stripes, showColumnStripes=False)
    ws.add_table(t)
    ws.auto_filter.ref = None
    ws.freeze_panes = ws.cell(row=first_row + 1, column=1)






def finish(wb, data_tabs=()):
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = None
        ws.sheet_view.showGridLines = ws.title in data_tabs
        ws.sheet_view.zoomScale = 100
