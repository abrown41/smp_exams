"""
Workbook-writing helpers + shared header styles.

Used by both `level_summary.py` (when it appends the L#_summary
sheets to the QSIS workbook) and `level_overview.py` (when it builds
the per-level overview workbooks).
"""

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# Shared cell-level styles for summary / overview tables.
HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill('solid', fgColor='DDE8F4')
FLAG_N_FILL = PatternFill('solid', fgColor='F7D4D4')   # light red for 'N'
CENTRE   = Alignment(horizontal='center')
LEFT     = Alignment(horizontal='left')
WRAP_TOP = Alignment(horizontal='left', vertical='top', wrap_text=True)


def write_table(ws, rows, column_order, start_row=1, title=None,
                column_widths=None):
    """Write a single table (header + rows) into <ws> starting at
    <start_row>. Returns the next free row index (with one blank row
    of padding before the next table).

    Header cells get HEADER_FONT + HEADER_FILL + CENTRE. Data cells
    are left-aligned in the first column and centred elsewhere."""
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=12)
        r += 1
    for c, h in enumerate(column_order, start=1):
        cell = ws.cell(row=r, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTRE
    r += 1
    for row in rows:
        for c, h in enumerate(column_order, start=1):
            v = row.get(h, '')
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = LEFT if c == 1 else CENTRE
        r += 1
    if column_widths:
        for c, h in enumerate(column_order, start=1):
            current = ws.column_dimensions[get_column_letter(c)].width or 0
            ws.column_dimensions[get_column_letter(c)].width = max(
                current, column_widths.get(h, len(h) + 2))
    return r + 1   # leave one blank row before the next table


def write_sheet(wb, sheet_name, rows, column_order, column_widths=None):
    """Replace (or create) <sheet_name> in <wb> with a single table.
    Freezes the header row."""
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    write_table(ws, rows, column_order, column_widths=column_widths)
    ws.freeze_panes = 'A2'
    return ws


def set_column_widths(ws, widths):
    """Apply a list of column widths (in openpyxl character units)
    starting at column A."""
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
