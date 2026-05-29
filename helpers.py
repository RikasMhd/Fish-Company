"""Helper functions for sheet building"""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from config import *


def style_header_row(ws, row, col_start, col_end):
    """Apply header styling to a row range."""
    for col in range(col_start, col_end + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER


def style_data_rows(ws, start_row, end_row, col_start, col_end):
    """Apply alternating row styling."""
    for row in range(start_row, end_row + 1):
        for col in range(col_start, col_end + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = NORMAL_FONT
            cell.alignment = CENTER
            cell.border = THIN_BORDER
            if (row - start_row) % 2 == 1:
                cell.fill = ALT_FILL
            else:
                cell.fill = WHITE_FILL


def set_column_widths(ws, widths):
    """Set column widths from a dict {col_letter: width}."""
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def create_card(ws, row, col, title, value, card_index=0):
    """Create a dashboard metric card (2 rows x 2 cols)."""
    fill = CARD_FILLS[card_index % len(CARD_FILLS)]
    # Title row
    for c in range(col, col + 2):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.border = THIN_BORDER
    ws.cell(row=row, column=col).font = Font(name='Calibri', size=10, color='FFFFFF')
    ws.cell(row=row, column=col).value = title
    ws.cell(row=row, column=col).alignment = Alignment(horizontal='left', vertical='center')
    # Value row
    for c in range(col, col + 2):
        cell = ws.cell(row=row + 1, column=c)
        cell.fill = fill
        cell.border = THIN_BORDER
    ws.cell(row=row + 1, column=col).font = CARD_VALUE_FONT
    ws.cell(row=row + 1, column=col).value = value
    ws.cell(row=row + 1, column=col).alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)


def add_sheet_title(ws, title, row=1, col=1, merge_end=8):
    """Add a large title at the top of a sheet."""
    cell = ws.cell(row=row, column=col)
    cell.value = title
    cell.font = TITLE_FONT
    cell.alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_end)
    ws.row_dimensions[row].height = 40


def add_subtitle(ws, text, row, col=1, merge_end=8):
    """Add a subtitle/section header."""
    cell = ws.cell(row=row, column=col)
    cell.value = text
    cell.font = SUBTITLE_FONT
    cell.alignment = LEFT
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_end)
    ws.row_dimensions[row].height = 28


def protect_sheet(ws, allow_filter=True):
    """Protect sheet while allowing filtering."""
    ws.protection.sheet = True
    ws.protection.password = 'fish2026'
    ws.protection.autoFilter = not allow_filter
    ws.protection.sort = False


def set_sheet_tab_color(ws, color):
    """Set the sheet tab color."""
    ws.sheet_properties.tabColor = color
