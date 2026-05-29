"""Settings sheet builder"""
from helpers import *
from config import *

def build_settings(ws):
    set_sheet_tab_color(ws, COLORS['medium'])
    add_sheet_title(ws, '⚙ SETTINGS', row=1, col=1, merge_end=4)
    
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 40
    ws.column_dimensions['D'].width = 5
    
    add_subtitle(ws, 'Business Configuration', row=3, col=2, merge_end=3)
    
    row = 5
    for key, val in SETTINGS_DATA.items():
        ws.cell(row=row, column=2, value=key).font = BOLD_FONT
        ws.cell(row=row, column=2).fill = LIGHT_FILL
        ws.cell(row=row, column=2).border = THIN_BORDER
        ws.cell(row=row, column=2).alignment = LEFT
        c = ws.cell(row=row, column=3, value=val)
        c.font = NORMAL_FONT
        c.border = THIN_BORDER
        c.alignment = LEFT
        ws.row_dimensions[row].height = 28
        row += 1
    
    row += 1
    ws.cell(row=row, column=2, value='⚠ Do not modify settings keys.').font = Font(name='Calibri', size=10, color=COLORS['danger'], italic=True)
