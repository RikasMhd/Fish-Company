"""Fish Products sheet — Name, Supplier, Last Updated only (price entered by user on Invoice)"""
from helpers import *
from config import *

def build_fish_products(ws):
    set_sheet_tab_color(ws, COLORS['accent'])
    add_sheet_title(ws, 'SEA FISH — PRODUCT MANAGEMENT', row=1, col=1, merge_end=3)
    
    headers = ['Fish Name', 'Supplier Name', 'Last Updated']
    widths = {'A': 28, 'B': 28, 'C': 16}
    set_column_widths(ws, widths)
    
    header_row = 3
    for i, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=i, value=h)
    style_header_row(ws, header_row, 1, 3)
    ws.row_dimensions[header_row].height = 30
    
    for r, fish in enumerate(SAMPLE_FISH, header_row + 1):
        for c, val in enumerate(fish, 1):
            ws.cell(row=r, column=c, value=val)
    style_data_rows(ws, header_row + 1, header_row + len(SAMPLE_FISH), 1, 3)
    
    ws.auto_filter.ref = f'A{header_row}:C{header_row + len(SAMPLE_FISH)}'
    ws.freeze_panes = 'A4'
    
    # A4 print setup
    ws.print_area = f'A1:C{header_row + len(SAMPLE_FISH) + 1}'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
