"""Sales, Purchase, and Stock sheet builders — updated for simplified structure"""
from openpyxl.formatting.rule import CellIsRule
from helpers import *
from config import *

def build_sales(ws):
    set_sheet_tab_color(ws, COLORS['success'])
    add_sheet_title(ws, 'SALES RECORDS', row=1, col=1, merge_end=6)
    
    headers = ['Invoice No', 'Date', 'Customer Name', 'Fish Name', 'Qty (KG)', 'Total']
    widths = {'A': 14, 'B': 14, 'C': 20, 'D': 22, 'E': 12, 'F': 16}
    set_column_widths(ws, widths)
    
    hr = 3
    for i, h in enumerate(headers, 1):
        ws.cell(row=hr, column=i, value=h)
    style_header_row(ws, hr, 1, 6)
    ws.row_dimensions[hr].height = 30
    
    for r, sale in enumerate(SAMPLE_SALES, hr + 1):
        for c, val in enumerate(sale, 1):
            ws.cell(row=r, column=c, value=val)
    style_data_rows(ws, hr + 1, hr + len(SAMPLE_SALES), 1, 6)
    
    for r in range(hr + 1, hr + len(SAMPLE_SALES) + 1):
        ws.cell(row=r, column=6).number_format = '#,##0.00'
    
    sr = hr + len(SAMPLE_SALES) + 2
    ws.cell(row=sr, column=4, value='TOTALS:').font = BOLD_FONT
    ws.cell(row=sr, column=4).alignment = RIGHT
    ws.cell(row=sr, column=6, value=f'=SUM(F{hr+1}:F{hr+len(SAMPLE_SALES)})').font = BOLD_FONT
    ws.cell(row=sr, column=6).number_format = '#,##0.00'
    
    ws.auto_filter.ref = f'A{hr}:F{hr + len(SAMPLE_SALES)}'
    ws.freeze_panes = 'A4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def build_purchases(ws):
    """Purchase Records — no Purchase ID column, no Buying Price column"""
    set_sheet_tab_color(ws, COLORS['purple'])
    add_sheet_title(ws, 'PURCHASE RECORDS', row=1, col=1, merge_end=5)
    
    headers = ['Supplier Name', 'Fish Name', 'Qty Purchased', 'Total Cost', 'Purchase Date']
    widths = {'A': 26, 'B': 24, 'C': 16, 'D': 16, 'E': 16}
    set_column_widths(ws, widths)
    
    hr = 3
    for i, h in enumerate(headers, 1):
        ws.cell(row=hr, column=i, value=h)
    style_header_row(ws, hr, 1, 5)
    ws.row_dimensions[hr].height = 30
    
    for r, pur in enumerate(SAMPLE_PURCHASES, hr + 1):
        for c, val in enumerate(pur, 1):
            ws.cell(row=r, column=c, value=val)
    style_data_rows(ws, hr + 1, hr + len(SAMPLE_PURCHASES), 1, 5)
    
    for r in range(hr + 1, hr + len(SAMPLE_PURCHASES) + 1):
        ws.cell(row=r, column=4).number_format = '#,##0.00'
    
    sr = hr + len(SAMPLE_PURCHASES) + 2
    ws.cell(row=sr, column=3, value='TOTALS:').font = BOLD_FONT
    ws.cell(row=sr, column=3).alignment = RIGHT
    ws.cell(row=sr, column=4, value=f'=SUM(D{hr+1}:D{hr+len(SAMPLE_PURCHASES)})').font = BOLD_FONT
    ws.cell(row=sr, column=4).number_format = '#,##0.00'
    
    ws.auto_filter.ref = f'A{hr}:E{hr + len(SAMPLE_PURCHASES)}'
    ws.freeze_panes = 'A4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
