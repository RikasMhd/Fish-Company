"""Customers sheet builder — simplified: Name, Phone, Type only"""
from openpyxl.worksheet.datavalidation import DataValidation
from helpers import *
from config import *

def build_customers(ws):
    set_sheet_tab_color(ws, COLORS['primary_light'])
    add_sheet_title(ws, 'CUSTOMER MANAGEMENT', row=1, col=1, merge_end=3)
    
    headers = ['Customer Name', 'Phone Number', 'Customer Type']
    widths = {'A': 28, 'B': 20, 'C': 18}
    set_column_widths(ws, widths)
    
    header_row = 3
    for i, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=i, value=h)
    style_header_row(ws, header_row, 1, 3)
    ws.row_dimensions[header_row].height = 30
    
    for r, cust in enumerate(SAMPLE_CUSTOMERS, header_row + 1):
        for c, val in enumerate(cust, 1):
            ws.cell(row=r, column=c, value=val)
    style_data_rows(ws, header_row + 1, header_row + len(SAMPLE_CUSTOMERS), 1, 3)
    
    dv = DataValidation(type="list", formula1='"Retail,Wholesale"', allow_blank=True)
    dv.error = "Please select Retail or Wholesale"
    dv.errorTitle = "Invalid Type"
    ws.add_data_validation(dv)
    dv.add('C4:C500')
    
    ws.auto_filter.ref = f'A{header_row}:C{header_row + len(SAMPLE_CUSTOMERS)}'
    ws.freeze_panes = 'A4'
    
    # A4 print setup
    ws.print_area = f'A1:C{header_row + len(SAMPLE_CUSTOMERS) + 1}'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
