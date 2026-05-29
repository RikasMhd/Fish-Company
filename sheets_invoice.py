"""Invoice sheet — simplified: no payment due, category, discount, tax, subtotal, paid, balance. Logo added."""
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.drawing.image import Image as XlImage
from helpers import *
from config import *
import os

def build_invoice(ws):
    set_sheet_tab_color(ws, COLORS['gold'])
    
    widths = {'A': 4, 'B': 8, 'C': 28, 'D': 14, 'E': 16, 'F': 16, 'G': 4}
    set_column_widths(ws, widths)
    
    # ── Logo ──
    if os.path.exists(LOGO_PATH):
        img = XlImage(LOGO_PATH)
        img.width = 100
        img.height = 70
        ws.add_image(img, 'B2')
    
    # ── Business Header (shifted right for logo) ──
    ws.merge_cells('C2:F2')
    c = ws.cell(row=2, column=3, value=SETTINGS_DATA['Business Name'])
    c.font = Font(name='Calibri', size=20, bold=True, color=COLORS['primary'])
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 28
    
    ws.merge_cells('C3:F3')
    c = ws.cell(row=3, column=3, value=SETTINGS_DATA['Address'])
    c.font = Font(name='Calibri', size=9, color=COLORS['medium'])
    c.alignment = Alignment(horizontal='center', vertical='center')
    
    ws.merge_cells('C4:F4')
    c = ws.cell(row=4, column=3, value=f"Phone: {SETTINGS_DATA.get('Phone', '')}  |  Email: {SETTINGS_DATA.get('Email', '')}")
    c.font = Font(name='Calibri', size=9, color=COLORS['medium'])
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[4].height = 20
    
    # Divider
    for col in range(2, 7):
        ws.cell(row=5, column=col).border = Border(bottom=Side(style='medium', color=COLORS['primary']))
    ws.row_dimensions[5].height = 6
    
    # ── Invoice Info ──
    row = 7
    ws.cell(row=row, column=2, value='Invoice No:').font = BOLD_FONT
    ws.cell(row=row, column=2).alignment = LEFT
    c = ws.cell(row=row, column=3, value='INV-0010')
    c.font = NORMAL_FONT
    c.border = Border(bottom=Side(style='thin', color=COLORS['border']))
    
    ws.cell(row=row + 1, column=2, value='Date:').font = BOLD_FONT
    ws.cell(row=row + 1, column=2).alignment = LEFT
    c = ws.cell(row=row + 1, column=3, value='=TODAY()')
    c.font = NORMAL_FONT
    c.number_format = 'DD-MMM-YYYY'
    c.border = Border(bottom=Side(style='thin', color=COLORS['border']))
    
    # Customer info on right
    ws.cell(row=row, column=5, value='Customer:').font = BOLD_FONT
    ws.cell(row=row, column=5).alignment = LEFT
    c = ws.cell(row=row, column=6, value='')
    c.font = NORMAL_FONT
    c.border = Border(bottom=Side(style='thin', color=COLORS['border']))
    
    ws.cell(row=row + 1, column=5, value='Phone:').font = BOLD_FONT
    ws.cell(row=row + 1, column=5).alignment = LEFT
    # Auto-fill phone from Customers sheet (col A=name, B=phone)
    ws.cell(row=row + 1, column=6, value='=IFERROR(VLOOKUP(F7,Customers!A:B,2,FALSE),"")').font = NORMAL_FONT
    ws.cell(row=row + 1, column=6).border = Border(bottom=Side(style='thin', color=COLORS['border']))
    
    # Customer dropdown
    dv = DataValidation(type="list", formula1='Customers!$A$4:$A$100', allow_blank=True)
    dv.error = "Select a customer from the list"
    ws.add_data_validation(dv)
    dv.add('F7')
    
    # ── Invoice Items Table ──
    item_row = 11
    ws.merge_cells(f'B{item_row-1}:F{item_row-1}')
    ws.cell(row=item_row - 1, column=2, value='INVOICE ITEMS').font = SUBTITLE_FONT
    
    # Simplified: S.No, Fish Name, Qty (KG), Unit Price, Total
    item_headers = ['S.No', 'Fish Name', 'Qty (KG)', 'Unit Price', 'Total']
    for i, h in enumerate(item_headers):
        ws.cell(row=item_row, column=i + 2, value=h)
    style_header_row(ws, item_row, 2, 6)
    ws.row_dimensions[item_row].height = 26
    
    # Fish dropdown
    fish_dv = DataValidation(type="list", formula1='Fish_Products!$A$4:$A$100', allow_blank=True)
    ws.add_data_validation(fish_dv)
    
    # 10 item rows
    for i in range(10):
        r = item_row + 1 + i
        ws.cell(row=r, column=2, value=i + 1).font = NORMAL_FONT
        ws.cell(row=r, column=2).alignment = CENTER
        fish_dv.add(f'C{r}')
        # Unit Price (col E) — user enters manually
        ws.cell(row=r, column=5).number_format = '#,##0.00'
        # Total = Qty * Unit Price (auto-calculated)
        ws.cell(row=r, column=6, value=f'=IF(D{r}="",0,D{r}*E{r})')
        ws.cell(row=r, column=6).number_format = '#,##0.00'
        
        for c in range(2, 7):
            cell = ws.cell(row=r, column=c)
            cell.border = THIN_BORDER
            if i % 2 == 1:
                cell.fill = ALT_FILL
        ws.row_dimensions[r].height = 22
    
    # ── Grand Total only ──
    total_row = item_row + 12
    ws.cell(row=total_row, column=4, value='Grand Total:').font = Font(name='Calibri', size=14, bold=True, color=COLORS['primary'])
    ws.cell(row=total_row, column=4).alignment = RIGHT
    ws.merge_cells(start_row=total_row, start_column=4, end_row=total_row, end_column=5)
    c = ws.cell(row=total_row, column=6, value=f'=SUM(F{item_row+1}:F{item_row+10})')
    c.font = Font(name='Calibri', size=14, bold=True, color=COLORS['primary'])
    c.number_format = '#,##0.00'
    c.border = Border(
        bottom=Side(style='double', color=COLORS['primary']),
        top=Side(style='thin', color=COLORS['primary'])
    )
    
    # ── Footer ──
    foot = total_row + 3
    ws.merge_cells(f'B{foot}:D{foot}')
    ws.cell(row=foot, column=2, value='Terms & Conditions:').font = BOLD_FONT
    ws.merge_cells(f'B{foot+1}:D{foot+2}')
    ws.cell(row=foot + 1, column=2, value='1. Goods once sold will not be returned.\n2. Payment due within 7 days.\n3. Subject to local jurisdiction.').font = SMALL_FONT
    ws.cell(row=foot + 1, column=2).alignment = Alignment(wrap_text=True, vertical='top')
    
    ws.merge_cells(f'E{foot}:F{foot}')
    ws.cell(row=foot, column=5, value='Authorized Signature').font = BOLD_FONT
    ws.cell(row=foot, column=5).alignment = CENTER
    ws.cell(row=foot, column=5).border = Border(top=Side(style='thin', color=COLORS['dark']))

    # Signature name & company (row 27 & 28)
    sig_name_row = foot + 1
    ws.merge_cells(f'E{sig_name_row}:F{sig_name_row}')
    c = ws.cell(row=sig_name_row, column=5, value='MAM.Aasik Ahamed(President).')
    c.font = Font(name='Calibri', size=11, bold=True, color=COLORS['dark'])
    c.alignment = Alignment(horizontal='center', vertical='center')

    sig_company_row = foot + 2
    ws.merge_cells(f'E{sig_company_row}:F{sig_company_row}')
    c = ws.cell(row=sig_company_row, column=5, value='MAYIZ SEA FOODS.')
    c.font = Font(name='Calibri', size=11, bold=True, color=COLORS['dark'])
    c.alignment = Alignment(horizontal='center', vertical='center')
    
    # ── Print Instructions ──
    instr_row = foot + 4
    ws.merge_cells(f'B{instr_row}:F{instr_row}')
    ws.cell(row=instr_row, column=2, value='HOW TO PRINT / SAVE AS PDF:').font = Font(name='Calibri', size=11, bold=True, color=COLORS['danger'])
    ws.merge_cells(f'B{instr_row+1}:F{instr_row+3}')
    ws.cell(row=instr_row + 1, column=2).font = Font(name='Calibri', size=10, color=COLORS['medium'])
    ws.cell(row=instr_row + 1, column=2).alignment = Alignment(wrap_text=True, vertical='top')
    ws.cell(row=instr_row + 1, column=2, value=(
        'PRINT INVOICE: Press Ctrl+P.\n'
        'To print 4 small invoices on 1 A4 sheet: Set "Copies" to 4, and under printer properties choose "4 Pages per Sheet".\n'
        'DOWNLOAD AS PDF: File > Save As > PDF.'
    ))
    
    # ── A4 Print Area ──
    ws.print_area = f'B1:F{foot + 2}'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    
    # Page margins (inches) for A4
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
