"""Dashboard and Reports — uses fish names instead of categories for charts"""
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from helpers import *
from config import *


def build_dashboard(ws):
    set_sheet_tab_color(ws, COLORS['primary'])
    ws.sheet_view.showGridLines = False
    
    widths = {'A': 3}
    for letter in 'BCDEFGHIJKLM':
        widths[letter] = 16
    set_column_widths(ws, widths)
    
    # ── Title Bar ──
    for col in range(2, 13):
        ws.cell(row=1, column=col).fill = PatternFill(start_color=COLORS['primary'], end_color=COLORS['primary'], fill_type='solid')
    ws.merge_cells('B1:L1')
    c = ws.cell(row=1, column=2, value='OCEAN FRESH FISH MARKET - DASHBOARD')
    c.font = Font(name='Calibri', size=18, bold=True, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 50
    
    ws.merge_cells('B2:L2')
    c = ws.cell(row=2, column=2, value='Business Management System  |  Real-Time Overview')
    c.font = Font(name='Calibri', size=10, color=COLORS['medium'])
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 25
    
    # ── KPI Cards ──
    row = 4
    cards = [
        ('TOTAL SALES', '=SUM(Sales_Records!F4:F500)', 1),
        ('TOTAL PURCHASES', '=SUM(Purchase_Records!D4:D500)', 5),
        ('TOTAL CUSTOMERS', '=COUNTA(Customers!A4:A500)', 0),
        ('FISH PRODUCTS', '=COUNTA(Fish_Products!A4:A500)', 4),
    ]
    col = 2
    for title, formula, idx in cards:
        create_card(ws, row, col, title, formula, idx)
        col += 3
    
    # ── Navigation ──
    nav_row = 8
    ws.merge_cells(f'B{nav_row}:L{nav_row}')
    ws.cell(row=nav_row, column=2, value='QUICK NAVIGATION').font = SUBTITLE_FONT
    
    nav_items = ['Customers', 'Fish_Products', 'Invoice', 'Sales_Records',
                 'Purchase_Records', 'Reports', 'Settings']
    nav_labels = ['Customers', 'Fish Products', 'Invoice', 'Sales',
                  'Purchases', 'Reports', 'Settings']
    col = 2
    for i, (sheet, label) in enumerate(zip(nav_items, nav_labels)):
        cell = ws.cell(row=nav_row + 1, column=col)
        cell.value = label
        cell.font = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
        cell.fill = CARD_FILLS[i % len(CARD_FILLS)]
        cell.alignment = CENTER
        cell.border = THIN_BORDER
        cell.hyperlink = f"#{sheet}!A1"
        col += 1

    # ── Chart data (hidden area row 14+) — Sales by Fish Name ──
    top_fish = ['Pomfret (White)', 'King Fish (Surmai)', 'Seer Fish (Vanjaram)',
                'Tuna', 'Hilsa', 'Barramundi']
    ws.cell(row=14, column=2, value='Fish Name').font = BOLD_FONT
    ws.cell(row=14, column=3, value='Sales').font = BOLD_FONT
    for i, name in enumerate(top_fish):
        ws.cell(row=15 + i, column=2, value=name)
        ws.cell(row=15 + i, column=3, value=f'=SUMIF(Sales_Records!D$4:D$500,B{15+i},Sales_Records!F$4:F$500)')

    # Monthly data
    months = ['Jan', 'Feb', 'Mar', 'Apr', 'May']
    ws.cell(row=14, column=5, value='Month').font = BOLD_FONT
    ws.cell(row=14, column=6, value='Sales').font = BOLD_FONT
    sample_sales = [8500, 12000, 15600, 22000, 35930]
    for i, m in enumerate(months):
        ws.cell(row=15 + i, column=5, value=m)
        ws.cell(row=15 + i, column=6, value=sample_sales[i])

    # ── PIE CHART: Sales by Fish Name ──
    pie = PieChart()
    pie.title = "Sales by Sea Fish"
    pie.style = 10
    pie.width = 16
    pie.height = 12
    data = Reference(ws, min_col=3, min_row=14, max_row=20)
    cats = Reference(ws, min_col=2, min_row=15, max_row=20)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showCatName = True
    ws.add_chart(pie, "B25")

    # ── BAR CHART: Monthly Sales ──
    bar = BarChart()
    bar.type = "col"
    bar.title = "Monthly Sales"
    bar.style = 10
    bar.width = 20
    bar.height = 12
    bar.y_axis.title = "Amount (Rs.)"
    bar.x_axis.title = "Month"
    data = Reference(ws, min_col=6, min_row=14, max_row=19)
    cats = Reference(ws, min_col=5, min_row=15, max_row=19)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.series[0].graphicalProperties.solidFill = COLORS['primary_light']
    ws.add_chart(bar, "H25")

    ws.freeze_panes = 'A3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def build_reports(ws):
    set_sheet_tab_color(ws, COLORS['danger'])
    add_sheet_title(ws, 'REPORTS & ANALYTICS', row=1, col=1, merge_end=10)
    
    widths = {'A': 22, 'B': 16, 'C': 16, 'D': 16, 'E': 16, 'F': 22, 'G': 16}
    set_column_widths(ws, widths)
    
    # ── Summary ──
    add_subtitle(ws, 'Key Metrics Summary', row=3, col=1, merge_end=4)
    
    metrics = [
        ('Total Revenue', '=SUM(Sales_Records!F4:F500)'),
        ('Total Cost', '=SUM(Purchase_Records!D4:D500)'),
        ('Total KG Sold', '=SUM(Sales_Records!E4:E500)'),
        ('Avg Invoice Value', '=IFERROR(AVERAGE(Sales_Records!F4:F500),0)'),
        ('Unique Customers', '=COUNTA(Customers!A4:A500)'),
    ]
    
    hr = 5
    ws.cell(row=hr, column=1, value='Metric').font = HEADER_FONT
    ws.cell(row=hr, column=1).fill = HEADER_FILL
    ws.cell(row=hr, column=1).border = THIN_BORDER
    ws.cell(row=hr, column=2, value='Value').font = HEADER_FONT
    ws.cell(row=hr, column=2).fill = HEADER_FILL
    ws.cell(row=hr, column=2).border = THIN_BORDER
    
    for i, (label, formula) in enumerate(metrics):
        r = hr + 1 + i
        ws.cell(row=r, column=1, value=label).font = BOLD_FONT
        ws.cell(row=r, column=1).border = THIN_BORDER
        ws.cell(row=r, column=1).fill = LIGHT_FILL
        c = ws.cell(row=r, column=2, value=formula)
        c.font = BOLD_FONT
        c.number_format = '#,##0.00'
        c.border = THIN_BORDER
    
    # ── Top Selling Fish ──
    add_subtitle(ws, 'Top Selling Sea Fish', row=13, col=1, merge_end=3)
    
    top_headers = ['Fish Name', 'Total Qty Sold', 'Total Revenue']
    for i, h in enumerate(top_headers):
        ws.cell(row=14, column=i + 1, value=h)
    style_header_row(ws, 14, 1, 3)
    
    top_fish = ['Pomfret (White)', 'King Fish (Surmai)', 'Seer Fish (Vanjaram)',
                'Tuna', 'Barramundi', 'Hilsa']
    for i, name in enumerate(top_fish):
        r = 15 + i
        ws.cell(row=r, column=1, value=name).font = NORMAL_FONT
        ws.cell(row=r, column=1).border = THIN_BORDER
        ws.cell(row=r, column=2, value=f'=SUMIF(Sales_Records!D:D,A{r},Sales_Records!E:E)')
        ws.cell(row=r, column=2).border = THIN_BORDER
        ws.cell(row=r, column=2).number_format = '#,##0.00'
        ws.cell(row=r, column=3, value=f'=SUMIF(Sales_Records!D:D,A{r},Sales_Records!F:F)')
        ws.cell(row=r, column=3).border = THIN_BORDER
        ws.cell(row=r, column=3).number_format = '#,##0.00'
    style_data_rows(ws, 15, 20, 1, 3)
    
    # ── Customer Summary ──
    add_subtitle(ws, 'Customer Purchase Summary', row=23, col=1, merge_end=4)
    cust_headers = ['Customer Name', 'Total Orders', 'Total Spent', 'Avg Order']
    for i, h in enumerate(cust_headers):
        ws.cell(row=24, column=i + 1, value=h)
    style_header_row(ws, 24, 1, 4)
    
    for i, cust in enumerate(SAMPLE_CUSTOMERS[:5]):
        r = 25 + i
        name = cust[0]
        ws.cell(row=r, column=1, value=name).font = NORMAL_FONT
        ws.cell(row=r, column=1).border = THIN_BORDER
        ws.cell(row=r, column=2, value=f'=COUNTIF(Sales_Records!C:C,A{r})')
        ws.cell(row=r, column=2).border = THIN_BORDER
        ws.cell(row=r, column=3, value=f'=SUMIF(Sales_Records!C:C,A{r},Sales_Records!F:F)')
        ws.cell(row=r, column=3).border = THIN_BORDER
        ws.cell(row=r, column=3).number_format = '#,##0.00'
        ws.cell(row=r, column=4, value=f'=IFERROR(C{r}/B{r},0)')
        ws.cell(row=r, column=4).border = THIN_BORDER
        ws.cell(row=r, column=4).number_format = '#,##0.00'
    style_data_rows(ws, 25, 29, 1, 4)
    
    # ── Chart: Revenue by Fish ──
    ws.cell(row=32, column=6, value='Fish').font = BOLD_FONT
    ws.cell(row=32, column=7, value='Revenue').font = BOLD_FONT
    for i, name in enumerate(top_fish):
        ws.cell(row=33 + i, column=6, value=name)
        ws.cell(row=33 + i, column=7, value=f'=SUMIF(Sales_Records!D:D,F{33+i},Sales_Records!F:F)')
    
    bar = BarChart()
    bar.type = "col"
    bar.title = "Revenue by Sea Fish"
    bar.style = 10
    bar.width = 22
    bar.height = 13
    bar.y_axis.title = "Revenue (Rs.)"
    data = Reference(ws, min_col=7, min_row=32, max_row=38)
    cats = Reference(ws, min_col=6, min_row=33, max_row=38)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.series[0].graphicalProperties.solidFill = COLORS['primary_light']
    ws.add_chart(bar, "F3")
    
    ws.freeze_panes = 'A3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
