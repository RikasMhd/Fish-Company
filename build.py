"""
OCEAN FRESH FISH MARKET — Excel Billing & Stock Management System
Main builder script — generates the complete workbook.
"""
import os
from openpyxl import Workbook
from config import SHEET_NAMES
from sheets_settings import build_settings
from sheets_customers import build_customers
from sheets_fish import build_fish_products
from sheets_invoice import build_invoice
from sheets_data import build_sales, build_purchases
from sheets_dashboard import build_dashboard, build_reports


def main():
    wb = Workbook()
    
    # Create all sheets
    sheets = {}
    for i, name in enumerate(SHEET_NAMES):
        if i == 0:
            ws = wb.active
            ws.title = name
        else:
            ws = wb.create_sheet(title=name)
        sheets[name] = ws
    
    print("Building Settings...")
    build_settings(sheets['Settings'])
    
    print("Building Customers...")
    build_customers(sheets['Customers'])
    
    print("Building Fish Products...")
    build_fish_products(sheets['Fish_Products'])
    
    print("Building Invoice...")
    build_invoice(sheets['Invoice'])
    
    print("Building Sales Records...")
    build_sales(sheets['Sales_Records'])
    
    print("Building Purchase Records...")
    build_purchases(sheets['Purchase_Records'])
    
    print("Building Reports...")
    build_reports(sheets['Reports'])
    
    print("Building Dashboard...")
    build_dashboard(sheets['Dashboard'])
    
    # Set Dashboard as active sheet
    wb.active = sheets['Dashboard']
    
    # Save
    output = os.path.join(os.path.dirname(__file__), 'Fish_Billing_System_v7.xlsx')
    wb.save(output)
    print(f"\n[OK] Workbook saved: {output}")
    print("Open in Excel to use the Fish Billing System!")


if __name__ == '__main__':
    main()
