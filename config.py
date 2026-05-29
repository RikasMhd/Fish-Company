"""Configuration and constants for Fish Billing System"""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ── Color Palette (Ocean Theme) ──
COLORS = {
    'primary': '1B4F72',       # Deep ocean blue
    'primary_light': '2E86C1', # Medium blue
    'accent': '17A2B8',        # Teal accent
    'success': '28A745',       # Green
    'warning': 'FFC107',       # Amber
    'danger': 'DC3545',        # Red
    'dark': '1C2833',          # Near black
    'medium': '566573',        # Gray
    'light': 'D6EAF8',        # Light blue
    'lighter': 'EBF5FB',      # Very light blue
    'white': 'FFFFFF',
    'header_bg': '154360',     # Dark blue header
    'row_alt': 'EBF5FB',      # Alternating row
    'border': 'AED6F1',       # Light border
    'gold': 'F39C12',         # Gold accent
    'purple': '8E44AD',       # Purple accent
}

# ── Reusable Styles ──
HEADER_FONT = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
HEADER_FILL = PatternFill(start_color=COLORS['header_bg'], end_color=COLORS['header_bg'], fill_type='solid')
TITLE_FONT = Font(name='Calibri', size=18, bold=True, color=COLORS['primary'])
SUBTITLE_FONT = Font(name='Calibri', size=13, bold=True, color=COLORS['primary_light'])
NORMAL_FONT = Font(name='Calibri', size=11, color=COLORS['dark'])
BOLD_FONT = Font(name='Calibri', size=11, bold=True, color=COLORS['dark'])
SMALL_FONT = Font(name='Calibri', size=9, color=COLORS['medium'])

CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
RIGHT = Alignment(horizontal='right', vertical='center')

THIN_BORDER = Border(
    left=Side(style='thin', color=COLORS['border']),
    right=Side(style='thin', color=COLORS['border']),
    top=Side(style='thin', color=COLORS['border']),
    bottom=Side(style='thin', color=COLORS['border'])
)

ALT_FILL = PatternFill(start_color=COLORS['row_alt'], end_color=COLORS['row_alt'], fill_type='solid')
WHITE_FILL = PatternFill(start_color=COLORS['white'], end_color=COLORS['white'], fill_type='solid')
LIGHT_FILL = PatternFill(start_color=COLORS['light'], end_color=COLORS['light'], fill_type='solid')
SUCCESS_FILL = PatternFill(start_color='D5F5E3', end_color='D5F5E3', fill_type='solid')
WARNING_FILL = PatternFill(start_color='FEF9E7', end_color='FEF9E7', fill_type='solid')
DANGER_FILL = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')

# Card style fills
CARD_FILLS = [
    PatternFill(start_color='1B4F72', end_color='1B4F72', fill_type='solid'),
    PatternFill(start_color='17A2B8', end_color='17A2B8', fill_type='solid'),
    PatternFill(start_color='28A745', end_color='28A745', fill_type='solid'),
    PatternFill(start_color='F39C12', end_color='F39C12', fill_type='solid'),
    PatternFill(start_color='8E44AD', end_color='8E44AD', fill_type='solid'),
    PatternFill(start_color='DC3545', end_color='DC3545', fill_type='solid'),
]
CARD_FONT = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
CARD_VALUE_FONT = Font(name='Calibri', size=20, bold=True, color='FFFFFF')

# Logo path
LOGO_PATH = r'C:\Users\Dell\.gemini\antigravity\brain\c69202f7-fc2d-48d1-8a7d-bc39a9d1bd55\company_logo_1778397988198.png'

# ── Sample Data ──
# Customers: Name, Phone, Type (no ID, address, email, reg date, notes)
SAMPLE_CUSTOMERS = [
    ['Rajesh Kumar', '9876543210', 'Retail'],
    ['Priya Sharma', '9876543211', 'Wholesale'],
    ['Ahmed Khan', '9876543212', 'Retail'],
    ['Sunita Patel', '9876543213', 'Wholesale'],
    ['Vikram Singh', '9876543214', 'Retail'],
    ['Meera Nair', '9876543215', 'Retail'],
    ['Deepak Reddy', '9876543216', 'Wholesale'],
    ['Lakshmi Devi', '9876543217', 'Retail'],
]

# Fish: Name, Supplier, Last Updated
# (no Price — user enters price on Invoice manually)
SAMPLE_FISH = [
    ['Pomfret (White)', 'Ocean Fresh Suppliers', '2026-05-01'],
    ['King Fish (Surmai)', 'Marine Traders', '2026-05-01'],
    ['Seer Fish (Vanjaram)', 'Ocean Fresh Suppliers', '2026-05-02'],
    ['Red Snapper', 'Marine Traders', '2026-05-02'],
    ['Tuna', 'Deep Sea Traders', '2026-05-03'],
    ['Mackerel (Bangda)', 'Ocean Fresh Suppliers', '2026-05-03'],
    ['Sardine (Mathi)', 'Marine Traders', '2026-05-04'],
    ['Barramundi', 'Deep Sea Traders', '2026-05-04'],
    ['Hilsa', 'Bengal Fish Market', '2026-05-05'],
    ['Indian Salmon (Rawas)', 'Ocean Fresh Suppliers', '2026-05-05'],
    ['Silver Pomfret', 'Marine Traders', '2026-05-06'],
    ['Grouper (Kalava)', 'Deep Sea Traders', '2026-05-06'],
]

# Sales: Invoice No, Date, Customer Name, Fish Name, Qty (KG), Total
# (no Unit Price, no Payment Status, no Profit)
SAMPLE_SALES = [
    ['INV-0001', '2026-05-01', 'Rajesh Kumar', 'Pomfret (White)', 5, 2750],
    ['INV-0001', '2026-05-01', 'Rajesh Kumar', 'King Fish (Surmai)', 3, 1950],
    ['INV-0002', '2026-05-02', 'Priya Sharma', 'Seer Fish (Vanjaram)', 20, 14000],
    ['INV-0002', '2026-05-02', 'Priya Sharma', 'Tuna', 10, 8000],
    ['INV-0003', '2026-05-03', 'Ahmed Khan', 'Mackerel (Bangda)', 8, 1760],
    ['INV-0004', '2026-05-04', 'Sunita Patel', 'Barramundi', 15, 14250],
    ['INV-0004', '2026-05-04', 'Sunita Patel', 'Red Snapper', 5, 3000],
    ['INV-0005', '2026-05-05', 'Vikram Singh', 'Hilsa', 2, 2400],
    ['INV-0006', '2026-05-06', 'Meera Nair', 'Sardine (Mathi)', 10, 1500],
    ['INV-0006', '2026-05-06', 'Meera Nair', 'Indian Salmon (Rawas)', 5, 2900],
    ['INV-0007', '2026-05-07', 'Deepak Reddy', 'Pomfret (White)', 25, 13750],
    ['INV-0007', '2026-05-07', 'Deepak Reddy', 'Grouper (Kalava)', 10, 6800],
    ['INV-0008', '2026-05-08', 'Lakshmi Devi', 'Silver Pomfret', 4, 2000],
    ['INV-0009', '2026-05-09', 'Rajesh Kumar', 'Tuna', 3, 2400],
    ['INV-0009', '2026-05-09', 'Rajesh Kumar', 'Red Snapper', 5, 3000],
]

# Purchases: Supplier Name, Fish Name, Qty Purchased, Total Cost, Purchase Date
# (no Buying Price)
SAMPLE_PURCHASES = [
    ['Ocean Fresh Suppliers', 'Pomfret (White)', 50, 17500, '2026-04-28'],
    ['Marine Traders', 'King Fish (Surmai)', 30, 12000, '2026-04-28'],
    ['Ocean Fresh Suppliers', 'Seer Fish (Vanjaram)', 40, 18000, '2026-04-29'],
    ['Deep Sea Traders', 'Tuna', 25, 12500, '2026-04-30'],
    ['Ocean Fresh Suppliers', 'Mackerel (Bangda)', 100, 12000, '2026-05-01'],
    ['Deep Sea Traders', 'Barramundi', 20, 12000, '2026-05-02'],
    ['Bengal Fish Market', 'Hilsa', 15, 12000, '2026-05-03'],
    ['Marine Traders', 'Sardine (Mathi)', 120, 9600, '2026-05-04'],
    ['Ocean Fresh Suppliers', 'Indian Salmon (Rawas)', 40, 14000, '2026-05-05'],
    ['Deep Sea Traders', 'Grouper (Kalava)', 25, 10500, '2026-05-06'],
]

SETTINGS_DATA = {
    'Business Name': 'MAYIZ SEA FOODS',
    'Address': '123 Harbor Road, Marine Drive, Mumbai - 400001',
    'Phone': '+94 76 653 5430',
    'Email': 'info@oceanfreshfish.com',
    'Invoice Prefix': 'INV-',
    'Currency Symbol': 'Rs.',
}

SHEET_NAMES = [
    'Dashboard', 'Customers', 'Fish_Products', 'Invoice',
    'Sales_Records', 'Purchase_Records', 'Reports', 'Settings'
]

