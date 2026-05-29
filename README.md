# Fish Billing System

An automated Python-based solution for generating a complete, macro-enabled Excel workbook for a Fish Market (e.g., MAYIZ SEA FOODS). This system handles billing, stock management, customer records, and dashboard reporting.

## Features

- **Automated Excel Generation**: Uses `openpyxl` to programmatically build an entire Excel workbook from scratch, complete with custom styling, formatting, and sample data.
- **Multiple Sheets**: Includes structured sheets for:
  - Dashboard
  - Customers
  - Fish Products
  - Invoice
  - Sales Records
  - Purchase Records
  - Reports
  - Settings
- **Macro Injection**: Uses `win32com` (via Excel COM interop) to automatically inject VBA macros (`InvoiceMacros.bas`) into the generated workbook.
- **Automated UI Controls**: Programmatically adds Form Control buttons directly into the Excel "Invoice" sheet, wired up to the injected macros.
- **Invoice Automation**: Macros allow for:
  - Saving and printing invoices
  - Exporting invoices to PDF
  - Clearing the invoice form
  - Automatically incrementing the invoice number

## Project Structure

- `build.py` - The main builder script that generates the `Fish_Billing_System_v7.xlsx` file using `openpyxl`.
- `add_macros.py` - The script that takes the generated `.xlsx` file, enables VBA access, injects `InvoiceMacros.bas`, adds macro buttons, and saves it as `Fish_Billing_System_v7.xlsm`.
- `InvoiceMacros.bas` - The raw VBA code containing the macros for the Invoice sheet.
- `config.py` - Configuration constants, color palettes, styles, and sample data used during generation.
- `sheets_*.py` - Modularized Python scripts responsible for generating specific sheets (e.g., `sheets_invoice.py`, `sheets_dashboard.py`).
- `helpers.py` - Utility functions for styling and Excel cell manipulation.

## Prerequisites

- **OS**: Windows (Required for Excel COM Interop)
- **Software**: Microsoft Excel (Desktop Version)
- **Python Packages**:
  - `openpyxl`
  - `pywin32`

## Installation

1. Clone or download this repository.
2. Install the required Python packages:
   ```bash
   pip install openpyxl pywin32
   ```

## Usage

### 1. Generate the Excel Workbook

Run the main build script to generate the structured `.xlsx` file:
```bash
python build.py
```
This will create `Fish_Billing_System_v7.xlsx` in the project directory.

### 2. Inject Macros and Finalize

Run the macro injection script to add VBA code, add buttons, and save as `.xlsm`:
```bash
python add_macros.py
```
*Note: This script will temporarily modify your Windows Registry to allow programmatic access to the Excel VBA project object model, and then restore the setting afterward. It will briefly open Microsoft Excel in the background.*

### 3. Open the System

Open the generated `Fish_Billing_System_v7.xlsm` file in Microsoft Excel. Make sure to **Enable Macros** if prompted by Excel's security banner. You can now use the fully functional Fish Billing System!

## Configuration

You can modify the sample data, business details, and color themes by editing the `config.py` file before running `build.py`. 

Business settings can also be modified directly within the generated Excel file on the **Settings** sheet.
