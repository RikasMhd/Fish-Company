"""
Injects VBA macros by enabling trust access via registry, then using COM.
Also adds macro buttons to the Invoice sheet.
"""
import os, sys, time, winreg
import win32com.client as win32

def enable_vba_access():
    """Temporarily enable programmatic access to VBA projects via registry."""
    key_path = r"Software\Microsoft\Office\16.0\Excel\Security"
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE | winreg.KEY_READ)
        # Save old value
        try:
            old_val, _ = winreg.QueryValueEx(key, "AccessVBOM")
        except:
            old_val = 0
        winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, 1)
        winreg.CloseKey(key)
        return old_val
    except Exception as e:
        print(f"Registry access failed: {e}")
        return None

def restore_vba_access(old_val):
    """Restore original VBA access setting."""
    key_path = r"Software\Microsoft\Office\16.0\Excel\Security"
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE)
        winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, old_val if old_val else 0)
        winreg.CloseKey(key)
    except:
        pass

def main():
    xlsx_path = os.path.abspath(os.path.join(os.path.dirname(__file__), 'Fish_Billing_System_v7.xlsx'))
    xlsm_path = xlsx_path.replace('_v7.xlsx', '_v7.xlsm')
    bas_path = os.path.abspath(os.path.join(os.path.dirname(__file__), 'InvoiceMacros.bas'))
    
    if not os.path.exists(xlsx_path):
        print(f"ERROR: {xlsx_path} not found.")
        sys.exit(1)
    
    # Enable VBA access
    print("Enabling VBA project access...")
    old_val = enable_vba_access()
    
    print("Opening Excel...")
    excel = win32.DispatchEx('Excel.Application')
    try:
        excel.Visible = True
    except:
        pass
    
    try:
        excel.DisplayAlerts = False
    except:
        pass
    
    try:
        wb = excel.Workbooks.Open(xlsx_path)
        time.sleep(2)
        
        # Import the .bas module
        print("Importing VBA module...")
        wb.VBProject.VBComponents.Import(bas_path)
        
        # Add buttons to Invoice sheet using Form Controls
        print("Adding macro buttons to Invoice sheet...")
        ws_inv = wb.Sheets("Invoice")
        
        btn_top = ws_inv.Rows("35:35").Top
        btn_left = ws_inv.Columns("B:B").Left
        
        # xlButtonControl = 0
        buttons_info = [
            ("Save & Print", "SaveAndPrintInvoice", btn_left, btn_top, 100, 32),
            ("Save Invoice", "SaveInvoice", btn_left + 110, btn_top, 100, 32),
            ("Download PDF", "ExportToPDF", btn_left + 220, btn_top, 100, 32),
            ("Clear Form", "ClearInvoiceForm", btn_left + 330, btn_top, 100, 32),
        ]
        
        for text, macro, left, top, width, height in buttons_info:
            shp = ws_inv.Shapes.AddFormControl(0, left, top, width, height)
            shp.OnAction = macro
            shp.TextFrame.Characters().Text = text
        
        # Save as xlsm
        if os.path.exists(xlsm_path):
            os.remove(xlsm_path)
        
        print(f"Saving as: {xlsm_path}")
        wb.SaveAs(xlsm_path, FileFormat=52)
        wb.Close(False)
        
        print("\n[OK] SUCCESS! Macro-enabled workbook created:")
        print(f"     {xlsm_path}")
        print("\nButtons added to Invoice sheet:")
        print("  - Save & Print : Saves data + prints + clears + increments invoice#")
        print("  - Save Invoice : Saves data + clears (no print)")
        print("  - Download PDF : Exports invoice as PDF")
        print("  - Clear Form   : Clears invoice fields only")
        
    except Exception as e:
        print(f"ERROR: {e}")
        try:
            wb.Close(False)
        except:
            pass
    finally:
        try:
            excel.DisplayAlerts = True
        except:
            pass
        try:
            excel.Quit()
        except:
            pass
            
        # Restore original setting
        if old_val is not None:
            restore_vba_access(old_val)
            print("\nVBA access setting restored.")

if __name__ == '__main__':
    main()
