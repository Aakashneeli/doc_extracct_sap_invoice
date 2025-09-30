import os
import openpyxl
from datetime import datetime

print("=" * 70)
print("EXCEL FILE STATUS CHECKER")
print("=" * 70)

files = [
    'SAP_Invoice_Upload_Inv_PDF.xlsx',
    'SAP_Invoice_Upload_Nesco_RentPDF.xlsx'
]

for file in files:
    print(f"\n📁 FILE: {file}")
    print("-" * 50)
    
    # Check if file exists
    if os.path.exists(file):
        # File properties
        stat = os.stat(file)
        print(f"   ✅ File exists: YES")
        print(f"   📏 File size: {stat.st_size:,} bytes")
        print(f"   📅 Last modified: {datetime.fromtimestamp(stat.st_mtime)}")
        print(f"   🔐 File permissions: {oct(stat.st_mode)}")
        
        # Check if file is currently open (temp files indicate this)
        temp_file = f"~${file}"
        if os.path.exists(temp_file):
            print(f"   ⚠️  CURRENTLY OPEN: Excel temp file exists ({temp_file})")
        else:
            print(f"   ✅ NOT CURRENTLY OPEN: No temp file found")
            
        # Try to open and read key data
        try:
            wb = openpyxl.load_workbook(file)
            ws = wb['Decoration_Apr-25']
            
            print(f"   📊 Sheet access: SUCCESS")
            print(f"   🏢 Expense Type (Row 5): '{ws.cell(5,1).value}'")
            print(f"   🏦 GL Account (Row 5): '{ws.cell(5,2).value}'")
            print(f"   📍 Location (Row 5): '{ws.cell(5,3).value}'")
            
            # Check if data exists in multiple rows
            has_data_rows = []
            for row in range(5, 10):
                if ws.cell(row, 1).value:
                    has_data_rows.append(row)
            print(f"   📋 Data rows found: {has_data_rows}")
            
            wb.close()
            
        except PermissionError:
            print(f"   ❌ PERMISSION ERROR: File is locked or read-only")
        except Exception as e:
            print(f"   ❌ ERROR reading file: {e}")
    else:
        print(f"   ❌ File exists: NO")

print("\n" + "=" * 70)
print("INSTRUCTIONS TO CHECK EXCEL READ-ONLY STATUS:")
print("=" * 70)
print("1. Close ALL Excel windows completely")
print("2. Right-click on each Excel file → Properties")
print("3. Check if 'Read-only' attribute is checked")
print("4. Open Excel file and look at the title bar:")
print("   - If it shows '[Read-Only]' → File is in read-only mode")
print("   - If it shows '[Compatibility Mode]' → Old Excel format")
print("   - Normal title = File is editable")
print("5. When opening, Excel might ask 'Enable Editing' - click it")
print("\n💡 TIP: Try opening files with 'Open with Excel' instead of double-clicking")