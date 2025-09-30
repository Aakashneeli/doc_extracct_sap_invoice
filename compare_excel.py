import openpyxl

print("=" * 60)
print("COMPARING EXCEL FILES")
print("=" * 60)

# Load both Excel files
wb1 = openpyxl.load_workbook('SAP_Invoice_Upload_Inv_PDF.xlsx')
ws1 = wb1['Decoration_Apr-25']

wb2 = openpyxl.load_workbook('SAP_Invoice_Upload_Nesco_RentPDF.xlsx')
ws2 = wb2['Decoration_Apr-25']

print("\n📄 INV PDF.xlsx (Row 5):")
print(f"   Expense Type: {ws1.cell(5,1).value}")
print(f"   GL Account: {ws1.cell(5,2).value}")
print(f"   Location: {ws1.cell(5,3).value}")
print(f"   Cost Center: {ws1.cell(5,4).value}")
print(f"   Net Amount: {ws1.cell(5,7).value}")
print(f"   HSN Codes: {ws1.cell(5,6).value}")

print("\n📄 NESCO RENTPDF.xlsx (Row 5):")
print(f"   Expense Type: {ws2.cell(5,1).value}")
print(f"   GL Account: {ws2.cell(5,2).value}")
print(f"   Location: {ws2.cell(5,3).value}")
print(f"   Cost Center: {ws2.cell(5,4).value}")
print(f"   Net Amount: {ws2.cell(5,7).value}")
print(f"   HSN Codes: {ws2.cell(5,6).value}")

print(f"\n🔍 Are the files identical? {ws1.cell(5,1).value == ws2.cell(5,1).value and ws1.cell(5,3).value == ws2.cell(5,3).value}")
print("=" * 60)