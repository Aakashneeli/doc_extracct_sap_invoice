import os
import fitz  # PyMuPDF
from groq import Groq
from dotenv import load_dotenv
import json
from collections import defaultdict
import openpyxl

# Load environment variables from .env file
load_dotenv()


def extract_text_from_pdf(pdf_path: str) -> str:
    """Extracts raw text content from a PDF file."""
    try:
        if not os.path.exists(pdf_path):
            print(f"❌ ERROR: PDF file not found at '{pdf_path}'.")
            return ""
        doc = fitz.open(pdf_path)
        text = ""
        for page in doc:
            text += page.get_text()
        doc.close()
        # No need for a print statement here, the main block handles it
        return text
    except Exception as e:
        print(f"Error extracting text from PDF: {e}")
        return ""

# --- UPDATED UTILITY FUNCTION TO LOAD VENDOR MASTER ---
def load_vendor_master(filepath: str) -> dict:
    """Loads vendor master data from a two-column, tab-separated file."""
    vendor_map = {}
    print(f"📄 Loading Vendor Master from '{filepath}'...")
    try:
        with open(filepath, 'r') as f:
            next(f)  # Skip the header line
            for line in f:
                # Switched to splitting by Tab and expecting 2 columns
                parts = line.strip().split('\t')
                if len(parts) == 2:
                    name, code = parts
                    # Use the vendor name (in uppercase) as the unique key
                    vendor_map[name.strip().upper()] = code.strip()
    except FileNotFoundError:
        print(f"❌ CRITICAL ERROR: Vendor Master file not found at '{filepath}'.")
        return {}
    except StopIteration:
        print(f"⚠️ WARNING: Vendor Master file '{filepath}' might be empty or header is missing.")
    
    if not vendor_map:
         print(f"⚠️ WARNING: Vendor Master was loaded but no valid data was found. Check the file format.")
    else:
        print("✅ Vendor Master loaded successfully.")
    return vendor_map


def load_gl_accounts(filepath: str) -> dict:
    """Loads GL accounts and their codes from a text file."""
    gl_map = {}
    print(f"📄 Loading GL Accounts from '{filepath}'...")
    try:
        with open(filepath, 'r') as f:
            # Assumes the first line is a header and skips it.
            # If your file has no header, you can remove the next(f) line.
            next(f)
            for line in f:
                # This assumes the separator is a tab. Change '\t' if it's different (e.g., ' - ').
                parts = line.strip().split('\t')
                if len(parts) == 2:
                    account_name, account_code = parts
                    gl_map[account_name.strip()] = account_code.strip()
    except FileNotFoundError:
        print(f"❌ CRITICAL ERROR: GL Account file not found at '{filepath}'.")
        return {}
    except StopIteration:
        print(f"⚠️ WARNING: GL Account file '{filepath}' might be empty or header is missing.")
    print("✅ GL Accounts loaded successfully.")
    return gl_map

# --- PHASE 1 FUNCTION (Updated for City Extraction) ---
def get_invoice_data_from_groq(text_content: str) -> dict:
    """Sends extracted text to Groq LLM for data extraction, including vendor city."""
    api_key = os.getenv("GROQ_API_KEY")
    if not api_key:
        raise ValueError("GROQ_API_KEY not found in environment variables.")
    client = Groq(api_key=api_key)
    prompt = f"""
    You are an expert data extraction AI. Analyze the invoice text and return a structured JSON object.
    Desired JSON structure:
    {{
      "vendor_name": "string", "vendor_gstin": "string", "vendor_address": "string",
      "vendor_city": "string",
      "invoice_number": "string", "invoice_date": "DD/MM/YYYY", "due_date": "DD/MM/YYYY",
      "bill_to_name": "string", "bill_to_gstin": "string", "bill_to_address": "string",
      "line_items": [
        {{
          "description": "string", "hsn_sac": "string", "quantity": "float", "rate": "float",
          "cgst_percent": "float", "cgst_amount": "float", "sgst_percent": "float", "sgst_amount": "float",
          "amount": "float"
        }}
      ], "sub_total": "float", "total_taxable_amount": "float", "total_cgst": "float", "total_sgst": "float",
      "rounding": "float", "grand_total": "float", "amount_payable": "float", "amount_in_words": "string",
      "currency": "string (ISO 4217 code, e.g., INR)"
    }}
    Rules:
    - Extract the city from the vendor's address for the 'vendor_city' field.
    - Capture all 8 digits for HSN/SAC codes.
    - Determine the correct three-letter ISO 4217 currency code.
    - Provide final, calculated numbers only, no math expressions in JSON values.
    --- INVOICE TEXT START ---
    {text_content}
    --- INVOICE TEXT END ---
    Return ONLY the JSON object.
    """
    print("🧠 Sending data to Groq for extraction (with city detection)...")
    try:
        chat_completion = client.chat.completions.create(
            messages=[{"role": "user", "content": prompt}],
            model="meta-llama/llama-4-maverick-17b-128e-instruct",
            temperature=0,
            response_format={"type": "json_object"}
        )
        response_content = chat_completion.choices[0].message.content
        print("✅ Received structured data from Groq.")
        return json.loads(response_content)
    except Exception as e:
        print(f"Error communicating with Groq API: {e}")
        return {}

# --- DYNAMIC CATEGORIZATION FUNCTION ---
def get_dynamic_categories(line_items: list, valid_categories: list) -> dict:
    """Uses an LLM to categorize line items based on a dynamically loaded list of valid expenses."""
    print("🤖 Asking AI to categorize line items...")
    api_key = os.getenv("GROQ_API_KEY")
    client = Groq(api_key=api_key)
    descriptions = [item['description'] for item in line_items]

    prompt = f"""
    You are an expert accounts payable clerk. Your task is to categorize a list of invoice items.
    You MUST map each item to one of the following predefined categories:
    {valid_categories}

    Here is the list of item descriptions from an invoice:
    {descriptions}

    Return a JSON object that maps each description to one of the predefined categories.
    Return ONLY the JSON object.
    """
    try:
        chat_completion = client.chat.completions.create(
            messages=[{"role": "user", "content": prompt}],
            model="meta-llama/llama-4-maverick-17b-128e-instruct",
            temperature=0,
            response_format={"type": "json_object"}
        )
        categories = json.loads(chat_completion.choices[0].message.content)
        print("✅ AI categorization complete.")
        return categories
    except Exception as e:
        print(f"Error during AI categorization: {e}")
        return {desc: "Other" for desc in descriptions}

# --- UPGRADED PHASE 2 FUNCTIONS ---
def categorize_and_aggregate(line_items: list, gl_account_map: dict) -> dict:
    """Aggregates line items using dynamically assigned categories."""
    valid_categories = list(gl_account_map.keys())
    # Add a fallback category
    valid_categories.append("Other")
    
    category_map = get_dynamic_categories(line_items, valid_categories)
    
    print("📊 Aggregating line items by dynamic category and tax rate...")
    aggregated_data = defaultdict(lambda: {'net_amount': 0, 'gst_amount': 0, 'hsn_codes': set()})
    
    for item in line_items:
        description = item.get('description', '')
        category = category_map.get(description, "Other")
        tax_rate = item.get('cgst_percent', 0) + item.get('sgst_percent', 0)
        group_key = (category, tax_rate)
        
        aggregated_data[group_key]['net_amount'] += item.get('amount', 0)
        aggregated_data[group_key]['gst_amount'] += item.get('cgst_amount', 0) + item.get('sgst_amount', 0)
        aggregated_data[group_key]['hsn_codes'].add(item.get('hsn_sac'))
        
    print("✅ Aggregation complete.")
    return aggregated_data

def map_to_sap_format(aggregated_data: dict, invoice_data: dict, gl_account_map: dict) -> list:
    """Applies business rules with a dynamically loaded GL Account map."""
    print("🗺️ Mapping data to SAP format...")
    TAX_CODE_MAP = {12.0: "C2", 18.0: "C3", 5.0: "C1", 28.0: "C4"}
    location = invoice_data.get("vendor_city", "UNKNOWN")
    cost_center = f"Z00{location.upper()}"
    
    # Add a fallback GL code for the 'Other' category
    gl_account_map_with_fallback = gl_account_map.copy()
    gl_account_map_with_fallback['Other'] = '999999' # Default fallback code
    
    sap_rows = []
    for (category, tax_rate), data in aggregated_data.items():
        net_amount = data['net_amount']
        gst_amount = data['gst_amount']
        gross_amount = net_amount + gst_amount
        row = {
            "Expense Type": category,
            "GL A/C Number (Finance use only)": gl_account_map_with_fallback.get(category, "NOT_FOUND"),
            "Location/Business Area": location,
            "Cost Center": cost_center,
            "Tax Code": TAX_CODE_MAP.get(tax_rate, "NOT_FOUND"),
            "HSN/SAC Code": ", ".join(sorted(list(data['hsn_codes']))),
            "Net Invoice Amount": round(net_amount, 2),
            "GST/Other Sales Taxes": round(gst_amount, 2),
            "Gross Amount": round(gross_amount, 2),
            "WHT/TDS": 0,
            "Amount Payable": round(gross_amount, 2),
            "Currency": invoice_data.get("currency", "INR")
        }
        sap_rows.append(row)
    print("✅ SAP data mapping complete.")
    return sap_rows

# --- PHASE 3 FUNCTION (No Changes) ---
def create_excel_from_template(sap_data: list, template_path: str, sheet_name: str, start_row: int, output_filename: str):
    """Loads an existing Excel template, writes data to it, and saves as a new file."""
    print(f"📄 Loading template '{template_path}'...")
    try:
        wb = openpyxl.load_workbook(template_path)
        ws = wb[sheet_name]
    except FileNotFoundError:
        print(f"❌ ERROR: Template file not found at '{template_path}'.")
        return
    except KeyError:
        print(f"❌ ERROR: Sheet named '{sheet_name}' not found in the template.")
        return
    headers = ["Expense Type", "GL A/C Number (Finance use only)", "Location/Business Area", "Cost Center", "Tax Code", "HSN/SAC Code", "Net Invoice Amount", "GST/Other Sales Taxes", "Gross Amount", "WHT/TDS", "Amount Payable", "Currency"]
    current_row = start_row
    for row_data in sap_data:
        for col_num, header in enumerate(headers, 1):
            ws.cell(row=current_row, column=col_num, value=row_data.get(header))
        current_row += 1
    wb.save(output_filename)
    print(f"✅ Successfully created formatted Excel file: '{output_filename}'")

# --- MAIN EXECUTION BLOCK ---
if __name__ == "__main__":
    import sys
    
    # Check if PDF file path is provided as command line argument
    if len(sys.argv) < 2:
        print("📝 Usage: python extract_invoice.py <pdf_file_path> [output_file_name]")
        print("📂 Available PDF files in current directory:")
        import glob
        pdf_files = glob.glob("*.pdf")
        if pdf_files:
            for i, pdf in enumerate(pdf_files, 1):
                print(f"   {i}. {pdf}")
            print("\n💡 Example: python extract_invoice.py 'Inv PDF.pdf'")
        else:
            print("   No PDF files found in current directory")
        exit()
    
    # Get PDF file path from command line argument
    pdf_file_path = sys.argv[1]
    
    # Generate output file name based on input PDF name
    pdf_basename = os.path.splitext(os.path.basename(pdf_file_path))[0]
    if len(sys.argv) >= 3:
        output_file = sys.argv[2]
    else:
        output_file = f"SAP_Invoice_Upload_{pdf_basename.replace(' ', '_')}.xlsx"
    
    # Define file paths and settings
    gl_account_file = "GL Account SAP Ac Code.txt"
    vendor_master_file = "Vendor Name SAP Vendor Code.txt"
    template_file = "Excel1.xlsx"
    target_sheet = "Decoration_Apr-25"
    data_start_row = 5
    
    print(f"📄 Processing PDF: {pdf_file_path}")
    print(f"📊 Output will be saved as: {output_file}")
    
    # Validate that the PDF file exists
    if not os.path.exists(pdf_file_path):
        print(f"❌ ERROR: PDF file '{pdf_file_path}' not found!")
        print("📂 Available PDF files in current directory:")
        import glob
        pdf_files = glob.glob("*.pdf")
        if pdf_files:
            for i, pdf in enumerate(pdf_files, 1):
                print(f"   {i}. {pdf}")
        else:
            print("   No PDF files found in current directory")
        exit()
    
    print("🔄 Starting invoice processing pipeline...")
    
    # Load business rules from external files at the start
    gl_map = load_gl_accounts(gl_account_file)
    vendor_map = load_vendor_master(vendor_master_file)
    if not gl_map or not vendor_map:
        print("Halting execution due to missing master data.")
        exit()

    # --- Run the full pipeline ---
    print("\n" + "="*50)
    print(f"PROCESSING: {os.path.basename(pdf_file_path)}")
    print("="*50)
    
    # Phase 1: Extract
    print("\n📋 PHASE 1: EXTRACTING DATA FROM PDF")
    invoice_text = extract_text_from_pdf(pdf_file_path)
    if not invoice_text: 
        print(f"❌ Failed to extract text from {pdf_file_path}")
        exit()
        
    structured_data = get_invoice_data_from_groq(invoice_text)
    if not structured_data: 
        print("❌ Failed to get structured data from Groq")
        exit()
        
    # --- Updated Step: Find the Vendor Code by Name ---
    print("\n🏢 VENDOR LOOKUP")
    invoice_vendor_name = structured_data.get("vendor_name", "").strip().upper()
    found_vendor_code = vendor_map.get(invoice_vendor_name, "NOT_FOUND")
    
    if found_vendor_code != "NOT_FOUND":
        print(f"✅ Vendor Code found for '{invoice_vendor_name}': {found_vendor_code}")
    else:
        print(f"⚠️ WARNING: Vendor '{invoice_vendor_name}' not found in Vendor Master. An exact name match is required.")

    # Phase 2: Transform
    print("\n🔄 PHASE 2: TRANSFORMING DATA")
    aggregated_items = categorize_and_aggregate(structured_data.get("line_items", []), gl_map)
    final_sap_data = map_to_sap_format(aggregated_items, structured_data, gl_map)
        
    # Phase 3: Load
    print("\n📊 PHASE 3: CREATING EXCEL FILE")
    create_excel_from_template(sap_data=final_sap_data, template_path=template_file, sheet_name=target_sheet, start_row=data_start_row, output_filename=output_file)
    
    print("\n" + "="*50)
    print("🎉 PROCESSING COMPLETE!")
    print(f"📄 Input: {pdf_file_path}")
    print(f"📊 Output: {output_file}")
    print("="*50)