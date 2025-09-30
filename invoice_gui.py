import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import threading
from datetime import datetime
import traceback

# Import your existing invoice processing functions
from extract_invoice import (
    extract_text_from_pdf,
    get_invoice_data_from_groq,
    load_gl_accounts,
    load_vendor_master,
    categorize_and_aggregate,
    map_to_sap_format,
    create_excel_from_template
)

class InvoiceProcessorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Invoice PDF to Excel Converter")
        self.root.geometry("600x500")
        self.root.configure(bg="#f0f2f5")
        
        # Center the window
        self.center_window()
        
        # Variables
        self.selected_file = tk.StringVar()
        self.processing = False
        
        # Create GUI elements
        self.create_widgets()
        
        # Load master data at startup
        self.load_master_data()
    
    def center_window(self):
        """Center the window on screen"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
    
    def create_widgets(self):
        """Create all GUI widgets"""
        
        # Main frame
        main_frame = tk.Frame(self.root, bg="#f0f2f5", padx=40, pady=30)
        main_frame.pack(fill="both", expand=True)
        
        # Title
        title_label = tk.Label(
            main_frame,
            text="📄 Invoice PDF to Excel Converter",
            font=("Segoe UI", 20, "bold"),
            fg="#2c3e50",
            bg="#f0f2f5"
        )
        title_label.pack(pady=(0, 10))
        
        # Subtitle
        subtitle_label = tk.Label(
            main_frame,
            text="Upload your invoice PDF and get a formatted Excel file ready for SAP",
            font=("Segoe UI", 10),
            fg="#7f8c8d",
            bg="#f0f2f5"
        )
        subtitle_label.pack(pady=(0, 30))
        
        # File selection frame
        file_frame = tk.Frame(main_frame, bg="#ffffff", relief="solid", bd=1)
        file_frame.pack(fill="x", pady=(0, 20))
        
        file_inner_frame = tk.Frame(file_frame, bg="#ffffff", padx=20, pady=20)
        file_inner_frame.pack(fill="both", expand=True)
        
        # File selection label
        tk.Label(
            file_inner_frame,
            text="Select PDF File:",
            font=("Segoe UI", 12, "bold"),
            fg="#2c3e50",
            bg="#ffffff"
        ).pack(anchor="w", pady=(0, 10))
        
        # File selection area
        file_select_frame = tk.Frame(file_inner_frame, bg="#ffffff")
        file_select_frame.pack(fill="x", pady=(0, 10))
        
        self.file_entry = tk.Entry(
            file_select_frame,
            textvariable=self.selected_file,
            font=("Segoe UI", 10),
            state="readonly",
            bg="#f8f9fa",
            relief="solid",
            bd=1
        )
        self.file_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        self.browse_button = tk.Button(
            file_select_frame,
            text="Browse",
            command=self.browse_file,
            font=("Segoe UI", 10, "bold"),
            bg="#3498db",
            fg="white",
            relief="flat",
            padx=20,
            cursor="hand2"
        )
        self.browse_button.pack(side="right")
        
        # Process button
        self.process_button = tk.Button(
            file_inner_frame,
            text="🚀 Process Invoice",
            command=self.start_processing,
            font=("Segoe UI", 12, "bold"),
            bg="#27ae60",
            fg="white",
            relief="flat",
            padx=30,
            pady=10,
            cursor="hand2",
            state="disabled"
        )
        self.process_button.pack(pady=(10, 0))
        
        # Progress frame
        self.progress_frame = tk.Frame(main_frame, bg="#ffffff", relief="solid", bd=1)
        self.progress_frame.pack(fill="x", pady=(0, 20))
        self.progress_frame.pack_forget()  # Initially hidden
        
        progress_inner_frame = tk.Frame(self.progress_frame, bg="#ffffff", padx=20, pady=20)
        progress_inner_frame.pack(fill="both", expand=True)
        
        self.progress_label = tk.Label(
            progress_inner_frame,
            text="Processing your invoice...",
            font=("Segoe UI", 11),
            fg="#2c3e50",
            bg="#ffffff"
        )
        self.progress_label.pack(pady=(0, 10))
        
        self.progress_bar = ttk.Progressbar(
            progress_inner_frame,
            mode="indeterminate",
            length=400
        )
        self.progress_bar.pack(pady=(0, 10))
        
        # Result frame
        self.result_frame = tk.Frame(main_frame, bg="#ffffff", relief="solid", bd=1)
        self.result_frame.pack(fill="x", pady=(0, 20))
        self.result_frame.pack_forget()  # Initially hidden
        
        self.result_inner_frame = tk.Frame(self.result_frame, bg="#ffffff", padx=20, pady=20)
        self.result_inner_frame.pack(fill="both", expand=True)
        
        # Footer
        footer_frame = tk.Frame(main_frame, bg="#f0f2f5")
        footer_frame.pack(fill="x", pady=(20, 0))
        
        features_text = "✨ AI-powered extraction  •  📊 SAP-ready format  •  🔄 Automatic categorization  •  🔍 Vendor matching"
        tk.Label(
            footer_frame,
            text=features_text,
            font=("Segoe UI", 9),
            fg="#95a5a6",
            bg="#f0f2f5"
        ).pack()
    
    def browse_file(self):
        """Open file browser to select PDF file"""
        file_path = filedialog.askopenfilename(
            title="Select Invoice PDF",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
        )
        
        if file_path:
            self.selected_file.set(file_path)
            self.process_button.config(state="normal")
            self.result_frame.pack_forget()
    
    def load_master_data(self):
        """Load GL accounts and vendor master data"""
        try:
            self.gl_map = load_gl_accounts("GL Account SAP Ac Code.txt")
            self.vendor_map = load_vendor_master("Vendor Name SAP Vendor Code.txt")
            
            if not self.gl_map or not self.vendor_map:
                messagebox.showwarning(
                    "Warning",
                    "Could not load master data files. Please ensure 'GL Account SAP Ac Code.txt' and 'Vendor Name SAP Vendor Code.txt' are in the same directory."
                )
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load master data: {str(e)}")
    
    def start_processing(self):
        """Start processing in a separate thread"""
        if not self.selected_file.get():
            messagebox.showwarning("Warning", "Please select a PDF file first.")
            return
        
        if self.processing:
            return
        
        # Start processing in background thread
        self.processing = True
        threading.Thread(target=self.process_invoice, daemon=True).start()
    
    def process_invoice(self):
        """Process the selected PDF file"""
        try:
            # Show progress
            self.root.after(0, self.show_progress)
            
            pdf_path = self.selected_file.get()
            
            # Generate output filename
            pdf_basename = os.path.splitext(os.path.basename(pdf_path))[0]
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_filename = f"SAP_Invoice_Upload_{pdf_basename.replace(' ', '_')}_{timestamp}.xlsx"
            
            # File paths
            template_file = "Excel1.xlsx"
            target_sheet = "Decoration_Apr-25"
            data_start_row = 5
            
            # Phase 1: Extract text and get structured data
            self.root.after(0, lambda: self.progress_label.config(text="Extracting text from PDF..."))
            
            invoice_text = extract_text_from_pdf(pdf_path)
            if not invoice_text:
                raise Exception("Failed to extract text from PDF")
            
            self.root.after(0, lambda: self.progress_label.config(text="Processing with AI..."))
            
            structured_data = get_invoice_data_from_groq(invoice_text)
            if not structured_data:
                raise Exception("Failed to extract structured data from PDF")
            
            # Vendor lookup
            invoice_vendor_name = structured_data.get("vendor_name", "").strip().upper()
            found_vendor_code = self.vendor_map.get(invoice_vendor_name, "NOT_FOUND")
            
            # Phase 2: Transform data
            self.root.after(0, lambda: self.progress_label.config(text="Categorizing and transforming data..."))
            
            aggregated_items = categorize_and_aggregate(structured_data.get("line_items", []), self.gl_map)
            final_sap_data = map_to_sap_format(aggregated_items, structured_data, self.gl_map)
            
            # Phase 3: Create Excel file
            self.root.after(0, lambda: self.progress_label.config(text="Creating Excel file..."))
            
            create_excel_from_template(
                sap_data=final_sap_data,
                template_path=template_file,
                sheet_name=target_sheet,
                start_row=data_start_row,
                output_filename=output_filename
            )
            
            # Success
            self.root.after(0, lambda: self.show_success(output_filename, found_vendor_code))
            
        except Exception as e:
            error_msg = str(e)
            traceback.print_exc()
            self.root.after(0, lambda: self.show_error(error_msg))
        
        finally:
            self.processing = False
    
    def show_progress(self):
        """Show progress indicator"""
        self.progress_frame.pack(fill="x", pady=(0, 20))
        self.progress_bar.start()
        self.process_button.config(state="disabled")
        self.browse_button.config(state="disabled")
    
    def hide_progress(self):
        """Hide progress indicator"""
        self.progress_bar.stop()
        self.progress_frame.pack_forget()
        self.process_button.config(state="normal")
        self.browse_button.config(state="normal")
    
    def show_success(self, output_filename, vendor_code):
        """Show success message with download option"""
        self.hide_progress()
        
        # Clear previous results
        for widget in self.result_inner_frame.winfo_children():
            widget.destroy()
        
        # Success message
        success_label = tk.Label(
            self.result_inner_frame,
            text="✅ Invoice processed successfully!",
            font=("Segoe UI", 12, "bold"),
            fg="#27ae60",
            bg="#ffffff"
        )
        success_label.pack(pady=(0, 10))
        
        # File info
        info_text = f"Output file: {output_filename}"
        if vendor_code != "NOT_FOUND":
            info_text += f"\nVendor code found: {vendor_code}"
        else:
            info_text += "\nWarning: Vendor code not found in master data"
        
        info_label = tk.Label(
            self.result_inner_frame,
            text=info_text,
            font=("Segoe UI", 10),
            fg="#2c3e50",
            bg="#ffffff",
            justify="left"
        )
        info_label.pack(pady=(0, 15))
        
        # Buttons frame
        button_frame = tk.Frame(self.result_inner_frame, bg="#ffffff")
        button_frame.pack()
        
        # Open file button
        open_button = tk.Button(
            button_frame,
            text="📂 Open Excel File",
            command=lambda: os.startfile(output_filename),
            font=("Segoe UI", 10, "bold"),
            bg="#3498db",
            fg="white",
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2"
        )
        open_button.pack(side="left", padx=(0, 10))
        
        # Open folder button
        folder_button = tk.Button(
            button_frame,
            text="📁 Open Folder",
            command=lambda: os.startfile(os.path.dirname(os.path.abspath(output_filename))),
            font=("Segoe UI", 10, "bold"),
            bg="#9b59b6",
            fg="white",
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2"
        )
        folder_button.pack(side="left", padx=(0, 10))
        
        # Process another button
        another_button = tk.Button(
            button_frame,
            text="🔄 Process Another",
            command=self.reset_form,
            font=("Segoe UI", 10, "bold"),
            bg="#95a5a6",
            fg="white",
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2"
        )
        another_button.pack(side="left")
        
        self.result_frame.pack(fill="x", pady=(0, 20))
    
    def show_error(self, error_msg):
        """Show error message"""
        self.hide_progress()
        
        # Clear previous results
        for widget in self.result_inner_frame.winfo_children():
            widget.destroy()
        
        # Error message
        error_label = tk.Label(
            self.result_inner_frame,
            text="❌ Processing failed",
            font=("Segoe UI", 12, "bold"),
            fg="#e74c3c",
            bg="#ffffff"
        )
        error_label.pack(pady=(0, 10))
        
        # Error details
        error_text = tk.Text(
            self.result_inner_frame,
            height=4,
            width=50,
            font=("Segoe UI", 9),
            bg="#fdf2f2",
            fg="#721c24",
            relief="solid",
            bd=1,
            wrap="word"
        )
        error_text.pack(pady=(0, 15), fill="x")
        error_text.insert("1.0", error_msg)
        error_text.config(state="disabled")
        
        # Try again button
        retry_button = tk.Button(
            self.result_inner_frame,
            text="🔄 Try Again",
            command=self.reset_form,
            font=("Segoe UI", 10, "bold"),
            bg="#e74c3c",
            fg="white",
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2"
        )
        retry_button.pack()
        
        self.result_frame.pack(fill="x", pady=(0, 20))
    
    def reset_form(self):
        """Reset the form for processing another file"""
        self.selected_file.set("")
        self.process_button.config(state="disabled")
        self.result_frame.pack_forget()
        self.progress_frame.pack_forget()

def main():
    """Main function to run the GUI application"""
    root = tk.Tk()
    app = InvoiceProcessorGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()