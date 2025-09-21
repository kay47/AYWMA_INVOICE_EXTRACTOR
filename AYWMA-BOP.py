import re
from typing import List, Dict, Any
import fitz
import os
import openpyxl
import csv

# Try to import alternative PDF libraries
try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

try:
    import PyPDF2
    HAS_PYPDF2 = True
except ImportError:
    HAS_PYPDF2 = False

def extract_business_invoice_data(text: str) -> List[Dict[str, Any]]:
    """
    Extract relevant data from business tax invoices.
    
    Args:
        text (str): The full text content of the PDF
        
    Returns:
        List[Dict]: List of dictionaries containing extracted data
    """
    invoices = []
    
    # Updated invoice pattern to match both INVNBOP and INVNROP formats
    invoice_pattern = r'(#INVNBOP\d{4}-\d{5}|#INVNROP\d{4}-\d{5})'
    invoice_matches = list(re.finditer(invoice_pattern, text))
    
    # Extract sections between invoice numbers
    for i, match in enumerate(invoice_matches):
        invoice_data = {}
        invoice_number = match.group(1)
        invoice_data['invoice_number'] = invoice_number
        
        # Find the start and end of this invoice section
        # We need to get the table data that appears BEFORE this invoice number
        if i == 0:
            # For the first invoice, start from beginning to capture its table data
            table_start = 0
        else:
            # For subsequent invoices, start after the previous invoice's details section
            # Find where the previous invoice details end (look for the end of previous invoice content)
            prev_invoice_start = invoice_matches[i-1].start()
            # Look for the next table header after the previous invoice
            table_pattern = r'Invoice Type\s*\|\s*Business Type\s*\|\s*Category\s*\|\s*Amount'
            table_matches = list(re.finditer(table_pattern, text[prev_invoice_start:]))
            if table_matches:
                table_start = prev_invoice_start + table_matches[0].start()
            else:
                table_start = prev_invoice_start
        
        # Table section ends just before current invoice number
        table_end = match.start()
        table_section = text[table_start:table_end]
        
        # Details section starts from invoice number
        if i < len(invoice_matches) - 1:
            details_end = invoice_matches[i+1].start()
            # But we need to stop before the next table header
            next_table_pattern = r'Invoice Type\s*\|\s*Business Type\s*\|\s*Category\s*\|\s*Amount'
            next_table_match = re.search(next_table_pattern, text[match.start():details_end])
            if next_table_match:
                details_end = match.start() + next_table_match.start()
        else:
            details_end = len(text)
        
        details_section = text[match.start():details_end]
        
        # Use table_section for extracting business type/category, details_section for other info
        section = details_section  # Use for most extractions
        table_text = table_section  # Use specifically for business type and category
        
        # Extract Business Code (AYW codes) - Updated to handle 10-13 digits
        business_code_pattern = r'(AYW\d{10,13})'
        business_code_matches = re.findall(business_code_pattern, section, re.IGNORECASE)
        if business_code_matches:
            invoice_data['business_code'] = business_code_matches[0]
        
        # Extract Business Name (appears above the business code)
        # Look for the "To:" section
        to_pattern = r'To:\s*\n\s*([^\n]+)'
        to_match = re.search(to_pattern, section, re.IGNORECASE)
        if to_match:
            invoice_data['business_name'] = to_match.group(1).strip()
        
        # Extract Business Type and Category from the table
        # The table has this format: BOP | Business Type | Category | Amount
        # Example: "BOP    Service/Filling Stations(Gas) | K    | GHS 1,089.00"
        
        # First try to find the table header to locate the table in the table_section
        table_header_pattern = r'Invoice Type\s*\|\s*Business Type\s*\|\s*Category\s*\|\s*Amount'
        table_header_match = re.search(table_header_pattern, table_text)
        
        if table_header_match:
            # Get the text after the table header
            table_start = table_header_match.end()
            table_data = table_text[table_start:]
            
            # Find the first line after the header (the actual data)
            # Updated pattern to be more flexible with category matching
            table_line_match = re.search(r'^\s*BOP\s+([^|]+?)\s*\|\s*(.+?)\s*\|\s*GHS\s+([\d,]+\.?\d*)', table_data, re.MULTILINE | re.DOTALL)
            
            if table_line_match:
                invoice_data['business_type'] = table_line_match.group(1).strip()
                invoice_data['category'] = table_line_match.group(2).strip()
                amount = table_line_match.group(3).replace(',', '')
                invoice_data['subtotal'] = float(amount)
        
        # If table extraction failed, try alternative methods in table_text
        if 'business_type' not in invoice_data:
            # Try a simpler pattern for business type
            biz_type_pattern = r'BOP\s+([^\n|]+)'
            biz_type_match = re.search(biz_type_pattern, table_text)
            if biz_type_match:
                invoice_data['business_type'] = biz_type_match.group(1).strip()
        
        if 'category' not in invoice_data:
            # Try multiple alternative patterns for category extraction in table_text
            category_patterns = [
                # Pattern 1: Look for single character/symbol between pipes before GHS
                r'BOP\s+[^|]+\s*\|\s*(.)\s*\|\s*GHS',
                # Pattern 2: More flexible pattern for any content between pipes
                r'\|\s*([^|\n]+?)\s*\|\s*GHS\s+[\d,]+',
                # Pattern 3: Look for the pattern at the beginning of the table line
                r'BOP\s+[^|]+\s+([A-Z?])\s+GHS'
            ]
            
            for pattern in category_patterns:
                category_match = re.search(pattern, table_text)
                if category_match:
                    invoice_data['category'] = category_match.group(1).strip()
                    break
        
        # Extract Subtotal (alternative method if table extraction failed)
        if 'subtotal' not in invoice_data:
            subtotal_pattern = r'Subtotal\s+([\d,]+\.?[\d]*)'
            subtotal_match = re.search(subtotal_pattern, section)
            if subtotal_match:
                subtotal_amount = subtotal_match.group(1).replace(',', '')
                invoice_data['subtotal'] = float(subtotal_amount)
            
        # Extract Arrears
        arrears_pattern = r'Arrears\s+([\d,]+\.?[\d]*)'
        arrears_match = re.search(arrears_pattern, section)
        if arrears_match:
            arrears_amount = arrears_match.group(1).replace(',', '')
            invoice_data['arrears'] = float(arrears_amount)
        
        # Extract Payment (NEW)
        payment_pattern = r'Payment\s+([\d,]+\.?[\d]*)'
        payment_match = re.search(payment_pattern, section)
        if payment_match:
            payment_amount = payment_match.group(1).replace(',', '')
            invoice_data['payment'] = float(payment_amount)
        else:
            # If no payment found, assume 0.00
            invoice_data['payment'] = 0.0
        
        # Extract Penalty (NEW)
        penalty_pattern = r'Penalty\s+GHS\s+([\d,]+\.?[\d]*)'
        penalty_match = re.search(penalty_pattern, section)
        if penalty_match:
            penalty_amount = penalty_match.group(1).replace(',', '')
            invoice_data['penalty'] = float(penalty_amount)
        else:
            # If no penalty found, assume 0.00
            invoice_data['penalty'] = 0.0
        
        # Extract Total Outstanding (handles misspelling "Oustanding")
        total_patterns = [
            r'Total Oustanding\s+GHS\s+([\d,]+\.?[\d]*)',
            r'Total Outstanding\s+GHS\s+([\d,]+\.?[\d]*)'
        ]
        
        for pattern in total_patterns:
            total_match = re.search(pattern, section)
            if total_match:
                total_amount = total_match.group(1).replace(',', '')
                invoice_data['total_outstanding'] = float(total_amount)
                break
        
        invoices.append(invoice_data)
    
    return invoices

def process_pdf_document(pdf_path: str) -> List[Dict[str, Any]]:
    """
    Process PDF document and extract business invoice data using multiple methods.
    """
    print(f"Processing PDF: {os.path.basename(pdf_path)}")
    
    # Method 1: Try PyMuPDF with enhanced error handling
    full_text = ""
    pymupdf_success = False
    
    try:
        print("Attempting extraction with PyMuPDF...")
        doc = fitz.open(pdf_path)
        print(f"PDF has {len(doc)} pages")
        
        failed_pages = []
        
        for page_num in range(len(doc)):
            try:
                page = doc.load_page(page_num)
                page_text = ""
                
                # Try different extraction methods
                try:
                    page_text = page.get_text()
                except:
                    try:
                        page_text = page.get_text("text")
                    except:
                        try:
                            text_blocks = page.get_text("blocks")
                            page_text = "\n".join([block[4] for block in text_blocks if len(block) > 4])
                        except:
                            failed_pages.append(page_num + 1)
                            continue
                
                if page_text.strip():
                    full_text += page_text + "\n"
                    if page_num % 10 == 0:  # Progress update every 10 pages
                        print(f"Processed page {page_num + 1}")
                        
            except Exception as e:
                print(f"Error on page {page_num + 1}: {e}")
                failed_pages.append(page_num + 1)
                continue
        
        doc.close()
        
        if failed_pages:
            print(f"PyMuPDF failed on pages: {failed_pages}")
        else:
            print("PyMuPDF extraction completed successfully")
            pymupdf_success = True
            
    except Exception as e:
        print(f"PyMuPDF failed completely: {e}")
    
    # Method 2: Try pdfplumber if PyMuPDF had issues
    if not pymupdf_success and HAS_PDFPLUMBER:
        print("Trying alternative extraction with pdfplumber...")
        try:
            with pdfplumber.open(pdf_path) as pdf:
                full_text = ""
                print(f"PDF has {len(pdf.pages)} pages")
                
                for page_num, page in enumerate(pdf.pages):
                    try:
                        page_text = page.extract_text()
                        if page_text:
                            full_text += page_text + "\n"
                        if page_num % 10 == 0:
                            print(f"Processed page {page_num + 1}")
                    except Exception as e:
                        print(f"Error on page {page_num + 1}: {e}")
                        continue
                        
                print("pdfplumber extraction completed")
                
        except Exception as e:
            print(f"pdfplumber also failed: {e}")
    
    # Method 3: Try PyPDF2 as last resort
    if not full_text.strip() and HAS_PYPDF2:
        print("Trying extraction with PyPDF2...")
        try:
            with open(pdf_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                print(f"PDF has {len(pdf_reader.pages)} pages")
                
                for page_num, page in enumerate(pdf_reader.pages):
                    try:
                        page_text = page.extract_text()
                        if page_text:
                            full_text += page_text + "\n"
                        if page_num % 10 == 0:
                            print(f"Processed page {page_num + 1}")
                    except Exception as e:
                        print(f"Error on page {page_num + 1}: {e}")
                        continue
                        
                print("PyPDF2 extraction completed")
                
        except Exception as e:
            print(f"PyPDF2 also failed: {e}")
    
    if not full_text.strip():
        print("ERROR: All PDF extraction methods failed!")
        return []
    
    # Clean up text
    full_text = re.sub(r'\n+', '\n', full_text)
    full_text = re.sub(r'(\w)-\n(\w)', r'\1\2', full_text)
    
    print(f"Total text extracted: {len(full_text)} characters")
    
    # Extract invoice data
    extracted_data = extract_business_invoice_data(full_text)
    print(f"Found {len(extracted_data)} invoices in extracted text")
    
    return extracted_data

def export_to_excel(invoices: List[Dict], output_file: str = 'business_invoice_data.xlsx'):
    """
    Export extracted data to Excel (.xlsx) file.
    """
    if not invoices:
        print("No data to export.")
        return

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Business Invoices"

    # Define headers - Updated to include payment and penalty
    headers = ['invoice_number', 'business_code', 'business_name', 'business_type', 
               'category', 'subtotal', 'arrears', 'payment', 'penalty', 'total_outstanding']
    sheet.append(headers)

    # Write data rows
    for invoice in invoices:
        row = [invoice.get(h, '') for h in headers]
        sheet.append(row)

    workbook.save(output_file)
    print(f"\nData exported to: {output_file}")
    print(f"Exported {len(invoices)} records")

def export_to_csv(data: List[Dict[str, Any]], filename: str):
    """
    Export extracted data to CSV file.
    """
    if not data:
        print("No data to export.")
        return
    keys = sorted({k for d in data for k in d.keys()})
    with open(filename, 'w', newline='', encoding='utf-8') as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=keys)
        writer.writeheader()
        for row in data:
            writer.writerow(row)
    print(f"Data exported to {filename}")

def generate_summary(data):
    """
    Generate summary statistics.
    """
    print("\nSummary:")
    print("-" * 40)
    print(f"Total invoices: {len(data)}")
    total_outstanding = sum(inv.get('total_outstanding', 0) for inv in data)
    total_subtotal = sum(inv.get('subtotal', 0) for inv in data)
    total_arrears = sum(inv.get('arrears', 0) for inv in data)
    total_payments = sum(inv.get('payment', 0) for inv in data)
    total_penalties = sum(inv.get('penalty', 0) for inv in data)
    
    print(f"Total Outstanding: GHS {total_outstanding:,.2f}")
    print(f"Total Subtotal: GHS {total_subtotal:,.2f}")
    print(f"Total Arrears: GHS {total_arrears:,.2f}")
    print(f"Total Payments: GHS {total_payments:,.2f}")
    print(f"Total Penalties: GHS {total_penalties:,.2f}")

if __name__ == "__main__":
    default_pdf = "ilovepdf_merged.pdf"
    print("Business Tax Invoice Data Extractor")
    print("=" * 60)
    if os.path.exists(default_pdf):
        use_default = input(f"Use default file '{default_pdf}'? (y/n): ").lower()
        if use_default in ['y', 'yes', '']:
            pdf_path = default_pdf
        else:
            pdf_path = input("Enter PDF file path: ").strip()
    else:
        pdf_path = input("Enter PDF file path: ").strip()
    if not pdf_path or not os.path.exists(pdf_path):
        print("File not found or no file specified.")
        exit()
    try:
        print(f"\nProcessing: {pdf_path}")
        extracted_data = process_pdf_document(pdf_path)
        if not extracted_data:
            print("No invoice data found. Please check if the PDF contains the expected format.")
            exit()
        print(f"\nSuccessfully extracted {len(extracted_data)} invoices!")
        for idx, invoice in enumerate(extracted_data, 1):
            print(f"\nInvoice {idx}:")
            for key, value in invoice.items():
                print(f"  {key}: {value}")
        generate_summary(extracted_data)
        # Ask about CSV export
        export_csv = input("\nExport to CSV file? (y/n): ").lower()
        if export_csv in ['y', 'yes']:
            csv_name = input("CSV filename (or Enter for 'business_invoice_data.csv'): ").strip()
            if not csv_name:
                csv_name = 'business_invoice_data.csv'
            export_to_csv(extracted_data, csv_name)
        # Ask about Excel export
        export_excel = input("\nExport to Excel file? (y/n): ").lower()
        if export_excel in ['y', 'yes']:
            excel_name = input("Excel filename (or Enter for 'business_invoice_data.xlsx'): ").strip()
            if not excel_name:
                excel_name = 'business_invoice_data.xlsx'
            export_to_excel(extracted_data, excel_name)
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        print("Make sure you have PyMuPDF and openpyxl installed: pip install PyMuPDF openpyxl")