import re
from typing import List, Dict, Any
import fitz
import os
import openpyxl
import csv

# Try to import alternative PDF libraries for better extraction reliability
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

def extract_invoice_data_ordered(text: str) -> List[Dict[str, Any]]:
    """
    Extract relevant data from property tax invoices in the order they appear.
    Enhanced version with better rateable value extraction and additional fields.
    
    Args:
        text (str): The full text content of the PDF
        
    Returns:
        List[Dict]: List of dictionaries containing extracted data in PDF order
    """
    invoices = []
    
    # Find all invoice numbers and their positions to maintain order
    invoice_pattern = r'(#INVNBPR\d{4}-\d{5})'
    invoice_matches = list(re.finditer(invoice_pattern, text))
    
    # Extract sections between invoice numbers
    for i, match in enumerate(invoice_matches):
        invoice_data = {}
        invoice_number = match.group(1)
        invoice_data['invoice_number'] = invoice_number
        
        # Find the start and end of this invoice section
        start_pos = match.start()
        if i < len(invoice_matches) - 1:
            end_pos = invoice_matches[i+1].start()
        else:
            end_pos = len(text)
            
        # Extract the section from current invoice to next invoice  
        # This section contains the property owner name and AyWMA code
        section = text[start_pos:end_pos]
        
        # CRITICAL FIX FOR PYMUPDF TEXT EXTRACTION ORDER:
        # PyMuPDF extracts page content where the table (PROPERTY RATE line) 
        # appears in the text BEFORE the invoice number, not after it.
        # So we need to look BACKWARD from the current invoice number to find its table.
        if i > 0:
            # For invoices 2+: look from previous invoice to current invoice
            table_start = invoice_matches[i-1].start()
            table_section = text[table_start:start_pos]
        else:
            # For first invoice: look from beginning of document to first invoice
            table_section = text[0:start_pos]
        
        # Extract AyWMA codes (words with prefix AYWMA or AyWMA)
        aywma_pattern = r'((?:AyWMA|AYWMA|AyW|AYW)[0-9A-Za-z]+)'
        aywma_matches = re.findall(aywma_pattern, section, re.IGNORECASE)
        if aywma_matches:
            invoice_data['aywma_code'] = aywma_matches[0]
        
        # Extract names with bracket codes (preserve the figures in brackets)
        # Improved pattern to better capture property owner names
        to_section = re.search(r'To:\s*\n+(.*?)(?:AyWMA|Due Date)', section, re.DOTALL | re.IGNORECASE)
        if to_section:
            name_section = to_section.group(1).strip()
            # Keep the full name with bracket codes
            lines = name_section.split('\n')
            property_code = None
            property_owner_found = False
            
            for line in lines:
                line = line.strip()
                # Skip empty lines and clearly non-name content
                # FIXED: More precise filter - only skip obvious metadata, not location-like names
                if not line or re.match(r'^(Due Date|Office Contact|Invoice Date|Bank Name|Account No|Bank Branch|Swift Code|\.)$', line, re.IGNORECASE):
                    continue
                
                # Skip pure location names that appear alone (not part of organization names)
                if re.match(r'^(EAST LEGON|DZORWULU|WESTLAND|SOUTH LEGON)$', line, re.IGNORECASE):
                    continue
                    
                # Extract property codes in brackets like (A1002), (B904) etc.
                bracket_match = re.search(r'\(([A-Z]\d+)\)', line)
                if bracket_match:
                    property_code = bracket_match.group(1)  # Store code without parentheses
                    invoice_data['property_owner'] = line  # Keep full name with brackets
                    property_owner_found = True
                    break
                else:
                    # This is a valid property owner name
                    invoice_data['property_owner'] = line
                    property_owner_found = True
                    break
            
            # If no property owner found (blank name), set to empty string or placeholder
            if not property_owner_found:
                invoice_data['property_owner'] = ""  # Changed from skipping to empty string
            
            # Store the property code separately
            if property_code:
                invoice_data['property_code'] = property_code
        
        # Enhanced rateable value extraction from table section
        # Pattern matches: PROPERTY RATE followed by number, rate, and amount
        rateable_patterns = [
            # Pattern 1: Standard table format - PROPERTY RATE [value] [rate] GHS [amount]
            # Improved to handle decimals like 0.00160000 properly
            r'PROPERTY\s+RATE\s+([\d,]+\.?\d*)\s+(0\.\d+|\d+\.\d+)\s+GHS\s+([\d,]+\.?\d*)',
            # Pattern 2: Alternative with more flexible decimal matching
            r'PROPERTY\s+RATE\s+([\d,]+(?:\.\d+)?)\s+(\d+\.?\d*)\s+GHS\s+([\d,]+(?:\.\d+)?)',
            # Pattern 3: Most permissive pattern
            r'PROPERTY\s+RATE\s+([\d,]+\.?\d*)\s+([\d.]+)\s+GHS\s+([\d,]+\.?\d*)'
        ]
        
        for pattern in rateable_patterns:
            rateable_match = re.search(pattern, table_section, re.IGNORECASE | re.DOTALL)
            if rateable_match:
                rateable_value = rateable_match.group(1).replace(',', '')
                rate_impost = rateable_match.group(2)
                amount = rateable_match.group(3).replace(',', '')
                
                invoice_data['rateable_value'] = float(rateable_value)
                invoice_data['rate_impost'] = float(rate_impost) 
                invoice_data['current_charge'] = float(amount)
                break
        
        # If table extraction failed, try alternative method in main section
        if 'rateable_value' not in invoice_data:
            # Look for standalone rateable value patterns
            rateable_alt_patterns = [
                r'Rateable\s+Value[:\s]+([\d,]+\.?\d*)',
                r'PROPERTY\s+RATE\s+([\d,]+\.?\d*)',
            ]
            
            for pattern in rateable_alt_patterns:
                rateable_match = re.search(pattern, section, re.IGNORECASE)
                if rateable_match:
                    rateable_value = rateable_match.group(1).replace(',', '')
                    invoice_data['rateable_value'] = float(rateable_value)
                    break
        
        # Extract rate impost if not found in table
        if 'rate_impost' not in invoice_data:
            rate_patterns = [
                r'Rate\s+Impost[:\s]+([\d.]+)',
                r'Rate[:\s]+([\d.]+)',
            ]
            
            for pattern in rate_patterns:
                rate_match = re.search(pattern, section, re.IGNORECASE)
                if rate_match:
                    invoice_data['rate_impost'] = float(rate_match.group(1))
                    break
        
        # Extract current year charge (subtotal) if not found in table
        if 'current_charge' not in invoice_data:
            subtotal_pattern = r'Subtotal\s+([\d,]+\.?[\d]*)'
            subtotal_match = re.search(subtotal_pattern, section)
            if subtotal_match:
                subtotal_amount = subtotal_match.group(1).replace(',', '')
                invoice_data['current_charge'] = float(subtotal_amount)
            
        # Extract arrears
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
        penalty_patterns = [
            r'Penalty\s+GHS\s+([\d,]+\.?[\d]*)',
            r'Penalty[:\s]+([\d,]+\.?[\d]*)'
        ]
        
        for pattern in penalty_patterns:
            penalty_match = re.search(pattern, section)
            if penalty_match:
                penalty_amount = penalty_match.group(1).replace(',', '')
                invoice_data['penalty'] = float(penalty_amount)
                break
        
        if 'penalty' not in invoice_data:
            # If no penalty found, assume 0.00
            invoice_data['penalty'] = 0.0
        
        # Extract total outstanding amount (beside "Total Outstanding")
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
        
        # Only add to list if we found essential data (at minimum the aywma_code)
        # Changed to allow invoices without property_owner names
        if 'aywma_code' in invoice_data:
            invoices.append(invoice_data)
    
    return invoices

def process_pdf_document_ordered(pdf_path: str) -> List[Dict[str, Any]]:
    """
    Enhanced PDF processing that handles page boundaries better with multiple extraction methods.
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
    
    # Clean up any potential formatting issues from page breaks
    full_text = re.sub(r'\n+', '\n', full_text)  # Remove excessive newlines
    full_text = re.sub(r'(\w)-\n(\w)', r'\1\2', full_text)  # Handle word breaks across pages
    
    print(f"Total text extracted: {len(full_text)} characters")
    
    # Extract invoice data
    extracted_data = extract_invoice_data_ordered(full_text)
    print(f"Found {len(extracted_data)} invoices in extracted text")
    
    return extracted_data

def export_to_excel(invoices: List[Dict], output_file: str = 'invoice_data.xlsx'):
    """
    Export extracted data to Excel (.xlsx) file.
    Updated to include new fields: rate_impost, payment, penalty
    """
    if not invoices:
        print("No data to export.")
        return

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Invoices"

    # Define headers - Updated to include new fields
    headers = ['invoice_number', 'aywma_code', 'property_owner', 'property_code', 'rateable_value',
               'rate_impost', 'current_charge', 'arrears', 'payment', 'penalty', 'total_outstanding']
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
    Updated to include new fields: payment, penalty
    """
    print("\nSummary:")
    print("-" * 40)
    print(f"Total invoices: {len(data)}")
    total_outstanding = sum(inv.get('total_outstanding', 0) for inv in data)
    total_current_charge = sum(inv.get('current_charge', 0) for inv in data)
    total_arrears = sum(inv.get('arrears', 0) for inv in data)
    total_payments = sum(inv.get('payment', 0) for inv in data)
    total_penalties = sum(inv.get('penalty', 0) for inv in data)
    total_rateable_value = sum(inv.get('rateable_value', 0) for inv in data)
    
    print(f"Total Outstanding: GHS {total_outstanding:,.2f}")
    print(f"Total Current Charge: GHS {total_current_charge:,.2f}")
    print(f"Total Arrears: GHS {total_arrears:,.2f}")
    print(f"Total Payments: GHS {total_payments:,.2f}")
    print(f"Total Penalties: GHS {total_penalties:,.2f}")
    print(f"Total Rateable Value: GHS {total_rateable_value:,.2f}")

if __name__ == "__main__":
    default_pdf = "PDFsam_merge .pdf"
    print("Property Tax Invoice Data Extractor - Enhanced Extraction")
    print("=" * 200)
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
        extracted_data = process_pdf_document_ordered(pdf_path)
        if not extracted_data:
            print("No invoice data found. Please check if the PDF contains the expected format.")
            exit()
        print(f"\nSuccessfully extracted {len(extracted_data)} invoices in PDF order!")
        for idx, invoice in enumerate(extracted_data, 1):
            print(f"\nInvoice {idx}:")
            for key, value in invoice.items():
                print(f"  {key}: {value}")
        generate_summary(extracted_data)
        # Ask about CSV export
        export_csv = input("\nExport to CSV file? (y/n): ").lower()
        if export_csv in ['y', 'yes']:
            csv_name = input("CSV filename (or Enter for 'invoice_data.csv'): ").strip()
            if not csv_name:
                csv_name = 'invoice_data.csv'
            export_to_csv(extracted_data, csv_name)
        # Ask about Excel export
        export_excel = input("\nExport to Excel file? (y/n): ").lower()
        if export_excel in ['y', 'yes']:
            excel_name = input("Excel filename (or Enter for 'invoice_data.xlsx'): ").strip()
            if not excel_name:
                excel_name = 'invoice_data.xlsx'
            export_to_excel(extracted_data, excel_name)
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        print("Make sure you have PyMuPDF and openpyxl installed: pip install PyMuPDF openpyxl")