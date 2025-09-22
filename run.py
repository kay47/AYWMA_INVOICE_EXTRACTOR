from flask import Flask, render_template, request, redirect, url_for, send_file, flash
import os
import webbrowser
from threading import Timer
from werkzeug.utils import secure_filename
import re
from typing import List, Dict, Any
import fitz
import openpyxl
import csv
from datetime import datetime

# Import your existing AYWMA module functions
try:
    from AYWMA import process_pdf_document_ordered, export_to_excel as aywma_export_excel, export_to_csv as aywma_export_csv
    HAS_AYWMA = True
except ImportError:
    HAS_AYWMA = False
    print("Warning: AYWMA module not found. Property tax extractor will be disabled.")

# Try to import alternative PDF libraries for BOP extractor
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

app = Flask(__name__)
app.secret_key = 'aywma-invoice-extractor-2024'  # Change this to a random secret key
app.config['MAX_CONTENT_LENGTH'] = 2 * 1024 * 1024 * 1024  # 2GB max file size
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'downloads'

# Create necessary directories
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

# BOP Invoice Extraction Functions
def extract_business_invoice_data(text: str) -> List[Dict[str, Any]]:
    """Extract relevant data from business tax invoices (BOP)."""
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
        table_header_pattern = r'Invoice Type\s*\|\s*Business Type\s*\|\s*Category\s*\|\s*Amount'
        table_header_match = re.search(table_header_pattern, table_text)
        
        if table_header_match:
            # Get the text after the table header
            table_start = table_header_match.end()
            table_data = table_text[table_start:]
            
            # Find the first line after the header (the actual data)
            table_line_match = re.search(r'^\s*BOP\s+([^|]+?)\s*\|\s*(.+?)\s*\|\s*GHS\s+([\d,]+\.?\d*)', table_data, re.MULTILINE | re.DOTALL)
            
            if table_line_match:
                invoice_data['business_type'] = table_line_match.group(1).strip()
                invoice_data['category'] = table_line_match.group(2).strip()
                amount = table_line_match.group(3).replace(',', '')
                invoice_data['subtotal'] = float(amount)
        
        # If table extraction failed, try alternative methods
        if 'business_type' not in invoice_data:
            biz_type_pattern = r'BOP\s+([^\n|]+)'
            biz_type_match = re.search(biz_type_pattern, table_text)
            if biz_type_match:
                invoice_data['business_type'] = biz_type_match.group(1).strip()
        
        if 'category' not in invoice_data:
            category_patterns = [
                r'BOP\s+[^|]+\s*\|\s*(.)\s*\|\s*GHS',
                r'\|\s*([^|\n]+?)\s*\|\s*GHS\s+[\d,]+',
                r'BOP\s+[^|]+\s+([A-Z?])\s+GHS'
            ]
            
            for pattern in category_patterns:
                category_match = re.search(pattern, table_text)
                if category_match:
                    invoice_data['category'] = category_match.group(1).strip()
                    break
        
        # Extract financial data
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
        
        # Extract Payment
        payment_pattern = r'Payment\s+([\d,]+\.?[\d]*)'
        payment_match = re.search(payment_pattern, section)
        if payment_match:
            payment_amount = payment_match.group(1).replace(',', '')
            invoice_data['payment'] = float(payment_amount)
        else:
            invoice_data['payment'] = 0.0
        
        # Extract Penalty
        penalty_pattern = r'Penalty\s+GHS\s+([\d,]+\.?[\d]*)'
        penalty_match = re.search(penalty_pattern, section)
        if penalty_match:
            penalty_amount = penalty_match.group(1).replace(',', '')
            invoice_data['penalty'] = float(penalty_amount)
        else:
            invoice_data['penalty'] = 0.0
        
        # Extract Total Outstanding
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

def process_bop_pdf_document(pdf_path: str) -> List[Dict[str, Any]]:
    """Process PDF document and extract BOP business invoice data using multiple methods."""
    print(f"Processing BOP PDF: {os.path.basename(pdf_path)}")
    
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

def bop_export_to_excel(invoices: List[Dict], output_file: str):
    """Export BOP extracted data to Excel (.xlsx) file."""
    if not invoices:
        return False

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "BOP Invoices"

    # Define headers
    headers = ['invoice_number', 'business_code', 'business_name', 'business_type', 
               'category', 'subtotal', 'arrears', 'payment', 'penalty', 'total_outstanding']
    sheet.append(headers)

    # Write data rows
    for invoice in invoices:
        row = [invoice.get(h, '') for h in headers]
        sheet.append(row)

    workbook.save(output_file)
    return True

def bop_export_to_csv(data: List[Dict[str, Any]], filename: str):
    """Export BOP extracted data to CSV file."""
    if not data:
        return False
    
    keys = sorted({k for d in data for k in d.keys()})
    with open(filename, 'w', newline='', encoding='utf-8') as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=keys)
        writer.writeheader()
        for row in data:
            writer.writerow(row)
    return True

# Routes
@app.route('/')
def index():
    """Main property tax invoice extractor (original functionality)."""
    return render_template('index.html')

@app.route('/bop')
def bop_extractor():
    """BOP invoice extractor page."""
    return render_template('bop_extractor.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """Handle file upload for property tax invoices (original functionality)."""
    if not HAS_AYWMA:
        flash('Property tax extraction is not available. AYWMA module not found.')
        return redirect(url_for('index'))
    
    file = request.files.get("pdf")
    if not file or file.filename == '':
        flash("No file uploaded")
        return redirect(url_for('index'))

    filename = secure_filename(file.filename)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f"{timestamp}_{filename}"
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(filepath)

    try:
        extracted_data = process_pdf_document_ordered(filepath)
        if not extracted_data:
            flash("No invoice data found in PDF")
            os.remove(filepath)
            return redirect(url_for('index'))

        # Save results
        excel_filename = f"property_invoice_data_{timestamp}.xlsx"
        csv_filename = f"property_invoice_data_{timestamp}.csv"
        excel_path = os.path.join(app.config['OUTPUT_FOLDER'], excel_filename)
        csv_path = os.path.join(app.config['OUTPUT_FOLDER'], csv_filename)
        
        aywma_export_excel(extracted_data, excel_path)
        aywma_export_csv(extracted_data, csv_path)
        
        # Clean up uploaded file
        os.remove(filepath)

        return render_template(
            "index.html",
            success=True,
            invoices=extracted_data,
            excel_file=excel_filename,
            csv_file=csv_filename
        )
    except Exception as e:
        flash(f"Error processing PDF: {e}")
        if os.path.exists(filepath):
            os.remove(filepath)
        return redirect(url_for('index'))

@app.route('/upload_bop', methods=['POST'])
def upload_bop_file():
    """Handle file upload for BOP invoices."""
    if 'pdf' not in request.files:
        flash('No file selected')
        return redirect(url_for('bop_extractor'))
    
    file = request.files['pdf']
    if file.filename == '':
        flash('No file selected')
        return redirect(url_for('bop_extractor'))
    
    if file and file.filename.lower().endswith('.pdf'):
        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"bop_{timestamp}_{filename}"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        try:
            # Process the BOP PDF
            invoices = process_bop_pdf_document(filepath)
            
            if not invoices:
                flash('No BOP invoice data found in the PDF. Please check if the PDF contains the expected format.')
                os.remove(filepath)
                return redirect(url_for('bop_extractor'))
            
            # Create output files
            excel_filename = f"bop_invoices_{timestamp}.xlsx"
            csv_filename = f"bop_invoices_{timestamp}.csv"
            excel_path = os.path.join(app.config['OUTPUT_FOLDER'], excel_filename)
            csv_path = os.path.join(app.config['OUTPUT_FOLDER'], csv_filename)
            
            # Export data
            bop_export_to_excel(invoices, excel_path)
            bop_export_to_csv(invoices, csv_path)
            
            # Clean up uploaded file
            os.remove(filepath)
            
            return render_template('bop_extractor.html', 
                                 success=True, 
                                 invoices=invoices,
                                 excel_file=excel_filename,
                                 csv_file=csv_filename)
            
        except Exception as e:
            flash(f'Error processing BOP PDF: {str(e)}')
            if os.path.exists(filepath):
                os.remove(filepath)
            return redirect(url_for('bop_extractor'))
    
    else:
        flash('Please upload a valid PDF file')
        return redirect(url_for('bop_extractor'))

@app.route("/download/<filename>")
def download_file(filename):
    """Download generated files."""
    try:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        if not os.path.exists(file_path):
            # Try uploads folder as fallback for backward compatibility
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        return send_file(file_path, as_attachment=True)
    except FileNotFoundError:
        flash('File not found')
        return redirect(url_for('index'))

def open_browser():
    """Auto-open browser after server starts."""
    webbrowser.open_new("http://127.0.0.1:5000/")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    # Only open browser if this is the main process (not the reloader)
    if os.environ.get("WERKZEUG_RUN_MAIN") == "true":
        Timer(1, open_browser).start()
    app.run(host="0.0.0.0", port=port, debug=True)