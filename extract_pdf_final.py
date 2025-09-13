#!/usr/bin/env python3
"""
Final script to extract information from PDF with improved pattern matching
Based on the OCR results, looks for specific patterns in the extracted text
"""

import os
import re
import pandas as pd
from PyPDF2 import PdfReader
import fitz  # PyMuPDF
import pytesseract
from PIL import Image
import io
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

def extract_text_with_ocr(pdf_path):
    """Extract text from PDF using OCR for image-based PDFs"""
    try:
        # First try regular text extraction
        reader = PdfReader(pdf_path)
        text = ""
        for page in reader.pages:
            text += page.extract_text() + "\n"
        
        # If we got very little text, try OCR
        if len(text.strip()) < 50:
            print("📄 PDF appears to be image-based, using OCR...")
            doc = fitz.open(pdf_path)
            ocr_text = ""
            
            for page_num in range(len(doc)):
                page = doc.load_page(page_num)
                # Convert page to image
                pix = page.get_pixmap()
                img_data = pix.tobytes("png")
                img = Image.open(io.BytesIO(img_data))
                
                # Use OCR to extract text
                page_text = pytesseract.image_to_string(img, config='--psm 6')
                ocr_text += page_text + "\n"
                print(f"  Processed page {page_num + 1}")
            
            doc.close()
            return ocr_text
        else:
            print("📄 PDF contains readable text")
            return text
            
    except Exception as e:
        print(f"Error extracting text: {str(e)}")
        return ""

def extract_information(text):
    """Extract specific information from PDF text using improved patterns"""
    data = {
        'site_id': "",
        'site_name': "",
        'enodeb_name': "",
        'circle_name': "",
        'file_name': ""
    }
    
    print(f"🔍 Analyzing text: {text[:300]}...")
    
    # Clean the text
    text = re.sub(r'\s+', ' ', text)  # Replace multiple spaces with single space
    
    # Based on the OCR output, look for specific patterns
    # Circle name patterns (we saw "QA 4 INSPECTION CIRCLE, KOLKATA")
    circle_patterns = [
        r'([A-Z0-9\s]+CIRCLE[,\s]+[A-Z\s]+)',
        r'CIRCLE[,\s]*([A-Z\s]+)',
        r'([A-Z0-9\s]+CIRCLE)',
        r'KOLKATA|MUMBAI|DELHI|BANGALORE|CHENNAI|HYDERABAD|PUNE|AHMEDABAD|JAIPUR|LUCKNOW|KANPUR|NAGPUR|INDORE|THANE|BHOPAL|VISAKHAPATNAM|PIMPRI|PATNA|VADODARA|GHAZIABAD|LUDHIANA|AGRA|NASHIK|FARIDABAD|MEERUT|RAJKOT|KALYAN|VASANT|VARANASI|SRINAGAR|AURANGABAD|NASHIK|SOLAPUR|KOLHAPUR|SANGAMNER|MALEGAON|ULHASNAGAR|JALGAON|LATUR|AHMEDNAGAR|CHANDRAPUR|PARBHANI|ICHALKARANJI|JALNA|BHIWANDI|AMRAVATI|KOLHAPUR|NEW|DELHI|MUMBAI|KOLKATA|CHENNAI|BANGALORE|HYDERABAD|AHMEDABAD|PUNE|SURAT|JAIPUR|LUCKNOW|KANPUR|NAGPUR|INDORE|THANE|BHOPAL|VISAKHAPATNAM|PIMPRI|PATNA|VADODARA|GHAZIABAD|LUDHIANA|AGRA|NASHIK|FARIDABAD|MEERUT|RAJKOT|KALYAN|VASANT|VARANASI|SRINAGAR|AURANGABAD|NASHIK|SOLAPUR|KOLHAPUR|SANGAMNER|MALEGAON|ULHASNAGAR|JALGAON|LATUR|AHMEDNAGAR|CHANDRAPUR|PARBHANI|ICHALKARANJI|JALNA|BHIWANDI|AMRAVATI|KOLHAPUR'
    ]
    
    # Site ID patterns
    site_id_patterns = [
        r'SITE[:\s]*ID[:\s]*([A-Z0-9_-]+)',
        r'SITEID[:\s]*([A-Z0-9_-]+)',
        r'ID[:\s]*([A-Z0-9_-]+)',
        r'([A-Z0-9]{6,})',  # Look for alphanumeric codes
    ]
    
    # Site name patterns
    site_name_patterns = [
        r'SITE[:\s]*NAME[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|SITE|ENODEB|CIRCLE|FILE)',
        r'SITENAME[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|SITE|ENODEB|CIRCLE|FILE)',
    ]
    
    # EnodeB name patterns
    enodeb_patterns = [
        r'ENODEB[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|SITE|CIRCLE|FILE)',
        r'ENODEBNAME[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|SITE|CIRCLE|FILE)',
        r'ENODEB\s*NAME[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|SITE|CIRCLE|FILE)',
    ]
    
    # File name patterns
    file_name_patterns = [
        r'FILE[:\s]*NAME[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|SITE|ENODEB|CIRCLE)',
        r'FILENAME[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|SITE|ENODEB|CIRCLE)',
        r'FILE\s*NAME[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|SITE|ENODEB|CIRCLE)',
    ]
    
    # Extract circle name
    for pattern in circle_patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            circle_name = matches[0].strip()
            if len(circle_name) > 3:  # Avoid very short matches
                data['circle_name'] = circle_name
                print(f"✅ Found circle name: {circle_name}")
                break
    
    # Extract site ID
    for pattern in site_id_patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            site_id = matches[0].strip()
            if len(site_id) > 2:  # Avoid very short matches
                data['site_id'] = site_id
                print(f"✅ Found site ID: {site_id}")
                break
    
    # Extract site name
    for pattern in site_name_patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            site_name = matches[0].strip()
            if len(site_name) > 3:  # Avoid very short matches
                data['site_name'] = site_name
                print(f"✅ Found site name: {site_name}")
                break
    
    # Extract EnodeB name
    for pattern in enodeb_patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            enodeb_name = matches[0].strip()
            if len(enodeb_name) > 3:  # Avoid very short matches
                data['enodeb_name'] = enodeb_name
                print(f"✅ Found EnodeB name: {enodeb_name}")
                break
    
    # Extract file name
    for pattern in file_name_patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            file_name = matches[0].strip()
            if len(file_name) > 3:  # Avoid very short matches
                data['file_name'] = file_name
                print(f"✅ Found file name: {file_name}")
                break
    
    # If still no data found, try to extract from general structure
    if not any(data.values()):
        print("🔍 Trying general text analysis...")
        lines = text.split('\n')
        for i, line in enumerate(lines):
            line = line.strip()
            if len(line) > 5:
                # Look for lines that might contain our data
                if 'CIRCLE' in line.upper():
                    data['circle_name'] = line
                    print(f"✅ Found circle name (general): {line}")
                elif 'SITE' in line.upper() and 'ID' in line.upper():
                    data['site_id'] = line
                    print(f"✅ Found site ID (general): {line}")
                elif 'SITE' in line.upper() and 'NAME' in line.upper():
                    data['site_name'] = line
                    print(f"✅ Found site name (general): {line}")
                elif 'ENODEB' in line.upper():
                    data['enodeb_name'] = line
                    print(f"✅ Found EnodeB name (general): {line}")
                elif 'FILE' in line.upper() and 'NAME' in line.upper():
                    data['file_name'] = line
                    print(f"✅ Found file name (general): {line}")
    
    return data

def create_excel_file(data, output_file):
    """Create Excel file with extracted data"""
    try:
        # Create a new workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Extracted Data"
        
        # Define headers
        headers = ['Site ID', 'Site Name', 'EnodeB Name', 'Circle Name', 'File Name']
        
        # Style for headers
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        # Add headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
        
        # Add data
        row = 2
        for col, (key, value) in enumerate(data.items(), 1):
            ws.cell(row=row, column=col, value=value)
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Save the workbook
        wb.save(output_file)
        print(f"✅ Excel file created successfully: {output_file}")
        
    except Exception as e:
        print(f"❌ Error creating Excel file: {str(e)}")

def main():
    """Main function to extract data from PDF and create Excel file"""
    pdf_file = "ad.pdf"
    excel_file = "extracted_data_final.xlsx"
    
    # Check if PDF file exists
    if not os.path.exists(pdf_file):
        print(f"❌ Error: {pdf_file} not found!")
        return
    
    print(f"📄 Reading PDF file: {pdf_file}")
    
    # Extract text from PDF
    text = extract_text_with_ocr(pdf_file)
    if not text:
        print("❌ No text could be extracted from the PDF")
        return
    
    print(f"📊 Extracted {len(text)} characters from PDF")
    
    # Extract specific information
    print("🔍 Extracting specific information...")
    extracted_data = extract_information(text)
    
    # Display extracted data
    print("\n📋 Final Extracted Information:")
    print("-" * 50)
    for key, value in extracted_data.items():
        print(f"{key.replace('_', ' ').title()}: {value if value else 'Not found'}")
    
    # Create Excel file
    print(f"\n📊 Creating Excel file: {excel_file}")
    create_excel_file(extracted_data, excel_file)
    
    # Also create a CSV file for easy viewing
    csv_file = "extracted_data_final.csv"
    try:
        df = pd.DataFrame([extracted_data])
        df.to_csv(csv_file, index=False)
        print(f"📄 CSV file also created: {csv_file}")
    except Exception as e:
        print(f"⚠️  Could not create CSV file: {str(e)}")

if __name__ == "__main__":
    main()
