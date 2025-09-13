#!/usr/bin/env python3
"""
Script to extract table data from the second page of PDF
Focuses on table structure and extracts specific information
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

def extract_text_from_page(pdf_path, page_number):
    """Extract text from a specific page using OCR"""
    try:
        doc = fitz.open(pdf_path)
        if page_number >= len(doc):
            print(f"❌ Page {page_number} not found. PDF has {len(doc)} pages.")
            return ""
        
        page = doc.load_page(page_number)
        
        # Convert page to image
        pix = page.get_pixmap()
        img_data = pix.tobytes("png")
        img = Image.open(io.BytesIO(img_data))
        
        # Use OCR to extract text with table-specific settings
        text = pytesseract.image_to_string(img, config='--psm 6 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.,-:()[]/\\ ')
        
        doc.close()
        return text
        
    except Exception as e:
        print(f"Error extracting text from page {page_number}: {str(e)}")
        return ""

def extract_table_data(text):
    """Extract data from table structure"""
    data = {
        'site_id': "",
        'site_name': "",
        'enodeb_name': "",
        'circle_name': "",
        'file_name': ""
    }
    
    print(f"🔍 Analyzing table text ({len(text)} characters):")
    print("-" * 60)
    print(text[:500] + "..." if len(text) > 500 else text)
    print("-" * 60)
    
    # Split text into lines for table analysis
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    
    print(f"📊 Found {len(lines)} non-empty lines in table")
    
    # Look for table headers and data patterns
    for i, line in enumerate(lines):
        line_upper = line.upper()
        print(f"Line {i+1}: {line}")
        
        # Look for specific patterns in each line
        if 'SITE' in line_upper and 'ID' in line_upper:
            # Extract site ID from this line or next lines
            site_id = extract_value_from_line(line, ['SITE', 'ID'])
            if site_id:
                data['site_id'] = site_id
                print(f"✅ Found Site ID: {site_id}")
        
        elif 'SITE' in line_upper and 'NAME' in line_upper:
            # Extract site name
            site_name = extract_value_from_line(line, ['SITE', 'NAME'])
            if site_name:
                data['site_name'] = site_name
                print(f"✅ Found Site Name: {site_name}")
        
        elif 'ENODEB' in line_upper or 'ENODE' in line_upper:
            # Extract enodeb name
            enodeb_name = extract_value_from_line(line, ['ENODEB', 'ENODE'])
            if enodeb_name:
                data['enodeb_name'] = enodeb_name
                print(f"✅ Found EnodeB Name: {enodeb_name}")
        
        elif 'CIRCLE' in line_upper:
            # Extract circle name
            circle_name = extract_value_from_line(line, ['CIRCLE'])
            if circle_name:
                data['circle_name'] = circle_name
                print(f"✅ Found Circle Name: {circle_name}")
        
        elif 'FILE' in line_upper and 'NAME' in line_upper:
            # Extract file name
            file_name = extract_value_from_line(line, ['FILE', 'NAME'])
            if file_name:
                data['file_name'] = file_name
                print(f"✅ Found File Name: {file_name}")
        
        # Also check if this line contains data that might be in a table cell
        # Look for alphanumeric patterns that might be our data
        if not any(data.values()):
            # Try to extract any meaningful data from the line
            if len(line) > 3 and any(char.isalnum() for char in line):
                # This might be data in a table cell
                if 'SITE' in line_upper or 'ID' in line_upper:
                    data['site_id'] = line
                    print(f"✅ Found potential Site ID: {line}")
                elif 'CIRCLE' in line_upper:
                    data['circle_name'] = line
                    print(f"✅ Found potential Circle Name: {line}")
    
    # If still no data found, try to extract from table structure
    if not any(data.values()):
        print("🔍 Trying table structure analysis...")
        data = extract_from_table_structure(lines)
    
    return data

def extract_value_from_line(line, keywords):
    """Extract value from a line containing specific keywords"""
    # Look for patterns like "KEYWORD: VALUE" or "KEYWORD VALUE"
    for keyword in keywords:
        # Pattern 1: "KEYWORD: VALUE"
        pattern1 = rf'{keyword}[:\s]+([A-Za-z0-9\s_,.-]+)'
        match1 = re.search(pattern1, line, re.IGNORECASE)
        if match1:
            return match1.group(1).strip()
        
        # Pattern 2: "KEYWORD VALUE" (space separated)
        pattern2 = rf'{keyword}\s+([A-Za-z0-9\s_,.-]+)'
        match2 = re.search(pattern2, line, re.IGNORECASE)
        if match2:
            return match2.group(1).strip()
    
    return ""

def extract_from_table_structure(lines):
    """Extract data by analyzing table structure"""
    data = {
        'site_id': "",
        'site_name': "",
        'enodeb_name': "",
        'circle_name': "",
        'file_name': ""
    }
    
    print("🔍 Analyzing table structure...")
    
    # Look for lines that might contain our data
    for i, line in enumerate(lines):
        line_clean = re.sub(r'[^\w\s]', ' ', line).strip()
        words = line_clean.split()
        
        # Check if line contains meaningful data
        if len(words) >= 2:
            # Look for specific patterns
            if any(word.upper() in ['SITE', 'ID'] for word in words):
                data['site_id'] = line
                print(f"✅ Table structure - Site ID: {line}")
            elif any(word.upper() in ['CIRCLE'] for word in words):
                data['circle_name'] = line
                print(f"✅ Table structure - Circle Name: {line}")
            elif any(word.upper() in ['ENODEB', 'ENODE'] for word in words):
                data['enodeb_name'] = line
                print(f"✅ Table structure - EnodeB Name: {line}")
            elif any(word.upper() in ['FILE'] for word in words):
                data['file_name'] = line
                print(f"✅ Table structure - File Name: {line}")
    
    return data

def create_excel_file(data, output_file):
    """Create Excel file with extracted data"""
    try:
        # Create a new workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Table Data"
        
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
    """Main function to extract table data from second page"""
    pdf_file = "ad.pdf"
    excel_file = "table_data_extracted.xlsx"
    page_number = 1  # Second page (0-indexed, so 1 = second page)
    
    # Check if PDF file exists
    if not os.path.exists(pdf_file):
        print(f"❌ Error: {pdf_file} not found!")
        return
    
    print(f"📄 Reading page {page_number + 1} from PDF: {pdf_file}")
    
    # Extract text from second page
    text = extract_text_from_page(pdf_file, page_number)
    if not text:
        print("❌ No text could be extracted from the second page")
        return
    
    print(f"📊 Extracted {len(text)} characters from page {page_number + 1}")
    
    # Extract table data
    print("🔍 Extracting data from table...")
    extracted_data = extract_table_data(text)
    
    # Display extracted data
    print("\n📋 Extracted Table Data:")
    print("-" * 50)
    for key, value in extracted_data.items():
        print(f"{key.replace('_', ' ').title()}: {value if value else 'Not found'}")
    
    # Create Excel file
    print(f"\n📊 Creating Excel file: {excel_file}")
    create_excel_file(extracted_data, excel_file)
    
    # Also create a CSV file for easy viewing
    csv_file = "table_data_extracted.csv"
    try:
        df = pd.DataFrame([extracted_data])
        df.to_csv(csv_file, index=False)
        print(f"📄 CSV file also created: {csv_file}")
    except Exception as e:
        print(f"⚠️  Could not create CSV file: {str(e)}")

if __name__ == "__main__":
    main()
