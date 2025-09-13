#!/usr/bin/env python3
"""
Script to extract specific information from PDF and save to Excel
Extracts: site id, site name, enodeb name, circle name, file name
"""

import os
import re
import pandas as pd
from PyPDF2 import PdfReader
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

def extract_text_from_pdf(pdf_path):
    """Extract text from PDF file"""
    try:
        reader = PdfReader(pdf_path)
        text = ""
        for page in reader.pages:
            text += page.extract_text() + "\n"
        return text
    except Exception as e:
        print(f"Error reading PDF: {str(e)}")
        return ""

def extract_information(text):
    """Extract specific information from PDF text using regex patterns"""
    data = []
    
    # Define regex patterns for different fields
    patterns = {
        'site_id': [
            r'site\s*id[:\s]*(\w+)',
            r'siteid[:\s]*(\w+)',
            r'site\s*ID[:\s]*(\w+)',
            r'id[:\s]*(\w+)',
        ],
        'site_name': [
            r'site\s*name[:\s]*([^\n\r]+)',
            r'sitename[:\s]*([^\n\r]+)',
            r'site\s*Name[:\s]*([^\n\r]+)',
        ],
        'enodeb_name': [
            r'enodeb\s*name[:\s]*([^\n\r]+)',
            r'enodebname[:\s]*([^\n\r]+)',
            r'enodeb\s*Name[:\s]*([^\n\r]+)',
            r'eNodeB[:\s]*([^\n\r]+)',
        ],
        'circle_name': [
            r'circle\s*name[:\s]*([^\n\r]+)',
            r'circlename[:\s]*([^\n\r]+)',
            r'circle\s*Name[:\s]*([^\n\r]+)',
            r'circle[:\s]*([^\n\r]+)',
        ],
        'file_name': [
            r'file\s*name[:\s]*([^\n\r]+)',
            r'filename[:\s]*([^\n\r]+)',
            r'file\s*Name[:\s]*([^\n\r]+)',
        ]
    }
    
    # Extract information using patterns
    extracted_data = {}
    for field, pattern_list in patterns.items():
        extracted_data[field] = ""
        for pattern in pattern_list:
            matches = re.findall(pattern, text, re.IGNORECASE)
            if matches:
                # Take the first match and clean it
                extracted_data[field] = matches[0].strip()
                break
    
    # If no specific patterns found, try to extract from general text structure
    if not any(extracted_data.values()):
        # Split text into lines and look for key-value pairs
        lines = text.split('\n')
        for line in lines:
            line = line.strip()
            if ':' in line:
                key, value = line.split(':', 1)
                key = key.strip().lower()
                value = value.strip()
                
                if 'site' in key and 'id' in key:
                    extracted_data['site_id'] = value
                elif 'site' in key and 'name' in key:
                    extracted_data['site_name'] = value
                elif 'enodeb' in key:
                    extracted_data['enodeb_name'] = value
                elif 'circle' in key:
                    extracted_data['circle_name'] = value
                elif 'file' in key:
                    extracted_data['file_name'] = value
    
    return extracted_data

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
    excel_file = "extracted_data.xlsx"
    
    # Check if PDF file exists
    if not os.path.exists(pdf_file):
        print(f"❌ Error: {pdf_file} not found!")
        return
    
    print(f"📄 Reading PDF file: {pdf_file}")
    
    # Extract text from PDF
    text = extract_text_from_pdf(pdf_file)
    if not text:
        print("❌ No text could be extracted from the PDF")
        return
    
    print(f"📊 Extracted {len(text)} characters from PDF")
    
    # Extract specific information
    print("🔍 Extracting specific information...")
    extracted_data = extract_information(text)
    
    # Display extracted data
    print("\n📋 Extracted Information:")
    print("-" * 40)
    for key, value in extracted_data.items():
        print(f"{key.replace('_', ' ').title()}: {value if value else 'Not found'}")
    
    # Create Excel file
    print(f"\n📊 Creating Excel file: {excel_file}")
    create_excel_file(extracted_data, excel_file)
    
    # Also create a CSV file for easy viewing
    csv_file = "extracted_data.csv"
    try:
        df = pd.DataFrame([extracted_data])
        df.to_csv(csv_file, index=False)
        print(f"📄 CSV file also created: {csv_file}")
    except Exception as e:
        print(f"⚠️  Could not create CSV file: {str(e)}")

if __name__ == "__main__":
    main()
