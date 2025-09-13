#!/usr/bin/env python3
"""
Enhanced script to extract information from PDF using OCR
Handles both text-based and image-based PDFs
Extracts: site id, site name, enodeb name, circle name, file name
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
    """Extract specific information from PDF text using regex patterns"""
    data = {
        'site_id': "",
        'site_name': "",
        'enodeb_name': "",
        'circle_name': "",
        'file_name': ""
    }
    
    # Clean the text
    text = re.sub(r'\s+', ' ', text)  # Replace multiple spaces with single space
    
    # Define comprehensive regex patterns for different fields
    patterns = {
        'site_id': [
            r'site\s*id[:\s]*([A-Za-z0-9_-]+)',
            r'siteid[:\s]*([A-Za-z0-9_-]+)',
            r'site\s*ID[:\s]*([A-Za-z0-9_-]+)',
            r'id[:\s]*([A-Za-z0-9_-]+)',
            r'ID[:\s]*([A-Za-z0-9_-]+)',
        ],
        'site_name': [
            r'site\s*name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|circle|file)',
            r'sitename[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|circle|file)',
            r'site\s*Name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|circle|file)',
        ],
        'enodeb_name': [
            r'enodeb\s*name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
            r'enodebname[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
            r'enodeb\s*Name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
            r'eNodeB[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
            r'ENODEB[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
        ],
        'circle_name': [
            r'circle\s*name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|file)',
            r'circlename[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|file)',
            r'circle\s*Name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|file)',
            r'circle[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|file)',
        ],
        'file_name': [
            r'file\s*name[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|site|enodeb|circle)',
            r'filename[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|site|enodeb|circle)',
            r'file\s*Name[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|site|enodeb|circle)',
        ]
    }
    
    # Extract information using patterns
    for field, pattern_list in patterns.items():
        for pattern in pattern_list:
            matches = re.findall(pattern, text, re.IGNORECASE | re.MULTILINE)
            if matches:
                # Take the first match and clean it
                value = matches[0].strip()
                if value and len(value) > 1:  # Avoid single characters
                    data[field] = value
                    break
    
    # If no specific patterns found, try to extract from general text structure
    if not any(data.values()):
        print("🔍 Trying alternative extraction methods...")
        # Split text into lines and look for key-value pairs
        lines = text.split('\n')
        for line in lines:
            line = line.strip()
            if ':' in line and len(line) > 5:
                try:
                    key, value = line.split(':', 1)
                    key = key.strip().lower()
                    value = value.strip()
                    
                    if 'site' in key and 'id' in key and not data['site_id']:
                        data['site_id'] = value
                    elif 'site' in key and 'name' in key and not data['site_name']:
                        data['site_name'] = value
                    elif 'enodeb' in key and not data['enodeb_name']:
                        data['enodeb_name'] = value
                    elif 'circle' in key and not data['circle_name']:
                        data['circle_name'] = value
                    elif 'file' in key and not data['file_name']:
                        data['file_name'] = value
                except:
                    continue
    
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
    excel_file = "extracted_data_ocr.xlsx"
    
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
    print(f"📝 First 200 characters: {text[:200]}...")
    
    # Extract specific information
    print("🔍 Extracting specific information...")
    extracted_data = extract_information(text)
    
    # Display extracted data
    print("\n📋 Extracted Information:")
    print("-" * 50)
    for key, value in extracted_data.items():
        print(f"{key.replace('_', ' ').title()}: {value if value else 'Not found'}")
    
    # Create Excel file
    print(f"\n📊 Creating Excel file: {excel_file}")
    create_excel_file(extracted_data, excel_file)
    
    # Also create a CSV file for easy viewing
    csv_file = "extracted_data_ocr.csv"
    try:
        df = pd.DataFrame([extracted_data])
        df.to_csv(csv_file, index=False)
        print(f"📄 CSV file also created: {csv_file}")
    except Exception as e:
        print(f"⚠️  Could not create CSV file: {str(e)}")

if __name__ == "__main__":
    main()
