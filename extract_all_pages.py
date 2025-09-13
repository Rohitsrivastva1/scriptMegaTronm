#!/usr/bin/env python3
"""
Script to extract data from all pages of PDF and find table data
Uses different OCR settings for better table recognition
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

def extract_text_from_all_pages(pdf_path):
    """Extract text from all pages using different OCR settings"""
    try:
        doc = fitz.open(pdf_path)
        all_text = {}
        
        print(f"📄 PDF has {len(doc)} pages")
        
        for page_num in range(len(doc)):
            print(f"🔍 Processing page {page_num + 1}...")
            page = doc.load_page(page_num)
            
            # Convert page to image
            pix = page.get_pixmap()
            img_data = pix.tobytes("png")
            img = Image.open(io.BytesIO(img_data))
            
            # Try different OCR settings for better table recognition
            ocr_settings = [
                '--psm 6',  # Uniform block of text
                '--psm 4',  # Single column of text
                '--psm 3',  # Fully automatic page segmentation
                '--psm 1',  # Automatic page segmentation with OSD
            ]
            
            best_text = ""
            for setting in ocr_settings:
                try:
                    text = pytesseract.image_to_string(img, config=setting)
                    if len(text.strip()) > len(best_text.strip()):
                        best_text = text
                except:
                    continue
            
            all_text[page_num] = best_text
            print(f"  ✅ Extracted {len(best_text)} characters from page {page_num + 1}")
            
            # Show first 200 characters of each page
            preview = best_text[:200].replace('\n', ' ')
            print(f"  📝 Preview: {preview}...")
        
        doc.close()
        return all_text
        
    except Exception as e:
        print(f"Error extracting text: {str(e)}")
        return {}

def extract_table_data_from_text(text, page_num):
    """Extract data from text using improved patterns"""
    data = {
        'site_id': "",
        'site_name': "",
        'enodeb_name': "",
        'circle_name': "",
        'file_name': ""
    }
    
    print(f"\n🔍 Analyzing page {page_num + 1} text ({len(text)} characters):")
    print("-" * 80)
    print(text[:300] + "..." if len(text) > 300 else text)
    print("-" * 80)
    
    # Clean the text
    text = re.sub(r'\s+', ' ', text)
    
    # Look for table-like patterns
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    
    # Enhanced patterns for table data
    patterns = {
        'site_id': [
            r'site\s*id[:\s]*([A-Za-z0-9_-]+)',
            r'siteid[:\s]*([A-Za-z0-9_-]+)',
            r'id[:\s]*([A-Za-z0-9_-]+)',
            r'([A-Z0-9]{4,})',  # Look for alphanumeric codes
        ],
        'site_name': [
            r'site\s*name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|circle|file)',
            r'sitename[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|enodeb|circle|file)',
        ],
        'enodeb_name': [
            r'enodeb\s*name[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
            r'enodebname[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
            r'enodeb[:\s]*([A-Za-z0-9\s_-]+?)(?:\n|$|site|circle|file)',
        ],
        'circle_name': [
            r'circle\s*name[:\s]*([A-Za-z0-9\s_,-]+?)(?:\n|$|site|enodeb|file)',
            r'circlename[:\s]*([A-Za-z0-9\s_,-]+?)(?:\n|$|site|enodeb|file)',
            r'circle[:\s]*([A-Za-z0-9\s_,-]+?)(?:\n|$|site|enodeb|file)',
        ],
        'file_name': [
            r'file\s*name[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|site|enodeb|circle)',
            r'filename[:\s]*([A-Za-z0-9\s_.-]+?)(?:\n|$|site|enodeb|circle)',
        ]
    }
    
    # Extract using patterns
    for field, pattern_list in patterns.items():
        for pattern in pattern_list:
            matches = re.findall(pattern, text, re.IGNORECASE | re.MULTILINE)
            if matches:
                value = matches[0].strip()
                if value and len(value) > 2:
                    data[field] = value
                    print(f"✅ Found {field}: {value}")
                    break
    
    # If no patterns found, try line-by-line analysis
    if not any(data.values()):
        print("🔍 Trying line-by-line analysis...")
        for i, line in enumerate(lines):
            line_upper = line.upper()
            if len(line) > 3:
                # Look for lines that might contain our data
                if 'SITE' in line_upper and 'ID' in line_upper:
                    data['site_id'] = line
                    print(f"✅ Line {i+1} - Site ID: {line}")
                elif 'SITE' in line_upper and 'NAME' in line_upper:
                    data['site_name'] = line
                    print(f"✅ Line {i+1} - Site Name: {line}")
                elif 'ENODEB' in line_upper:
                    data['enodeb_name'] = line
                    print(f"✅ Line {i+1} - EnodeB Name: {line}")
                elif 'CIRCLE' in line_upper:
                    data['circle_name'] = line
                    print(f"✅ Line {i+1} - Circle Name: {line}")
                elif 'FILE' in line_upper:
                    data['file_name'] = line
                    print(f"✅ Line {i+1} - File Name: {line}")
    
    return data

def create_excel_file(all_data, output_file):
    """Create Excel file with extracted data from all pages"""
    try:
        # Create a new workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "All Pages Data"
        
        # Define headers
        headers = ['Page', 'Site ID', 'Site Name', 'EnodeB Name', 'Circle Name', 'File Name']
        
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
        
        # Add data for each page
        row = 2
        for page_num, data in all_data.items():
            ws.cell(row=row, column=1, value=f"Page {page_num + 1}")
            for col, (key, value) in enumerate(data.items(), 2):
                ws.cell(row=row, column=col, value=value)
            row += 1
        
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
    """Main function to extract data from all pages"""
    pdf_file = "ad.pdf"
    excel_file = "all_pages_data.xlsx"
    
    # Check if PDF file exists
    if not os.path.exists(pdf_file):
        print(f"❌ Error: {pdf_file} not found!")
        return
    
    print(f"📄 Reading all pages from PDF: {pdf_file}")
    
    # Extract text from all pages
    all_pages_text = extract_text_from_all_pages(pdf_file)
    if not all_pages_text:
        print("❌ No text could be extracted from any page")
        return
    
    # Extract data from each page
    all_pages_data = {}
    for page_num, text in all_pages_text.items():
        print(f"\n🔍 Extracting data from page {page_num + 1}...")
        data = extract_table_data_from_text(text, page_num)
        all_pages_data[page_num] = data
        
        # Display results for this page
        print(f"\n📋 Page {page_num + 1} Results:")
        print("-" * 40)
        for key, value in data.items():
            print(f"{key.replace('_', ' ').title()}: {value if value else 'Not found'}")
    
    # Create Excel file
    print(f"\n📊 Creating Excel file: {excel_file}")
    create_excel_file(all_pages_data, excel_file)
    
    # Also create a CSV file for easy viewing
    csv_file = "all_pages_data.csv"
    try:
        # Flatten data for CSV
        csv_data = []
        for page_num, data in all_pages_data.items():
            row = {'Page': f"Page {page_num + 1}"}
            row.update(data)
            csv_data.append(row)
        
        df = pd.DataFrame(csv_data)
        df.to_csv(csv_file, index=False)
        print(f"📄 CSV file also created: {csv_file}")
    except Exception as e:
        print(f"⚠️  Could not create CSV file: {str(e)}")

if __name__ == "__main__":
    main()
