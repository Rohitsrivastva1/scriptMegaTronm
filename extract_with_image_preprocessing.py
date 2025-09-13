#!/usr/bin/env python3
"""
Script to extract data from PDF with image preprocessing
Uses image enhancement techniques to improve OCR accuracy
"""

import os
import re
import pandas as pd
from PyPDF2 import PdfReader
import fitz  # PyMuPDF
import pytesseract
from PIL import Image, ImageEnhance, ImageFilter
import io
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import cv2
import numpy as np

def preprocess_image(img):
    """Preprocess image to improve OCR accuracy"""
    try:
        # Convert PIL image to OpenCV format
        img_cv = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)
        
        # Convert to grayscale
        gray = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
        
        # Apply Gaussian blur to reduce noise
        blurred = cv2.GaussianBlur(gray, (3, 3), 0)
        
        # Apply threshold to get binary image
        _, thresh = cv2.threshold(blurred, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        
        # Apply morphological operations to clean up the image
        kernel = np.ones((2, 2), np.uint8)
        cleaned = cv2.morphologyEx(thresh, cv2.MORPH_CLOSE, kernel)
        
        # Convert back to PIL Image
        processed_img = Image.fromarray(cleaned)
        
        # Enhance contrast and sharpness
        enhancer = ImageEnhance.Contrast(processed_img)
        processed_img = enhancer.enhance(2.0)
        
        enhancer = ImageEnhance.Sharpness(processed_img)
        processed_img = enhancer.enhance(2.0)
        
        return processed_img
        
    except Exception as e:
        print(f"Warning: Image preprocessing failed: {e}")
        return img

def extract_text_with_preprocessing(pdf_path, page_number):
    """Extract text from a specific page with image preprocessing"""
    try:
        doc = fitz.open(pdf_path)
        if page_number >= len(doc):
            print(f"❌ Page {page_number} not found. PDF has {len(doc)} pages.")
            return ""
        
        page = doc.load_page(page_number)
        
        # Convert page to image with higher resolution
        mat = fitz.Matrix(2.0, 2.0)  # 2x zoom for better quality
        pix = page.get_pixmap(matrix=mat)
        img_data = pix.tobytes("png")
        img = Image.open(io.BytesIO(img_data))
        
        # Preprocess the image
        processed_img = preprocess_image(img)
        
        # Try different OCR settings
        ocr_configs = [
            '--psm 6 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.,-:()[]/\\ ',
            '--psm 4 -c tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.,-:()[]/\\ ',
            '--psm 3',
            '--psm 1',
        ]
        
        best_text = ""
        for config in ocr_configs:
            try:
                text = pytesseract.image_to_string(processed_img, config=config)
                if len(text.strip()) > len(best_text.strip()):
                    best_text = text
            except:
                continue
        
        doc.close()
        return best_text
        
    except Exception as e:
        print(f"Error extracting text from page {page_number}: {str(e)}")
        return ""

def extract_table_data_enhanced(text, page_num):
    """Enhanced table data extraction"""
    data = {
        'site_id': "",
        'site_name': "",
        'enodeb_name': "",
        'circle_name': "",
        'file_name': ""
    }
    
    print(f"\n🔍 Enhanced analysis of page {page_num + 1} ({len(text)} characters):")
    print("=" * 80)
    print(text)
    print("=" * 80)
    
    # Clean and normalize text
    text = re.sub(r'\s+', ' ', text.strip())
    
    # Look for table patterns more aggressively
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    
    print(f"📊 Found {len(lines)} lines to analyze:")
    for i, line in enumerate(lines):
        print(f"  {i+1}: {line}")
    
    # Enhanced pattern matching
    patterns = {
        'site_id': [
            r'site\s*id[:\s]*([A-Za-z0-9_-]+)',
            r'siteid[:\s]*([A-Za-z0-9_-]+)',
            r'id[:\s]*([A-Za-z0-9_-]+)',
            r'([A-Z0-9]{3,})',  # Any alphanumeric code
        ],
        'site_name': [
            r'site\s*name[:\s]*([A-Za-z0-9\s_-]+)',
            r'sitename[:\s]*([A-Za-z0-9\s_-]+)',
        ],
        'enodeb_name': [
            r'enodeb\s*name[:\s]*([A-Za-z0-9\s_-]+)',
            r'enodebname[:\s]*([A-Za-z0-9\s_-]+)',
            r'enodeb[:\s]*([A-Za-z0-9\s_-]+)',
        ],
        'circle_name': [
            r'circle\s*name[:\s]*([A-Za-z0-9\s_,-]+)',
            r'circlename[:\s]*([A-Za-z0-9\s_,-]+)',
            r'circle[:\s]*([A-Za-z0-9\s_,-]+)',
        ],
        'file_name': [
            r'file\s*name[:\s]*([A-Za-z0-9\s_.-]+)',
            r'filename[:\s]*([A-Za-z0-9\s_.-]+)',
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
                    print(f"✅ Pattern match - {field}: {value}")
                    break
    
    # If still no data, try to extract any meaningful information
    if not any(data.values()):
        print("🔍 Trying to extract any meaningful data...")
        for i, line in enumerate(lines):
            if len(line) > 2:
                # Try to identify what this line might be
                line_upper = line.upper()
                if any(word in line_upper for word in ['SITE', 'ID']):
                    data['site_id'] = line
                    print(f"✅ Line {i+1} as Site ID: {line}")
                elif any(word in line_upper for word in ['CIRCLE']):
                    data['circle_name'] = line
                    print(f"✅ Line {i+1} as Circle Name: {line}")
                elif any(word in line_upper for word in ['ENODEB', 'ENODE']):
                    data['enodeb_name'] = line
                    print(f"✅ Line {i+1} as EnodeB Name: {line}")
                elif any(word in line_upper for word in ['FILE']):
                    data['file_name'] = line
                    print(f"✅ Line {i+1} as File Name: {line}")
                elif len(line) > 5 and any(char.isalnum() for char in line):
                    # This might be a site name or other data
                    if not data['site_name']:
                        data['site_name'] = line
                        print(f"✅ Line {i+1} as Site Name: {line}")
    
    return data

def create_excel_file(all_data, output_file):
    """Create Excel file with extracted data"""
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Enhanced Extraction"
        
        headers = ['Page', 'Site ID', 'Site Name', 'EnodeB Name', 'Circle Name', 'File Name']
        
        # Style headers
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
        
        # Add data
        row = 2
        for page_num, data in all_data.items():
            ws.cell(row=row, column=1, value=f"Page {page_num + 1}")
            for col, (key, value) in enumerate(data.items(), 2):
                ws.cell(row=row, column=col, value=value)
            row += 1
        
        # Auto-adjust columns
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
        
        wb.save(output_file)
        print(f"✅ Excel file created: {output_file}")
        
    except Exception as e:
        print(f"❌ Error creating Excel file: {str(e)}")

def main():
    """Main function"""
    pdf_file = "ad.pdf"
    excel_file = "enhanced_extraction.xlsx"
    
    if not os.path.exists(pdf_file):
        print(f"❌ Error: {pdf_file} not found!")
        return
    
    print(f"📄 Enhanced extraction from PDF: {pdf_file}")
    
    # Check if opencv is available
    try:
        import cv2
        print("✅ OpenCV available for image preprocessing")
    except ImportError:
        print("⚠️  OpenCV not available, using basic preprocessing")
    
    # Extract from all pages with enhanced processing
    all_pages_data = {}
    doc = fitz.open(pdf_file)
    total_pages = len(doc)
    doc.close()
    
    for page_num in range(total_pages):
        print(f"\n🔍 Processing page {page_num + 1} with enhanced OCR...")
        text = extract_text_with_preprocessing(pdf_file, page_num)
        
        if text:
            data = extract_table_data_enhanced(text, page_num)
            all_pages_data[page_num] = data
            
            print(f"\n📋 Page {page_num + 1} Results:")
            print("-" * 50)
            for key, value in data.items():
                print(f"{key.replace('_', ' ').title()}: {value if value else 'Not found'}")
        else:
            print(f"❌ No text extracted from page {page_num + 1}")
            all_pages_data[page_num] = {
                'site_id': "", 'site_name': "", 'enodeb_name': "", 
                'circle_name': "", 'file_name': ""
            }
    
    # Create Excel file
    print(f"\n📊 Creating Excel file: {excel_file}")
    create_excel_file(all_pages_data, excel_file)
    
    # Create CSV
    csv_file = "enhanced_extraction.csv"
    try:
        csv_data = []
        for page_num, data in all_pages_data.items():
            row = {'Page': f"Page {page_num + 1}"}
            row.update(data)
            csv_data.append(row)
        
        df = pd.DataFrame(csv_data)
        df.to_csv(csv_file, index=False)
        print(f"📄 CSV file created: {csv_file}")
    except Exception as e:
        print(f"⚠️  Could not create CSV file: {str(e)}")

if __name__ == "__main__":
    main()
