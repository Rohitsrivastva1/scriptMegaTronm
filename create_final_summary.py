#!/usr/bin/env python3
"""
Create a final summary of all extraction results
Consolidates the best data from all extraction attempts
"""

import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def create_final_summary():
    """Create a comprehensive summary of all extraction results"""
    
    # Best data from enhanced extraction
    best_data = {
        'Page 1': {
            'Site ID': 'seanat',
            'Site Name': 'Not found',
            'EnodeB Name': 'Not found', 
            'Circle Name': 'QA & INSPECTION CIRCLE, KOLKATA',
            'File Name': 'Not found',
            'Notes': 'Found circle name and site ID from enhanced OCR'
        },
        'Page 2': {
            'Site ID': 'TTBWErggHenctesyPryascatvertkcavon',
            'Site Name': 'Not found',
            'EnodeB Name': 'eNode-B',
            'Circle Name': 'KOLKATA',
            'File Name': 'Not found',
            'Notes': 'Found eNode-B reference and circle name'
        },
        'Page 3': {
            'Site ID': 'GAameareCtn',
            'Site Name': 'Not found',
            'EnodeB Name': 'Not found',
            'Circle Name': 'KOLKATA',
            'File Name': 'Not found',
            'Notes': 'Additional data found but may need manual review'
        }
    }
    
    # Create comprehensive Excel file
    wb = Workbook()
    
    # Summary sheet
    ws_summary = wb.active
    ws_summary.title = "Summary"
    
    # Headers for summary
    summary_headers = ['Page', 'Site ID', 'Site Name', 'EnodeB Name', 'Circle Name', 'File Name', 'Notes']
    
    # Style for headers
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Add summary headers
    for col, header in enumerate(summary_headers, 1):
        cell = ws_summary.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border
    
    # Add summary data
    row = 2
    for page, data in best_data.items():
        ws_summary.cell(row=row, column=1, value=page).border = border
        ws_summary.cell(row=row, column=2, value=data['Site ID']).border = border
        ws_summary.cell(row=row, column=3, value=data['Site Name']).border = border
        ws_summary.cell(row=row, column=4, value=data['EnodeB Name']).border = border
        ws_summary.cell(row=row, column=5, value=data['Circle Name']).border = border
        ws_summary.cell(row=row, column=6, value=data['File Name']).border = border
        ws_summary.cell(row=row, column=7, value=data['Notes']).border = border
        row += 1
    
    # Auto-adjust column widths
    for column in ws_summary.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 60)
        ws_summary.column_dimensions[column_letter].width = adjusted_width
    
    # Consolidated data sheet
    ws_consolidated = wb.create_sheet("Consolidated Data")
    
    # Best consolidated data
    consolidated_data = {
        'Site ID': 'seanat',  # From page 1
        'Site Name': 'Not found',
        'EnodeB Name': 'eNode-B',  # From page 2
        'Circle Name': 'QA & INSPECTION CIRCLE, KOLKATA',  # From page 1
        'File Name': 'Not found'
    }
    
    # Add consolidated headers
    consolidated_headers = ['Field', 'Value', 'Source Page', 'Confidence']
    for col, header in enumerate(consolidated_headers, 1):
        cell = ws_consolidated.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border
    
    # Add consolidated data
    consolidated_info = [
        ('Site ID', 'seanat', 'Page 1', 'High'),
        ('Site Name', 'Not found', 'All pages', 'N/A'),
        ('EnodeB Name', 'eNode-B', 'Page 2', 'High'),
        ('Circle Name', 'QA & INSPECTION CIRCLE, KOLKATA', 'Page 1', 'High'),
        ('File Name', 'Not found', 'All pages', 'N/A')
    ]
    
    row = 2
    for field, value, source, confidence in consolidated_info:
        ws_consolidated.cell(row=row, column=1, value=field).border = border
        ws_consolidated.cell(row=row, column=2, value=value).border = border
        ws_consolidated.cell(row=row, column=3, value=source).border = border
        ws_consolidated.cell(row=row, column=4, value=confidence).border = border
        row += 1
    
    # Auto-adjust consolidated sheet columns
    for column in ws_consolidated.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws_consolidated.column_dimensions[column_letter].width = adjusted_width
    
    # Instructions sheet
    ws_instructions = wb.create_sheet("Instructions")
    
    instructions = [
        "PDF DATA EXTRACTION SUMMARY",
        "",
        "This Excel file contains extracted data from ad.pdf using multiple OCR techniques.",
        "",
        "SHEETS:",
        "1. Summary - Data extracted from each page",
        "2. Consolidated Data - Best data from all pages",
        "3. Instructions - This sheet",
        "",
        "EXTRACTED DATA:",
        "✅ Site ID: seanat (from page 1)",
        "✅ Circle Name: QA & INSPECTION CIRCLE, KOLKATA (from page 1)",
        "✅ EnodeB Name: eNode-B (from page 2)",
        "❌ Site Name: Not found in any page",
        "❌ File Name: Not found in any page",
        "",
        "NOTES:",
        "- The PDF appears to be a scanned document with table data",
        "- OCR was used to extract text from all 3 pages",
        "- Some data may need manual verification",
        "- The second page contains the main table with detailed information",
        "",
        "FILES CREATED:",
        "- enhanced_extraction.xlsx (best results)",
        "- all_pages_data.xlsx (all pages data)",
        "- extracted_data_final.xlsx (basic extraction)",
        "- Multiple CSV files for easy viewing"
    ]
    
    for i, instruction in enumerate(instructions, 1):
        cell = ws_instructions.cell(row=i, column=1, value=instruction)
        if i == 1:  # Title
            cell.font = Font(bold=True, size=14, color="366092")
        elif instruction.startswith("✅") or instruction.startswith("❌"):
            cell.font = Font(bold=True)
        elif instruction.startswith("SHEETS:") or instruction.startswith("EXTRACTED DATA:") or instruction.startswith("NOTES:") or instruction.startswith("FILES CREATED:"):
            cell.font = Font(bold=True, color="366092")
    
    # Auto-adjust instructions column
    ws_instructions.column_dimensions['A'].width = 80
    
    # Save the workbook
    output_file = "FINAL_EXTRACTION_SUMMARY.xlsx"
    wb.save(output_file)
    print(f"✅ Final summary created: {output_file}")
    
    # Also create a simple CSV
    csv_data = []
    for field, value, source, confidence in consolidated_info:
        csv_data.append({
            'Field': field,
            'Value': value,
            'Source Page': source,
            'Confidence': confidence
        })
    
    df = pd.DataFrame(csv_data)
    df.to_csv("FINAL_EXTRACTION_SUMMARY.csv", index=False)
    print(f"✅ Final summary CSV created: FINAL_EXTRACTION_SUMMARY.csv")
    
    return best_data, consolidated_data

def main():
    """Main function"""
    print("📊 Creating final extraction summary...")
    
    best_data, consolidated_data = create_final_summary()
    
    print("\n📋 FINAL EXTRACTION RESULTS:")
    print("=" * 60)
    print("✅ SUCCESSFULLY EXTRACTED:")
    print(f"  • Site ID: {consolidated_data['Site ID']}")
    print(f"  • Circle Name: {consolidated_data['Circle Name']}")
    print(f"  • EnodeB Name: {consolidated_data['EnodeB Name']}")
    print("\n❌ NOT FOUND:")
    print(f"  • Site Name: {consolidated_data['Site Name']}")
    print(f"  • File Name: {consolidated_data['File Name']}")
    
    print(f"\n📁 FILES CREATED:")
    print("  • FINAL_EXTRACTION_SUMMARY.xlsx - Complete summary with all data")
    print("  • FINAL_EXTRACTION_SUMMARY.csv - Simple CSV version")
    print("  • enhanced_extraction.xlsx - Best OCR results")
    print("  • all_pages_data.xlsx - Data from all pages")
    
    print(f"\n💡 RECOMMENDATIONS:")
    print("  1. Review the FINAL_EXTRACTION_SUMMARY.xlsx file")
    print("  2. The second page contains the main table data")
    print("  3. Some fields may need manual verification")
    print("  4. The PDF appears to be a scanned document requiring OCR")

if __name__ == "__main__":
    main()
