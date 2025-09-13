#!/usr/bin/env python3
"""
Script to convert PNG images to PDF
Converts all PNG files in the 'im' folder to a single PDF file
"""

import os
from PIL import Image
import glob

def convert_images_to_pdf():
    """Convert all PNG images in the 'im' folder to a single PDF"""
    
    # Get the current directory
    current_dir = os.path.dirname(os.path.abspath(__file__))
    im_folder = os.path.join(current_dir, 'im')
    
    # Check if im folder exists
    if not os.path.exists(im_folder):
        print(f"Error: '{im_folder}' folder not found!")
        return
    
    # Get all PNG files in the im folder
    png_files = glob.glob(os.path.join(im_folder, '*.png'))
    
    if not png_files:
        print("No PNG files found in the 'im' folder!")
        return
    
    # Sort files to ensure consistent order (1.png, 2.png, 3.png, etc.)
    png_files.sort()
    
    print(f"Found {len(png_files)} PNG files:")
    for file in png_files:
        print(f"  - {os.path.basename(file)}")
    
    try:
        # Open all images
        images = []
        for png_file in png_files:
            img = Image.open(png_file)
            # Convert to RGB if necessary (PDF doesn't support RGBA)
            if img.mode != 'RGB':
                img = img.convert('RGB')
            images.append(img)
        
        # Create PDF filename
        pdf_filename = os.path.join(current_dir, 'converted_images.pdf')
        
        # Save as PDF
        if images:
            images[0].save(
                pdf_filename,
                "PDF",
                resolution=100.0,
                save_all=True,
                append_images=images[1:]
            )
            
            print(f"\n✅ Successfully converted {len(images)} images to PDF!")
            print(f"📄 PDF saved as: {pdf_filename}")
            
            # Show file size
            file_size = os.path.getsize(pdf_filename)
            print(f"📊 File size: {file_size:,} bytes ({file_size/1024:.1f} KB)")
        else:
            print("No images to convert!")
            
    except Exception as e:
        print(f"❌ Error converting images: {str(e)}")
        print("Make sure you have the required dependencies installed:")
        print("pip install Pillow")

if __name__ == "__main__":
    convert_images_to_pdf()
