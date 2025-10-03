"""
Example usage script for PDF to Excel converter.

This script demonstrates how to use the PDFToExcelConverter class
and provides examples of different conversion methods.
"""

import os
from pdf_to_excel_converter import PDFToExcelConverter

def example_usage():
    """Demonstrate how to use the PDF converter."""

    converter = PDFToExcelConverter()

    pdf_file = "sample.pdf"  
    
    if not os.path.exists(pdf_file):
        print(f"⚠️  Sample PDF file '{pdf_file}' not found.")
        print("Please place a PDF file in this directory or modify the 'pdf_file' variable in this script.")
        print("\nTo use the converter with your own PDF:")
        print("1. Place your PDF file in this directory")
        print("2. Update the 'pdf_file' variable in this script")
        print("3. Run this script again")
        return
    
    print("🔄 Converting PDF using tabula-py method (multiple sheets)...")
    output_tabula = "output_tabula_multiple.xlsx"
    success = converter.convert(pdf_file, output_tabula, method='tabula', single_sheet=False)
    if success:
        print(f"✅ Tabula conversion successful: {output_tabula}")
    else:
        print("❌ Tabula conversion failed")

    print("\n🔄 Converting PDF using tabula-py method (single sheet)...")
    output_tabula_single = "output_tabula_single.xlsx"
    success = converter.convert(pdf_file, output_tabula_single, method='tabula', single_sheet=True)
    if success:
        print(f"✅ Tabula single sheet conversion successful: {output_tabula_single}")
    else:
        print("❌ Tabula single sheet conversion failed")
    
    print("\n🔄 Converting PDF using pdfplumber method (single sheet)...")
    output_pdfplumber = "output_pdfplumber_single.xlsx"
    success = converter.convert(pdf_file, output_pdfplumber, method='pdfplumber', single_sheet=True)
    if success:
        print(f"✅ PDFplumber single sheet conversion successful: {output_pdfplumber}")
    else:
        print("❌ PDFplumber single sheet conversion failed")

    print("\n🔄 Converting PDF using PyPDF2 method...")
    output_pypdf2 = "output_pypdf2.xlsx"
    success = converter.convert(pdf_file, output_pypdf2, method='pypdf2')
    if success:
        print(f"✅ PyPDF2 conversion successful: {output_pypdf2}")
    else:
        print("❌ PyPDF2 conversion failed")
    
    print("\n📝 Conversion completed! Check the generated Excel files.")

def interactive_converter():
    """Interactive mode for converting PDFs."""
    print("🚀 PDF to Excel Interactive Converter")
    print("=====================================")

    while True:
        pdf_path = input("\nEnter the path to your PDF file: ").strip().strip('"')
        if os.path.exists(pdf_path) and pdf_path.lower().endswith('.pdf'):
            break
        else:
            print("❌ File not found or not a PDF. Please try again.")
    
    default_output = pdf_path.replace('.pdf', '.xlsx')
    output_path = input(f"Enter output Excel file path (default: {default_output}): ").strip().strip('"')
    if not output_path:
        output_path = default_output
    
    print("\nAvailable conversion methods:")
    print("1. tabula (recommended for PDFs with tables)")
    print("2. pdfplumber (good for mixed content)")
    print("3. pypdf2 (basic text extraction)")
    
    method_map = {'1': 'tabula', '2': 'pdfplumber', '3': 'pypdf2'}
    while True:
        choice = input("Choose method (1-3, default: 1): ").strip()
        if not choice:
            choice = '1'
        if choice in method_map:
            method = method_map[choice]
            break
        else:
            print("❌ Invalid choice. Please enter 1, 2, or 3.")

    print("\nOutput format:")
    print("1. Multiple sheets (separate sheet for each table/page)")
    print("2. Single sheet (combine all content into one sheet)")
    
    while True:
        sheet_choice = input("Choose format (1-2, default: 1): ").strip()
        if not sheet_choice:
            sheet_choice = '1'
        if sheet_choice in ['1', '2']:
            single_sheet = sheet_choice == '2'
            break
        else:
            print("❌ Invalid choice. Please enter 1 or 2.")
    
    converter = PDFToExcelConverter()
    sheet_info = "single sheet" if single_sheet else "multiple sheets"
    print(f"\n🔄 Converting {pdf_path} using {method} method ({sheet_info})...")
    
    success = converter.convert(pdf_path, output_path, method, single_sheet)
    
    if success:
        print(f"✅ Conversion successful!")
        print(f"📁 Output file: {output_path}")
    else:
        print("❌ Conversion failed. Check the log for details.")

def main():
    """Main function to choose between example and interactive mode."""
    print("PDF to Excel Converter - Example Usage")
    print("======================================")
    print("1. Run example conversion (requires sample.pdf)")
    print("2. Interactive converter (choose your own PDF)")
    print("3. Exit")
    
    while True:
        choice = input("\nEnter your choice (1-3): ").strip()
        
        if choice == '1':
            example_usage()
            break
        elif choice == '2':
            interactive_converter()
            break
        elif choice == '3':
            print("👋 Goodbye!")
            break
        else:
            print("❌ Invalid choice. Please enter 1, 2, or 3.")

if __name__ == "__main__":
    main()