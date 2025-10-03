# PDF to Excel Converter

A Python utility to convert PDF files to Excel format using multiple extraction methods.

## Features

- **Multiple Conversion Methods**: Choose from tabula-py, pdfplumber, or PyPDF2 based on your PDF type
- **Automatic Table Detection**: Intelligently detects and extracts tables from PDFs
- **Text Extraction**: Handles PDFs with mixed content (text and tables)
- **Batch Processing**: Can process multiple pages and tables
- **Comprehensive Logging**: Detailed logs for troubleshooting
- **Error Handling**: Robust error handling for various PDF formats

## Installation

1. Ensure you have Python 3.7+ installed
2. Install required packages:

```bash
pip install pandas openpyxl tabula-py pdfplumber PyPDF2
```

**Note**: For tabula-py, you also need Java installed on your system.

## Usage

### Method 1: Command Line

```bash
# Basic usage (uses tabula-py by default, multiple sheets)
python pdf_to_excel_converter.py input.pdf output.xlsx

# Specify conversion method
python pdf_to_excel_converter.py input.pdf output.xlsx tabula
python pdf_to_excel_converter.py input.pdf output.xlsx pdfplumber
python pdf_to_excel_converter.py input.pdf output.xlsx pypdf2

# Combine all pages/tables into a single Excel sheet
python pdf_to_excel_converter.py input.pdf output.xlsx tabula --single-sheet
python pdf_to_excel_converter.py input.pdf output.xlsx pdfplumber --single-sheet
python pdf_to_excel_converter.py input.pdf output.xlsx pypdf2 -s
```

### Method 2: Interactive Mode

```bash
python example_usage.py
```

Choose option 2 for interactive mode where you can:
- Select your PDF file
- Choose output location
- Pick the conversion method
- Get guided assistance

### Method 3: Python Script

```python
from pdf_to_excel_converter import PDFToExcelConverter

converter = PDFToExcelConverter()

# Convert using tabula-py (multiple sheets)
converter.convert('input.pdf', 'output.xlsx', method='tabula')

# Convert using tabula-py (single sheet)
converter.convert('input.pdf', 'output.xlsx', method='tabula', single_sheet=True)

# Convert using pdfplumber (single sheet)
converter.convert('input.pdf', 'output.xlsx', method='pdfplumber', single_sheet=True)

# Convert using PyPDF2 (basic text extraction)
converter.convert('input.pdf', 'output.xlsx', method='pypdf2')
```

## Conversion Methods

### 1. Tabula-py (Recommended for Tables)
- **Best for**: PDFs with well-structured tables
- **Pros**: Excellent table detection and extraction
- **Cons**: Requires Java, may not work well with unstructured text
- **Use when**: Your PDF contains clear tables with rows and columns

### 2. PDFplumber
- **Best for**: Mixed content PDFs (text + tables)
- **Pros**: Good balance between table and text extraction
- **Cons**: May be slower than other methods
- **Use when**: Your PDF has both tables and regular text content

### 3. PyPDF2
- **Best for**: Simple text extraction
- **Pros**: Fast, no external dependencies
- **Cons**: Limited table detection capabilities
- **Use when**: You need basic text extraction or other methods fail

## Output Format

The converter creates Excel files (.xlsx) with two output options:

### Multiple Sheets (Default)
- Separate sheets for different tables/pages
- Preserved table structure where possible
- Clear sheet naming (e.g., "Table_1", "Page_1_Text")

### Single Sheet (New Feature)
- All content combined into one Excel sheet
- Section headers to separate different tables/pages
- Automatic spacing between sections
- Ideal for creating a comprehensive overview

## Examples

### Converting a Financial Report (Multiple Sheets)
```bash
python pdf_to_excel_converter.py financial_report.pdf report_data.xlsx tabula
```

### Converting a Financial Report (Single Sheet)
```bash
python pdf_to_excel_converter.py financial_report.pdf report_data_single.xlsx tabula --single-sheet
```

### Converting a Mixed Content Document
```bash
python pdf_to_excel_converter.py document.pdf extracted_data.xlsx pdfplumber
```

### Converting Multiple Tables into One Sheet
```bash
python pdf_to_excel_converter.py multi_table_doc.pdf combined_data.xlsx pdfplumber --single-sheet
```

### Batch Processing (Custom Script)
```python
import os
from pdf_to_excel_converter import PDFToExcelConverter

converter = PDFToExcelConverter()
pdf_folder = "input_pdfs"
output_folder = "output_excel"

for filename in os.listdir(pdf_folder):
    if filename.endswith('.pdf'):
        pdf_path = os.path.join(pdf_folder, filename)
        excel_path = os.path.join(output_folder, filename.replace('.pdf', '.xlsx'))
        converter.convert(pdf_path, excel_path, method='tabula')
```

## Troubleshooting

### Common Issues

1. **Java not found** (for tabula-py):
   - Install Java JRE 8+ on your system
   - Ensure Java is in your system PATH

2. **No tables detected**:
   - Try different methods (pdfplumber or pypdf2)
   - Check if your PDF is scanned (may need OCR preprocessing)

3. **Permission errors**:
   - Ensure you have write permissions to the output directory
   - Close any open Excel files with the same name

4. **Encoding issues**:
   - Some PDFs may have encoding problems
   - Try different conversion methods

### Log Files

Check `pdf_converter.log` for detailed information about the conversion process and any errors.

## Dependencies

- **pandas**: Data manipulation and Excel writing
- **openpyxl**: Excel file format support
- **tabula-py**: Table extraction from PDFs (requires Java)
- **pdfplumber**: Advanced PDF text and table extraction
- **PyPDF2**: Basic PDF text extraction

## Limitations

- Scanned PDFs (images) require OCR preprocessing
- Complex layouts may not convert perfectly
- Password-protected PDFs are not supported
- Very large PDFs may consume significant memory
