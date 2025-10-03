import sys
import os
import pandas as pd
import logging
from pathlib import Path
from typing import List, Dict, Any, Optional

try:
    import tabula
except ImportError:
    tabula = None

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import PyPDF2
except ImportError:
    PyPDF2 = None


class PDFToExcelConverter:
    """A class to convert PDF files to Excel format using various methods."""
    
    def __init__(self):
        """Initialize the converter with logging."""
        self.setup_logging()
        self.logger = logging.getLogger(__name__)
    
    def setup_logging(self):
        """Set up logging configuration."""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('pdf_converter.log'),
                logging.StreamHandler(sys.stdout)
            ]
        )
    
    def convert_with_tabula(self, pdf_path: str, output_path: str, single_sheet: bool = False) -> bool:
        """
        Convert PDF to Excel using tabula-py (best for tables).
        
        Args:
            pdf_path: Path to the input PDF file
            output_path: Path to the output Excel file
            single_sheet: If True, combine all tables into one sheet
            
        Returns:
            bool: True if conversion successful, False otherwise
        """
        if not tabula:
            self.logger.error("tabula-py is not installed. Install it with: pip install tabula-py")
            return False
        
        try:
            self.logger.info(f"Converting {pdf_path} to {output_path} using tabula-py...")
            
            dfs = tabula.read_pdf(pdf_path, pages='all', multiple_tables=True)
            
            if not dfs:
                self.logger.warning("No tables found in the PDF")
                return False
            
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                if single_sheet:
                    combined_df = pd.DataFrame()
                    for i, df in enumerate(dfs):
                        if not df.empty:
                            if not combined_df.empty:
                                separator_row = pd.DataFrame([[''] * len(df.columns)], columns=df.columns)
                                combined_df = pd.concat([combined_df, separator_row], ignore_index=True)
                            
                            header_row = pd.DataFrame([[f'--- Table {i+1} ---'] + [''] * (len(df.columns) - 1)], columns=df.columns)
                            combined_df = pd.concat([combined_df, header_row], ignore_index=True)
                            
                            combined_df = pd.concat([combined_df, df], ignore_index=True)
                    
                    combined_df.to_excel(writer, sheet_name='All_Tables', index=False)
                    self.logger.info(f"Combined {len(dfs)} tables into single sheet 'All_Tables'")
                else:
                    for i, df in enumerate(dfs):
                        if not df.empty:
                            sheet_name = f'Table_{i+1}'
                            df.to_excel(writer, sheet_name=sheet_name, index=False)
                            self.logger.info(f"Added table {i+1} to sheet '{sheet_name}'")
            
            self.logger.info(f"Successfully converted PDF to Excel: {output_path}")
            return True
            
        except Exception as e:
            self.logger.error(f"Error converting with tabula: {str(e)}")
            return False
    
    def convert_with_pdfplumber(self, pdf_path: str, output_path: str, single_sheet: bool = False) -> bool:
        """
        Convert PDF to Excel using pdfplumber for text extraction.
        
        Args:
            pdf_path: Path to the input PDF file
            output_path: Path to the output Excel file
            single_sheet: If True, combine all content into one sheet
            
        Returns:
            bool: True if conversion successful, False otherwise
        """
        if not pdfplumber:
            self.logger.error("pdfplumber is not installed. Install it with: pip install pdfplumber")
            return False
        
        try:
            self.logger.info(f"Converting {pdf_path} to {output_path} using pdfplumber...")
            
            all_data = []
            
            with pdfplumber.open(pdf_path) as pdf:
                for page_num, page in enumerate(pdf.pages, 1):
                    self.logger.info(f"Processing page {page_num}...")
                    
                    tables = page.extract_tables()
                    if tables:
                        for table_num, table in enumerate(tables):
                            df = pd.DataFrame(table[1:], columns=table[0] if table[0] else None)
                            all_data.append({
                                'sheet_name': f'Page_{page_num}_Table_{table_num+1}',
                                'data': df
                            })
                    else:
                        text = page.extract_text()
                        if text:
                            lines = [line.strip() for line in text.split('\n') if line.strip()]
                            df = pd.DataFrame({'Content': lines})
                            all_data.append({
                                'sheet_name': f'Page_{page_num}_Text',
                                'data': df
                            })
            
            if not all_data:
                self.logger.warning("No data could be extracted from the PDF")
                return False
            
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                if single_sheet:
                    combined_df = pd.DataFrame()
                    
                    for item in all_data:
                        df = item['data']
                        if not df.empty:
                            if not combined_df.empty:
                                separator_row = pd.DataFrame([[''] * max(len(df.columns), len(combined_df.columns))], 
                                                           columns=list(range(max(len(df.columns), len(combined_df.columns)))))
                                combined_df = pd.concat([combined_df, separator_row], ignore_index=True)
                            
                            header_row = pd.DataFrame([[f'--- {item["sheet_name"]} ---'] + [''] * (max(len(df.columns), len(combined_df.columns)) - 1)], 
                                                    columns=list(range(max(len(df.columns), len(combined_df.columns)))))
                            combined_df = pd.concat([combined_df, header_row], ignore_index=True)
                            
                            max_cols = max(len(df.columns), len(combined_df.columns))
                            
                            if len(df.columns) < max_cols:
                                for i in range(len(df.columns), max_cols):
                                    df[i] = ''
                            df.columns = list(range(max_cols))
                            
                            if len(combined_df.columns) < max_cols:
                                for i in range(len(combined_df.columns), max_cols):
                                    combined_df[i] = ''
                            combined_df.columns = list(range(max_cols))
                            
                            combined_df = pd.concat([combined_df, df], ignore_index=True)
                    
                    combined_df.to_excel(writer, sheet_name='All_Content', index=False)
                    self.logger.info(f"Combined all content into single sheet 'All_Content'")
                else:
                    for item in all_data:
                        item['data'].to_excel(writer, sheet_name=item['sheet_name'], index=False)
                        self.logger.info(f"Added data to sheet '{item['sheet_name']}'")
            
            self.logger.info(f"Successfully converted PDF to Excel: {output_path}")
            return True
            
        except Exception as e:
            self.logger.error(f"Error converting with pdfplumber: {str(e)}")
            return False
    
    def convert_with_pypdf2(self, pdf_path: str, output_path: str, single_sheet: bool = False) -> bool:
        """
        Convert PDF to Excel using PyPDF2 for basic text extraction.
        
        Args:
            pdf_path: Path to the input PDF file
            output_path: Path to the output Excel file
            single_sheet: If True, combine all pages into one sheet (default behavior for PyPDF2)
            
        Returns:
            bool: True if conversion successful, False otherwise
        """
        if not PyPDF2:
            self.logger.error("PyPDF2 is not installed. Install it with: pip install PyPDF2")
            return False
        
        try:
            self.logger.info(f"Converting {pdf_path} to {output_path} using PyPDF2...")
            
            all_text = []
            
            with open(pdf_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                
                for page_num, page in enumerate(pdf_reader.pages, 1):
                    self.logger.info(f"Processing page {page_num}...")
                    text = page.extract_text()
                    if text:
                        lines = [line.strip() for line in text.split('\n') if line.strip()]
                        for line in lines:
                            all_text.append({'Page': page_num, 'Content': line})
            
            if not all_text:
                self.logger.warning("No text could be extracted from the PDF")
                return False
            
            df = pd.DataFrame(all_text)
            df.to_excel(output_path, index=False, engine='openpyxl')
            
            self.logger.info(f"Successfully converted PDF to Excel: {output_path}")
            return True
            
        except Exception as e:
            self.logger.error(f"Error converting with PyPDF2: {str(e)}")
            return False
    
    def convert(self, pdf_path: str, output_path: str, method: str = 'tabula', single_sheet: bool = False) -> bool:
        """
        Convert PDF to Excel using the specified method.
        
        Args:
            pdf_path: Path to the input PDF file
            output_path: Path to the output Excel file
            method: Conversion method ('tabula', 'pdfplumber', or 'pypdf2')
            single_sheet: If True, combine all pages/tables into one Excel sheet
            
        Returns:
            bool: True if conversion successful, False otherwise
        """

        if not os.path.exists(pdf_path):
            self.logger.error(f"Input file does not exist: {pdf_path}")
            return False
        
        if not pdf_path.lower().endswith('.pdf'):
            self.logger.error("Input file must be a PDF")
            return False
        
        output_dir = os.path.dirname(output_path)
        if output_dir:
            os.makedirs(output_dir, exist_ok=True)
        
        if method.lower() == 'tabula':
            return self.convert_with_tabula(pdf_path, output_path, single_sheet)
        elif method.lower() == 'pdfplumber':
            return self.convert_with_pdfplumber(pdf_path, output_path, single_sheet)
        elif method.lower() == 'pypdf2':
            return self.convert_with_pypdf2(pdf_path, output_path, single_sheet)
        else:
            self.logger.error(f"Unknown method: {method}. Use 'tabula', 'pdfplumber', or 'pypdf2'")
            return False


def main():
    """Main function to handle command line execution."""
    if len(sys.argv) < 3:
        print("Usage: python pdf_to_excel_converter.py input.pdf output.xlsx [method] [--single-sheet]")
        print("Methods: tabula (default), pdfplumber, pypdf2")
        print("Options: --single-sheet (combine all pages/tables into one Excel sheet)")
        sys.exit(1)
    
    pdf_path = sys.argv[1]
    output_path = sys.argv[2]
    method = 'tabula'
    single_sheet = False
    
    for i in range(3, len(sys.argv)):
        arg = sys.argv[i].lower()
        if arg in ['tabula', 'pdfplumber', 'pypdf2']:
            method = arg
        elif arg in ['--single-sheet', '-s']:
            single_sheet = True
    
    converter = PDFToExcelConverter()
    success = converter.convert(pdf_path, output_path, method, single_sheet)
    
    if success:
        sheet_info = "in one sheet" if single_sheet else "in multiple sheets"
        print(f"✅ Successfully converted {pdf_path} to {output_path} {sheet_info}")
    else:
        print(f"❌ Failed to convert {pdf_path}")
        sys.exit(1)


if __name__ == "__main__":
    main()