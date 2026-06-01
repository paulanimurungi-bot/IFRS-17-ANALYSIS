#!/usr/bin/env python3
"""
IFRS 17 Financial Report Analysis Script
Extracts data from PDF financial reports, validates against criteria, 
and generates an Excel workbook with results.
"""

import os
import sys
import logging
from pathlib import Path
from typing import List, Dict, Any
import pandas as pd
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from tqdm import tqdm

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('logs/analysis.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class PDFFinancialExtractor:
    """Extract financial data from PDF reports."""
    
    def __init__(self, pdf_path: str):
        self.pdf_path = pdf_path
        self.data = {}
    
    def extract_data(self) -> Dict[str, Any]:
        """
        Extract financial data from PDF.
        
        TODO: Customize based on your PDF structure:
        - Identify key tables and sections
        - Define field names and extraction logic
        - Handle varied PDF formats if needed
        """
        try:
            with pdfplumber.open(self.pdf_path) as pdf:
                logger.info(f"Processing: {self.pdf_path}")
                
                # Example: Extract text from first page
                first_page = pdf.pages[0]
                text = first_page.extract_text()
                
                # Example: Extract tables
                tables = first_page.extract_tables()
                
                self.data = {
                    'filename': Path(self.pdf_path).name,
                    'pages': len(pdf.pages),
                    'text_sample': text[:100] if text else None,
                    'tables_found': len(tables) if tables else 0,
                }
                
                return self.data
                
        except Exception as e:
            logger.error(f"Error extracting from {self.pdf_path}: {str(e)}")
            return {}


class FinancialValidator:
    """Validate extracted data against IFRS 17 criteria."""
    
    @staticmethod
    def validate(data: Dict[str, Any]) -> Dict[str, Any]:
        """
        Validate financial data against criteria.
        
        TODO: Define your validation criteria:
        - Required fields
        - Value ranges
        - Date formats
        - Calculations
        """
        validation_result = {
            'filename': data.get('filename'),
            'status': 'PASS',
            'errors': [],
            'warnings': []
        }
        
        # Example validations
        if not data.get('filename'):
            validation_result['status'] = 'FAIL'
            validation_result['errors'].append('Missing filename')
        
        return validation_result


class ExcelWorkbookGenerator:
    """Generate Excel workbook with analysis results."""
    
    def __init__(self, output_path: str = 'output/IFRS17_Analysis_Results.xlsx'):
        self.output_path = output_path
        self.wb = Workbook()
        self.setup_styles()
    
    def setup_styles(self):
        """Setup Excel cell styles."""
        self.header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        self.header_font = Font(bold=True, color="FFFFFF")
        self.pass_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
        self.fail_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    
    def add_results(self, results: List[Dict[str, Any]]):
        """Add validation results to workbook."""
        ws = self.wb.active
        ws.title = "Analysis Results"
        
        # Add headers
        headers = ['Filename', 'Status', 'Errors', 'Warnings']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Add data
        for row_idx, result in enumerate(results, 2):
            ws.cell(row=row_idx, column=1, value=result.get('filename'))
            
            status_cell = ws.cell(row=row_idx, column=2, value=result.get('status'))
            status_cell.fill = self.pass_fill if result.get('status') == 'PASS' else self.fail_fill
            status_cell.font = Font(bold=True, color="FFFFFF")
            
            ws.cell(row=row_idx, column=3, value='; '.join(result.get('errors', [])))
            ws.cell(row=row_idx, column=4, value='; '.join(result.get('warnings', [])))
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
    
    def save(self):
        """Save workbook to file."""
        Path(self.output_path).parent.mkdir(parents=True, exist_ok=True)
        self.wb.save(self.output_path)
        logger.info(f"Excel workbook saved: {self.output_path}")


def main():
    """Main analysis pipeline."""
    
    # Create necessary directories
    Path('logs').mkdir(exist_ok=True)
    Path('output').mkdir(exist_ok=True)
    
    logger.info("Starting IFRS 17 Financial Report Analysis")
    
    # Find all PDFs in datasets folder
    dataset_dir = Path('datasets')
    if not dataset_dir.exists():
        logger.error(f"Datasets directory not found: {dataset_dir}")
        sys.exit(1)
    
    pdf_files = list(dataset_dir.glob('*.pdf'))
    
    if not pdf_files:
        logger.warning(f"No PDF files found in {dataset_dir}")
        return
    
    logger.info(f"Found {len(pdf_files)} PDF files to process")
    
    # Process PDFs
    results = []
    for pdf_path in tqdm(pdf_files, desc="Processing PDFs"):
        try:
            # Extract data
            extractor = PDFFinancialExtractor(str(pdf_path))
            extracted_data = extractor.extract_data()
            
            # Validate data
            validation_result = FinancialValidator.validate(extracted_data)
            results.append(validation_result)
            
        except Exception as e:
            logger.error(f"Failed to process {pdf_path.name}: {str(e)}")
            results.append({
                'filename': pdf_path.name,
                'status': 'ERROR',
                'errors': [str(e)],
                'warnings': []
            })
    
    # Generate Excel workbook
    if results:
        generator = ExcelWorkbookGenerator()
        generator.add_results(results)
        generator.save()
        logger.info(f"Analysis complete. {len(results)} files processed.")
    else:
        logger.warning("No results to generate.")


if __name__ == '__main__':
    main()
