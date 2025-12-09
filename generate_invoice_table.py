#!/usr/bin/env python3
"""
Generate Invoice Table from PDFs using OCR
Creates/updates Excel table with invoice data and file links
"""

import os
from pathlib import Path
from typing import List, Set
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from invoice_ocr import InvoiceOCR, InvoiceData


# Configuration
INVOICES_DIR = Path(__file__).parent / "invoices"
OUTPUT_FILE = Path(__file__).parent / "invoice_table.xlsx"
PROCESSED_TRACKING_SHEET = "Processed"  # Hidden sheet to track processed files


class InvoiceTableGenerator:
    """Generate and update Excel table with invoice data"""
    
    def __init__(self, invoices_dir: Path = INVOICES_DIR, output_file: Path = OUTPUT_FILE):
        self.invoices_dir = invoices_dir
        self.output_file = output_file
        self.ocr = InvoiceOCR()
        
    def get_processed_files(self, wb: Workbook) -> Set[str]:
        """Get set of already processed filenames from tracking sheet"""
        if PROCESSED_TRACKING_SHEET in wb.sheetnames:
            sheet = wb[PROCESSED_TRACKING_SHEET]
            processed = set()
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if row[0]:  # filename in first column
                    processed.add(row[0])
            return processed
        return set()
    
    def update_processed_files(self, wb: Workbook, filenames: List[str]):
        """Update tracking sheet with newly processed files"""
        if PROCESSED_TRACKING_SHEET not in wb.sheetnames:
            sheet = wb.create_sheet(PROCESSED_TRACKING_SHEET)
            sheet.append(["Filename", "Processed Date"])
            # Hide the tracking sheet
            sheet.sheet_state = 'hidden'
        else:
            sheet = wb[PROCESSED_TRACKING_SHEET]
        
        # Add new filenames
        for filename in filenames:
            sheet.append([filename, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    
    def get_existing_invoice_numbers(self, wb: Workbook) -> Set[str]:
        """Get set of existing invoice numbers from the table to prevent duplicates"""
        invoice_numbers = set()
        if 'Invoices' in wb.sheetnames:
            ws = wb['Invoices']
            # Read invoice numbers from column A (skip header row 1)
            for row in range(2, ws.max_row + 1):
                invoice_num = ws.cell(row=row, column=1).value
                if invoice_num and invoice_num != "N/A":
                    invoice_numbers.add(str(invoice_num))
        return invoice_numbers
    
    def create_new_workbook(self) -> Workbook:
        """Create new workbook with headers"""
        wb = Workbook()
        ws = wb.active
        ws.title = "Invoices"
        
        # Headers - invoice number as first column
        headers = ["发票号码", "开票日期", "金额", "商品名称", "文件链接"]
        ws.append(headers)
        
        # Style headers
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Set column widths
        ws.column_dimensions['A'].width = 20  # Invoice Number
        ws.column_dimensions['B'].width = 15  # Date
        ws.column_dimensions['C'].width = 15  # Amount
        ws.column_dimensions['D'].width = 40  # Product
        ws.column_dimensions['E'].width = 50  # File Link
        
        return wb
    
    def parse_amount(self, amount_str: str) -> float:
        """Parse amount string to float (e.g., '¥1,234.56' or '1234.56' -> 1234.56)"""
        try:
            # Remove currency symbols and commas
            cleaned = amount_str.replace('¥', '').replace('$', '').replace(',', '').strip()
            return float(cleaned)
        except (ValueError, AttributeError):
            return 0.0
    
    def add_invoice_row(self, ws, invoice: InvoiceData, row_num: int):
        """Add invoice data as a row with hyperlink"""
        # Add invoice number (first column)
        ws.cell(row=row_num, column=1, value=invoice.invoice_number)
        
        # Add date
        ws.cell(row=row_num, column=2, value=invoice.date)
        
        # Add amount as numeric value (no currency symbol)
        amount_value = self.parse_amount(invoice.amount)
        amount_cell = ws.cell(row=row_num, column=3, value=amount_value)
        amount_cell.number_format = '#,##0.00'  # Format with thousand separators
        
        # Add product
        ws.cell(row=row_num, column=4, value=invoice.product)
        
        # Add hyperlink to file
        file_path = (self.invoices_dir / invoice.filename).absolute()
        file_uri = file_path.as_uri()
        
        cell = ws.cell(row=row_num, column=5, value=invoice.filename)
        cell.hyperlink = file_uri
        cell.font = Font(color="0563C1", underline="single")
        cell.alignment = Alignment(horizontal="left")
        
        # Add note if extraction failed
        if not invoice.success:
            for col in range(1, 5):
                ws.cell(row=row_num, column=col).fill = PatternFill(
                    start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"
                )
    
    def process_invoices(self, pdf_files: List[Path]) -> List[InvoiceData]:
        """Process multiple invoices with progress tracking"""
        results = []
        total = len(pdf_files)
        
        print(f"\nProcessing {total} invoice(s)...")
        print("="*60)
        
        for idx, pdf_file in enumerate(pdf_files, 1):
            print(f"[{idx}/{total}] {pdf_file.name}")
            result = self.ocr.process_invoice(pdf_file)
            
            if result.success:
                print(f"  ✓ Invoice#: {result.invoice_number} | Date: {result.date} | Amount: {result.amount}")
            else:
                print(f"  ✗ Failed: {result.error}")
            
            results.append(result)
        
        print("="*60)
        return results
    
    def add_summary_row(self, ws):
        """Add summary row with Excel formulas for count and sum"""
        # Find the last data row (skip header at row 1)
        last_row = ws.max_row
        
        # Calculate total count (excluding header)
        total_count = last_row - 1
        
        # Add summary row (2 rows below last data for spacing)
        summary_row = last_row + 2
        
        # Style for summary row
        summary_fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
        summary_font = Font(bold=True, size=11)
        
        # Add summary label (column A)
        label_cell = ws.cell(row=summary_row, column=1, value="汇总")
        label_cell.fill = summary_fill
        label_cell.font = summary_font
        label_cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Empty cell for date column (column B)
        ws.cell(row=summary_row, column=2).fill = summary_fill
        
        # Add SUM formula for amount (column C)
        amount_cell = ws.cell(row=summary_row, column=3)
        amount_cell.value = f"=SUM(C2:C{last_row})"  # Sum all amounts from row 2 to last data row
        amount_cell.fill = summary_fill
        amount_cell.font = summary_font
        amount_cell.number_format = '#,##0.00'  # Format with thousand separators
        amount_cell.alignment = Alignment(horizontal="right", vertical="center")
        
        # Add count in product column (column D)
        count_cell = ws.cell(row=summary_row, column=4, value=f"共 {total_count} 张发票")
        count_cell.fill = summary_fill
        count_cell.font = summary_font
        count_cell.alignment = Alignment(horizontal="left", vertical="center")
        
        # Empty cell for file link column (column E)
        ws.cell(row=summary_row, column=5).fill = summary_fill
    
    def generate_table(self, force_reprocess: bool = False):
        """Generate or update invoice table"""
        # Get all PDF files
        all_pdfs = sorted(self.invoices_dir.glob("*.pdf"))
        
        if not all_pdfs:
            print(f"No PDF files found in {self.invoices_dir}")
            return
        
        print(f"Found {len(all_pdfs)} PDF file(s) in {self.invoices_dir}")
        
        # Load or create workbook
        if self.output_file.exists() and not force_reprocess:
            print(f"Loading existing table: {self.output_file}")
            wb = load_workbook(self.output_file)
            ws = wb.active
            
            # Get already processed files
            processed = self.get_processed_files(wb)
            print(f"Already processed: {len(processed)} file(s)")
            
            # Filter to only new files
            new_pdfs = [pdf for pdf in all_pdfs if pdf.name not in processed]
            
            if not new_pdfs:
                print("✓ No new invoices to process!")
                return
            
            print(f"New invoices to process: {len(new_pdfs)}")
            pdfs_to_process = new_pdfs
            start_row = ws.max_row + 1
            
        else:
            print("Creating new table...")
            wb = self.create_new_workbook()
            ws = wb.active
            pdfs_to_process = all_pdfs
            start_row = 2
        
        # Process invoices
        results = self.process_invoices(pdfs_to_process)
        
        # Get existing invoice numbers to prevent duplicates
        existing_invoice_numbers = self.get_existing_invoice_numbers(wb)
        
        # Filter out duplicates based on invoice number
        unique_results = []
        duplicate_count = 0
        for result in results:
            if result.invoice_number == "N/A" or result.invoice_number not in existing_invoice_numbers:
                unique_results.append(result)
                # Add to set to prevent duplicates within this batch
                if result.invoice_number != "N/A":
                    existing_invoice_numbers.add(result.invoice_number)
            else:
                duplicate_count += 1
                print(f"  ⚠️  Skipping duplicate invoice: {result.invoice_number} ({result.filename})")
        
        if duplicate_count > 0:
            print(f"\n⚠️  Skipped {duplicate_count} duplicate invoice(s)")
        
        # Add unique invoices to table
        for idx, result in enumerate(unique_results):
            self.add_invoice_row(ws, result, start_row + idx)
        
        # Update tracking (track all processed files, even duplicates)
        self.update_processed_files(wb, [r.filename for r in results])
        
        # Add summary row with totals
        self.add_summary_row(ws)
        
        # Save workbook
        wb.save(self.output_file)
        
        # Print summary
        successful = sum(1 for r in results if r.success)
        failed = len(results) - successful
        
        print(f"\n{'='*60}")
        print(f"Table Generation Summary:")
        print(f"  Total processed: {len(results)}")
        print(f"  Successful: {successful}")
        print(f"  Failed: {failed}")
        print(f"  Output file: {self.output_file.absolute()}")
        print(f"{'='*60}")
        
        if failed > 0:
            print(f"\n⚠️  {failed} invoice(s) failed to process (marked in red)")
            print("   You may need to manually review these files")


def main():
    """Main entry point"""
    import sys
    
    # Check for force reprocess flag
    force = "--force" in sys.argv or "-f" in sys.argv
    
    if force:
        print("⚠️  Force reprocess mode: will reprocess ALL invoices")
    
    # Test connection first
    print("Testing LM Studio connection...")
    ocr = InvoiceOCR()
    if not ocr.test_connection():
        print("\n❌ Cannot connect to LM Studio!")
        print("Please ensure:")
        print("  1. LM Studio is running")
        print("  2. The model is loaded (qwen3-vl-8b)")
        print("  3. The API server is started")
        sys.exit(1)
    
    print()
    
    # Generate table
    generator = InvoiceTableGenerator()
    generator.generate_table(force_reprocess=force)


if __name__ == "__main__":
    main()
