#!/usr/bin/env python3
"""
Universal Document Extractor CLI
Generates Excel tables from documents based on YAML configuration
"""

import sys
import os
import argparse
from pathlib import Path
from datetime import datetime
from typing import List, Set, Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from copy import copy

from config_manager import ConfigManager, Config
from doc_extractor_core import DocExtractorCore

class DocTableGenerator:
    """Generates Excel table based on Config"""
    
    def __init__(self, config: Config):
        self.config = config
        self.extractor = DocExtractorCore(config)
        self.processed_sheet_name = "Processed_Tracking"

    def get_processed_files(self, wb: Workbook) -> Set[str]:
        if self.processed_sheet_name in wb.sheetnames:
            sheet = wb[self.processed_sheet_name]
            processed = set()
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if row[0]:
                    processed.add(row[0])
            return processed
        return set()

    def update_processed_files(self, wb: Workbook, filenames: List[str]):
        if self.processed_sheet_name not in wb.sheetnames:
            sheet = wb.create_sheet(self.processed_sheet_name)
            sheet.append(["Filename", "Processed Date"])
            sheet.sheet_state = 'hidden'
        else:
            sheet = wb[self.processed_sheet_name]
            
        for filename in filenames:
            sheet.append([filename, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])

    def get_existing_primary_keys(self, wb: Workbook) -> Set[str]:
        """Get set of existing primary keys to prevent duplicates"""
        pks = set()
        if self.config.sheet_name in wb.sheetnames:
            ws = wb[self.config.sheet_name]
            
            # Find primary key column index
            pk_col_idx = -1
            for i, field in enumerate(self.config.fields, 1):
                if field.primary_key:
                    pk_col_idx = i
                    break
            
            if pk_col_idx != -1:
                # Read from column (skip header)
                for row in range(2, ws.max_row + 1):
                    val = ws.cell(row=row, column=pk_col_idx).value
                    if val and val != "N/A":
                        pks.add(str(val))
        return pks

    def create_workbook(self) -> Workbook:
        wb = Workbook()
        ws = wb.active
        ws.title = self.config.sheet_name
        
        # Headers
        headers = [f.column_header for f in self.config.fields]
        # Add extra columns
        for extra in self.config.extra_columns:
            headers.append(extra['header'])
            
        ws.append(headers)
        
        # Style headers
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            
        # Set widths variables
        for i, field in enumerate(self.config.fields, 1):
            ws.column_dimensions[get_column_letter(i)].width = field.width
            
        current_col = len(self.config.fields) + 1
        for extra in self.config.extra_columns:
            ws.column_dimensions[get_column_letter(current_col)].width = extra.get('width', 20)
            current_col += 1
            
        return wb

    def parse_value(self, value: Any, field_type: str) -> Any:
        if field_type == 'currency':
            try:
                # Remove common currency symbols
                cleaned = str(value).replace('¥', '').replace('$', '').replace(',', '').strip()
                return float(cleaned)
            except:
                return 0.0
        return value

    def add_row(self, ws, data: dict, row_num: int):
        # Add main fields
        for i, field in enumerate(self.config.fields, 1):
             val = data.get(field.name, "N/A")
             parsed_val = self.parse_value(val, field.type)
             cell = ws.cell(row=row_num, column=i, value=parsed_val)
             
             if field.type == 'currency':
                 cell.number_format = '#,##0.00'
        
        # Add extra columns
        current_col = len(self.config.fields) + 1
        for extra in self.config.extra_columns:
            if extra['type'] == 'file_link':
                filename = data.get('filename', '')
                # Calculate relative path from output file to source file
                # output file is at config.output_file (e.g. output/table.xlsx)
                # source file is at config.source_dir / filename (e.g. output/invoices/file.pdf)
                
                try:
                    # Resolve to absolute first to be safe
                    abs_output_dir = self.config.output_file.parent.absolute()
                    abs_file_path = (self.config.source_dir / filename).absolute()
                    
                    # Compute relative path
                    rel_path = os.path.relpath(abs_file_path, abs_output_dir)
                    
                    cell = ws.cell(row=row_num, column=current_col, value=filename)
                    cell.hyperlink = rel_path
                    cell.font = Font(color="0563C1", underline="single")
                except ValueError:
                    # Fallback if paths are on different drives
                    print(f"Warning: Could not create relative path for {filename}")
                    cell = ws.cell(row=row_num, column=current_col, value=filename)
            
            current_col += 1

    def add_summary_row(self, ws):
        last_row = ws.max_row
        summary_row = last_row + 2
        
        summary_fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
        summary_font = Font(bold=True)
        
        # Add "Total" label in first column
        label_cell = ws.cell(row=summary_row, column=1, value="TOTAL")
        label_cell.fill = summary_fill
        label_cell.font = summary_font
        label_cell.alignment = Alignment(horizontal="center")
        
        # Loop through columns to check if they need sum
        total_cols = len(self.config.fields) + len(self.config.extra_columns)
        
        for i in range(1, total_cols + 1):
            cell = ws.cell(row=summary_row, column=i)
            cell.fill = summary_fill
            cell.font = summary_font
            
            # Check if this column maps to a summable field
            if i <= len(self.config.fields):
                field = self.config.fields[i-1]
                if field.sum_in_footer:
                    col_letter = get_column_letter(i)
                    cell.value = f"=SUM({col_letter}2:{col_letter}{last_row})"
                    cell.number_format = '#,##0.00'
                    cell.alignment = Alignment(horizontal="right")

    def sort_workbook(self, ws):
        """Sorts the workbook based on config"""
        if not self.config.sort_by:
            return

        # Find sort column index
        sort_col_idx = -1
        for i, field in enumerate(self.config.fields, 1):
            if field.name == self.config.sort_by:
                sort_col_idx = i
                break
        
        if sort_col_idx == -1:
            print(f"Warning: Sort field '{self.config.sort_by}' not found in fields.")
            return

        print(f"Sorting by {self.config.sort_by} ({self.config.sort_order})...")

        # Read all data rows (skipping header)
        rows = []
        for row in ws.iter_rows(min_row=2, max_col=ws.max_column):
            # Store cell data to preserve properties
            row_data = []
            for cell in row:
                row_data.append({
                    'value': cell.value,
                    'hyperlink': cell.hyperlink,
                    'number_format': cell.number_format,
                    'font': copy(cell.font),
                    'alignment': copy(cell.alignment),
                    'fill': copy(cell.fill)
                })
            rows.append(row_data)

        # Sort rows
        reverse = self.config.sort_order.lower() == 'desc'
        
        def get_sort_key(row):
            val = row[sort_col_idx-1]['value']
            # handle None/N/A
            if val is None or val == "N/A":
                return ""
            return val

        rows.sort(key=get_sort_key, reverse=reverse)

        # Write back
        for r_idx, row_data in enumerate(rows, 2):
            for c_idx, cell_data in enumerate(row_data, 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.value = cell_data['value']
                if cell_data['hyperlink']:
                    cell.hyperlink = cell_data['hyperlink']
                cell.number_format = cell_data['number_format']
                # Restore key styles
                # Note: openpyxl objects are mutable, copying them directly often works if they aren't tied to the sheet strictly
                # But safer to just set attributes if we modify content
                # For this simple tool, preserving hyperlink and basic format is key. 
                # Font/Fill might be lost if we don't re-apply, but we are overwriting the same cells.
                # Actually, simply overwriting value/hyperlink/format is usually enough if we didn't delete the cells.
                # However, if we swap rows, the style stays in the CELL location unless we move it.
                # Use styling from the source data
                cell.font = cell_data['font']
                cell.alignment = cell_data['alignment']
                cell.fill = cell_data['fill']

    def run(self, force: bool = False, limit: int = None):
        if not self.config.source_dir.exists():
            print(f"Source directory not found: {self.config.source_dir}")
            return

        all_files = sorted([
            f for f in self.config.source_dir.iterdir() 
            if f.suffix.lower() in ['.pdf', '.jpg', '.png', '.jpeg']
        ])
        
        if not all_files:
            print(f"No files found in {self.config.source_dir}")
            return

        print(f"Found {len(all_files)} files in {self.config.source_dir}")

        if self.config.output_file.exists() and not force:
            print(f"Loading existing table: {self.config.output_file}")
            wb = load_workbook(self.config.output_file)
            ws = wb[self.config.sheet_name]
            processed = self.get_processed_files(wb)
            
            new_files = [f for f in all_files if f.name not in processed]
            if not new_files:
                print("All files already processed.")
                return
            
            files_to_process = new_files
            start_row = ws.max_row + 1
            if ws.cell(row=ws.max_row, column=1).value == "TOTAL":
                # If existing table has summary row, overwrite it
                start_row = ws.max_row - 1 # Simple heuristic, assume summary is last + space
                # Better: find actual last data row.
                # For simplicity in this generic tool, we might just append and tell user to fix
                # or find the "TOTAL" row and overwrite.
                for r in range(ws.max_row, 1, -1):
                    if ws.cell(row=r, column=1).value == "TOTAL":
                        start_row = r - 1 # Overwrite empty row before total
                        # actually we want to delete these rows
                        ws.delete_rows(r, 2) # delete total and empty row
                        start_row = r - 1
                        break
        else:
            print("Creating new table...")
            wb = self.create_workbook()
            ws = wb.active
            files_to_process = all_files
            start_row = 2

        if limit:
             files_to_process = files_to_process[:limit]
             print(f"Limiting to first {limit} files.")

        print(f"Processing {len(files_to_process)} files...")
        
        existing_pks = self.get_existing_primary_keys(wb)
        processed_files = []
        
        for idx, file_path in enumerate(files_to_process, 1):
             print(f"[{idx}/{len(files_to_process)}] {file_path.name}")
             result = self.extractor.process_document(file_path)
             
             if result['success']:
                 # Check Primary Key Deduplication
                 pk_val = None
                 duplicate = False
                 for field in self.config.fields:
                     if field.primary_key:
                         pk_val = str(result.get(field.name, ''))
                         if pk_val in existing_pks:
                             duplicate = True
                             print(f"  Duplicate PK found: {pk_val}, skipping.")
                         break
                 
                 if not duplicate:
                     self.add_row(ws, result, start_row)
                     start_row += 1
                     if pk_val: 
                         existing_pks.add(pk_val)
                     processed_files.append(result['filename'])
                     print("  ✓ Success")
                 else:
                     # Even if duplicate data, mark file as processed so we don't scan again?
                     # Ideally yes.
                     processed_files.append(result['filename'])
             else:
                 print(f"  ✗ Failed: {result.get('error')}")

        if processed_files:
            self.update_processed_files(wb, processed_files)
            
            # Sort before summary
            self.sort_workbook(ws)
            
            self.add_summary_row(ws)
            # Ensure output directory exists
            if not self.config.output_file.parent.exists():
                self.config.output_file.parent.mkdir(parents=True, exist_ok=True)
                
            wb.save(self.config.output_file)
            print(f"Saved to {self.config.output_file}")


def main():
    parser = argparse.ArgumentParser(description="Universal Document Extractor")
    parser.add_argument("--config", required=True, help="Configuration file (e.g., invoices.yaml)")
    parser.add_argument("--force", action="store_true", help="Force reprocess all files")
    parser.add_argument("--limit", type=int, help="Limit number of files to process")
    args = parser.parse_args()

    try:
        config = ConfigManager.load_config(args.config)
        generator = DocTableGenerator(config)
        generator.run(force=args.force, limit=args.limit)
    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
