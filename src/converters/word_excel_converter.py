#!/usr/bin/env python3
"""
Word to Excel Converter with High-Fidelity Layout Preservation
Supports NL form metadata and enhanced table structure preservation
"""

from pathlib import Path
from typing import Tuple, Dict, Optional, List
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
import re
import pandas as pd
from datetime import datetime
import hashlib

class WordToExcelConverter:
    """High-fidelity Word to Excel converter with NL form support"""
    
    def __init__(self, preserve_formatting: bool = True, detect_nl_forms: bool = False):
        self.preserve_formatting = preserve_formatting
        self.detect_nl_forms = detect_nl_forms
        
        # NL form patterns for detection
        self.nl_patterns = {
            "nl_standard": re.compile(r'\bNL[-\s]*(\d{1,2}(?:[A-Za-z])?)\b', re.IGNORECASE),
            "revenue_account": re.compile(r'\bREVENUE\s+ACCOUNT\b', re.IGNORECASE),
            "balance_sheet": re.compile(r'\bBALANCE\s+SHEET\b', re.IGNORECASE),
            "profit_loss": re.compile(r'\bPROFIT\s+.*LOSS\b', re.IGNORECASE),
        }
        
        # Default styles
        self.default_font = Font(name='Calibri', size=11)
        self.header_font = Font(name='Calibri', size=11, bold=True)
        self.numeric_alignment = Alignment(horizontal='right', vertical='center')
        self.text_alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        self.center_alignment = Alignment(horizontal='center', vertical='center')
        
        # Table detection settings
        self.min_table_rows = 2
        self.min_table_cols = 2
    
    def convert(self, word_path: Path, output_dir: Path, index: int, 
                is_nl_form: bool = False, nl_form_code: str = None) -> Tuple[Optional[Path], str, Dict]:
        """
        Convert Word document to Excel with high-fidelity preservation.
        
        Args:
            word_path: Path to input Word document
            output_dir: Directory for output Excel file
            index: File index for naming
            is_nl_form: Whether this is an NL form document
            nl_form_code: NL form code (e.g., "NL-1")
        
        Returns:
            Tuple of (excel_file_path, status_message, metadata)
        """
        metadata = {
            "word_path": str(word_path),
            "tables_converted": 0,
            "sheets_created": 0,
            "total_cells": 0,
            "merged_cells": 0,
            "success": False,
            "error": None,
            "nl_form_detected": False,
            "nl_form_code": nl_form_code,
            "conversion_timestamp": datetime.now().isoformat()
        }
        
        try:
            # Read Word document
            doc = Document(word_path)
            metadata["word_pages"] = len(doc.sections) if doc.sections else 1
            metadata["paragraphs_count"] = len(doc.paragraphs)
            
            # Auto-detect NL form if not specified
            if self.detect_nl_forms and not nl_form_code:
                detected_nl = self._detect_nl_form(doc)
                if detected_nl:
                    metadata["nl_form_detected"] = True
                    metadata["nl_form_code"] = detected_nl
                    nl_form_code = detected_nl
            
            # Create Excel workbook
            wb = Workbook()
            
            # Remove default sheet if it exists
            if "Sheet" in wb.sheetnames:
                default_sheet = wb["Sheet"]
                wb.remove(default_sheet)
            
            # Extract and process tables
            table_count = 0
            all_tables = doc.tables
            
            if all_tables:
                print(f"    📊 Found {len(all_tables)} table(s) in Word document")
                
                # Process each table
                for table_idx, table in enumerate(all_tables, 1):
                    table_metadata = self._process_table_to_sheet(
                        wb, table, table_idx, is_nl_form, nl_form_code
                    )
                    
                    if table_metadata["success"]:
                        table_count += 1
                        metadata["tables_converted"] += 1
                        metadata["sheets_created"] += 1
                        metadata["total_cells"] += table_metadata.get("cells_count", 0)
                        metadata["merged_cells"] += table_metadata.get("merged_cells", 0)
            
            # If no tables, extract text paragraphs
            if table_count == 0:
                self._create_text_sheet(wb, doc)
                metadata["sheets_created"] = 1
                print(f"    📝 No tables found, created text sheet")
            
            # Add metadata sheet
            metadata_sheet = self._create_metadata_sheet(
                wb, word_path, index, is_nl_form, nl_form_code, metadata
            )
            
            # Move metadata sheet to first position
            wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(metadata_sheet)))
            
            # Generate output filename
            excel_filename = self._generate_output_filename(
                word_path, index, is_nl_form, nl_form_code
            )
            excel_path = output_dir / excel_filename
            
            # Ensure unique filename
            excel_path = self._ensure_unique_filename(excel_path)
            
            # Save workbook
            wb.save(excel_path)
            
            # Update metadata
            metadata.update({
                "success": True,
                "excel_path": str(excel_path),
                "excel_size": excel_path.stat().st_size,
                "message": f"Converted {table_count} tables to {metadata['sheets_created']} sheets"
            })
            
            print(f"    ✅ {metadata['message']}")
            return excel_path, metadata["message"], metadata
            
        except Exception as e:
            metadata.update({
                "error": str(e),
                "message": f"Conversion failed: {str(e)}"
            })
            print(f"    ❌ {metadata['message']}")
            return None, metadata["message"], metadata
    
    def _detect_nl_form(self, doc: Document) -> Optional[str]:
        """Auto-detect NL form from document content"""
        # Check first few paragraphs for NL form indicators
        text_to_check = ""
        for i, para in enumerate(doc.paragraphs[:10]):
            if para.text:
                text_to_check += para.text.upper() + "\n"
        
        # Look for NL form patterns
        for pattern_name, pattern in self.nl_patterns.items():
            matches = list(pattern.finditer(text_to_check))
            if matches:
                if pattern_name == "nl_standard":
                    for match in matches:
                        form_num = match.group(1)
                        if form_num.isdigit() and 1 <= int(form_num) <= 48:
                            return f"NL-{form_num}"
                else:
                    # Map pattern to NL form
                    nl_mapping = {
                        "revenue_account": "NL-1",
                        "balance_sheet": "NL-3", 
                        "profit_loss": "NL-2"
                    }
                    if pattern_name in nl_mapping:
                        return nl_mapping[pattern_name]
        
        return None
    
    def _process_table_to_sheet(self, wb: Workbook, table, table_idx: int, 
                               is_nl_form: bool, nl_form_code: str) -> Dict:
        """Process a single Word table to Excel sheet"""
        table_metadata = {
            "success": False,
            "cells_count": 0,
            "merged_cells": 0,
            "rows": 0,
            "cols": 0
        }
        
        try:
            # Extract table dimensions
            rows = len(table.rows)
            cols = len(table.columns) if hasattr(table, 'columns') else 0
            
            if cols == 0:
                # Estimate columns by checking first row
                if rows > 0 and len(table.rows[0].cells) > 0:
                    cols = len(table.rows[0].cells)
                else:
                    return table_metadata
            
            if rows < self.min_table_rows or cols < self.min_table_cols:
                return table_metadata
            
            # Create sheet name
            sheet_name = self._generate_sheet_name(table_idx, is_nl_form, nl_form_code)
            
            # Ensure unique sheet name
            original_sheet_name = sheet_name
            counter = 1
            while sheet_name in wb.sheetnames:
                sheet_name = f"{original_sheet_name}_{counter}"
                if len(sheet_name) > 31:
                    sheet_name = original_sheet_name[:31-len(str(counter))-1] + f"_{counter}"
                counter += 1
            
            # Create worksheet
            ws = wb.create_sheet(title=sheet_name)
            
            # Extract table data with formatting
            table_data = []
            max_cols = 0
            
            for i, row in enumerate(table.rows):
                row_data = []
                for j, cell in enumerate(row.cells):
                    if j >= cols:  # Safety check
                        break
                    
                    cell_text = cell.text.strip()
                    
                    # Clean up text
                    cell_text = self._clean_cell_text(cell_text)
                    
                    row_data.append(cell_text)
                
                # Ensure row has correct number of columns
                while len(row_data) < cols:
                    row_data.append("")
                
                table_data.append(row_data)
                max_cols = max(max_cols, len(row_data))
            
            # Write data to Excel with formatting
            for i, row_data in enumerate(table_data):
                for j, cell_value in enumerate(row_data):
                    if j < max_cols:
                        cell = ws.cell(row=i+1, column=j+1, value=cell_value)
                        table_metadata["cells_count"] += 1
                        
                        # Apply formatting
                        self._apply_cell_formatting(cell, cell_value, i, j, table_data)
                        
                        # Auto-adjust column width
                        if cell_value:
                            self._adjust_column_width(ws, j, cell_value)
            
            # Detect and apply header formatting
            self._format_header_row(ws, table_data)
            
            # Apply table borders
            if self.preserve_formatting:
                self._apply_table_borders(ws, len(table_data), max_cols)
            
            # Auto-filter for header row if it looks like a data table
            if len(table_data) > 1:
                self._maybe_add_auto_filter(ws, table_data)
            
            # Freeze header row if table is large
            if len(table_data) > 10:
                ws.freeze_panes = 'A2'
            
            table_metadata.update({
                "success": True,
                "rows": len(table_data),
                "cols": max_cols
            })
            
            return table_metadata
            
        except Exception as e:
            print(f"      ⚠ Error processing table {table_idx}: {str(e)}")
            return table_metadata
    
    def _generate_sheet_name(self, table_idx: int, is_nl_form: bool, nl_form_code: str) -> str:
        """Generate appropriate sheet name"""
        if is_nl_form and nl_form_code:
            # Shorten NL form code for sheet name
            short_code = nl_form_code.replace("NL-", "NL")
            return f"{short_code}_Table{table_idx}"
        else:
            return f"Table_{table_idx:03d}"
    
    def _clean_cell_text(self, text: str) -> str:
        """Clean and normalize cell text"""
        if not text:
            return ""
        
        # Remove excessive whitespace
        text = re.sub(r'\s+', ' ', text)
        
        # Clean up common artifacts
        text = text.replace('�', '')  # Remove replacement characters
        text = text.strip()
        
        return text
    
    def _apply_cell_formatting(self, cell, cell_value: str, row_idx: int, col_idx: int, table_data: List):
        """Apply appropriate formatting to cell based on content"""
        
        # Default alignment
        cell.alignment = self.text_alignment
        
        # Check if numeric
        if self._looks_numeric(cell_value):
            cell.alignment = self.numeric_alignment
            
            # Try to preserve number format
            if '.' in cell_value:
                try:
                    cell.number_format = '#,##0.00'
                except:
                    pass
            else:
                try:
                    cell.number_format = '#,##0'
                except:
                    pass
        
        # Check if percentage
        elif '%' in cell_value and any(c.isdigit() for c in cell_value):
            cell.alignment = self.numeric_alignment
            try:
                cell.number_format = '0.00%'
            except:
                pass
        
        # Check if currency
        elif any(symbol in cell_value for symbol in ['$', '₹', '€', '£', '¥']):
            cell.alignment = self.numeric_alignment
            try:
                cell.number_format = '"₹"#,##0.00'
            except:
                pass
        
        # Header row formatting
        if row_idx == 0 and len(table_data) > 1:
            cell.font = self.header_font
            cell.alignment = self.center_alignment
            if self.preserve_formatting:
                cell.fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    
    def _looks_numeric(self, text: str) -> bool:
        """Check if text looks like a numeric value"""
        if not text:
            return False
        
        # Clean the text
        cleaned = text.strip()
        
        # Remove common formatting
        cleaned = cleaned.replace(',', '')
        cleaned = cleaned.replace(' ', '')
        
        # Check for parenthesized numbers (negative in accounting)
        if cleaned.startswith('(') and cleaned.endswith(')'):
            cleaned = cleaned[1:-1]
        
        # Remove currency symbols and percentage
        cleaned = cleaned.replace('$', '').replace('₹', '').replace('€', '').replace('£', '').replace('¥', '')
        cleaned = cleaned.replace('%', '')
        
        # Check if it's a number
        try:
            float(cleaned)
            return True
        except ValueError:
            return False
    
    def _adjust_column_width(self, ws: Worksheet, col_idx: int, cell_value: str):
        """Adjust column width based on content"""
        col_letter = get_column_letter(col_idx + 1)
        
        # Get current width
        current_width = ws.column_dimensions[col_letter].width
        
        if current_width is None:
            current_width = 8.43  # Default Excel column width
        
        # Calculate needed width
        content_length = len(str(cell_value))
        
        # Adjust based on content type
        if self._looks_numeric(cell_value):
            # Numbers need less width
            needed_width = min(15, max(10, content_length * 0.8))
        else:
            # Text needs more width
            needed_width = min(50, max(12, content_length * 1.1))
        
        # Update if needed
        if needed_width > current_width:
            ws.column_dimensions[col_letter].width = needed_width
    
    def _format_header_row(self, ws: Worksheet, table_data: List):
        """Format the header row if it looks like a header"""
        if len(table_data) < 2:
            return
        
        first_row = table_data[0]
        
        # Check if first row looks like headers (most cells have content, not too long)
        non_empty_cells = sum(1 for cell in first_row if cell and str(cell).strip())
        avg_length = sum(len(str(cell)) for cell in first_row if cell) / max(1, len(first_row))
        
        if non_empty_cells >= len(first_row) * 0.7 and avg_length < 30:
            # It's likely a header row
            for col_idx in range(len(first_row)):
                cell = ws.cell(row=1, column=col_idx + 1)
                cell.font = self.header_font
                cell.alignment = self.center_alignment
                
                if self.preserve_formatting:
                    # Add light gray background
                    cell.fill = PatternFill(
                        start_color="F2F2F2", 
                        end_color="F2F2F2", 
                        fill_type="solid"
                    )
                    
                    # Add bottom border
                    thin_border = Border(
                        bottom=Side(style='thin')
                    )
                    cell.border = thin_border
    
    def _apply_table_borders(self, ws: Worksheet, rows: int, cols: int):
        """Apply borders to table cells"""
        if rows == 0 or cols == 0:
            return
        
        # Create border style
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Apply to all cells
        for row in range(1, rows + 1):
            for col in range(1, cols + 1):
                cell = ws.cell(row=row, column=col)
                
                # Only apply if cell has content or is adjacent to content
                if cell.value or self._adjacent_to_content(ws, row, col, rows, cols):
                    cell.border = thin_border
    
    def _adjacent_to_content(self, ws: Worksheet, row: int, col: int, max_rows: int, max_cols: int) -> bool:
        """Check if cell is adjacent to content"""
        # Check neighbors
        neighbors = [
            (row-1, col), (row+1, col), (row, col-1), (row, col+1),
            (row-1, col-1), (row-1, col+1), (row+1, col-1), (row+1, col+1)
        ]
        
        for r, c in neighbors:
            if 1 <= r <= max_rows and 1 <= c <= max_cols:
                if ws.cell(row=r, column=c).value:
                    return True
        
        return False
    
    def _maybe_add_auto_filter(self, ws: Worksheet, table_data: List):
        """Add auto-filter if table looks like data"""
        if len(table_data) < 3:
            return
        
        first_row = table_data[0]
        
        # Check if first row looks like headers
        header_like = sum(1 for cell in first_row if cell and str(cell).strip()) >= len(first_row) * 0.5
        
        if header_like:
            # Add auto-filter
            max_col = get_column_letter(len(first_row))
            ws.auto_filter.ref = f"A1:{max_col}{len(table_data)}"
    
    def _create_text_sheet(self, wb: Workbook, doc: Document):
        """Create sheet from text paragraphs (when no tables found)"""
        ws = wb.create_sheet(title="Document_Text")
        
        # Extract and write paragraphs
        text_lines = []
        for para in doc.paragraphs:
            text = para.text.strip()
            if text:
                text_lines.append(text)
        
        # Write to Excel
        for i, line in enumerate(text_lines, 1):
            cell = ws.cell(row=i, column=1, value=line)
            cell.alignment = Alignment(wrap_text=True)
        
        # Adjust column width
        if text_lines:
            max_length = max(len(line) for line in text_lines)
            ws.column_dimensions['A'].width = min(100, max(20, max_length * 1.1))
    
    def _create_metadata_sheet(self, wb: Workbook, word_path: Path, index: int,
                              is_nl_form: bool, nl_form_code: str, metadata: Dict) -> Worksheet:
        """Create metadata sheet with document information"""
        ws = wb.create_sheet(title="_METADATA")
        
        # Basic metadata
        metadata_rows = [
            ["DOCUMENT METADATA", ""],
            ["", ""],
            ["Source Information", ""],
            ["Source File", word_path.name],
            ["File Index", index],
            ["Original Path", str(word_path)],
            ["File Size", f"{word_path.stat().st_size:,} bytes"],
            ["", ""],
            ["Conversion Information", ""],
            ["Conversion Date", datetime.now().strftime("%Y-%m-%d")],
            ["Conversion Time", datetime.now().strftime("%H:%M:%S")],
            ["Conversion Mode", "High-Fidelity"],
            ["Tables Converted", metadata.get("tables_converted", 0)],
            ["Sheets Created", metadata.get("sheets_created", 0)],
            ["Total Cells", metadata.get("total_cells", 0)],
            ["", ""],
            ["Processing Statistics", ""],
            ["Word Paragraphs", metadata.get("paragraphs_count", 0)],
            ["Word Pages", metadata.get("word_pages", 0)],
            ["Merged Cells", metadata.get("merged_cells", 0)],
        ]
        
        # Add NL form info if applicable
        if is_nl_form and nl_form_code:
            metadata_rows.append(["", ""])
            metadata_rows.append(["NL Form Information", ""])
            metadata_rows.append(["NL Form Code", nl_form_code])
            metadata_rows.append(["Form Type", "Non-Life Insurance Form"])
            
            # Extract numeric part for sorting
            nl_num_match = re.search(r'(\d+)', nl_form_code)
            if nl_num_match:
                metadata_rows.append(["Form Number", int(nl_num_match.group(1))])
        
        # Add file hash for verification
        file_hash = self._calculate_file_hash(word_path)
        metadata_rows.append(["", ""])
        metadata_rows.append(["File Integrity", ""])
        metadata_rows.append(["MD5 Hash", file_hash])
        
        # Write metadata
        for i, row_data in enumerate(metadata_rows, 1):
            for j, value in enumerate(row_data, 1):
                cell = ws.cell(row=i, column=j, value=value)
                
                # Format headers
                if j == 1 and isinstance(value, str) and value.endswith("INFORMATION"):
                    cell.font = Font(bold=True, size=12)
                elif j == 1 and value:
                    cell.font = Font(bold=True)
        
        # Format columns
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 40
        
        return ws
    
    def _calculate_file_hash(self, file_path: Path) -> str:
        """Calculate MD5 hash of file"""
        hash_md5 = hashlib.md5()
        with open(file_path, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    
    def _generate_output_filename(self, word_path: Path, index: int, 
                                 is_nl_form: bool, nl_form_code: str) -> str:
        """Generate output Excel filename"""
        base_name = word_path.stem
        
        if is_nl_form and nl_form_code:
            # Use NL form code in filename
            short_code = nl_form_code.replace("NL-", "NL")
            return f"{index:03d}_{short_code}_{base_name}.xlsx"
        else:
            return f"{index:03d}_{base_name}.xlsx"
    
    def _ensure_unique_filename(self, file_path: Path) -> Path:
        """Ensure filename is unique by appending version if needed"""
        if not file_path.exists():
            return file_path
        
        counter = 1
        while file_path.exists():
            new_name = f"{file_path.stem}_v{counter}{file_path.suffix}"
            file_path = file_path.parent / new_name
            counter += 1
        
        return file_path


def word_to_excel_high_fidelity(word_path: Path, output_dir: Path, index: int, 
                               is_nl_form: bool = False, nl_form_code: str = None) -> Tuple[Optional[Path], str, Dict]:
    """
    Main function for Word to Excel conversion.
    
    Args:
        word_path: Path to input Word document
        output_dir: Directory for output Excel file
        index: File index for naming
        is_nl_form: Whether this is an NL form document
        nl_form_code: NL form code (e.g., "NL-1")
    
    Returns:
        Tuple of (excel_file_path, status_message, metadata)
    """
    converter = WordToExcelConverter(
        preserve_formatting=True,
        detect_nl_forms=(is_nl_form or nl_form_code is not None)
    )
    
    return converter.convert(word_path, output_dir, index, is_nl_form, nl_form_code)