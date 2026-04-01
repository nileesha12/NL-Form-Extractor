#!/usr/bin/env python3
"""
Word to Excel Converter with High-Fidelity Layout Preservation
Supports NL form metadata and robust filename generation
"""

import hashlib
import re
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet


class WordToExcelConverter:
    """High-fidelity Word to Excel converter with NL form support"""

    def __init__(self, preserve_formatting: bool = True, detect_nl_forms: bool = False):
        self.preserve_formatting = preserve_formatting
        self.detect_nl_forms = detect_nl_forms

        # NL form patterns for detection
        self.nl_patterns = {
            "nl_standard": re.compile(
                r"\bNL[-\s]*(\d{1,2}(?:[A-Za-z])?)\b", re.IGNORECASE
            ),
            "revenue_account": re.compile(r"\bREVENUE\s+ACCOUNT\b", re.IGNORECASE),
            "balance_sheet": re.compile(r"\bBALANCE\s+SHEET\b", re.IGNORECASE),
            "profit_loss": re.compile(r"\bPROFIT\s+.*LOSS\b", re.IGNORECASE),
        }

        # Default styles
        self.default_font = Font(name="Calibri", size=11)
        self.header_font = Font(name="Calibri", size=11, bold=True)
        self.numeric_alignment = Alignment(horizontal="right", vertical="center")
        self.text_alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=True
        )
        self.center_alignment = Alignment(horizontal="center", vertical="center")

        # Table detection settings
        self.min_table_rows = 2
        self.min_table_cols = 2

    def convert(
        self,
        word_path: Path,
        output_dir: Path,
        index: str,
        is_nl_form: bool = False,
        nl_form_code: str = None,
    ) -> Tuple[Optional[Path], str, Dict]:
        """Convert Word document to Excel with high-fidelity preservation."""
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
            "conversion_timestamp": datetime.now().isoformat(),
        }

        try:
            doc = Document(word_path)
            metadata["word_pages"] = len(doc.sections) if doc.sections else 1
            metadata["paragraphs_count"] = len(doc.paragraphs)

            if self.detect_nl_forms and not nl_form_code:
                detected_nl = self._detect_nl_form(doc)
                if detected_nl:
                    metadata["nl_form_detected"] = True
                    metadata["nl_form_code"] = detected_nl
                    nl_form_code = detected_nl

            wb = Workbook()
            if "Sheet" in wb.sheetnames:
                wb.remove(wb["Sheet"])

            all_tables = doc.tables
            table_count = 0

            if all_tables:
                print(f"    📊 Found {len(all_tables)} table(s) in Word document")
                for table_idx, table in enumerate(all_tables, 1):
                    table_metadata = self._process_table_to_sheet(
                        wb, table, table_idx, is_nl_form, nl_form_code
                    )
                    if table_metadata["success"]:
                        table_count += 1
                        metadata["tables_converted"] += 1
                        metadata["sheets_created"] += 1
                        metadata["total_cells"] += table_metadata.get("cells_count", 0)

            if table_count == 0:
                self._create_text_sheet(wb, doc)
                metadata["sheets_created"] = 1

            # Metadata sheet creation
            metadata_sheet = self._create_metadata_sheet(
                wb, word_path, index, is_nl_form, nl_form_code, metadata
            )
            wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(metadata_sheet)))

            # Generate output filename
            excel_filename = self._generate_output_filename(
                word_path, index, is_nl_form, nl_form_code
            )
            excel_path = output_dir / excel_filename
            excel_path = self._ensure_unique_filename(excel_path)

            wb.save(excel_path)
            metadata.update(
                {
                    "success": True,
                    "excel_path": str(excel_path),
                    "message": f"Converted {table_count} tables",
                }
            )
            return excel_path, metadata["message"], metadata

        except Exception as e:
            metadata.update(
                {"error": str(e), "message": f"Conversion failed: {str(e)}"}
            )
            return None, metadata["message"], metadata

    # --- HELPER METHODS ---

    def _generate_output_filename(self, word_path, index, is_nl_form, nl_form_code):
        """Generate filename - for NL forms just use the form code"""
        prefix = str(index)

        if is_nl_form and nl_form_code:
            # For NL forms, just use the form code (e.g., NL-4)
            clean_name = nl_form_code
        else:
            clean_name = word_path.stem

        # Build filename
        filename = f"{prefix}_{clean_name}.xlsx"
        # Remove illegal characters
        filename = re.sub(r'[\\/*?:"<>|]', "_", filename)
        filename = re.sub(r'__+', '_', filename)
        return filename

    def _ensure_unique_filename(self, file_path: Path) -> Path:
        """Ensure filename is unique by appending version if needed."""
        if not file_path.exists():
            return file_path
        counter = 1
        base_path = file_path
        while file_path.exists():
            file_path = (
                base_path.parent / f"{base_path.stem}_v{counter}{base_path.suffix}"
            )
            counter += 1
        return file_path

    def _detect_nl_form(self, doc: Document) -> Optional[str]:
        """Detect NL form from document content."""
        text_to_check = "\n".join([p.text.upper() for p in doc.paragraphs[:10]])
        for pattern_name, pattern in self.nl_patterns.items():
            matches = list(pattern.finditer(text_to_check))
            if matches:
                if pattern_name == "nl_standard":
                    return f"NL-{matches[0].group(1)}"
                nl_mapping = {
                    "revenue_account": "NL-1",
                    "balance_sheet": "NL-3",
                    "profit_loss": "NL-2",
                }
                return nl_mapping.get(pattern_name)
        return None

    def _process_table_to_sheet(self, wb, table, table_idx, is_nl_form, nl_form_code):
        """Process a Word table into an Excel worksheet."""
        table_metadata = {"success": False, "cells_count": 0}
        try:
            rows = table.rows
            if len(rows) < self.min_table_rows:
                return table_metadata

            sheet_name = self._generate_sheet_name(table_idx, is_nl_form, nl_form_code)
            ws = wb.create_sheet(title=sheet_name[:31])  # Excel limit

            for i, row in enumerate(rows):
                for j, cell in enumerate(row.cells):
                    val = self._clean_cell_text(cell.text)
                    excel_cell = ws.cell(row=i + 1, column=j + 1, value=val)
                    self._apply_cell_formatting(excel_cell, val, i, j, rows)
                    table_metadata["cells_count"] += 1

            table_metadata["success"] = True
            return table_metadata
        except Exception as e:
            return table_metadata

    def _generate_sheet_name(self, table_idx, is_nl_form, nl_form_code):
        """Generate sheet name for the table."""
        if is_nl_form and nl_form_code:
            return f"{nl_form_code.replace('-', '')}_T{table_idx}"
        return f"Table_{table_idx}"

    def _clean_cell_text(self, text: str) -> str:
        """Clean and normalize cell text."""
        return re.sub(r"\s+", " ", text).strip() if text else ""

    def _apply_cell_formatting(self, cell, val, row_idx, col_idx, rows):
        """Apply formatting to cell based on content and position."""
        cell.alignment = self.text_alignment
        if self._looks_numeric(val):
            cell.alignment = self.numeric_alignment
        if row_idx == 0:
            cell.font = self.header_font

    def _looks_numeric(self, text: str) -> bool:
        """Check if text appears to be a number."""
        if not text:
            return False
        try:
            float(text.replace(",", "").replace("%", "").replace("₹", "").strip("()"))
            return True
        except:
            return False

    def _create_text_sheet(self, wb, doc):
        """Create a sheet with all document text when no tables found."""
        ws = wb.create_sheet(title="Document_Text")
        for i, para in enumerate(doc.paragraphs, 1):
            ws.cell(row=i, column=1, value=para.text.strip())

    def _create_metadata_sheet(
        self, wb, word_path, index, is_nl_form, nl_form_code, metadata
    ):
        """Create metadata sheet with form information."""
        ws = wb.create_sheet(title="_METADATA")
        
        # Base metadata
        data = [
            ["Source File", word_path.name],
            ["Index", index],
        ]
        
        # Add form-specific metadata
        if is_nl_form and nl_form_code:
            data.append(["Form Code", nl_form_code])
        
        # Add conversion metadata
        data.extend([
            ["Conversion Date", datetime.now().strftime('%Y-%m-%d %H:%M:%S')],
            ["Tables Converted", metadata.get("tables_converted", 0)],
            ["Total Cells", metadata.get("total_cells", 0)],
        ])
        
        # Write to sheet
        for i, row in enumerate(data, 1):
            ws.cell(row=i, column=1, value=row[0]).font = Font(bold=True)
            ws.cell(row=i, column=2, value=row[1])
        
        return ws

    def _calculate_file_hash(self, file_path: Path) -> str:
        """Calculate MD5 hash of file."""
        hash_md5 = hashlib.md5()
        with open(file_path, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()


# Main Entry Function - THIS NAME MUST MATCH THE IMPORT
def word_to_excel_high_fidelity(
    word_path: Path,
    output_dir: Path,
    index: str,
    is_nl_form: bool = False,
    nl_form_code: str = None,
    nl_form_title: str = ""  # Kept for compatibility
) -> Tuple[Optional[Path], str, Dict]:
    """
    Convert Word document to Excel with high fidelity.
    
    Args:
        word_path: Path to the Word document
        output_dir: Directory to save the Excel file
        index: Index/identifier for the output file
        is_nl_form: Whether this is an NL form document
        nl_form_code: NL form code (e.g., 'NL-4')
        nl_form_title: Kept for compatibility but not used
    
    Returns:
        Tuple of (excel_path, status_message, metadata_dict)
    """
    converter = WordToExcelConverter(preserve_formatting=True, detect_nl_forms=True)
    
    # Call converter without title
    excel_path, message, metadata = converter.convert(
        word_path, 
        output_dir, 
        index, 
        is_nl_form, 
        nl_form_code
    )
    
    return excel_path, message, metadata