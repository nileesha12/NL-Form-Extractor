#!/usr/bin/env python3
"""
Main Pipeline Orchestrator with NL Form Detection
(Enhanced with better single-form PDF handling and proper title extraction)
"""

import argparse
import csv
import re
import shutil
import sys
import traceback
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any, Callable

import pandas as pd
import numpy as np

# ----------------------------------------------------------------------
# Optional dependency: tqdm (progress bars)
# ----------------------------------------------------------------------
try:
    from tqdm import tqdm
except ImportError:
    def tqdm(iterable, **kwargs):
        """Fallback: return iterable unchanged (no progress bar)."""
        return iterable
    print("ℹ️  tqdm not installed – progress bars disabled. (Install with: pip install tqdm)")

from converters.pdf_to_word import pdf_to_word_high_fidelity
from converters.word_to_excel import word_to_excel_high_fidelity
from downloaders.link_validator import process_links_file
from downloaders.pdf_downloader import download_pdf_for_pipeline
from nl_form_detector import NLForm, NLFormDetector
from utils.file_utils import create_run_folder
from utils.logging_utils import PipelineLogger


# ------------------------------------------------------------------------------
# ENHANCED CONSOLIDATION ENGINE – Optimized for NL-4 and NL-5
# ------------------------------------------------------------------------------

@dataclass
class ExtractedRow:
    """One row of the final master table."""
    insurer_name: str
    nl_name: str
    nl_number: str
    line_of_business: str
    metric: str
    quarter_value: Optional[float] = None
    ytd_value: Optional[float] = None
    quarter_period: str = "Q4 2025"
    ytd_period: str = "YTD 2025"

    def to_dict(self):
        return {
            'Insurer name': self.insurer_name,
            'NL name': self.nl_name,
            'NL number': self.nl_number,
            'Line of Business': self.line_of_business,
            'Metric': self.metric,
            'Quarter Value': self.quarter_value,
            'YTD Value': self.ytd_value,
            'Quarter Period': self.quarter_period,
            'YTD Period': self.ytd_period
        }


def clean_number(val: Any) -> Optional[float]:
    """Robustly convert any Excel value to a float."""
    if pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s == '-':
        return None
    s = s.replace(',', '').replace(' ', '')
    if s.startswith('(') and s.endswith(')'):
        s = '-' + s[1:-1]
    try:
        return float(s)
    except ValueError:
        return None


def extract_metadata_from_excel(file_path: Path) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    """Extract Form Code, Form Title and Source File from _METADATA sheet."""
    try:
        df = pd.read_excel(file_path, sheet_name='_METADATA', header=None, dtype=str)
    except Exception:
        return None, None, None
    form_code = None
    form_title = None
    source_file = None
    for _, row in df.iterrows():
        row_vals = row.astype(str).tolist()
        for i, val in enumerate(row_vals):
            if 'Form Code' in val and i + 1 < len(row_vals):
                form_code = row_vals[i + 1].strip()
            elif 'Form Title' in val and i + 1 < len(row_vals):
                form_title = row_vals[i + 1].strip()
            elif 'Source File' in val and i + 1 < len(row_vals):
                source_file = row_vals[i + 1].strip()
    return form_code, form_title, source_file


def infer_insurer_name(source_file_hint: Optional[str], file_path: Path) -> str:
    """Infer insurer name from source file hint or filename."""
    if source_file_hint and 'HDFC' in source_file_hint.upper():
        return "HDFC ERGO GENERAL INSURANCE COMPANY LIMITED"
    parts = file_path.stem.split('_')
    if len(parts) >= 2:
        return parts[1] if 'NL' not in parts[1] else "Unknown"
    return "Unknown"


# LOB normalization
def normalize_lob(lob_name: str) -> str:
    """Normalize LOB names to consistent format."""
    if not lob_name or pd.isna(lob_name):
        return 'Unknown'
    
    lob_clean = str(lob_name).strip()
    
    # Simple mappings
    if 'FIRE' in lob_clean.upper():
        return 'Fire'
    elif 'MARINE' in lob_clean.upper():
        if 'CARGO' in lob_clean.upper():
            return 'Marine Cargo'
        elif 'HULL' in lob_clean.upper():
            return 'Marine Hull'
        return 'Marine'
    elif 'MOTOR' in lob_clean.upper():
        if 'OD' in lob_clean.upper():
            return 'Motor Own Damage'
        elif 'TP' in lob_clean.upper():
            return 'Motor Third Party'
        return 'Motor'
    elif 'HEALTH' in lob_clean.upper():
        return 'Health'
    elif 'PERSONAL' in lob_clean.upper() and 'ACCIDENT' in lob_clean.upper():
        return 'Personal Accident'
    elif 'TRAVEL' in lob_clean.upper():
        return 'Travel'
    elif 'WORKMEN' in lob_clean.upper():
        return "Workmen's Compensation"
    elif 'PUBLIC' in lob_clean.upper() or 'PRODUCT' in lob_clean.upper():
        return 'Public/Product Liability'
    elif 'ENGINEERING' in lob_clean.upper():
        return 'Engineering'
    elif 'AVIATION' in lob_clean.upper():
        return 'Aviation'
    elif 'CROP' in lob_clean.upper() or 'WEATHER' in lob_clean.upper():
        return 'Crop'
    elif 'CREDIT' in lob_clean.upper():
        return 'Credit'
    elif 'GRAND TOTAL' in lob_clean.upper():
        return 'Grand Total'
    
    return lob_clean


# ------------------------------------------------------------------------------
# Enhanced Consolidator Class
# ------------------------------------------------------------------------------
class NlFormConsolidator:
    """Consolidates NL Excel files into one master table with enhanced NL-4/NL-5 parsing."""
    
    # NL-4 specific metrics
    NL4_METRICS = [
        'Gross Direct Premium',
        'Premium on reinsurance accepted',
        'Premium on reinsurance ceded',
        'Net Written Premium',
        'Opening balance of UPR',
        'Closing balance of UPR',
        'Net Earned Premium'
    ]
    
    # NL-5 specific metrics
    NL5_METRICS = [
        'Claims Paid (Direct)',
        'Re-insurance accepted to direct claims',
        'Re-insurance Ceded to claims paid',
        'Net Claim Paid',
        'Claims Outstanding at the end of the year',
        'Claims Outstanding at the beginning of the year',
        'Net Incurred Claims',
        'Estimates of IBNR and IBNER at the end of the period',
        'Estimates of IBNR and IBNER at the beginning of the period'
    ]

    def __init__(self, insurer_name_override: Optional[str] = None):
        self.insurer_override = insurer_name_override
        self.stats = {
            'total_files': 0,
            'successful': 0,
            'failed': 0,
            'rows_extracted': 0,
            'skipped_no_metadata': 0,
            'skipped_unparsed': 0,
        }

    def process_folder(self, input_folder: Path, output_file: Path) -> pd.DataFrame:
        """Process all .xlsx files in input_folder and write consolidated Excel."""
        all_rows = []
        files = list(input_folder.glob('*.xlsx'))
        self.stats['total_files'] = len(files)

        print(f"📊 Consolidating {len(files)} NL Excel files...")
        for file_path in tqdm(files, desc="Consolidating NL forms", unit="file"):
            rows = self._process_single_file(file_path)
            if rows:
                all_rows.extend(rows)
                self.stats['successful'] += 1
                self.stats['rows_extracted'] += len(rows)
            else:
                self.stats['failed'] += 1

        if not all_rows:
            print("⚠ No data extracted during consolidation.")
            return pd.DataFrame()

        df = pd.DataFrame([r.to_dict() for r in all_rows])
        
        # Define column order
        col_order = ['Insurer name', 'NL name', 'NL number', 'Line of Business', 
                    'Metric', 'Quarter Value', 'YTD Value', 'Quarter Period', 'YTD Period']
        df = df[[c for c in col_order if c in df.columns]]
        
        # Sort for better readability
        if 'NL number' in df.columns:
            df = df.sort_values(by=['NL number', 'Line of Business', 'Metric'])
        
        df.to_excel(output_file, index=False)
        print(f"✅ Consolidated {len(df)} rows into {output_file}")
        
        # Also save as CSV
        csv_output = output_file.with_suffix('.csv')
        df.to_csv(csv_output, index=False)
        print(f"📄 CSV version saved to {csv_output}")
        
        self._log_stats()
        return df

    def _process_single_file(self, file_path: Path) -> List[ExtractedRow]:
        """Process a single Excel file."""
        form_code, form_title, source_file = extract_metadata_from_excel(file_path)
        if not form_code:
            self.stats['skipped_no_metadata'] += 1
            return []
        
        insurer = self.insurer_override or infer_insurer_name(source_file, file_path)
        
        # Special handling for NL-4 and NL-5
        if form_code == 'NL-4':
            return self._parse_nl4(file_path, form_code, form_title or 'Premium Schedule', insurer)
        elif form_code == 'NL-5':
            return self._parse_nl5(file_path, form_code, form_title or 'Claims Schedule', insurer)
        else:
            # For other forms, use existing parsers
            return self._parse_other_form(file_path, form_code, form_title, insurer)

    def _parse_nl4(self, file_path: Path, form_code: str, form_name: str, insurer_name: str) -> List[ExtractedRow]:
        """Specialized parser for NL-4 Premium Schedule."""
        results = []
        
        try:
            sheets = pd.read_excel(file_path, sheet_name=None, header=None, dtype=str, keep_default_na=False)
            
            for sheet_name, df in sheets.items():
                if sheet_name == '_METADATA' or df.empty:
                    continue
                
                # Find LOB header row
                lob_row_idx = None
                for i in range(min(20, len(df))):
                    row = df.iloc[i].astype(str)
                    row_text = ' '.join(row.tolist()).upper()
                    if any(lob in row_text for lob in ['FIRE', 'MARINE', 'MOTOR', 'HEALTH']):
                        lob_row_idx = i
                        break
                
                if lob_row_idx is None:
                    continue
                
                # Extract LOB columns
                lob_row = df.iloc[lob_row_idx].fillna('').astype(str)
                lob_columns = []
                
                j = 0
                while j < len(lob_row):
                    cell = str(lob_row.iloc[j]).strip()
                    if cell and cell not in ('nan', 'Particulars'):
                        lob_name = normalize_lob(cell)
                        
                        # Check if next column is empty (YTD column)
                        if j + 1 < len(lob_row):
                            next_cell = str(lob_row.iloc[j + 1]).strip()
                            if not next_cell or next_cell in ('nan', ''):
                                lob_columns.append({
                                    'name': lob_name,
                                    'quarter_col': j,
                                    'ytd_col': j + 1
                                })
                                j += 2
                            else:
                                lob_columns.append({
                                    'name': lob_name,
                                    'quarter_col': j,
                                    'ytd_col': None
                                })
                                j += 1
                        else:
                            lob_columns.append({
                                'name': lob_name,
                                'quarter_col': j,
                                'ytd_col': None
                            })
                            j += 1
                    else:
                        j += 1
                
                if not lob_columns:
                    continue
                
                # Parse data rows
                data_start = lob_row_idx + 2
                for idx in range(data_start, len(df)):
                    row = df.iloc[idx]
                    metric = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                    
                    if not metric or metric in ('nan', 'None', ''):
                        continue
                    
                    # Check if this is a known NL-4 metric
                    matched_metric = None
                    for known_metric in self.NL4_METRICS:
                        if known_metric.lower() in metric.lower():
                            matched_metric = known_metric
                            break
                    
                    if not matched_metric:
                        continue
                    
                    # Extract values for each LOB
                    for lob_info in lob_columns:
                        q_val = None
                        ytd_val = None
                        
                        if lob_info['quarter_col'] < len(row):
                            q_val = clean_number(row.iloc[lob_info['quarter_col']])
                        
                        if lob_info['ytd_col'] and lob_info['ytd_col'] < len(row):
                            ytd_val = clean_number(row.iloc[lob_info['ytd_col']])
                        
                        if q_val is not None or ytd_val is not None:
                            results.append(ExtractedRow(
                                insurer_name=insurer_name,
                                nl_name=form_name,
                                nl_number=form_code,
                                line_of_business=lob_info['name'],
                                metric=matched_metric,
                                quarter_value=q_val,
                                ytd_value=ytd_val,
                                quarter_period="Q4 2025",
                                ytd_period="YTD 2025"
                            ))
        
        except Exception as e:
            print(f"   Error parsing NL-4 {file_path.name}: {e}")
        
        return results

    def _parse_nl5(self, file_path: Path, form_code: str, form_name: str, insurer_name: str) -> List[ExtractedRow]:
        """Specialized parser for NL-5 Claims Schedule."""
        results = []
        
        try:
            sheets = pd.read_excel(file_path, sheet_name=None, header=None, dtype=str, keep_default_na=False)
            
            for sheet_name, df in sheets.items():
                if sheet_name == '_METADATA' or df.empty:
                    continue
                
                # Find LOB header row
                lob_row_idx = None
                for i in range(min(20, len(df))):
                    row = df.iloc[i].astype(str)
                    row_text = ' '.join(row.tolist()).upper()
                    if any(lob in row_text for lob in ['FIRE', 'MARINE', 'MOTOR', 'HEALTH']):
                        lob_row_idx = i
                        break
                
                if lob_row_idx is None:
                    continue
                
                # Extract LOB columns
                lob_row = df.iloc[lob_row_idx].fillna('').astype(str)
                lob_columns = []
                
                j = 0
                while j < len(lob_row):
                    cell = str(lob_row.iloc[j]).strip()
                    if cell and cell not in ('nan', 'Particulars'):
                        lob_name = normalize_lob(cell)
                        
                        if j + 1 < len(lob_row):
                            next_cell = str(lob_row.iloc[j + 1]).strip()
                            if not next_cell or next_cell in ('nan', ''):
                                lob_columns.append({
                                    'name': lob_name,
                                    'quarter_col': j,
                                    'ytd_col': j + 1
                                })
                                j += 2
                            else:
                                lob_columns.append({
                                    'name': lob_name,
                                    'quarter_col': j,
                                    'ytd_col': None
                                })
                                j += 1
                        else:
                            lob_columns.append({
                                'name': lob_name,
                                'quarter_col': j,
                                'ytd_col': None
                            })
                            j += 1
                    else:
                        j += 1
                
                if not lob_columns:
                    continue
                
                # Parse data rows
                data_start = lob_row_idx + 2
                for idx in range(data_start, len(df)):
                    row = df.iloc[idx]
                    metric = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                    
                    if not metric or metric in ('nan', 'None', ''):
                        continue
                    
                    # Check if this is a known NL-5 metric
                    matched_metric = None
                    for known_metric in self.NL5_METRICS:
                        if known_metric.lower() in metric.lower():
                            matched_metric = known_metric
                            break
                    
                    if not matched_metric:
                        continue
                    
                    # Extract values for each LOB
                    for lob_info in lob_columns:
                        q_val = None
                        ytd_val = None
                        
                        if lob_info['quarter_col'] < len(row):
                            q_val = clean_number(row.iloc[lob_info['quarter_col']])
                        
                        if lob_info['ytd_col'] and lob_info['ytd_col'] < len(row):
                            ytd_val = clean_number(row.iloc[lob_info['ytd_col']])
                        
                        if q_val is not None or ytd_val is not None:
                            results.append(ExtractedRow(
                                insurer_name=insurer_name,
                                nl_name=form_name,
                                nl_number=form_code,
                                line_of_business=lob_info['name'],
                                metric=matched_metric,
                                quarter_value=q_val,
                                ytd_value=ytd_val,
                                quarter_period="Q4 2025",
                                ytd_period="YTD 2025"
                            ))
        
        except Exception as e:
            print(f"   Error parsing NL-5 {file_path.name}: {e}")
        
        return results

    def _parse_other_form(self, file_path: Path, form_code: str, form_title: Optional[str], insurer_name: str) -> List[ExtractedRow]:
        """Parse other NL forms using existing logic."""
        results = []
        
        # Use existing parser registry logic
        from parser_registry import PARSER_REGISTRY, GENERIC_PARSER
        
        if form_code in PARSER_REGISTRY:
            form_name, parser = PARSER_REGISTRY[form_code]
        else:
            form_name = form_title if form_title else f"NL-{form_code.replace('NL-', '')} Schedule"
            parser = GENERIC_PARSER
        
        try:
            # Convert existing parser output to new format
            old_rows = parser.parse(file_path, form_code, form_name, insurer_name)
            for old_row in old_rows:
                results.append(ExtractedRow(
                    insurer_name=old_row.insurer_name,
                    nl_name=old_row.nl_name,
                    nl_number=old_row.nl_number,
                    line_of_business=old_row.lob,
                    metric=old_row.particulars,
                    quarter_value=old_row.amt,
                    ytd_value=None,
                    quarter_period=old_row.time_period,
                    ytd_period=""
                ))
        except Exception as e:
            print(f"   Error parsing {file_path.name}: {e}")
        
        return results

    def _log_stats(self):
        """Log consolidation statistics."""
        print("\n" + "=" * 50)
        print("CONSOLIDATION STATISTICS")
        print("=" * 50)
        print(f"Total files processed : {self.stats['total_files']}")
        print(f"Successfully parsed   : {self.stats['successful']}")
        print(f"Failed to parse       : {self.stats['failed']}")
        print(f"Rows extracted        : {self.stats['rows_extracted']}")
        print(f"Skipped (no metadata) : {self.stats['skipped_no_metadata']}")
        print(f"Skipped (unparsed)    : {self.stats['skipped_unparsed']}")
        print("=" * 50)


# ------------------------------------------------------------------------------
# MAIN PIPELINE CLASS - Everything below here remains EXACTLY as in your original
# ------------------------------------------------------------------------------
class HighFidelityPipeline:
    """Main pipeline orchestrator with NL form detection and built-in consolidation."""

    def __init__(
        self,
        input_file: Path,
        base_output_dir: str = "runs",
        enable_nl_detection: bool = True,
        skip_consolidation: bool = False,
    ):
        self.input_file = input_file
        self.run_folder = create_run_folder(base_output_dir)
        self.logger = PipelineLogger(self.run_folder / "05_logs")
        self.enable_nl_detection = enable_nl_detection
        self.skip_consolidation = skip_consolidation
        self.nl_detector = NLFormDetector() if enable_nl_detection else None

        # Store paths for easy access
        self.paths = {
            "input": self.run_folder / "00_input",
            "pdfs": self.run_folder / "01_downloaded_pdfs",
            "nl_split": self.run_folder / "01b_nl_separated_pdfs",
            "word": self.run_folder / "02_pdf_to_word",
            "nl_word": self.run_folder / "02b_nl_word_docs",
            "excel_raw": self.run_folder / "03_word_to_excel_raw",
            "nl_excel_raw": self.run_folder / "03b_nl_excel_raw",
            "excel_processed": self.run_folder / "04_processed_output",
            "nl_excel_processed": self.run_folder / "04b_nl_excel_processed",
            "logs": self.run_folder / "05_logs",
            "consolidated": self.run_folder / "06_consolidated",
        }

        # Create all directories
        for path in self.paths.values():
            path.mkdir(parents=True, exist_ok=True)

        # Copy input file to run folder
        self._copy_input_file()

        print(f"🚀 Pipeline initialized")
        print(f"📁 Run folder: {self.run_folder}")
        print(f"📄 Input file: {self.input_file.name}")
        print(f"🔍 NL Form Detection: {'ENABLED' if enable_nl_detection else 'DISABLED'}")
        print(f"📊 Consolidation: {'SKIPPED' if skip_consolidation else 'ENABLED'}")
        print()

    def _copy_input_file(self):
        """Copy input file to run folder for record keeping"""
        dest = self.paths["input"] / self.input_file.name
        shutil.copy2(self.input_file, dest)
        print(f"📋 Input file copied to: {dest}")

    def run(self):
        """Execute the complete pipeline"""
        print("=" * 70)
        print("HIGH-FIDELITY PDF → WORD → EXCEL PIPELINE")
        if self.enable_nl_detection:
            print("✨ WITH NL FORM DETECTION & SEPARATION")
        print("=" * 70)

        overall_start = datetime.now()

        try:
            # Step 1: Validate and process links
            print("\n" + "=" * 70)
            print("STEP 1: VALIDATING LINKS")
            print("=" * 70)
            links_data = self._step1_validate_links()

            # Check if we have any links to process
            if not links_data:
                print("\n⚠ No valid links to process. Exiting.")
                self._finalize_pipeline(overall_start)
                return

            # Process each valid link
            for link_data in links_data:
                if link_data["is_valid"]:
                    self._process_link(link_data)
                else:
                    self._handle_invalid_link(link_data)

            # Step 6: Consolidate NL Excel files (with enhanced parsing)
            if not self.skip_consolidation:
                self._consolidate_nl_excel_files()
            else:
                print("\n⏩ Skipping consolidation (--skip-consolidation)")

            # Finalize
            self._finalize_pipeline(overall_start)

        except KeyboardInterrupt:
            print("\n⚠ Pipeline interrupted by user")
            self._handle_interruption()
        except Exception as e:
            print(f"\n💥 Critical pipeline error: {str(e)}")
            traceback.print_exc()
            self._handle_error(e)

    def _step1_validate_links(self) -> List[Dict]:
        """Step 1: Validate all links in input file – returns list (never None)."""
        print(f"📄 Processing input file: {self.input_file}")

        try:
            links_data = process_links_file(self.input_file)
        except Exception as e:
            print(f"❌ Failed to process links file: {e}")
            self.logger.log_step(0, "link_validation", "error", {"error": str(e)})
            return []

        # Ensure it's a list
        if links_data is None:
            print("❌ process_links_file returned None – assuming empty list.")
            links_data = []
        elif not isinstance(links_data, list):
            print(f"❌ process_links_file returned unexpected type: {type(links_data)} – coercing to list.")
            links_data = list(links_data) if hasattr(links_data, '__iter__') else []

        valid_count = sum(1 for ld in links_data if ld.get("is_valid", False))
        print(f"✅ Valid links: {valid_count}/{len(links_data)}")
        print(f"📊 PDF links found: {sum(ld.get('pdf_count', 0) for ld in links_data)}")

        # Log summary
        self.logger.update_summary("total_links", len(links_data))

        return links_data

    def _process_link(self, link_data: Dict):
        """Process a single valid link through all pipeline steps"""
        index = link_data["index"]
        original_url = link_data["original_url"]
        resolved_url = link_data.get("resolved_url", "")

        print(f"\n" + "-" * 60)
        print(f"PROCESSING LINK #{index}: {original_url[:80]}...")
        print("-" * 60)

        # Initialize log row
        log_row = {
            "File_Index": index,
            "Original_Link": original_url,
            "Resolved_Link": resolved_url,
            "Start_Time": datetime.now().isoformat(),
            "Error_Message": "",
            "Conversion_Mode": "text",
            "Has_Scanned_Pages": False,
            "PDF_Total_Pages": 0,
            "NL_Forms_Detected": 0,
            "NL_Forms_Processed": 0,
            "Processing_Mode": "full_document",
        }

        try:
            # Process each PDF URL from this link
            pdf_urls = link_data.get("pdf_urls", [])
            if not pdf_urls and link_data.get("is_pdf"):
                pdf_urls = [resolved_url]

            for pdf_idx, pdf_url in enumerate(pdf_urls, 1):
                if len(pdf_urls) > 1:
                    print(f"  📄 PDF {pdf_idx}/{len(pdf_urls)}: {pdf_url[:60]}...")

                # Step 2: Download PDF
                file_index = index
                if len(pdf_urls) > 1:
                    file_index = int(f"{index}{pdf_idx:02d}")

                pdf_path, pdf_msg, pdf_metadata = download_pdf_for_pipeline(
                    pdf_url, self.paths["pdfs"], file_index
                )

                if not pdf_path:
                    print(f"  ❌ PDF download failed: {pdf_msg}")
                    self._update_log_row_failure(log_row, "pdf_download", pdf_msg)
                    continue

                print(f"    ✅ {pdf_msg}")

                # Check if we should detect NL forms
                should_detect_nl = (
                    self.enable_nl_detection and self._should_detect_nl_forms(pdf_path)
                )

                if should_detect_nl:
                    # Detect and process NL forms
                    nl_processing_result = self._process_with_nl_detection(
                        pdf_path, file_index, pdf_url, resolved_url, log_row
                    )

                    if nl_processing_result["forms_detected"] > 0:
                        log_row["Processing_Mode"] = "nl_forms"
                        log_row["NL_Forms_Detected"] = nl_processing_result["forms_detected"]
                        log_row["NL_Forms_Processed"] = nl_processing_result["forms_processed"]

                        print(f"    ✅ Processed {nl_processing_result['forms_processed']} NL forms")
                    else:
                        # No NL forms detected, process as full document
                        print(f"    ⚠ No NL forms detected, processing as full document")
                        self._process_full_document(
                            pdf_path, file_index, pdf_url, resolved_url, log_row
                        )
                else:
                    # Process as full document (no NL detection)
                    self._process_full_document(
                        pdf_path, file_index, pdf_url, resolved_url, log_row
                    )

        except Exception as e:
            error_msg = f"Processing error: {str(e)}"
            print(f"  💥 {error_msg}")
            log_row["Error_Message"] = error_msg

        # Finalize log row
        log_row["End_Time"] = datetime.now().isoformat()
        duration = (
            datetime.fromisoformat(log_row["End_Time"])
            - datetime.fromisoformat(log_row["Start_Time"])
        ).total_seconds()
        log_row["Duration_Seconds"] = duration

        # Write to run log
        self.logger.update_run_log(log_row)
    def _should_detect_nl_forms(self, pdf_path: Path) -> bool:
        """
        Determine if we should try to detect NL forms in this PDF using regex.
        """
        import re
        
        filename = pdf_path.name.lower()
        print(f"    🔍 Checking file: {filename}")  # DEBUG
        
        # Regex pattern for NL forms (matches NL-4, NL_4, nl4, NL5, etc.)
        nl_pattern = re.compile(r'nl[_-]?(\d{1,2})', re.IGNORECASE)
        
        # Check for NL pattern
        match = nl_pattern.search(filename)
        if match:
            print(f"    ✅ NL form detected via regex: NL-{match.group(1)}")
            return True
        
        print(f"    ❌ No NL pattern match in filename")  # DEBUG
        
        # Check for other form indicators
        form_patterns = [
            (re.compile(r'form[_-]?(\d+)', re.IGNORECASE), "form"),
            (re.compile(r'schedule', re.IGNORECASE), "schedule"),
            (re.compile(r'annexure', re.IGNORECASE), "annexure"),
            (re.compile(r'irda', re.IGNORECASE), "irda"),
            (re.compile(r'premium', re.IGNORECASE), "premium"),
            (re.compile(r'claims', re.IGNORECASE), "claims"),
        ]
        
        for pattern, name in form_patterns:
            if pattern.search(filename):
                print(f"    ✅ Possible form detected via {name}")
                return True
        
        # Always attempt detection for files larger than 1 MB
        file_size = pdf_path.stat().st_size
        print(f"    📊 File size: {file_size} bytes")  # DEBUG
        
        if file_size > 1 * 1024 * 1024:
            print(f"    ✅ Large file ({file_size/1024/1024:.1f}MB), attempting NL detection")
            return True
        
        print(f"    ❌ Not detecting as NL form")
        return False
    def _should_detect_nl_forms_not_usable(self, pdf_path: Path) -> bool:
        """
        Determine if we should try to detect NL forms in this PDF.
        Enhanced: always attempt detection for files > 1 MB (may be scanned but contain forms).
        """
        # Always attempt detection for files larger than 1 MB
        if pdf_path.stat().st_size > 1 * 1024 * 1024:
            return True

        # Otherwise rely on filename hints
        filename = pdf_path.name.lower()
        nl_keywords = [
            "nl-",
            "form-",
            "schedule",
            "annexure",
            "irda",
            "insurance",
            "financial",
        ]
        return any(keyword in filename for keyword in nl_keywords)

    def _process_with_nl_detection(
        self, pdf_path: Path, index: int, pdf_url: str, resolved_url: str, log_row: Dict
    ) -> Dict:
        """Process PDF with NL form detection and separation"""
        print(f"  🔍 Detecting NL forms...")

        result = {"forms_detected": 0, "forms_processed": 0, "forms": []}

        try:
            # Detect NL forms
            nl_forms = self.nl_detector.detect_nl_forms(pdf_path, analyze_pages=0)

            if not nl_forms or len(nl_forms) == 0:
                print(f"    ⚠ No NL forms detected")
                return result

            result["forms_detected"] = len(nl_forms)
            result["forms"] = nl_forms

            # Split PDF into separate NL form files
            print(f"  ✂ Splitting PDF into NL form files...")
            nl_pdf_files = self.nl_detector.split_pdf_by_forms(
                pdf_path, self.paths["nl_split"], nl_forms
            )

            if not nl_pdf_files:
                print(f"    ⚠ Failed to split PDF into NL forms")
                return result

            # Process each NL form
            for form_code, nl_pdf_path in nl_pdf_files.items():
                # SIMPLE INDEX: Just use form code
                nl_index = f"{index}_{form_code}"

                print(f"  📋 Processing {form_code}...")

                # Convert NL PDF to Word
                nl_word_path, word_msg, word_metadata = pdf_to_word_high_fidelity(
                    nl_pdf_path, self.paths["nl_word"], nl_index
                )

                if not nl_word_path:
                    print(f"    ❌ {form_code} PDF to Word failed: {word_msg}")
                    continue

                # Convert NL Word to Excel - no title needed
                nl_excel_path, excel_msg, excel_metadata = word_to_excel_high_fidelity(
                    nl_word_path,
                    self.paths["nl_excel_raw"],
                    nl_index,
                    is_nl_form=True,
                    nl_form_code=form_code,
                    # nl_form_title not needed
                )

                if not nl_excel_path:
                    print(f"    ❌ {form_code} Word to Excel failed: {excel_msg}")
                    continue

                # Copy to processed folder with SIMPLE filename
                processed_filename = f"{form_code}.xlsx"
                processed_excel_path = self.paths["nl_excel_processed"] / processed_filename
                
                # Handle duplicates
                counter = 1
                while processed_excel_path.exists():
                    processed_filename = f"{form_code}_{counter}.xlsx"
                    processed_excel_path = self.paths["nl_excel_processed"] / processed_filename
                    counter += 1
                
                shutil.copy2(nl_excel_path, processed_excel_path)
                print(f"    ✅ Saved as: {processed_filename}")

                # Successfully processed NL form
                result["forms_processed"] += 1

                # Log NL form processing
                self._log_nl_form_processing(
                    index,
                    form_code,
                    "",  # No title needed
                    nl_pdf_path,
                    nl_word_path,
                    nl_excel_path,
                    processed_excel_path,
                    resolved_url,
                    word_metadata,
                )

            return result

        except Exception as e:
            print(f"  💥 NL detection error: {str(e)}")
            return result
        
    def _process_full_document(
        self, pdf_path: Path, index: int, pdf_url: str, resolved_url: str, log_row: Dict
    ):
        """Process PDF as a full document (no NL form separation)"""
        print(f"  📄 Processing as full document...")

        # Step 3: PDF → Word (enhanced converter with OCR)
        word_path, word_msg, word_metadata = pdf_to_word_high_fidelity(
            pdf_path, self.paths["word"], index
        )

        if not word_path:
            print(f"    ❌ PDF → Word failed: {word_msg}")
            # Suggest OCR installation if the PDF appears scanned
            if "OCR" in word_msg:
                print("    💡 Tip: Install 'pytesseract' and 'pdf2image' to convert scanned PDFs.")
            self._update_log_row_failure(log_row, "pdf_to_word", word_msg)
            return

        print(f"    ✅ {word_msg}")

        # Step 4: Word → Excel
        excel_path, excel_msg, excel_metadata = word_to_excel_high_fidelity(
            word_path, self.paths["excel_raw"], index
        )

        if not excel_path:
            print(f"    ❌ Word → Excel failed: {excel_msg}")
            self._update_log_row_failure(log_row, "word_to_excel", excel_msg)
            return

        print(f"    ✅ {excel_msg}")

        # Update success log with enhanced metadata
        self._update_log_row_success(
            log_row,
            pdf_path,
            word_path,
            excel_path,
            excel_path,
            pdf_metadata={},
            word_metadata=word_metadata,
            excel_metadata=excel_metadata,
            process_metadata=excel_metadata,
        )

        print(f"  ✅ Full document processing complete")

    def _consolidate_nl_excel_files(self):
        """Run the enhanced consolidation engine on the nl_excel_processed folder."""
        print("\n" + "=" * 70)
        print("STEP 6: CONSOLIDATING NL EXCEL FILES")
        print("=" * 70)

        nl_excel_folder = self.paths["nl_excel_processed"]
        if not nl_excel_folder.exists() or not list(nl_excel_folder.glob('*.xlsx')):
            print("⚠ No NL Excel files found – skipping consolidation.")
            return

        output_file = self.paths["consolidated"] / "master_nl_forms.xlsx"
        
        # Use enhanced consolidator
        consolidator = NlFormConsolidator(insurer_name_override=None)  # No override, use metadata
        df = consolidator.process_folder(nl_excel_folder, output_file)

        # Log consolidation summary
        self.logger.update_summary("consolidated_rows", len(df) if not df.empty else 0)
        self.logger.update_summary("consolidated_file", str(output_file))

    def _log_nl_form_processing(
        self,
        parent_index: int,
        form_code: str,
        form_title: str,
        pdf_path: Path,
        word_path: Path,
        excel_raw_path: Path,
        excel_processed_path: Path,
        resolved_url: str,
        word_metadata: Dict,
    ):
        """Create a separate log entry for NL form processing with both raw and processed paths."""
        nl_log_row = {
            "File_Index": f"{parent_index}_{form_code}",
            "Form_Code": form_code,
            "Form_Title": form_title,
            "Original_Link": f"Extracted from index {parent_index}",
            "Resolved_Link": resolved_url,
            "PDF_Download_Status": "success",
            "PDF_File_Path": str(pdf_path),
            "PDF_File_Size": pdf_path.stat().st_size,
            "PDF_To_Word_Status": "success",
            "Word_File_Path": str(word_path),
            "Word_To_Excel_Status": "success",
            "Raw_Excel_File_Path": str(excel_raw_path),
            "Processed_File_Path": str(excel_processed_path),
            "Error_Message": "",
            "Start_Time": datetime.now().isoformat(),
            "End_Time": datetime.now().isoformat(),
            "Duration_Seconds": 0,
            "Conversion_Mode": word_metadata.get("conversion_mode", "text"),
            "Has_Scanned_Pages": word_metadata.get("has_scanned_pages", False),
            "PDF_Total_Pages": word_metadata.get("total_pages", 0),
            "Tables_Extracted": word_metadata.get("tables_extracted", 0),
            "NL_Form": form_code,
            "Parent_Index": parent_index,
        }

        # Save to a separate NL log file
        nl_log_path = self.paths["logs"] / "nl_forms_log.csv"

        # Write header if file doesn't exist
        if not nl_log_path.exists():
            with open(nl_log_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(nl_log_row.keys())

        # Append row
        with open(nl_log_path, "a", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(nl_log_row.values())

    def _update_log_row_success(
        self,
        log_row: Dict,
        pdf_path: Path,
        word_path: Path,
        excel_path: Path,
        processed_path: Path,
        pdf_metadata: Dict,
        word_metadata: Dict,
        excel_metadata: Dict,
        process_metadata: Dict,
    ):
        """Update log row for successful processing"""
        log_row.update(
            {
                "PDF_Download_Status": "success",
                "PDF_File_Path": str(pdf_path),
                "PDF_File_Size": pdf_path.stat().st_size,
                "PDF_To_Word_Status": "success",
                "Word_File_Path": str(word_path),
                "Word_To_Excel_Status": "success",
                "Raw_Excel_File_Path": str(excel_path),
                "Processed_Status": "success",
                "Processed_File_Path": str(processed_path),
                "Conversion_Mode": word_metadata.get("conversion_mode", "text"),
                "Has_Scanned_Pages": word_metadata.get("has_scanned_pages", False),
                "PDF_Total_Pages": word_metadata.get("total_pages", 0),
                "Tables_Extracted": excel_metadata.get("tables_converted", 0),
            }
        )

    def _update_log_row_failure(self, log_row: Dict, failed_step: str, error_msg: str):
        """Update log row for failed processing"""
        steps = ["pdf_download", "pdf_to_word", "word_to_excel"]
        failed_index = steps.index(failed_step) if failed_step in steps else 0

        for i in range(failed_index, len(steps)):
            status_field = {
                "pdf_download": "PDF_Download_Status",
                "pdf_to_word": "PDF_To_Word_Status",
                "word_to_excel": "Word_To_Excel_Status",
            }.get(steps[i])

            if status_field:
                log_row[status_field] = "failed"

        log_row["Error_Message"] = error_msg

    def _handle_invalid_link(self, link_data: Dict):
        """Handle invalid links"""
        index = link_data["index"]
        error = link_data.get("error", "Invalid link")

        print(f"\n⚠ Link #{index}: {link_data['original_url'][:60]}...")
        print(f"  ❌ Skipped: {error}")

        self.logger.log_step(
            index,
            "link_validation",
            "error",
            {"message": error, "url": link_data["original_url"]},
        )

        self.logger.update_summary(
            "failed_link", {"index": index, "reason": f"Invalid link: {error}"}
        )

        # Log to run_log.csv
        log_row = {
            "File_Index": index,
            "Original_Link": link_data["original_url"],
            "Resolved_Link": link_data.get("resolved_url", ""),
            "PDF_Download_Status": "failed",
            "PDF_File_Path": "",
            "PDF_File_Size": 0,
            "PDF_To_Word_Status": "failed",
            "Word_File_Path": "",
            "Word_To_Excel_Status": "failed",
            "Raw_Excel_File_Path": "",
            "Processed_Status": "failed",
            "Processed_File_Path": "",
            "Error_Message": error,
            "Start_Time": datetime.now().isoformat(),
            "End_Time": datetime.now().isoformat(),
            "Duration_Seconds": 0,
            "Conversion_Mode": "",
            "Has_Scanned_Pages": False,
            "PDF_Total_Pages": 0,
            "Tables_Extracted": 0,
            "NL_Forms_Detected": 0,
            "NL_Forms_Processed": 0,
            "Processing_Mode": "invalid_link",
        }

        self.logger.update_run_log(log_row)

    def _finalize_pipeline(self, overall_start: datetime):
        """Finalize pipeline and print summary"""
        overall_end = datetime.now()
        duration = (overall_end - overall_start).total_seconds()

        # Finalize logs
        summary = self.logger.finalize_summary()

        print("\n" + "=" * 70)
        print("PIPELINE COMPLETE!")
        print("=" * 70)

        # Print summary report
        print(self.logger.get_summary_report())

        # Print duration
        minutes = int(duration // 60)
        seconds = int(duration % 60)
        print(f"Total processing time: {minutes}m {seconds}s")

        # OCR usage summary
        run_log_path = self.paths["logs"] / "run_log.csv"
        ocr_count = 0
        if run_log_path.exists():
            with open(run_log_path, "r", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                ocr_count = sum(1 for row in reader if row.get("Conversion_Mode") == "text+ocr")
        if ocr_count > 0:
            print(f"🖨️  Scanned PDFs processed with OCR: {ocr_count}")

        # Print output locations
        print("\n📁 OUTPUT FOLDER STRUCTURE:")
        print(f"  Run Folder: {self.run_folder}")
        for name, path in self.paths.items():
            if path.exists():
                files = list(path.rglob("*"))
                file_count = len([f for f in files if f.is_file()])
                print(f"  {name}/: {file_count} files")

    def _handle_interruption(self):
        """Handle pipeline interruption"""
        print("\n⚠ Pipeline was interrupted")
        print(f"Partial results saved to: {self.run_folder}")
        self.logger.finalize_summary()

    def _handle_error(self, error: Exception):
        """Handle critical pipeline error"""
        print(f"\n💥 Pipeline crashed with error: {str(error)}")
        self.logger.log_step(
            0,
            "pipeline",
            "critical_error",
            {"message": "Pipeline crashed", "error": str(error)},
        )
        self.logger.finalize_summary()


# ------------------------------------------------------------------------------
# COMMAND LINE INTERFACE
# ------------------------------------------------------------------------------
def main():
    """Main entry point"""
    parser = argparse.ArgumentParser(
        description="High-Fidelity PDF → Word → Excel Pipeline with NL Form Detection & Consolidation"
    )

    parser.add_argument(
        "--input", "-i", required=True, help="Input file with URLs (TXT or CSV)"
    )

    parser.add_argument(
        "--output",
        "-o",
        default="runs",
        help="Base output directory for all runs (default: runs)",
    )

    parser.add_argument(
        "--no-nl-detection",
        action="store_true",
        help="Disable NL form detection (process as full documents only)",
    )

    parser.add_argument(
        "--skip-consolidation",
        action="store_true",
        help="Skip the final consolidation of NL Excel files",
    )

    args = parser.parse_args()

    # Validate input file
    input_file = Path(args.input)
    if not input_file.exists():
        print(f"❌ Error: Input file not found: {args.input}")
        sys.exit(1)

    try:
        # Run pipeline
        pipeline = HighFidelityPipeline(
            input_file,
            args.output,
            enable_nl_detection=not args.no_nl_detection,
            skip_consolidation=args.skip_consolidation
        )
        pipeline.run()

    except Exception as e:
        print(f"💥 Failed to initialize pipeline: {str(e)}")
        sys.exit(1)


if __name__ == "__main__":
    main()