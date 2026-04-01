#!/usr/bin/env python3
"""
NL Form Consolidator - Specialized for NL-4 and NL-5
----------------------------------------------------
Optimized for Premium and Claims schedules with wide-format LOB tables.
"""

import argparse
import logging
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any, Set
import re

import pandas as pd
import numpy as np
from tqdm import tqdm

# ------------------------------------------------------------------------------
# Logging setup
# ------------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(f'consolidate_nl_forms_{datetime.now().strftime("%Y%m%d_%H%M%S")}.log')
    ]
)
logger = logging.getLogger(__name__)


# ------------------------------------------------------------------------------
# Data model
# ------------------------------------------------------------------------------
@dataclass
class ExtractedRow:
    """One row in the final consolidated table."""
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
            'Insurer Name': self.insurer_name,
            'Form Type': self.nl_name,
            'Form Number': self.nl_number,
            'Line of Business': self.line_of_business,
            'Metric': self.metric,
            'Quarter Value': self.quarter_value,
            'YTD Value': self.ytd_value,
            'Quarter Period': self.quarter_period,
            'YTD Period': self.ytd_period
        }


# ------------------------------------------------------------------------------
# Utility functions
# ------------------------------------------------------------------------------
def clean_number(val: Any) -> Optional[float]:
    """Robustly convert any value to float."""
    if pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    
    s = str(val).strip()
    if not s or s in ('-', 'nan', 'None', ''):
        return None
    
    # Remove commas and spaces
    s = s.replace(',', '').replace(' ', '')
    
    # Handle parentheses for negative numbers
    if s.startswith('(') and s.endswith(')'):
        s = '-' + s[1:-1]
    
    # Handle special cases
    if s in ('-', '--', '---'):
        return None
    
    try:
        return float(s)
    except ValueError:
        return None


def extract_metadata(file_path: Path) -> Dict[str, str]:
    """Extract metadata from the _METADATA sheet."""
    metadata = {
        'form_code': None,
        'form_title': None,
        'source_file': None,
        'insurer_name': None
    }
    
    try:
        df = pd.read_excel(file_path, sheet_name='_METADATA', header=None, dtype=str)
        for _, row in df.iterrows():
            row_str = ' '.join(row.astype(str).tolist())
            if 'Form Code' in row_str:
                for i, val in enumerate(row):
                    if val and 'Form Code' in str(val):
                        if i + 1 < len(row):
                            metadata['form_code'] = str(row[i + 1]).strip()
            elif 'Form Title' in row_str:
                for i, val in enumerate(row):
                    if val and 'Form Title' in str(val):
                        if i + 1 < len(row):
                            metadata['form_title'] = str(row[i + 1]).strip()
            elif 'Source File' in row_str:
                for i, val in enumerate(row):
                    if val and 'Source File' in str(val):
                        if i + 1 < len(row):
                            metadata['source_file'] = str(row[i + 1]).strip()
            elif 'Insurer' in row_str and 'Name' in row_str:
                for i, val in enumerate(row):
                    if val and ('Insurer' in str(val) or 'Company' in str(val)):
                        if i + 1 < len(row):
                            metadata['insurer_name'] = str(row[i + 1]).strip()
    except Exception as e:
        logger.debug(f"Could not read metadata from {file_path.name}: {e}")
    
    return metadata


# ------------------------------------------------------------------------------
# LOB mapping for consistent naming
# ------------------------------------------------------------------------------
LOB_MAPPING = {
    # Fire
    'FIRE': 'Fire',
    'fire': 'Fire',
    
    # Marine
    'Marine Cargo': 'Marine Cargo',
    'Marine Hull': 'Marine Hull',
    'Total Marine': 'Marine Total',
    
    # Motor
    'Motor OD': 'Motor Own Damage',
    'Motor TP': 'Motor Third Party',
    'Total Motor': 'Motor Total',
    
    # Health
    'Health': 'Health',
    'Personal Accident': 'Personal Accident',
    'Travel Insurance': 'Travel',
    'Total Health': 'Health Total',
    
    # Liability
    'Workmen’s Compensation': 'Workmen\'s Compensation',
    'Workmen’s Compensation/': 'Workmen\'s Compensation',
    'Employer’s liability': 'Employer\'s Liability',
    'Public/Product Liability': 'Public/Product Liability',
    'Public/ Product Liability': 'Public/Product Liability',
    
    # Other
    'Engineering': 'Engineering',
    'Aviation': 'Aviation',
    'Crop Insurance': 'Crop',
    'Credit Insurance': 'Credit',
    'Weather / Crop Insurance': 'Crop',
    
    # Miscellaneous categories
    'Other Miscellaneous segment': 'Other Miscellaneous',
    'Other Liability': 'Other Liability',
    'Specialty': 'Specialty',
    'Home': 'Home',
    'Miscellaneous': 'Miscellaneous',
    'Other Miscellaneous': 'Other Miscellaneous',
    'Total Miscellaneous': 'Miscellaneous Total',
    
    # Grand Total
    'Grand Total': 'Grand Total'
}


def normalize_lob(lob_name: str) -> str:
    """Normalize LOB names to consistent format."""
    if not lob_name or pd.isna(lob_name):
        return 'Unknown'
    
    lob_clean = str(lob_name).strip()
    
    # Direct match
    if lob_clean in LOB_MAPPING:
        return LOB_MAPPING[lob_clean]
    
    # Try case-insensitive match
    for key, value in LOB_MAPPING.items():
        if lob_clean.upper() == key.upper():
            return value
    
    # Handle common variations
    if 'FIRE' in lob_clean.upper():
        return 'Fire'
    elif 'MARINE' in lob_clean.upper():
        if 'CARGO' in lob_clean.upper():
            return 'Marine Cargo'
        elif 'HULL' in lob_clean.upper():
            return 'Marine Hull'
        else:
            return 'Marine'
    elif 'MOTOR' in lob_clean.upper():
        if 'OD' in lob_clean.upper():
            return 'Motor Own Damage'
        elif 'TP' in lob_clean.upper():
            return 'Motor Third Party'
        else:
            return 'Motor'
    elif 'HEALTH' in lob_clean.upper():
        return 'Health'
    elif 'PERSONAL' in lob_clean.upper() and 'ACCIDENT' in lob_clean.upper():
        return 'Personal Accident'
    elif 'TRAVEL' in lob_clean.upper():
        return 'Travel'
    elif 'WORKMEN' in lob_clean.upper():
        return 'Workmen\'s Compensation'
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
# NL-4 Premium Schedule Parser
# ------------------------------------------------------------------------------
class NL4PremiumParser:
    """Parser for NL-4 Premium Schedule."""
    
    # Metrics that appear in the premium schedule
    METRICS = [
        'Gross Direct Premium',
        'Premium on reinsurance accepted',
        'Premium on reinsurance ceded',
        'Net Written Premium',
        'Opening balance of UPR',
        'Closing balance of UPR',
        'Net Earned Premium'
    ]
    
    def parse(self, file_path: Path, metadata: Dict[str, str]) -> List[ExtractedRow]:
        """Parse NL-4 premium schedule."""
        results = []
        
        try:
            # Read all sheets
            excel_file = pd.ExcelFile(file_path)
            
            for sheet_name in excel_file.sheet_names:
                if sheet_name == '_METADATA':
                    continue
                
                df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
                results.extend(self._parse_sheet(df, metadata, sheet_name))
        
        except Exception as e:
            logger.error(f"Error parsing NL-4 {file_path.name}: {e}")
        
        return results
    
    def _parse_sheet(self, df: pd.DataFrame, metadata: Dict[str, str], sheet_name: str) -> List[ExtractedRow]:
        """Parse a single sheet of NL-4."""
        results = []
        
        # Find the header row (contains LOB names)
        lob_row_idx = None
        for i in range(min(20, len(df))):
            row_str = ' '.join(df.iloc[i].astype(str).tolist())
            if any(lob in row_str for lob in ['FIRE', 'Marine', 'Motor', 'Health']):
                lob_row_idx = i
                break
        
        if lob_row_idx is None:
            return results
        
        # Extract LOB columns
        lob_row = df.iloc[lob_row_idx].fillna('').astype(str)
        lob_columns = []
        
        j = 0
        while j < len(lob_row):
            cell = str(lob_row.iloc[j]).strip()
            if cell and cell not in ('nan', 'Particulars', 'Unnamed:'):
                lob_name = normalize_lob(cell)
                
                # Check if next column is empty (YTD column)
                if j + 1 < len(lob_row) and pd.isna(lob_row.iloc[j + 1]):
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
                j += 1
        
        if not lob_columns:
            return results
        
        # Find period row (usually right after LOB row)
        period_row_idx = lob_row_idx + 1
        period_row = df.iloc[period_row_idx].fillna('').astype(str) if period_row_idx < len(df) else []
        
        # Extract period information
        quarter_period = "Q4 2025"
        ytd_period = "YTD 2025"
        
        for col in lob_columns:
            if col['quarter_col'] < len(period_row):
                period_text = str(period_row.iloc[col['quarter_col']]).strip()
                if 'quarter' in period_text.lower() or 'dec' in period_text.lower():
                    quarter_period = self._extract_period(period_text)
            if col['ytd_col'] and col['ytd_col'] < len(period_row):
                period_text = str(period_row.iloc[col['ytd_col']]).strip()
                if 'period' in period_text.lower() or 'ytd' in period_text.lower():
                    ytd_period = self._extract_period(period_text)
        
        # Parse data rows
        data_start = lob_row_idx + 2
        for row_idx in range(data_start, len(df)):
            row = df.iloc[row_idx]
            
            # Get metric name from first column
            metric = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
            if not metric or metric in ('nan', 'None', ''):
                continue
            
            # Check if this is a known metric
            matched_metric = None
            for known_metric in self.METRICS:
                if known_metric.lower() in metric.lower():
                    matched_metric = known_metric
                    break
            
            if not matched_metric:
                continue
            
            # Extract values for each LOB
            for lob_info in lob_columns:
                lob_name = lob_info['name']
                
                # Quarter value
                if lob_info['quarter_col'] < len(row):
                    q_val = clean_number(row.iloc[lob_info['quarter_col']])
                else:
                    q_val = None
                
                # YTD value
                if lob_info['ytd_col'] and lob_info['ytd_col'] < len(row):
                    ytd_val = clean_number(row.iloc[lob_info['ytd_col']])
                else:
                    ytd_val = None
                
                if q_val is not None or ytd_val is not None:
                    row_data = ExtractedRow(
                        insurer_name=metadata.get('insurer_name', 'Unknown'),
                        nl_name=metadata.get('form_title', 'Premium Schedule'),
                        nl_number=metadata.get('form_code', 'NL-4'),
                        line_of_business=lob_name,
                        metric=matched_metric,
                        quarter_value=q_val,
                        ytd_value=ytd_val,
                        quarter_period=quarter_period,
                        ytd_period=ytd_period
                    )
                    results.append(row_data)
        
        return results
    
    def _extract_period(self, period_text: str) -> str:
        """Extract clean period string."""
        period_text = str(period_text).strip()
        
        # Look for year
        year_match = re.search(r'20\d{2}', period_text)
        year = year_match.group(0) if year_match else '2025'
        
        if 'quarter' in period_text.lower():
            return f"Q4 {year}"
        elif 'dec' in period_text.lower() or 'december' in period_text.lower():
            return f"Q4 {year}"
        elif 'ytd' in period_text.lower() or 'period' in period_text.lower():
            return f"YTD {year}"
        
        return period_text


# ------------------------------------------------------------------------------
# NL-5 Claims Schedule Parser
# ------------------------------------------------------------------------------
class NL5ClaimsParser:
    """Parser for NL-5 Claims Schedule."""
    
    # Metrics that appear in the claims schedule
    METRICS = [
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
    
    def parse(self, file_path: Path, metadata: Dict[str, str]) -> List[ExtractedRow]:
        """Parse NL-5 claims schedule."""
        results = []
        
        try:
            excel_file = pd.ExcelFile(file_path)
            
            for sheet_name in excel_file.sheet_names:
                if sheet_name == '_METADATA':
                    continue
                
                df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
                results.extend(self._parse_sheet(df, metadata, sheet_name))
        
        except Exception as e:
            logger.error(f"Error parsing NL-5 {file_path.name}: {e}")
        
        return results
    
    def _parse_sheet(self, df: pd.DataFrame, metadata: Dict[str, str], sheet_name: str) -> List[ExtractedRow]:
        """Parse a single sheet of NL-5."""
        results = []
        
        # Find the header row with LOBs (similar to NL-4)
        lob_row_idx = None
        for i in range(min(20, len(df))):
            row_str = ' '.join(df.iloc[i].astype(str).tolist())
            if any(lob in row_str for lob in ['FIRE', 'Marine', 'Motor', 'Health']):
                lob_row_idx = i
                break
        
        if lob_row_idx is None:
            return results
        
        # Extract LOB columns (similar structure to NL-4)
        lob_row = df.iloc[lob_row_idx].fillna('').astype(str)
        lob_columns = []
        
        j = 0
        while j < len(lob_row):
            cell = str(lob_row.iloc[j]).strip()
            if cell and cell not in ('nan', 'Particulars', 'Unnamed:'):
                lob_name = normalize_lob(cell)
                
                if j + 1 < len(lob_row) and pd.isna(lob_row.iloc[j + 1]):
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
                j += 1
        
        if not lob_columns:
            return results
        
        # Find period row
        period_row_idx = lob_row_idx + 1
        period_row = df.iloc[period_row_idx].fillna('').astype(str) if period_row_idx < len(df) else []
        
        quarter_period = "Q4 2025"
        ytd_period = "YTD 2025"
        
        # Parse data rows
        data_start = lob_row_idx + 2
        for row_idx in range(data_start, len(df)):
            row = df.iloc[row_idx]
            
            # Get metric from first column
            metric = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
            if not metric or metric in ('nan', 'None', ''):
                continue
            
            # Check if this is a known metric
            matched_metric = None
            for known_metric in self.METRICS:
                if known_metric.lower() in metric.lower():
                    matched_metric = known_metric
                    break
            
            if not matched_metric:
                continue
            
            # Extract values for each LOB
            for lob_info in lob_columns:
                lob_name = lob_info['name']
                
                q_val = None
                ytd_val = None
                
                if lob_info['quarter_col'] < len(row):
                    q_val = clean_number(row.iloc[lob_info['quarter_col']])
                
                if lob_info['ytd_col'] and lob_info['ytd_col'] < len(row):
                    ytd_val = clean_number(row.iloc[lob_info['ytd_col']])
                
                if q_val is not None or ytd_val is not None:
                    row_data = ExtractedRow(
                        insurer_name=metadata.get('insurer_name', 'Unknown'),
                        nl_name=metadata.get('form_title', 'Claims Schedule'),
                        nl_number=metadata.get('form_code', 'NL-5'),
                        line_of_business=lob_name,
                        metric=matched_metric,
                        quarter_value=q_val,
                        ytd_value=ytd_val,
                        quarter_period=quarter_period,
                        ytd_period=ytd_period
                    )
                    results.append(row_data)
        
        return results


# ------------------------------------------------------------------------------
# Generic Fallback Parser
# ------------------------------------------------------------------------------
class GenericFallbackParser:
    """Fallback parser for any other NL forms."""
    
    def parse(self, file_path: Path, metadata: Dict[str, str]) -> List[ExtractedRow]:
        """Attempt to extract any data we can."""
        results = []
        
        try:
            excel_file = pd.ExcelFile(file_path)
            
            for sheet_name in excel_file.sheet_names:
                if sheet_name == '_METADATA':
                    continue
                
                df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
                
                # Try to find any numbers and labels
                for col in range(min(5, df.shape[1])):
                    for row_idx in range(len(df)):
                        cell_val = df.iloc[row_idx, col]
                        if isinstance(cell_val, (int, float)) or (isinstance(cell_val, str) and cell_val.replace(',', '').replace('-', '').strip().isdigit()):
                            # Found a number, try to get label from previous column
                            label = ''
                            if col > 0:
                                label = str(df.iloc[row_idx, col - 1]).strip() if pd.notna(df.iloc[row_idx, col - 1]) else ''
                            
                            if label and label not in ('nan', 'None', ''):
                                amt = clean_number(cell_val)
                                if amt is not None:
                                    row_data = ExtractedRow(
                                        insurer_name=metadata.get('insurer_name', 'Unknown'),
                                        nl_name=metadata.get('form_title', 'Unknown Form'),
                                        nl_number=metadata.get('form_code', 'Unknown'),
                                        line_of_business='Unknown',
                                        metric=label[:100],  # Truncate long labels
                                        quarter_value=amt,
                                        ytd_value=None,
                                        quarter_period='Unknown',
                                        ytd_period='Unknown'
                                    )
                                    results.append(row_data)
        
        except Exception as e:
            logger.debug(f"Fallback parsing failed for {file_path.name}: {e}")
        
        return results


# ------------------------------------------------------------------------------
# Main Consolidator
# ------------------------------------------------------------------------------
class NLFormConsolidator:
    """Main consolidator for NL forms."""
    
    def __init__(self, insurer_override: Optional[str] = None):
        self.insurer_override = insurer_override
        self.parsers = {
            'NL-4': NL4PremiumParser(),
            'NL-5': NL5ClaimsParser(),
        }
        self.fallback_parser = GenericFallbackParser()
        
        self.stats = {
            'total_files': 0,
            'nl4_files': 0,
            'nl5_files': 0,
            'other_files': 0,
            'successful': 0,
            'failed': 0,
            'rows_extracted': 0,
            'skipped_no_metadata': 0
        }
    
    def process_folder(self, input_folder: Path, output_file: Path) -> pd.DataFrame:
        """Process all Excel files in folder and produce consolidated output."""
        all_rows = []
        files = list(input_folder.glob('*.xlsx'))
        self.stats['total_files'] = len(files)
        
        logger.info(f"Found {len(files)} Excel files in {input_folder}")
        
        for file_path in tqdm(files, desc="Processing NL forms"):
            rows = self._process_file(file_path)
            if rows:
                all_rows.extend(rows)
                self.stats['successful'] += 1
                self.stats['rows_extracted'] += len(rows)
            else:
                self.stats['failed'] += 1
        
        if not all_rows:
            logger.error("No data extracted. Exiting.")
            return pd.DataFrame()
        
        # Create DataFrame
        df = pd.DataFrame([r.to_dict() for r in all_rows])
        
        # Sort for better readability
        sort_cols = ['Form Number', 'Line of Business', 'Metric']
        df = df.sort_values(by=[c for c in sort_cols if c in df.columns])
        
        # Save to Excel
        df.to_excel(output_file, index=False)
        
        # Also save as CSV for easy import
        csv_file = output_file.with_suffix('.csv')
        df.to_csv(csv_file, index=False)
        
        logger.info(f"✅ Saved {len(df)} rows to:")
        logger.info(f"   Excel: {output_file}")
        logger.info(f"   CSV:   {csv_file}")
        
        self._log_stats()
        return df
    
    def _process_file(self, file_path: Path) -> List[ExtractedRow]:
        """Process a single Excel file."""
        # Extract metadata
        metadata = extract_metadata(file_path)
        form_code = metadata.get('form_code', '')
        
        if not form_code:
            logger.debug(f"{file_path.name}: No form code in metadata, skipping")
            self.stats['skipped_no_metadata'] += 1
            return []
        
        # Override insurer if specified
        if self.insurer_override:
            metadata['insurer_name'] = self.insurer_override
        
        # Select appropriate parser
        if form_code == 'NL-4':
            self.stats['nl4_files'] += 1
            parser = self.parsers['NL-4']
            logger.debug(f"{file_path.name}: Using NL-4 Premium parser")
        elif form_code == 'NL-5':
            self.stats['nl5_files'] += 1
            parser = self.parsers['NL-5']
            logger.debug(f"{file_path.name}: Using NL-5 Claims parser")
        else:
            self.stats['other_files'] += 1
            parser = self.fallback_parser
            logger.debug(f"{file_path.name}: Using fallback parser for {form_code}")
        
        # Parse
        try:
            rows = parser.parse(file_path, metadata)
            if rows:
                logger.debug(f"{file_path.name}: Extracted {len(rows)} rows")
            return rows
        except Exception as e:
            logger.error(f"{file_path.name}: Parser failed – {e}", exc_info=True)
            return []
    
    def _log_stats(self):
        """Log processing statistics."""
        logger.info("=" * 60)
        logger.info("CONSOLIDATION STATISTICS")
        logger.info("=" * 60)
        logger.info(f"Total files processed     : {self.stats['total_files']}")
        logger.info(f"  ├─ NL-4 files           : {self.stats['nl4_files']}")
        logger.info(f"  ├─ NL-5 files           : {self.stats['nl5_files']}")
        logger.info(f"  └─ Other files          : {self.stats['other_files']}")
        logger.info(f"Successfully parsed       : {self.stats['successful']}")
        logger.info(f"Failed to parse           : {self.stats['failed']}")
        logger.info(f"Rows extracted            : {self.stats['rows_extracted']}")
        logger.info(f"Skipped (no metadata)     : {self.stats['skipped_no_metadata']}")
        logger.info("=" * 60)


# ------------------------------------------------------------------------------
# Command Line Interface
# ------------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(
        description='Consolidate NL-4 and NL-5 Excel files into a single master table.',
        formatter_class=argparse.RawDescriptionHelpFormatter
    )
    
    parser.add_argument(
        '-i', '--input',
        required=True,
        help='Input folder containing NL Excel files (e.g., 04b_nl_excel_processed)'
    )
    
    parser.add_argument(
        '-o', '--output',
        default='consolidated_nl_forms.xlsx',
        help='Output Excel file path (default: consolidated_nl_forms.xlsx)'
    )
    
    parser.add_argument(
        '--insurer',
        help='Override insurer name for all files'
    )
    
    parser.add_argument(
        '--log-level',
        default='INFO',
        choices=['DEBUG', 'INFO', 'WARNING', 'ERROR'],
        help='Set logging level (default: INFO)'
    )
    
    args = parser.parse_args()
    
    # Configure logging
    logger.setLevel(getattr(logging, args.log_level.upper()))
    
    # Validate input folder
    input_path = Path(args.input)
    if not input_path.exists():
        logger.error(f"Input folder does not exist: {input_path}")
        return
    
    # Create output directory if needed
    output_path = Path(args.output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    
    # Run consolidator
    logger.info("=" * 60)
    logger.info("NL FORM CONSOLIDATOR - OPTIMIZED FOR NL-4 & NL-5")
    logger.info("=" * 60)
    
    consolidator = NLFormConsolidator(insurer_override=args.insurer)
    consolidator.process_folder(input_path, output_path)


if __name__ == '__main__':
    main()