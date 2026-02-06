"""
NL Form Detector & Separator for Indian Insurance Company PDFs
Detects and extracts individual NL forms from consolidated PDFs
"""

import re
from pathlib import Path
from typing import List, Dict, Tuple, Optional
import PyPDF2
import pdfplumber
from dataclasses import dataclass

@dataclass
class NLForm:
    """Represents a detected NL Form"""
    form_number: int  # NL-1, NL-2, etc.
    start_page: int   # 1-based page index
    end_page: int     # Inclusive end page
    form_code: str    # "NL-1", "NL-2", etc.
    confidence: float # Detection confidence (0-1)
    title: str = ""   # Form title if detected
    keywords: List[str] = None  # Keywords found in the form
    
    def __post_init__(self):
        if self.keywords is None:
            self.keywords = []

class NLFormDetector:
    """
    Detects NL (Non-Life) insurance forms in PDF documents.
    Handles Indian insurance company financial reports.
    """
    
    def __init__(self):
        # Regex patterns for NL form detection
        self.patterns = {
            # Standard NL patterns
            "nl_standard": re.compile(r'\bNL[-\s]*(\d{1,2}(?:[A-Za-z])?)\b', re.IGNORECASE),
            "nl_with_form": re.compile(r'\bFORM\s*NL[-\s]*(\d{1,2}(?:[A-Za-z])?)\b', re.IGNORECASE),
            "nl_full": re.compile(r'\bNON[-\s]*LIFE[-\s]*FORM[-\s]*(\d{1,2}(?:[A-Za-z])?)\b', re.IGNORECASE),
            
            # Section headers that indicate NL forms
            "section_header": re.compile(r'\b(?:SCHEDULE|ANNEXURE|FORM|STATEMENT)\s+[A-Z]*[-]?(\d{1,2}(?:[A-Za-z])?)\b', re.IGNORECASE),
            
            # Common NL form titles
            "nl_titles": {
                "1": ["REVENUE ACCOUNT", "PREMIUM", "UNDERWRITING"],
                "2": ["PROFIT AND LOSS", "INCOME STATEMENT", "EARNINGS"],
                "3": ["BALANCE SHEET", "FINANCIAL POSITION", "ASSETS AND LIABILITIES"],
                "4": ["PREMIUM SCHEDULE", "PREMIUM DETAILS"],
                "5": ["CLAIMS SCHEDULE", "CLAIMS DETAILS"],
                "6": ["COMMISSION SCHEDULE", "COMMISSION DETAILS"],
                "7": ["OPERATING EXPENSES", "MANAGEMENT EXPENSES"],
                "8": ["SHARE CAPITAL", "CAPITAL STRUCTURE"],
                "9": ["SHAREHOLDING", "SHAREHOLDER PATTERN"],
                "10": ["RESERVE AND SURPLUS", "RESERVES"],
                "11": ["BORROWINGS", "LOANS"],
                "12": ["INVESTMENTS", "INVESTMENT PORTFOLIO"],
                "13": ["LOANS AND ADVANCES"],
                "14": ["FIXED ASSETS", "PROPERTY PLANT EQUIPMENT"],
                "15": ["CASH AND BANK", "BANK BALANCES"],
                "16": ["ADVANCES AND OTHER ASSETS"],
                "17": ["CURRENT LIABILITIES"],
                "18": ["PROVISIONS"],
                "19": ["MISCELLANEOUS EXPENDITURE"],
                "20": ["ANALYTICAL RATIOS", "FINANCIAL RATIOS"],
                "21": ["RELATED PARTY TRANSACTIONS"],
                "22": ["RECEIPT AND PAYMENT"],
                "23": ["SOLVENCY MARGIN", "SOLVENCY"],
                "24": ["SOLVENCY MARGIN TR"],
                "25": ["SOLVENCY MARGIN TABLE"],
                "26": ["SOLVENCY MARGIN TABLE"],
                "27": ["PRODUCT INFORMATION"],
                "28": ["INVESTMENT ASSETS"],
                "29": ["DEBT SECURITIES"],
                "30": ["NON-PERFORMING ASSETS", "NPA"],
                "31": ["INVESTMENT INCOME"],
                "32": ["DOWNGRADED INVESTMENTS"],
                "33": ["REINSURANCE", "RETROCESSION"],
                "34": ["GEOGRAPHICAL DISTRIBUTION"],
                "35": ["BUSINESS RETURNS", "LINE OF BUSINESS"],
                "36": ["CHANNEL-WISE PREMIUM"],
                "37": ["CLAIMS DATA"],
                "38": ["LOSS DEVELOPMENT"],
                "39": ["AGEING OF CLAIMS"],
                "40": ["RESERVED"],
                "41": ["OFFICE INFORMATION"],
                "42": ["KEY MANAGEMENT PERSONS"],
                "43": ["RURAL AND SOCIAL SECTOR"],
                "44": ["MOTOR THIRD PARTY"],
                "45": ["GRIEVANCE DISPOSAL"],
                "46": ["VOTING ACTIVITY"],
                "47": ["HEALTH INSURANCE PROFILE"],
                "48": ["HEALTH SERVICES PARAMETERS"]
            }
        }
    
    def detect_nl_forms(self, pdf_path: Path, analyze_pages: int = 10) -> List[NLForm]:
        """
        Detect NL forms in a PDF document.
        
        Args:
            pdf_path: Path to PDF file
            analyze_pages: Number of pages to analyze deeply (0 = all pages)
        
        Returns:
            List of detected NLForm objects
        """
        forms = []
        
        try:
            # First pass: Quick scan with PyPDF2
            with open(pdf_path, 'rb') as f:
                pdf_reader = PyPDF2.PdfReader(f)
                total_pages = len(pdf_reader.pages)
                
                # Determine pages to analyze deeply
                if analyze_pages == 0 or analyze_pages > total_pages:
                    pages_to_analyze = total_pages
                else:
                    pages_to_analyze = analyze_pages
                
                # Analyze each page
                for page_num in range(pages_to_analyze):
                    page_idx = page_num + 1  # Convert to 1-based
                    
                    try:
                        page_text = pdf_reader.pages[page_num].extract_text()
                        if page_text:
                            forms_on_page = self._detect_forms_on_page(page_text, page_idx)
                            
                            for form in forms_on_page:
                                # Check if this form already exists
                                existing_form = self._find_existing_form(forms, form.form_number)
                                
                                if existing_form:
                                    # Update end page if this page continues the form
                                    if page_idx == existing_form.end_page + 1:
                                        existing_form.end_page = page_idx
                                        existing_form.confidence = max(existing_form.confidence, form.confidence)
                                else:
                                    # New form
                                    forms.append(form)
                    
                    except Exception:
                        continue
            
            # Second pass: Use pdfplumber for more accurate detection
            forms = self._refine_with_pdfplumber(pdf_path, forms)
            
            # Sort by form number
            forms.sort(key=lambda x: self._extract_form_number(x.form_code))
            
            return forms
            
        except Exception as e:
            print(f"Error detecting NL forms: {str(e)}")
            return []
    
    def _detect_forms_on_page(self, page_text: str, page_num: int) -> List[NLForm]:
        """Detect NL forms on a single page"""
        detected_forms = []
        
        # Clean and normalize text
        clean_text = page_text.upper()
        clean_text = re.sub(r'\s+', ' ', clean_text)
        
        # Look for NL form numbers
        for pattern_name, pattern in [
            ("nl_with_form", self.patterns["nl_with_form"]),
            ("nl_standard", self.patterns["nl_standard"]),
            ("nl_full", self.patterns["nl_full"]),
            ("section_header", self.patterns["section_header"])
        ]:
            for match in pattern.finditer(clean_text):
                form_num = match.group(1)
                
                # Convert to integer if possible
                base_num = self._extract_form_number(form_num)
                
                if base_num and 1 <= base_num <= 48:
                    # Calculate confidence based on pattern type
                    confidence = {
                        "nl_with_form": 0.95,
                        "nl_standard": 0.85,
                        "nl_full": 0.90,
                        "section_header": 0.70
                    }.get(pattern_name, 0.5)
                    
                    # Look for title keywords to increase confidence
                    title_confidence = self._check_for_title(clean_text, str(base_num))
                    confidence = max(confidence, title_confidence)
                    
                    # Check if this looks like a form header (not just a reference)
                    if self._looks_like_form_header(match, clean_text):
                        confidence = min(confidence + 0.1, 1.0)
                    
                    # Create form object
                    form = NLForm(
                        form_number=base_num,
                        start_page=page_num,
                        end_page=page_num,
                        form_code=f"NL-{base_num}",
                        confidence=confidence
                    )
                    
                    # Extract title if possible
                    form.title = self._extract_form_title(clean_text, base_num)
                    
                    detected_forms.append(form)
        
        # Remove duplicates (same form number on same page)
        unique_forms = []
        seen = set()
        for form in detected_forms:
            key = (form.form_number, form.start_page)
            if key not in seen:
                seen.add(key)
                unique_forms.append(form)
        
        return unique_forms
    
    def _extract_form_number(self, form_str: str) -> Optional[int]:
        """Extract numeric form number from string"""
        try:
            # Remove any letters (like "NL-1A" -> "1")
            numeric_part = re.sub(r'[^0-9]', '', form_str)
            if numeric_part:
                return int(numeric_part)
        except:
            pass
        return None
    
    def _check_for_title(self, text: str, form_num: str) -> float:
        """Check if text contains keywords for a specific NL form"""
        if form_num in self.patterns["nl_titles"]:
            keywords = self.patterns["nl_titles"][form_num]
            for keyword in keywords:
                if keyword.upper() in text:
                    return 0.9  # High confidence if title keyword found
        return 0.0
    
    def _looks_like_form_header(self, match: re.Match, text: str) -> bool:
        """Check if a match looks like a form header (not just a reference in text)"""
        match_start = match.start()
        
        # Get context before and after the match
        context_start = max(0, match_start - 50)
        context_end = min(len(text), match_start + 100)
        context = text[context_start:context_end]
        
        # Check for header indicators
        header_indicators = [
            "FORM", "SCHEDULE", "ANNEXURE", "STATEMENT",
            "TABLE", "EXHIBIT", "REPORT"
        ]
        
        for indicator in header_indicators:
            if indicator in context:
                return True
        
        return False
    
    def _extract_form_title(self, text: str, form_num: int) -> str:
        """Extract form title from text"""
        if form_num in self.patterns["nl_titles"]:
            keywords = self.patterns["nl_titles"][str(form_num)]
            
            # Look for title near NL references
            nl_pattern = rf'\bNL[-\s]*{form_num}\b'
            nl_matches = list(re.finditer(nl_pattern, text, re.IGNORECASE))
            
            for match in nl_matches:
                # Extract text after NL reference
                start_pos = match.end()
                end_pos = min(start_pos + 200, len(text))
                context = text[start_pos:end_pos]
                
                # Look for known keywords in context
                for keyword in keywords:
                    if keyword.upper() in context:
                        # Extract a reasonable title length
                        title_end = min(start_pos + 100, len(text))
                        title = text[start_pos:title_end].strip()
                        title = re.sub(r'[^\w\s-]', ' ', title)
                        title = ' '.join(title.split()[:10])
                        return title
        
        return f"NL-{form_num} Form"
    
    def _find_existing_form(self, forms: List[NLForm], form_number: int) -> Optional[NLForm]:
        """Find existing form with given number"""
        for form in forms:
            if form.form_number == form_number:
                return form
        return None
    
    def _refine_with_pdfplumber(self, pdf_path: Path, forms: List[NLForm]) -> List[NLForm]:
        """Refine form detection using pdfplumber"""
        refined_forms = []
        
        if not forms:
            return refined_forms
        
        try:
            with pdfplumber.open(pdf_path) as pdf:
                # For each detected form, verify with pdfplumber
                for form in forms:
                    # Sample pages for this form
                    sample_pages = range(max(1, form.start_page - 1), 
                                       min(len(pdf.pages), form.end_page + 2))
                    
                    confirmed = False
                    best_confidence = form.confidence
                    
                    for page_idx in sample_pages:
                        try:
                            page = pdf.pages[page_idx - 1]
                            page_text = page.extract_text()
                            
                            if page_text:
                                # Search for NL form on this page
                                clean_text = page_text.upper()
                                
                                # Check for NL reference
                                nl_pattern = rf'\bNL[-\s]*{form.form_number}\b'
                                if re.search(nl_pattern, clean_text, re.IGNORECASE):
                                    confirmed = True
                                    
                                    # Update start/end pages if needed
                                    if page_idx < form.start_page:
                                        form.start_page = page_idx
                                    if page_idx > form.end_page:
                                        form.end_page = page_idx
                                    
                                    # Increase confidence
                                    best_confidence = max(best_confidence, 0.8)
                        
                        except Exception:
                            continue
                    
                    if confirmed or form.confidence > 0.7:
                        form.confidence = best_confidence
                        refined_forms.append(form)
        
        except Exception:
            return forms  # Return original forms if refinement fails
        
        return refined_forms
    
    def split_pdf_by_forms(self, pdf_path: Path, output_dir: Path, 
                          forms: List[NLForm]) -> Dict[str, Path]:
        """
        Split PDF into separate files for each NL form.
        
        Args:
            pdf_path: Input PDF file
            output_dir: Directory for output PDFs
            forms: List of detected NL forms
        
        Returns:
            Dictionary mapping form codes to output file paths
        """
        output_files = {}
        
        if not forms:
            # If no forms detected, return empty dict
            return output_files
        
        try:
            with open(pdf_path, 'rb') as input_file:
                pdf_reader = PyPDF2.PdfReader(input_file)
                
                for form in forms:
                    # Create PDF writer for this form
                    pdf_writer = PyPDF2.PdfWriter()
                    
                    # Add pages for this form
                    start_idx = form.start_page - 1  # Convert to 0-based
                    end_idx = form.end_page  # Exclusive end
                    
                    for page_num in range(start_idx, end_idx):
                        pdf_writer.add_page(pdf_reader.pages[page_num])
                    
                    # Create output filename
                    safe_title = re.sub(r'[^\w\s-]', '', form.title)
                    safe_title = re.sub(r'\s+', '_', safe_title).strip('_')
                    
                    if not safe_title or len(safe_title) < 3:
                        safe_title = f"NL_{form.form_number:02d}"
                    
                    output_filename = f"{form.form_number:03d}_{safe_title}.pdf"
                    output_path = output_dir / output_filename
                    
                    # Ensure unique filename
                    counter = 1
                    while output_path.exists():
                        output_filename = f"{form.form_number:03d}_{safe_title}_v{counter}.pdf"
                        output_path = output_dir / output_filename
                        counter += 1
                    
                    # Write PDF
                    with open(output_path, 'wb') as output_file:
                        pdf_writer.write(output_file)
                    
                    output_files[form.form_code] = output_path
        
        except Exception as e:
            print(f"Error splitting PDF: {str(e)}")
        
        return output_files