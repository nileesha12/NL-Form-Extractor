"""
PDF utilities for validation and analysis
"""

import PyPDF2
from pathlib import Path
from typing import Dict, Tuple, Optional
import pdfplumber

def validate_pdf(file_path: Path) -> Tuple[bool, str, Dict]:
    """
    Validate PDF file and extract metadata.
    
    Returns:
        Tuple of (is_valid, message, metadata_dict)
    """
    metadata = {
        "pages": 0,
        "has_text": False,
        "is_scanned": False,
        "has_images": False,
        "file_size": file_path.stat().st_size
    }
    
    # Check file exists and has size
    if not file_path.exists():
        return False, "File does not exist", metadata
    
    if file_path.stat().st_size == 0:
        return False, "File is empty (0 bytes)", metadata
    
    try:
        # Try to open with PyPDF2
        with open(file_path, 'rb') as f:
            pdf_reader = PyPDF2.PdfReader(f)
            metadata["pages"] = len(pdf_reader.pages)
            
            # Check for text content
            text_content = ""
            for page in pdf_reader.pages[:5]:  # Check first 5 pages
                try:
                    text = page.extract_text()
                    if text and len(text.strip()) > 0:
                        text_content += text
                        metadata["has_text"] = True
                except:
                    continue
            
            # If no text found in first 5 pages, likely scanned
            if not metadata["has_text"] and metadata["pages"] > 0:
                metadata["is_scanned"] = True
            
            # Try with pdfplumber for more detailed analysis
            try:
                with pdfplumber.open(file_path) as pdf:
                    for page in pdf.pages[:3]:  # Check first 3 pages
                        # Check for images
                        if page.images:
                            metadata["has_images"] = True
                        
                        # Check text again with pdfplumber
                        text = page.extract_text()
                        if text and len(text.strip()) > 0:
                            metadata["has_text"] = True
                            metadata["is_scanned"] = False
            except:
                pass
            
            return True, "PDF is valid", metadata
            
    except Exception as e:
        return False, f"Invalid PDF: {str(e)}", metadata

def extract_pdf_metadata(file_path: Path) -> Dict:
    """Extract PDF metadata"""
    metadata = {}
    
    try:
        with open(file_path, 'rb') as f:
            pdf_reader = PyPDF2.PdfReader(f)
            
            if pdf_reader.metadata:
                for key, value in pdf_reader.metadata.items():
                    if hasattr(value, 'encode'):
                        metadata[key.replace('/', '')] = value
            
            metadata["Pages"] = len(pdf_reader.pages)
            
            # Try to extract title from first page
            if pdf_reader.pages:
                try:
                    first_page_text = pdf_reader.pages[0].extract_text()[:200]
                    if first_page_text:
                        # Extract potential title (first non-empty line)
                        lines = [line.strip() for line in first_page_text.split('\n') if line.strip()]
                        if lines:
                            metadata["First_Line"] = lines[0]
                except:
                    pass
    
    except Exception:
        pass
    
    return metadata