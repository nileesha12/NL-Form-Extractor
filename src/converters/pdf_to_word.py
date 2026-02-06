"""
Step 3: High-fidelity PDF to Word conversion
"""

from pathlib import Path
from typing import Tuple, Dict
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pdfplumber
import PyPDF2
from utils.pdf_utils import validate_pdf

def pdf_to_word_high_fidelity(pdf_path: Path, output_dir: Path, index: int) -> Tuple[Optional[Path], str, Dict]:
    """
    Convert PDF to Word with high-fidelity layout preservation.
    
    Returns:
        Tuple of (word_file_path, status_message, metadata)
    """
    metadata = {
        "pdf_path": str(pdf_path),
        "conversion_mode": "text",
        "pages_converted": 0,
        "tables_extracted": 0,
        "has_scanned_pages": False,
        "success": False
    }
    
    try:
        # Validate PDF first
        is_valid, message, pdf_metadata = validate_pdf(pdf_path)
        if not is_valid:
            return None, f"Invalid PDF: {message}", metadata
        
        metadata.update(pdf_metadata)
        
        # Determine conversion mode
        if pdf_metadata.get("is_scanned", False):
            metadata["conversion_mode"] = "scanned"
            return pdf_to_word_ocr(pdf_path, output_dir, index, metadata)
        else:
            return pdf_to_word_text(pdf_path, output_dir, index, metadata)
    
    except Exception as e:
        metadata["error"] = str(e)
        return None, f"Conversion failed: {str(e)}", metadata

def pdf_to_word_text(pdf_path: Path, output_dir: Path, index: int, metadata: Dict) -> Tuple[Optional[Path], str, Dict]:
    """Convert text-based PDF to Word"""
    try:
        # Create Word document
        doc = Document()
        
        # Set default font
        style = doc.styles['Normal']
        style.font.name = 'Calibri'
        style.font.size = Pt(11)
        
        # Process with pdfplumber for high-fidelity extraction
        with pdfplumber.open(pdf_path) as pdf:
            total_pages = len(pdf.pages)
            metadata["total_pages"] = total_pages
            
            for page_num, page in enumerate(pdf.pages, 1):
                # Add page header
                if page_num > 1:
                    doc.add_page_break()
                
                # Extract text with formatting hints
                text = page.extract_text()
                if text:
                    # Try to preserve paragraph structure
                    paragraphs = text.split('\n')
                    for para in paragraphs:
                        if para.strip():
                            p = doc.add_paragraph(para.strip())
                            # Try to detect alignment from text position
                            # This is simplified - in production you'd analyze text bounding boxes
                
                # Extract tables
                tables = page.extract_tables()
                if tables:
                    for table_num, table_data in enumerate(tables, 1):
                        if table_data and len(table_data) > 0 and len(table_data[0]) > 0:
                            add_table_to_word(doc, table_data)
                            metadata["tables_extracted"] += 1
                
                metadata["pages_converted"] = page_num
        
        # Generate output filename
        word_filename = f"{index:03d}_{pdf_path.stem}.docx"
        word_path = output_dir / word_filename
        
        doc.save(word_path)
        metadata.update({
            "success": True,
            "word_path": str(word_path),
            "word_size": word_path.stat().st_size
        })
        
        return word_path, f"Converted {metadata['pages_converted']} pages, extracted {metadata['tables_extracted']} tables", metadata
    
    except Exception as e:
        metadata["error"] = str(e)
        return None, f"Text conversion failed: {str(e)}", metadata

def pdf_to_word_ocr(pdf_path: Path, output_dir: Path, index: int, metadata: Dict) -> Tuple[Optional[Path], str, Dict]:
    """
    Convert scanned PDF to Word using OCR.
    Note: Requires additional dependencies (pytesseract, pdf2image).
    """
    try:
        # Check if OCR dependencies are available
        try:
            import pytesseract
            from pdf2image import convert_from_path
            import tempfile
        except ImportError:
            metadata["error"] = "OCR dependencies not installed"
            return None, "OCR conversion requires pytesseract and pdf2image", metadata
        
        doc = Document()
        style = doc.styles['Normal']
        style.font.name = 'Calibri'
        style.font.size = Pt(11)
        
        # Convert PDF pages to images
        with tempfile.TemporaryDirectory() as temp_dir:
            images = convert_from_path(pdf_path, output_folder=temp_dir)
            
            for page_num, image in enumerate(images, 1):
                if page_num > 1:
                    doc.add_page_break()
                
                # Perform OCR
                text = pytesseract.image_to_string(image)
                
                if text.strip():
                    # Add OCR text
                    p = doc.add_paragraph(f"[OCR Page {page_num}]")
                    p.add_run(text)
                
                metadata["pages_converted"] = page_num
        
        # Save document
        word_filename = f"{index:03d}_{pdf_path.stem}_OCR.docx"
        word_path = output_dir / word_filename
        
        doc.save(word_path)
        metadata.update({
            "success": True,
            "word_path": str(word_path),
            "word_size": word_path.stat().st_size,
            "conversion_mode": "ocr"
        })
        
        return word_path, f"OCR converted {metadata['pages_converted']} pages", metadata
    
    except Exception as e:
        metadata["error"] = str(e)
        return None, f"OCR conversion failed: {str(e)}", metadata

def add_table_to_word(doc: Document, table_data: list):
    """Add a table to Word document with formatting"""
    if not table_data or len(table_data) == 0:
        return
    
    rows = len(table_data)
    cols = max(len(row) for row in table_data)
    
    if cols == 0:
        return
    
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'
    
    for i, row in enumerate(table_data):
        for j, cell in enumerate(row):
            if j < cols and cell is not None:
                cell_text = str(cell).strip()
                if cell_text:
                    table.cell(i, j).text = cell_text
                    
                    # Simple formatting based on cell content
                    if any(char.isdigit() for char in cell_text):
                        # Right-align numeric cells
                        table.cell(i, j).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT