from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pdfplumber
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt


def add_table_to_word(doc: Document, table_data: list):
    """Add a table to Word document with formatting"""
    if not table_data or len(table_data) == 0:
        return

    rows = len(table_data)
    cols = max(len(row) for row in table_data)

    if cols == 0:
        return

    table = doc.add_table(rows=rows, cols=cols)
    table.style = "Table Grid"

    for i, row in enumerate(table_data):
        for j, cell in enumerate(row):
            if j < cols and cell is not None:
                cell_text = str(cell).strip()
                if cell_text:
                    table.cell(i, j).text = cell_text
                    # Right-align numeric cells for financial fidelity
                    if any(char.isdigit() for char in cell_text):
                        table.cell(i, j).paragraphs[
                            0
                        ].alignment = WD_ALIGN_PARAGRAPH.RIGHT


def pdf_to_word_text(
    pdf_path: Path, output_dir: Path, index: int, metadata: Dict
) -> Tuple[Optional[Path], str, Dict]:
    """Convert text-based PDF to Word maintaining original signature"""
    try:
        doc = Document()
        style = doc.styles["Normal"]
        style.font.name = "Calibri"
        style.font.size = Pt(11)

        with pdfplumber.open(pdf_path) as pdf:
            total_pages = len(pdf.pages)
            metadata["total_pages"] = total_pages

            for page_num, page in enumerate(pdf.pages, 1):
                if page_num > 1:
                    doc.add_page_break()

                # Extract text using layout=True to better mirror PDF visual structure
                text = page.extract_text(layout=True)
                if text:
                    paragraphs = text.split("\n")
                    for para in paragraphs:
                        if para.strip():
                            doc.add_paragraph(para.strip())

                # Extract tables
                tables = page.extract_tables()
                if tables:
                    for table_data in tables:
                        if table_data and any(any(row) for row in table_data):
                            add_table_to_word(doc, table_data)
                            metadata["tables_extracted"] += 1

                metadata["pages_converted"] = page_num

        # --- FIX: Type-safe filename generation ---
        try:
            # Try to treat as integer for padding (e.g., index=1 -> "001")
            word_filename = f"{int(index):03d}_{pdf_path.stem}.docx"
        except (ValueError, TypeError):
            # Fallback for string-based indices (e.g., index="NL-1" -> "NL-1")
            word_filename = f"{index}_{pdf_path.stem}.docx"

        word_path = output_dir / word_filename
        doc.save(word_path)

        metadata.update(
            {
                "success": True,
                "word_path": str(word_path),
                "word_size": word_path.stat().st_size,
            }
        )

        return word_path, f"Converted {metadata['pages_converted']} pages", metadata

    except Exception as e:
        metadata["error"] = str(e)
        return None, f"Text conversion failed: {str(e)}", metadata


def pdf_to_word_high_fidelity(
    pdf_path: Path, output_dir: Path, index: int
) -> Tuple[Optional[Path], str, Dict]:
    """
    Main Entry: High-fidelity PDF to Word conversion.
    Maintains original signature.
    """
    metadata = {
        "pdf_path": str(pdf_path),
        "conversion_mode": "text",
        "pages_converted": 0,
        "tables_extracted": 0,
        "has_scanned_pages": False,
        "success": False,
    }

    try:
        # Assuming text-based; if metadata check is needed, implement here
        return pdf_to_word_text(pdf_path, output_dir, index, metadata)

    except Exception as e:
        metadata["error"] = str(e)
        return None, f"Conversion failed: {str(e)}", metadata
