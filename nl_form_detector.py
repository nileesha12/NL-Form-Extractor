import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import PyPDF2


@dataclass
class NLForm:
    form_number: int
    start_page: int
    end_page: int
    form_code: str
    confidence: float
    title: str = ""  # Keep for metadata but not used in filename


class NLFormDetector:
    def __init__(self):
        # Pattern to catch NL forms (NL-1, NL-2-B, NL-4, etc.)
        self.nl_pattern = re.compile(
            r"(?:FORM|FORM NO\.?|FROM)[-\s]*(?:NL[-\s]*|NIL[-\s]*)?(\d{1,2}(?:[-\s]*[A-Za-z&]+)?)",
            re.IGNORECASE
        )

    def _extract_base_number(self, form_str: str) -> Optional[int]:
        """Extract the base number from a form string like '2-B' -> 2"""
        match = re.search(r"\d+", form_str)
        return int(match.group()) if match else None

    def detect_nl_forms(self, pdf_path: Path, analyze_pages: int = 0) -> List[NLForm]:
        """Detect NL forms in the PDF"""
        found_headers = []  # (page_num, form_number, confidence)
        seen_forms = set()

        try:
            with open(pdf_path, "rb") as f:
                reader = PyPDF2.PdfReader(f)
                total_pages = len(reader.pages)
                limit = analyze_pages if analyze_pages > 0 else total_pages

                print(f"    📄 Scanning {total_pages} pages for NL forms...")

                for i in range(limit):
                    page_num = i + 1
                    try:
                        text = reader.pages[i].extract_text()
                        if not text:
                            continue
                    except:
                        continue

                    # Find all NL pattern matches
                    matches = list(self.nl_pattern.finditer(text))
                    
                    for match in matches:
                        form_num_str = match.group(1)
                        base_num = self._extract_base_number(form_num_str)
                        
                        if base_num and base_num not in seen_forms:
                            # Simple confidence: if "FORM" is nearby, higher confidence
                            confidence = 70.0
                            context = text[max(0, match.start()-30):match.end()+30].upper()
                            if "FORM" in context or "SCHEDULE" in context:
                                confidence = 90.0
                            
                            found_headers.append((page_num, base_num, confidence))
                            seen_forms.add(base_num)
                            print(f"    📍 Found NL-{base_num} on page {page_num}")

                # Sort by page number
                found_headers.sort(key=lambda x: x[0])
                
                # Create NLForm objects
                results = []
                for idx, (start, num, conf) in enumerate(found_headers):
                    end = (
                        found_headers[idx + 1][0] - 1
                        if idx + 1 < len(found_headers)
                        else total_pages
                    )
                    
                    results.append(
                        NLForm(
                            form_number=num,
                            start_page=start,
                            end_page=end,
                            form_code=f"NL-{num}",
                            confidence=conf / 100.0,
                            title=""  # Title not needed for filename
                        )
                    )
                
                if results:
                    print(f"    ✅ Detected {len(results)} NL form(s)")
                else:
                    print(f"    ⚠ No NL forms detected")
                
                return results
                
        except Exception as e:
            print(f"    ❌ Error during detection: {e}")
            return []

    def split_pdf_by_forms(
        self, pdf_path: Path, output_dir: Path, forms: List[NLForm]
    ) -> Dict[str, Path]:
        """Split PDF into separate files with just NL number as filename"""
        output_files = {}
        output_dir.mkdir(parents=True, exist_ok=True)

        try:
            with open(pdf_path, "rb") as input_file:
                pdf_reader = PyPDF2.PdfReader(input_file)
                
                for form in forms:
                    pdf_writer = PyPDF2.PdfWriter()
                    
                    # Add pages
                    for p in range(form.start_page - 1, form.end_page):
                        try:
                            pdf_writer.add_page(pdf_reader.pages[p])
                        except Exception as e:
                            continue

                    # SIMPLE FILENAME: Just NL-{number}.pdf
                    filename = f"{form.form_code}.pdf"
                    out_path = output_dir / filename

                    # Handle duplicates
                    counter = 1
                    while out_path.exists():
                        filename = f"{form.form_code}_{counter}.pdf"
                        out_path = output_dir / filename
                        counter += 1

                    with open(out_path, "wb") as out_f:
                        pdf_writer.write(out_f)
                    
                    output_files[form.form_code] = out_path
                    print(f"    ✂ Saved as: {filename}")

            return output_files
            
        except Exception as e:
            print(f"    ❌ Error during split: {e}")
            return {}