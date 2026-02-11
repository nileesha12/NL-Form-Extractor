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
    title: str = ""


class NLFormDetector:
    def __init__(self):
        # Captures NL-1, NL-1B, NL-1-B, etc.
        self.nl_pattern = re.compile(
            r"\bNL[-\s]*(\d{1,2}(?:[-\s]*[A-Z])?)\b", re.IGNORECASE
        )

    def _extract_base_number(self, form_str: str) -> Optional[int]:
        match = re.search(r"\d+", form_str)
        return int(match.group()) if match else None

    def _calculate_priority(self, match: re.Match, text: str) -> float:
        """Calculates how likely a match is the ACTUAL form identity of the page."""
        score = 0.0
        pos = match.start()
        context_before = text[max(0, pos - 40) : pos].upper()
        full_match_text = match.group(0).upper()

        if any(
            word in context_before
            for word in ["FORM", "SCHEDULE", "ANNEXURE", "STATEMENT"]
        ):
            score += 100.0
        if any(char.isalpha() for char in full_match_text):
            score += 10.0
        if any(
            ref in context_before for ref in ["SEE", "REFER", "TO", "PER", "LIMITS"]
        ):
            score -= 50.0
        return score

    def detect_nl_forms(self, pdf_path: Path, analyze_pages: int = 0) -> List[NLForm]:
        found_headers = []
        seen_forms = set()

        try:
            with open(pdf_path, "rb") as f:
                reader = PyPDF2.PdfReader(f)
                total_pages = len(reader.pages)
                limit = analyze_pages if analyze_pages > 0 else total_pages

                for i in range(limit):
                    page_num = i + 1
                    text = reader.pages[i].extract_text()
                    if not text:
                        continue

                    all_matches = list(self.nl_pattern.finditer(text))
                    if not all_matches:
                        continue

                    ranked_matches = []
                    for m in all_matches:
                        priority = self._calculate_priority(m, text)
                        ranked_matches.append((priority, m))

                    ranked_matches.sort(key=lambda x: x[0], reverse=True)
                    best_score, best_match = ranked_matches[0]

                    if best_score > -10:
                        raw_code = best_match.group(1)
                        base_num = self._extract_base_number(raw_code)
                        if base_num and base_num not in seen_forms:
                            found_headers.append((page_num, base_num))
                            seen_forms.add(base_num)

                found_headers.sort(key=lambda x: x[0])
                results = []
                for idx, (start, num) in enumerate(found_headers):
                    end = (
                        found_headers[idx + 1][0] - 1
                        if idx + 1 < len(found_headers)
                        else total_pages
                    )
                    results.append(
                        NLForm(
                            form_number=num,
                            start_page=start,
                            end_page=max(start, end),
                            form_code=f"NL-{num}",
                            confidence=1.0,
                        )
                    )
                return results
        except Exception as e:
            print(f"Error during detection: {e}")
            return []

    def split_pdf_by_forms(
        self, pdf_path: Path, output_dir: Path, forms: List[NLForm]
    ) -> Dict[str, Path]:
        """Split PDF into separate files based on detected form ranges."""
        output_files = {}
        output_dir.mkdir(parents=True, exist_ok=True)

        try:
            with open(pdf_path, "rb") as input_file:
                pdf_reader = PyPDF2.PdfReader(input_file)
                for form in forms:
                    pdf_writer = PyPDF2.PdfWriter()
                    # Add pages (0-indexed)
                    for p in range(form.start_page - 1, form.end_page):
                        pdf_writer.add_page(pdf_reader.pages[p])

                    filename = f"NL_{form.form_number:02d}.pdf"
                    out_path = output_dir / filename

                    with open(out_path, "wb") as out_f:
                        pdf_writer.write(out_f)
                    output_files[form.form_code] = out_path

            return output_files
        except Exception as e:
            print(f"Error during split: {e}")
            return {}
