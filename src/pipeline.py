#!/usr/bin/env python3
"""
Main Pipeline Orchestrator with NL Form Detection
"""

import argparse
import sys
import csv
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Optional, Tuple
import traceback
import shutil

# Import pipeline components
from src.downloaders.link_validator import process_links_file
from src.downloaders.pdf_downloader import download_pdf_for_pipeline
from src.converters.pdf_to_word import pdf_to_word_high_fidelity
from src.converters.word_to_excel import word_to_excel_high_fidelity
from src.nl_form_detector import NLFormDetector, NLForm
from src.utils.logging_utils import PipelineLogger
from src.utils.file_utils import create_run_folder

class HighFidelityPipeline:
    """Main pipeline orchestrator with NL form detection"""
    
    def __init__(self, input_file: Path, base_output_dir: str = "runs", enable_nl_detection: bool = True):
        self.input_file = input_file
        self.run_folder = create_run_folder(base_output_dir)
        self.logger = PipelineLogger(self.run_folder / "05_logs")
        self.enable_nl_detection = enable_nl_detection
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
            "logs": self.run_folder / "05_logs"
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
            
            # Process each valid link
            for link_data in links_data:
                if link_data["is_valid"]:
                    self._process_link(link_data)
                else:
                    self._handle_invalid_link(link_data)
            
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
        """Step 1: Validate all links in input file"""
        print(f"📄 Processing input file: {self.input_file}")
        
        links_data = process_links_file(self.input_file)
        
        valid_count = sum(1 for ld in links_data if ld["is_valid"])
        print(f"✅ Valid links: {valid_count}/{len(links_data)}")
        print(f"📊 PDF links found: {sum(ld['pdf_count'] for ld in links_data)}")
        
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
            "NL_Forms_Detected": 0,
            "NL_Forms_Processed": 0,
            "Processing_Mode": "full_document"
        }
        
        start_time = datetime.now()
        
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
                should_detect_nl = self.enable_nl_detection and self._should_detect_nl_forms(pdf_path)
                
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
                        self._process_full_document(pdf_path, file_index, pdf_url, resolved_url, log_row)
                else:
                    # Process as full document (no NL detection)
                    self._process_full_document(pdf_path, file_index, pdf_url, resolved_url, log_row)
            
        except Exception as e:
            error_msg = f"Processing error: {str(e)}"
            print(f"  💥 {error_msg}")
            log_row["Error_Message"] = error_msg
        
        # Finalize log row
        log_row["End_Time"] = datetime.now().isoformat()
        duration = (datetime.fromisoformat(log_row["End_Time"]) - 
                   datetime.fromisoformat(log_row["Start_Time"])).total_seconds()
        log_row["Duration_Seconds"] = duration
        
        # Write to run log
        self.logger.update_run_log(log_row)
    
    def _should_detect_nl_forms(self, pdf_path: Path) -> bool:
        """Determine if we should try to detect NL forms in this PDF"""
        # Check file size (very small files unlikely to have multiple forms)
        file_size_mb = pdf_path.stat().st_size / (1024 * 1024)
        if file_size_mb < 0.1:
            return False
        
        # Check file name for hints
        filename = pdf_path.name.lower()
        nl_keywords = ["nl-", "form-", "schedule", "annexure", "irda", "insurance", "financial"]
        
        if any(keyword in filename for keyword in nl_keywords):
            return True
        
        # Default to detection for medium/large files
        return file_size_mb > 0.5
    
    def _process_with_nl_detection(self, pdf_path: Path, index: int, 
                                   pdf_url: str, resolved_url: str, 
                                   log_row: Dict) -> Dict:
        """Process PDF with NL form detection and separation"""
        print(f"  🔍 Detecting NL forms...")
        
        result = {
            "forms_detected": 0,
            "forms_processed": 0,
            "forms": []
        }
        
        try:
            # Detect NL forms
            nl_forms = self.nl_detector.detect_nl_forms(pdf_path, analyze_pages=15)
            
            if not nl_forms or len(nl_forms) == 0:
                print(f"    ⚠ No NL forms detected")
                return result
            
            result["forms_detected"] = len(nl_forms)
            result["forms"] = nl_forms
            
            print(f"    ✅ Found {len(nl_forms)} NL forms:")
            for form in nl_forms:
                print(f"      • {form.form_code}: {form.title} "
                      f"(pages {form.start_page}-{form.end_page}, confidence: {form.confidence:.0%})")
            
            # Filter by confidence
            high_confidence_forms = [f for f in nl_forms if f.confidence >= 0.6]
            
            if len(high_confidence_forms) < len(nl_forms):
                print(f"    📊 Keeping {len(high_confidence_forms)} high-confidence forms")
                nl_forms = high_confidence_forms
            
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
                form_num = form_code.replace("NL-", "")
                nl_index = f"{index}_NL{form_num}"
                
                print(f"  📋 Processing {form_code}...")
                
                # Convert NL PDF to Word
                nl_word_path, word_msg, word_metadata = pdf_to_word_high_fidelity(
                    nl_pdf_path, self.paths["nl_word"], nl_index
                )
                
                if not nl_word_path:
                    print(f"    ❌ {form_code} PDF to Word failed: {word_msg}")
                    continue
                
                # Convert NL Word to Excel
                nl_excel_path, excel_msg, excel_metadata = word_to_excel_high_fidelity(
                    nl_word_path, self.paths["nl_excel_raw"], nl_index, 
                    is_nl_form=True, nl_form_code=form_code
                )
                
                if not nl_excel_path:
                    print(f"    ❌ {form_code} Word to Excel failed: {excel_msg}")
                    continue
                
                # Successfully processed NL form
                result["forms_processed"] += 1
                print(f"    ✅ {form_code} processed successfully")
                
                # Log NL form processing
                self._log_nl_form_processing(
                    index, form_code, nl_pdf_path, nl_word_path, 
                    nl_excel_path, resolved_url
                )
            
            return result
            
        except Exception as e:
            print(f"  💥 NL detection error: {str(e)}")
            return result
    
    def _process_full_document(self, pdf_path: Path, index: int, 
                              pdf_url: str, resolved_url: str, 
                              log_row: Dict):
        """Process PDF as a full document (no NL form separation)"""
        print(f"  📄 Processing as full document...")
        
        # Step 3: PDF → Word
        word_path, word_msg, word_metadata = pdf_to_word_high_fidelity(pdf_path, self.paths["word"], index)
        
        if not word_path:
            print(f"    ❌ PDF → Word failed: {word_msg}")
            self._update_log_row_failure(log_row, "pdf_to_word", word_msg)
            return
        
        print(f"    ✅ {word_msg}")
        
        # Step 4: Word → Excel
        excel_path, excel_msg, excel_metadata = word_to_excel_high_fidelity(word_path, self.paths["excel_raw"], index)
        
        if not excel_path:
            print(f"    ❌ Word → Excel failed: {excel_msg}")
            self._update_log_row_failure(log_row, "word_to_excel", excel_msg)
            return
        
        print(f"    ✅ {excel_msg}")
        
        # Update success log
        self._update_log_row_success(
            log_row, pdf_path, word_path, excel_path, excel_path,  # processed same as raw
            {"pages": word_metadata.get("pages_converted", 0)},
            word_metadata, excel_metadata, excel_metadata
        )
        
        print(f"  ✅ Full document processing complete")
    
    def _log_nl_form_processing(self, parent_index: int, form_code: str,
                               pdf_path: Path, word_path: Path,
                               excel_path: Path, resolved_url: str):
        """Create a separate log entry for NL form processing"""
        nl_log_row = {
            "File_Index": f"{parent_index}_{form_code}",
            "Original_Link": f"Extracted from index {parent_index}",
            "Resolved_Link": resolved_url,
            "PDF_Download_Status": "success",
            "PDF_File_Path": str(pdf_path),
            "PDF_File_Size": pdf_path.stat().st_size,
            "PDF_To_Word_Status": "success",
            "Word_File_Path": str(word_path),
            "Word_To_Excel_Status": "success",
            "Raw_Excel_File_Path": str(excel_path),
            "Processed_Status": "success",
            "Processed_File_Path": str(excel_path),
            "Error_Message": "",
            "Start_Time": datetime.now().isoformat(),
            "End_Time": datetime.now().isoformat(),
            "Duration_Seconds": 0,
            "Conversion_Mode": "text",
            "PDF_Pages": 0,
            "Tables_Extracted": 0,
            "NL_Form": form_code,
            "Parent_Index": parent_index
        }
        
        # Save to a separate NL log file
        nl_log_path = self.paths["logs"] / "nl_forms_log.csv"
        
        # Write header if file doesn't exist
        if not nl_log_path.exists():
            with open(nl_log_path, 'w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(nl_log_row.keys())
        
        # Append row
        with open(nl_log_path, 'a', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(nl_log_row.values())
    
    def _update_log_row_success(self, log_row: Dict, pdf_path: Path, word_path: Path,
                              excel_path: Path, processed_path: Path,
                              pdf_metadata: Dict, word_metadata: Dict,
                              excel_metadata: Dict, process_metadata: Dict):
        """Update log row for successful processing"""
        log_row.update({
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
            "PDF_Pages": pdf_metadata.get("pages", 0),
            "Tables_Extracted": excel_metadata.get("tables_converted", 0)
        })
    
    def _update_log_row_failure(self, log_row: Dict, failed_step: str, error_msg: str):
        """Update log row for failed processing"""
        steps = ["pdf_download", "pdf_to_word", "word_to_excel"]
        failed_index = steps.index(failed_step) if failed_step in steps else 0
        
        for i in range(failed_index, len(steps)):
            status_field = {
                "pdf_download": "PDF_Download_Status",
                "pdf_to_word": "PDF_To_Word_Status",
                "word_to_excel": "Word_To_Excel_Status"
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
        
        self.logger.log_step(index, "link_validation", "error", {
            "message": error,
            "url": link_data["original_url"]
        })
        
        self.logger.update_summary("failed_link", {
            "index": index,
            "reason": f"Invalid link: {error}"
        })
        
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
            "PDF_Pages": 0,
            "Tables_Extracted": 0,
            "NL_Forms_Detected": 0,
            "NL_Forms_Processed": 0,
            "Processing_Mode": "invalid_link"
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
        self.logger.log_step(0, "pipeline", "critical_error", {
            "message": "Pipeline crashed",
            "error": str(error)
        })
        self.logger.finalize_summary()

def main():
    """Main entry point"""
    parser = argparse.ArgumentParser(
        description="High-Fidelity PDF → Word → Excel Pipeline with NL Form Detection"
    )
    
    parser.add_argument(
        "--input", "-i",
        required=True,
        help="Input file with URLs (TXT or CSV)"
    )
    
    parser.add_argument(
        "--output", "-o",
        default="runs",
        help="Base output directory for all runs (default: runs)"
    )
    
    parser.add_argument(
        "--no-nl-detection",
        action="store_true",
        help="Disable NL form detection (process as full documents only)"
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
            enable_nl_detection=not args.no_nl_detection
        )
        pipeline.run()
        
    except Exception as e:
        print(f"💥 Failed to initialize pipeline: {str(e)}")
        sys.exit(1)

if __name__ == "__main__":
    main()