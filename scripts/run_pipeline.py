#!/usr/bin/env python3
"""
High-Fidelity PDF → Word → Excel Pipeline with NL Form Detection
"""

import argparse
import sys
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Optional, Tuple
import traceback
import shutil

# Import pipeline steps
from step1_validate_links import process_links_file
from step2_download_pdfs import download_pdf_with_retry
from step3_pdf_to_word import pdf_to_word_high_fidelity
from step4_word_excel_converter import word_to_excel_high_fidelity
from step5_process_excel import process_excel_file

# Import NL form detector
from nl_form_detector import NLFormDetector, NLForm

# Import utilities
from utils.file_utils import create_run_folder, safe_filename, get_unique_filename
from utils.logging_utils import PipelineLogger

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
            "nl_split": self.run_folder / "01b_nl_separated_pdfs",  # NL forms split from PDFs
            "word": self.run_folder / "02_pdf_to_word",
            "nl_word": self.run_folder / "02b_nl_word_docs",  # NL form Word docs
            "excel_raw": self.run_folder / "03_word_to_excel_raw",
            "nl_excel_raw": self.run_folder / "03b_nl_excel_raw",  # NL form Excel files
            "excel_processed": self.run_folder / "04_processed_output",
            "nl_excel_processed": self.run_folder / "04b_nl_excel_processed",  # Processed NL forms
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
            "Processing_Mode": "full_document"  # or "nl_forms"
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
                pdf_path, pdf_msg, pdf_metadata = self._step2_download_pdf(
                    pdf_url, index, pdf_idx if len(pdf_urls) > 1 else None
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
                        pdf_path, index, pdf_url, resolved_url, log_row
                    )
                    
                    if nl_processing_result["forms_detected"] > 0:
                        log_row["Processing_Mode"] = "nl_forms"
                        log_row["NL_Forms_Detected"] = nl_processing_result["forms_detected"]
                        log_row["NL_Forms_Processed"] = nl_processing_result["forms_processed"]
                        
                        print(f"    ✅ Processed {nl_processing_result['forms_processed']} NL forms")
                    else:
                        # No NL forms detected, process as full document
                        self._process_full_document(pdf_path, index, pdf_url, resolved_url, log_row)
                else:
                    # Process as full document (no NL detection)
                    self._process_full_document(pdf_path, index, pdf_url, resolved_url, log_row)
            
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
        if file_size_mb < 0.1:  # Less than 100KB
            return False
        
        # Check file name for hints
        filename = pdf_path.name.lower()
        nl_keywords = ["nl-", "form-", "schedule", "annexure", "irda", "insurance", "financial"]
        
        if any(keyword in filename for keyword in nl_keywords):
            return True
        
        # Default to detection for medium/large files
        return file_size_mb > 0.5  # Only detect for files > 500KB
    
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
                nl_word_path, word_msg, word_metadata = self._step3_pdf_to_word(
                    nl_pdf_path, nl_index, is_nl_form=True
                )
                
                if not nl_word_path:
                    print(f"    ❌ {form_code} PDF to Word failed: {word_msg}")
                    continue
                
                # Convert NL Word to Excel
                nl_excel_path, excel_msg, excel_metadata = self._step4_word_to_excel(
                    nl_word_path, nl_index, is_nl_form=True
                )
                
                if not nl_excel_path:
                    print(f"    ❌ {form_code} Word to Excel failed: {excel_msg}")
                    continue
                
                # Process NL Excel with metadata
                nl_processed_path, process_msg, process_metadata = self._step5_process_excel(
                    nl_excel_path, nl_index, pdf_url, resolved_url, 
                    is_nl_form=True, nl_form_code=form_code
                )
                
                if nl_processed_path:
                    result["forms_processed"] += 1
                    print(f"    ✅ {form_code} processed successfully")
                    
                    # Log NL form processing
                    self._log_nl_form_processing(
                        index, form_code, nl_pdf_path, nl_word_path, 
                        nl_excel_path, nl_processed_path
                    )
                else:
                    print(f"    ❌ {form_code} Excel processing failed: {process_msg}")
            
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
        word_path, word_msg, word_metadata = self._step3_pdf_to_word(pdf_path, index)
        
        if not word_path:
            print(f"    ❌ PDF → Word failed: {word_msg}")
            self._update_log_row_failure(log_row, "pdf_to_word", word_msg)
            return
        
        print(f"    ✅ {word_msg}")
        
        # Step 4: Word → Excel
        excel_path, excel_msg, excel_metadata = self._step4_word_to_excel(word_path, index)
        
        if not excel_path:
            print(f"    ❌ Word → Excel failed: {excel_msg}")
            self._update_log_row_failure(log_row, "word_to_excel", excel_msg)
            return
        
        print(f"    ✅ {excel_msg}")
        
        # Step 5: Process Excel
        processed_path, process_msg, process_metadata = self._step5_process_excel(
            excel_path, index, pdf_url, resolved_url
        )
        
        if not processed_path:
            print(f"    ❌ Excel processing failed: {process_msg}")
            self._update_log_row_failure(log_row, "excel_processing", process_msg)
            return
        
        print(f"    ✅ {process_msg}")
        
        # Update success log
        self._update_log_row_success(
            log_row, pdf_path, word_path, excel_path, processed_path,
            {"pages": word_metadata.get("pages_converted", 0)},  # pdf_metadata
            word_metadata, excel_metadata, process_metadata
        )
        
        print(f"  ✅ Full document processing complete")
    
    def _step2_download_pdf(self, url: str, index: int, sub_index: int = None) -> tuple:
        """Step 2: Download PDF file"""
        # Adjust index for multiple PDFs from same link
        file_index = index
        if sub_index:
            file_index = int(f"{index}{sub_index:02d}")
        
        pdf_path, status_msg, metadata = download_pdf_with_retry(
            url, self.paths["pdfs"], file_index
        )
        
        if pdf_path:
            self.logger.update_summary("pdf_success")
            return pdf_path, status_msg, metadata
        else:
            self.logger.log_step(index, "pdf_download", "error", {
                "message": status_msg,
                "url": url,
                "error": metadata.get("error", "")
            })
            self.logger.update_summary("failed_link", {
                "index": index,
                "reason": f"PDF download failed: {status_msg}"
            })
            return None, status_msg, metadata
    
    def _step3_pdf_to_word(self, pdf_path: Path, index: int, is_nl_form: bool = False) -> tuple:
        """Step 3: Convert PDF to Word"""
        # Choose output directory
        if is_nl_form:
            output_dir = self.paths["nl_word"]
        else:
            output_dir = self.paths["word"]
        
        word_path, status_msg, metadata = pdf_to_word_high_fidelity(
            pdf_path, output_dir, index
        )
        
        if word_path:
            if not is_nl_form:
                self.logger.update_summary("word_success")
            return word_path, status_msg, metadata
        else:
            self.logger.log_step(index, "pdf_to_word", "error", {
                "message": status_msg,
                "pdf_path": str(pdf_path),
                "error": metadata.get("error", "")
            })
            return None, status_msg, metadata
    
    def _step4_word_to_excel(self, word_path: Path, index: int, is_nl_form: bool = False) -> tuple:
        """Step 4: Convert Word to Excel"""
        # Choose output directory
        if is_nl_form:
            output_dir = self.paths["nl_excel_raw"]
        else:
            output_dir = self.paths["excel_raw"]
        
        excel_path, status_msg, metadata = word_to_excel_high_fidelity(
            word_path, output_dir, index
        )
        
        if excel_path:
            if not is_nl_form:
                self.logger.update_summary("excel_success")
            return excel_path, status_msg, metadata
        else:
            self.logger.log_step(index, "word_to_excel", "error", {
                "message": status_msg,
                "word_path": str(word_path),
                "error": metadata.get("error", "")
            })
            return None, status_msg, metadata
    
    def _step5_process_excel(self, excel_path: Path, index: int, 
                            original_url: str, resolved_url: str,
                            is_nl_form: bool = False, nl_form_code: str = None) -> tuple:
        """Step 5: Process Excel file"""
        # Choose output directory
        if is_nl_form:
            output_dir = self.paths["nl_excel_processed"]
        else:
            output_dir = self.paths["excel_processed"]
        
        # Prepare additional metadata for NL forms
        additional_metadata = None
        if is_nl_form and nl_form_code:
            additional_metadata = {"NL_Form": nl_form_code}
        
        processed_path, status_msg, metadata = process_excel_file(
            excel_path, output_dir, index,
            original_url, resolved_url,
            additional_metadata=additional_metadata
        )
        
        if processed_path:
            if not is_nl_form:
                self.logger.update_summary("processed_success")
            return processed_path, status_msg, metadata
        else:
            self.logger.log_step(index, "excel_processing", "error", {
                "message": status_msg,
                "excel_path": str(excel_path),
                "error": metadata.get("error", "")
            })
            return None, status_msg, metadata
    
    def _log_nl_form_processing(self, parent_index: int, form_code: str,
                               pdf_path: Path, word_path: Path,
                               excel_path: Path, processed_path: Path):
        """Create a separate log entry for NL form processing"""
        nl_log_row = {
            "File_Index": f"{parent_index}_{form_code}",
            "Original_Link": f"Extracted from index {parent_index}",
            "Resolved_Link": form_code,
            "PDF_Download_Status": "success",
            "PDF_File_Path": str(pdf_path),
            "PDF_File_Size": pdf_path.stat().st_size,
            "PDF_To_Word_Status": "success",
            "Word_File_Path": str(word_path),
            "Word_To_Excel_Status": "success",
            "Raw_Excel_File_Path": str(excel_path),
            "Processed_Status": "success",
            "Processed_File_Path": str(processed_path),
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
        # Set all subsequent steps as failed
        steps = ["pdf_download", "pdf_to_word", "word_to_excel", "excel_processing"]
        failed_index = steps.index(failed_step) if failed_step in steps else 0
        
        for i in range(failed_index, len(steps)):
            status_field = {
                "pdf_download": "PDF_Download_Status",
                "pdf_to_word": "PDF_To_Word_Status",
                "word_to_excel": "Word_To_Excel_Status",
                "excel_processing": "Processed_Status"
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
        
        # Add NL-specific summary if enabled
        if self.enable_nl_detection:
            self._print_nl_summary()
        
        # Print duration
        minutes = int(duration // 60)
        seconds = int(duration % 60)
        print(f"Total processing time: {minutes}m {seconds}s")
        
        # Print output locations
        print("\n📁 OUTPUT FOLDER STRUCTURE:")
        print(f"  Run Folder: {self.run_folder}")
        
        # Count items in each directory
        dir_info = []
        for name, path in sorted(self.paths.items()):
            if path.exists():
                # Count files (not directories)
                files = [f for f in path.rglob("*") if f.is_file()]
                dir_info.append((name, len(files)))
        
        # Print in two columns for better readability
        for i in range(0, len(dir_info), 2):
            line = ""
            if i < len(dir_info):
                name1, count1 = dir_info[i]
                line += f"  {name}/: {count1:3d} files"
            if i + 1 < len(dir_info):
                name2, count2 = dir_info[i + 1]
                line += f"    {name2}/: {count2:3d} files"
            print(line)
        
        # Print next steps
        print("\n📊 NEXT STEPS:")
        print(f"  1. Review logs: {self.paths['logs']}")
        print(f"  2. Check processed files: {self.paths['excel_processed']}")
        if self.enable_nl_detection:
            print(f"  3. Check NL forms: {self.paths['nl_excel_processed']}")
        print(f"  4. Open summary: {self.paths['logs'] / 'summary.json'}")
    
    def _print_nl_summary(self):
        """Print NL form processing summary"""
        nl_log_path = self.paths["logs"] / "nl_forms_log.csv"
        
        if nl_log_path.exists():
            try:
                import pandas as pd
                nl_df = pd.read_csv(nl_log_path)
                
                if not nl_df.empty:
                    print(f"\n📊 NL FORM PROCESSING SUMMARY:")
                    print(f"  Total NL forms processed: {len(nl_df)}")
                    
                    # Count by form number
                    if "NL_Form" in nl_df.columns:
                        form_counts = nl_df["NL_Form"].value_counts()
                        print(f"  Forms by type:")
                        for form, count in form_counts.head(10).items():  # Top 10
                            print(f"    {form}: {count}")
                        
                        if len(form_counts) > 10:
                            print(f"    ... and {len(form_counts) - 10} more")
                    
                    print(f"  NL form logs: {nl_log_path}")
            except Exception as e:
                print(f"  ⚠ Could not read NL form logs: {str(e)}")
    
    def _handle_interruption(self):
        """Handle pipeline interruption"""
        print("\n⚠ Pipeline was interrupted")
        print(f"Partial results saved to: {self.run_folder}")
        
        # Save partial summary
        self.logger.finalize_summary()
        print(f"Partial logs saved to: {self.paths['logs']}")
    
    def _handle_error(self, error: Exception):
        """Handle critical pipeline error"""
        print(f"\n💥 Pipeline crashed with error: {str(error)}")
        print(f"Error details saved to logs")
        
        # Log the error
        self.logger.log_step(0, "pipeline", "critical_error", {
            "message": "Pipeline crashed",
            "error": str(error),
            "traceback": traceback.format_exc()
        })
        
        # Save what we have
        self.logger.finalize_summary()
        print(f"Partial results saved to: {self.run_folder}")

def main():
    """Main entry point"""
    parser = argparse.ArgumentParser(
        description="High-Fidelity PDF → Word → Excel Pipeline with NL Form Detection",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --input links.txt
  %(prog)s --input urls.csv --output runs
  %(prog)s --input links.txt --no-nl-detection
  %(prog)s --input links.txt --verbose
        """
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
    
    parser.add_argument(
        "--verbose", "-v",
        action="store_true",
        help="Enable verbose output"
    )
    
    args = parser.parse_args()
    
    # Validate input file
    input_file = Path(args.input)
    if not input_file.exists():
        print(f"❌ Error: Input file not found: {args.input}")
        sys.exit(1)
    
    if input_file.suffix.lower() not in ['.txt', '.csv']:
        print(f"⚠ Warning: Input file should be .txt or .csv, got {input_file.suffix}")
    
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
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    import csv  # Add this import at the top of the function
    main()