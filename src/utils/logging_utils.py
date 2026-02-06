"""
Logging utilities for the pipeline
"""

import csv
import json
from pathlib import Path
from datetime import datetime
from typing import Dict, List
import pandas as pd

class PipelineLogger:
    """Centralized logging for the pipeline"""
    
    def __init__(self, log_dir: Path):
        self.log_dir = log_dir
        self.run_log_path = log_dir / "run_log.csv"
        self.errors_log_path = log_dir / "errors.log"
        self.summary_path = log_dir / "summary.json"
        
        # Initialize logs
        self._init_run_log()
        self._init_errors_log()
        
        self.start_time = datetime.now()
        self.summary_data = {
            "run_start": self.start_time.isoformat(),
            "total_links": 0,
            "pdf_success": 0,
            "word_success": 0,
            "excel_success": 0,
            "processed_success": 0,
            "failed_links": []
        }
    
    def _init_run_log(self):
        """Initialize run log CSV with headers"""
        headers = [
            "File_Index", "Original_Link", "Resolved_Link", "PDF_Download_Status",
            "PDF_File_Path", "PDF_File_Size", "PDF_To_Word_Status", "Word_File_Path",
            "Word_To_Excel_Status", "Raw_Excel_File_Path", "Processed_Status",
            "Processed_File_Path", "Error_Message", "Start_Time", "End_Time",
            "Duration_Seconds", "Conversion_Mode", "PDF_Pages", "Tables_Extracted"
        ]
        
        with open(self.run_log_path, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(headers)
    
    def _init_errors_log(self):
        """Initialize errors log file"""
        with open(self.errors_log_path, 'w', encoding='utf-8') as f:
            f.write(f"Pipeline Error Log - Started: {datetime.now().isoformat()}\n")
            f.write("=" * 80 + "\n\n")
    
    def log_step(self, file_index: int, step: str, status: str, details: Dict = None):
        """Log a processing step"""
        details = details or {}
        timestamp = datetime.now().isoformat()
        
        log_entry = {
            "timestamp": timestamp,
            "file_index": file_index,
            "step": step,
            "status": status,
            "details": details
        }
        
        # Write to errors log if status is error
        if status.lower() == "error":
            with open(self.errors_log_path, 'a', encoding='utf-8') as f:
                f.write(f"[{timestamp}] Index {file_index} - {step}: {details.get('message', 'Unknown error')}\n")
                if "error" in details:
                    f.write(f"    Error: {details['error']}\n")
                f.write("\n")
        
        return log_entry
    
    def update_run_log(self, row_data: Dict):
        """Update the main run log CSV"""
        # Ensure all required fields exist
        required_fields = [
            "File_Index", "Original_Link", "Resolved_Link", "PDF_Download_Status",
            "PDF_File_Path", "PDF_File_Size", "PDF_To_Word_Status", "Word_File_Path",
            "Word_To_Excel_Status", "Raw_Excel_File_Path", "Processed_Status",
            "Processed_File_Path", "Error_Message", "Start_Time", "End_Time",
            "Duration_Seconds"
        ]
        
        for field in required_fields:
            if field not in row_data:
                row_data[field] = ""
        
        # Write to CSV
        with open(self.run_log_path, 'a', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow([row_data.get(field, "") for field in required_fields])
    
    def update_summary(self, category: str, value = None):
        """Update summary statistics"""
        if category == "total_links":
            self.summary_data["total_links"] += 1
        elif category == "pdf_success":
            self.summary_data["pdf_success"] += 1
        elif category == "word_success":
            self.summary_data["word_success"] += 1
        elif category == "excel_success":
            self.summary_data["excel_success"] += 1
        elif category == "processed_success":
            self.summary_data["processed_success"] += 1
        elif category == "failed_link" and value:
            self.summary_data["failed_links"].append(value)
    
    def finalize_summary(self):
        """Finalize and save summary"""
        end_time = datetime.now()
        duration = (end_time - self.start_time).total_seconds()
        
        self.summary_data.update({
            "run_end": end_time.isoformat(),
            "duration_seconds": duration,
            "duration_minutes": duration / 60,
            "success_rate": (
                self.summary_data["processed_success"] / max(1, self.summary_data["total_links"]) * 100
            )
        })
        
        with open(self.summary_path, 'w', encoding='utf-8') as f:
            json.dump(self.summary_data, f, indent=2, default=str)
        
        return self.summary_data
    
    def get_summary_report(self) -> str:
        """Get a human-readable summary report"""
        report_lines = [
            "=" * 60,
            "PIPELINE PROCESSING SUMMARY",
            "=" * 60,
            f"Run started: {self.start_time.strftime('%Y-%m-%d %H:%M:%S')}",
            f"Total links processed: {self.summary_data['total_links']}",
            "",
            "Success Rates:",
            f"  PDF downloads: {self.summary_data['pdf_success']}/{self.summary_data['total_links']}",
            f"  PDF to Word: {self.summary_data['word_success']}/{self.summary_data['pdf_success']}",
            f"  Word to Excel: {self.summary_data['excel_success']}/{self.summary_data['word_success']}",
            f"  Final processing: {self.summary_data['processed_success']}/{self.summary_data['excel_success']}",
            "",
            f"Overall success rate: {self.summary_data.get('success_rate', 0):.1f}%",
        ]
        
        if self.summary_data["failed_links"]:
            report_lines.extend([
                "",
                "Failed links:",
            ])
            for failed in self.summary_data["failed_links"]:
                report_lines.append(f"  Index {failed.get('index')}: {failed.get('reason')}")
        
        report_lines.extend([
            "",
            "Output location:",
            f"  Run folder: {self.log_dir.parent}",
            f"  Logs: {self.log_dir}",
            "=" * 60
        ])
        
        return "\n".join(report_lines)