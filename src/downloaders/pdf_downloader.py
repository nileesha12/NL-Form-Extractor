#!/usr/bin/env python3
"""
PDF Downloader - Downloads PDFs from URLs in TXT/CSV file
Also provides pipeline-compatible download function
"""

import argparse
import csv
import hashlib
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Tuple, Optional

import requests
import tldextract

# ---------------- Config ----------------
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/123.0 Safari/537.36 NL-AutoBot/2.0")
RETRIES = 3
TIMEOUT = 60

# --------------- Helpers ---------------

def company_slug_from_url(url: str) -> str:
    """Extract company name from URL domain"""
    ext = tldextract.extract(url)
    if ext.domain:
        return ext.domain.lower()
    return "company"

def hash_of(text: str) -> str:
    """Create short hash for filename"""
    return hashlib.md5(text.encode("utf-8")).hexdigest()[:10]

def ensure_dir(p: Path):
    """Ensure directory exists"""
    p.mkdir(parents=True, exist_ok=True)

def parse_input_file(inp: Path) -> List[Dict]:
    """Parse TXT or CSV input file"""
    rows = []
    if inp.suffix.lower() == ".csv":
        with open(inp, newline="", encoding="utf-8") as f:
            r = csv.DictReader(f)
            for row in r:
                if row.get("url"):
                    rows.append(row)
    else:
        with open(inp, encoding="utf-8") as f:
            for line in f:
                u = line.strip()
                if u and not u.startswith("#"):
                    rows.append({"url": u})
    return rows

# ---------- Pipeline-Compatible Function ----------

def download_pdf_for_pipeline(url: str, output_dir: Path, index: int, 
                             company_override: str = None) -> Tuple[Optional[Path], str, Dict]:
    """
    Pipeline-compatible single PDF download function.
    Returns: (file_path, status_message, metadata)
    """
    h = {"User-Agent": UA, "Accept": "application/pdf,*/*"}
    last_err = None
    
    for i in range(RETRIES):
        try:
            with requests.get(url, headers=h, timeout=TIMEOUT, stream=True) as r:
                r.raise_for_status()
                
                # Extract company name
                company = company_override or company_slug_from_url(url)
                url_hash = hash_of(url)
                
                # Get filename from Content-Disposition or URL
                content_disposition = r.headers.get('Content-Disposition', '')
                if 'filename=' in content_disposition:
                    filename = re.findall('filename="?([^"]+)"?', content_disposition)[0]
                    if not filename.lower().endswith('.pdf'):
                        filename += '.pdf'
                else:
                    filename = f"{company}_{url_hash}.pdf"
                
                # Ensure .pdf extension
                if not filename.lower().endswith('.pdf'):
                    filename += '.pdf'
                
                # Generate filename with index
                base_name = f"{index:03d}_{filename}"
                filepath = output_dir / base_name
                
                # Handle duplicates
                counter = 1
                while filepath.exists():
                    name_part = filename.rsplit('.', 1)[0]
                    base_name = f"{index:03d}_{name_part}_v{counter}.pdf"
                    filepath = output_dir / base_name
                    counter += 1
                
                # Download file
                with open(filepath, "wb") as f:
                    for chunk in r.iter_content(chunk_size=8192):
                        if chunk: 
                            f.write(chunk)
                
                # Verify file
                file_size = filepath.stat().st_size
                if file_size == 0:
                    filepath.unlink()
                    raise ValueError("Downloaded file is empty")
                
                # Quick PDF check
                with open(filepath, 'rb') as f:
                    header = f.read(5)
                    if not header.startswith(b'%PDF-'):
                        print(f"Warning: {filename} may not be a valid PDF")
                
                # Return pipeline format
                return filepath, f"Download successful ({file_size:,} bytes)", {
                    "url": url,
                    "filepath": str(filepath),
                    "filename": filename,
                    "company": company,
                    "success": True,
                    "size_bytes": file_size,
                    "download_time": time.time(),
                    "attempts": i + 1
                }
                
        except requests.exceptions.Timeout:
            last_err = "Timeout"
            if i < RETRIES - 1:
                time.sleep(1.5 * (i + 1))
                continue
            
        except requests.exceptions.HTTPError as e:
            last_err = f"HTTP {e.response.status_code}"
            break  # Don't retry HTTP errors
            
        except Exception as e:
            last_err = str(e)
            if i < RETRIES - 1:
                time.sleep(1.5 * (i + 1))
                continue
    
    # If we get here, download failed
    return None, f"Download failed: {last_err}", {
        "url": url,
        "success": False,
        "error": last_err,
        "attempts": RETRIES
    }

# ---------- Original Batch Function ----------

def download_pdf(url: str, outdir: Path, company_override: str = None) -> Dict:
    """Download a single PDF - original batch function"""
    h = {"User-Agent": UA, "Accept": "application/pdf,*/*"}
    last_err = None
    
    for i in range(RETRIES):
        try:
            with requests.get(url, headers=h, timeout=TIMEOUT, stream=True) as r:
                r.raise_for_status()
                
                # Create filename
                company = company_override or company_slug_from_url(url)
                url_hash = hash_of(url)
                
                # Try to get original filename from Content-Disposition
                content_disposition = r.headers.get('Content-Disposition', '')
                if 'filename=' in content_disposition:
                    filename = re.findall('filename="?([^"]+)"?', content_disposition)[0]
                    if not filename.lower().endswith('.pdf'):
                        filename += '.pdf'
                else:
                    # Use URL-based filename
                    filename = f"{company}_{url_hash}.pdf"
                
                # Ensure .pdf extension
                if not filename.lower().endswith('.pdf'):
                    filename += '.pdf'
                
                # Save file
                filepath = outdir / filename
                with open(filepath, "wb") as f:
                    for chunk in r.iter_content(chunk_size=8192):
                        if chunk: 
                            f.write(chunk)
                
                # Verify file is not empty and is PDF
                if filepath.stat().st_size == 0:
                    raise ValueError("Downloaded file is empty")
                
                # Quick PDF check
                with open(filepath, 'rb') as f:
                    header = f.read(5)
                    if not header.startswith(b'%PDF-'):
                        print(f"Warning: {filename} may not be a valid PDF")
                
                return {
                    "url": url,
                    "filepath": str(filepath),
                    "filename": filename,
                    "company": company,
                    "success": True,
                    "size_bytes": filepath.stat().st_size
                }
                
        except Exception as e:
            last_err = e
            time.sleep(1.5 * (i + 1))
    
    return {
        "url": url,
        "success": False,
        "error": str(last_err)
    }

# ---------- Main Function (Standalone Use) ----------

def main():
    """Main function for standalone batch downloading"""
    parser = argparse.ArgumentParser(description="Download PDFs from URLs")
    parser.add_argument("--input", required=True, help="Path to .txt or .csv file with URLs")
    parser.add_argument("--out", default="downloaded_pdfs", help="Output directory (default: downloaded_pdfs)")
    parser.add_argument("--workers", type=int, default=4, help="Parallel downloads (default: 4)")
    parser.add_argument("--log", default="download_log.csv", help="Log file (default: download_log.csv)")
    args = parser.parse_args()
    
    # Setup output directory
    outdir = Path(args.out).resolve()
    ensure_dir(outdir)
    
    # Parse input file
    rows = parse_input_file(Path(args.input))
    if not rows:
        print("No URLs found in input.")
        sys.exit(1)
    
    print(f"Found {len(rows)} URLs to download")
    print(f"Output directory: {outdir}")
    
    results = []
    
    def download_one(row):
        """Wrapper for parallel download"""
        url = row["url"].strip()
        company = row.get("company", "").strip() or None
        return download_pdf(url, outdir, company)
    
    # Download in parallel
    with ThreadPoolExecutor(max_workers=args.workers) as executor:
        futures = [executor.submit(download_one, row) for row in rows]
        
        for i, future in enumerate(as_completed(futures), 1):
            result = future.result()
            results.append(result)
            
            if result["success"]:
                print(f"[{i}/{len(rows)}] ✓ Downloaded: {result['filename']} ({result['size_bytes']:,} bytes)")
            else:
                print(f"[{i}/{len(rows)}] ✗ Failed: {result['url']} - {result.get('error', 'Unknown error')}")
    
    # Save log
    import pandas as pd
    df = pd.DataFrame(results)
    log_path = Path(args.log)
    df.to_csv(log_path, index=False, encoding="utf-8")
    
    # Summary
    successful = sum(1 for r in results if r.get("success", False))
    failed = len(results) - successful
    
    print(f"\n{'='*50}")
    print(f"DOWNLOAD SUMMARY")
    print(f"{'='*50}")
    print(f"Total URLs: {len(results)}")
    print(f"Successful: {successful}")
    print(f"Failed: {failed}")
    print(f"Output directory: {outdir}")
    print(f"Log file: {log_path}")
    
    if failed > 0:
        print(f"\nFailed downloads:")
        for r in results:
            if not r.get("success", False):
                print(f"  - {r['url']}: {r.get('error', 'Unknown error')}")

if __name__ == "__main__":
    main()