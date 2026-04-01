#!/usr/bin/env python3
"""
PDF Downloader - Enhanced with curl_cffi to bypass corporate WAFs (ICICI, HDFC, etc.)
Maintains full compatibility with the Pipeline Orchestrator.
"""

import hashlib
import re
import time
from pathlib import Path
from typing import Dict, List, Tuple, Optional

# Use curl_cffi for browser impersonation
try:
    from curl_cffi import requests
except ImportError:
    import requests
    print("⚠️  curl_cffi not installed. Falling back to standard requests (may be blocked by ICICI/HDFC).")
    print("👉 Fix: pip install curl_cffi")

import tldextract

# ---------------- Config ----------------
# We use Chrome impersonation, so a static UA is less critical, 
# but we provide one for the fallback requests mode.
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
RETRIES = 3
TIMEOUT = 60

# --------------- Helpers ---------------

def company_slug_from_url(url: str) -> str:
    ext = tldextract.extract(url)
    return ext.domain.lower() if ext.domain else "company"

def hash_of(text: str) -> str:
    return hashlib.md5(text.encode("utf-8")).hexdigest()[:10]

# ---------- Pipeline-Compatible Function ----------

def download_pdf_for_pipeline(url: str, output_dir: Path, index: int, 
                              company_override: str = None) -> Tuple[Optional[Path], str, Dict]:
    """
    STRICT PIPELINE COMPATIBILITY: Returns (file_path, status_message, metadata)
    Uses curl_cffi to impersonate Chrome and bypass WAFs.
    """
        
    last_err = None
    
    for i in range(RETRIES):
        try:
            # Use curl_cffi impersonate feature if available
            if 'curl_cffi' in globals():
                # This impersonates Chrome 120's TLS fingerpint and headers
                r = requests.get(
                    url, 
                    impersonate="chrome120", 
                    timeout=TIMEOUT, 
                    allow_redirects=True,
                    verify=False  # Sometimes corporate certs cause issues
                )
            else:
                # Fallback to standard requests
                r = requests.get(url, headers={"User-Agent": UA}, timeout=TIMEOUT)

            r.raise_for_status()

            # Security Check: Ensure we didn't get an HTML "Access Denied" page instead of a PDF
            content_type = r.headers.get("Content-Type", "").lower()
            if "html" in content_type and b"%PDF" not in r.content[:100]:
                last_err = "Blocked by WAF (received HTML instead of PDF)"
                continue

            # Metadata Extraction
            company = company_override or company_slug_from_url(url)
            url_hash = hash_of(url)
            
            # Filename Logic
            content_disposition = r.headers.get('Content-Disposition', '')
            if 'filename=' in content_disposition:
                filename = re.findall('filename="?([^"]+)"?', content_disposition)[0]
            else:
                filename = f"{company}_{url_hash}.pdf"
            
            if not filename.lower().endswith('.pdf'):
                filename += '.pdf'
                
            base_name = f"{index:03d}_{filename}"
            filepath = output_dir / base_name
            
            # Duplicate Handling
            counter = 1
            while filepath.exists():
                name_part = filename.rsplit('.', 1)[0]
                filepath = output_dir / f"{index:03d}_{name_part}_v{counter}.pdf"
                counter += 1
            
            # Save File
            with open(filepath, "wb") as f:
                f.write(r.content)
            
            # Final Validation
            file_size = filepath.stat().st_size
            if file_size < 1000: # Typical error pages are small
                if b"%PDF" not in r.content[:100]:
                    filepath.unlink()
                    last_err = "Invalid PDF content (possibly an error page)"
                    continue

            return filepath, f"Downloaded {file_size:,} bytes", {
                "url": url,
                "filepath": str(filepath),
                "success": True,
                "size_bytes": file_size,
                "attempts": i + 1
            }

        except Exception as e:
            last_err = str(e)
            time.sleep(2 * (i + 1))

    return None, f"Failed: {last_err}", {"url": url, "success": False, "error": last_err}