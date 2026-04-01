# 1. ALWAYS Standard libraries first
import re
from pathlib import Path
from typing import List, Dict, Tuple
from urllib.parse import urljoin

# 2. Third-party libraries second
try:
    from curl_cffi import requests
except ImportError:
    import requests
    print("⚠️ curl_cffi not found. Run: pip install curl_cffi")

# 3. Your local utilities last
try:
    from utils.html_utils import extract_pdf_links_from_html
except ImportError:
    def extract_pdf_links_from_html(url, html): return [] # Fallback

def validate_and_resolve_link(url: str, index: int) -> Tuple[List[str], Dict]:
    metadata = {
        "original_url": url.strip(),
        "resolved_url": url.strip(),
        "is_valid": False,
        "is_pdf": False,
        "is_html": False,
        "error": "",
        "pdf_urls_found": 0
    }
    
    url = url.strip()
    if not url or url.startswith('#'):
        return [], metadata
    
    try:
        # Using impersonate bypasses ICICI/HDFC blocks
        response = requests.get(
            url, 
            impersonate="chrome120", 
            timeout=30, 
            allow_redirects=True, 
            stream=True
        )
        
        metadata["resolved_url"] = response.url
        ctype = response.headers.get('content-type', '').lower()
        
        if 'pdf' in ctype or metadata["resolved_url"].lower().endswith('.pdf'):
            metadata.update({"is_valid": True, "is_pdf": True, "pdf_urls_found": 1})
            return [metadata["resolved_url"]], metadata
        
        elif 'html' in ctype:
            full_resp = requests.get(url, impersonate="chrome120", timeout=30)
            links = extract_pdf_links_from_html(url, full_resp.text)
            metadata.update({
                "is_valid": len(links) > 0,
                "is_html": True,
                "pdf_urls_found": len(links)
            })
            return links, metadata
            
    except Exception as e:
        metadata["error"] = str(e)
        
    return [], metadata

def process_links_file(input_file: Path) -> List[Dict]:
    links_data = []
    if not input_file.exists():
        return []

    with open(input_file, 'r', encoding='utf-8') as f:
        urls = [line.strip() for line in f if line.strip()]
    
    for idx, url in enumerate(urls, 1):
        pdf_urls, metadata = validate_and_resolve_link(url, idx)
        links_data.append({
            "index": idx,
            "original_url": url,
            "resolved_url": metadata["resolved_url"],
            "is_valid": metadata["is_valid"],
            "pdf_urls": pdf_urls,
            "pdf_count": len(pdf_urls),
            "error": metadata["error"]
        })
    return links_data