"""
Step 1: Validate links and extract PDF URLs from HTML pages
"""

import re
from typing import List, Dict, Tuple
import requests
from urllib.parse import urlparse
from utils.html_utils import extract_pdf_links_from_html

def validate_and_resolve_link(url: str, index: int) -> Tuple[List[str], Dict]:
    """
    Validate a link and resolve to PDF URLs.
    
    Returns:
        Tuple of (list_of_pdf_urls, metadata_dict)
    """
    metadata = {
        "original_url": url,
        "resolved_url": url,
        "is_valid": False,
        "is_pdf": False,
        "is_html": False,
        "error": "",
        "pdf_urls_found": 0
    }
    
    # Skip blank lines and comments
    url = url.strip()
    if not url or url.startswith('#'):
        metadata["error"] = "Skipped (blank or comment)"
        return [], metadata
    
    try:
        # Resolve redirects
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8'
        }
        
        response = requests.head(url, headers=headers, timeout=30, allow_redirects=True)
        metadata["resolved_url"] = response.url
        
        # Check content type
        content_type = response.headers.get('content-type', '').lower()
        
        if 'pdf' in content_type:
            metadata.update({
                "is_valid": True,
                "is_pdf": True,
                "pdf_urls_found": 1
            })
            return [metadata["resolved_url"]], metadata
        
        elif 'html' in content_type or 'text' in content_type:
            # Fetch full HTML to extract PDF links
            response = requests.get(url, headers=headers, timeout=30)
            response.raise_for_status()
            
            pdf_urls = extract_pdf_links_from_html(url, response.text)
            
            metadata.update({
                "is_valid": len(pdf_urls) > 0,
                "is_html": True,
                "pdf_urls_found": len(pdf_urls)
            })
            
            return pdf_urls, metadata
        
        else:
            metadata["error"] = f"Unsupported content type: {content_type}"
            return [], metadata
    
    except requests.exceptions.Timeout:
        metadata["error"] = "Connection timeout"
        return [], metadata
    except requests.exceptions.ConnectionError:
        metadata["error"] = "Connection failed"
        return [], metadata
    except requests.exceptions.HTTPError as e:
        metadata["error"] = f"HTTP error: {e.response.status_code}"
        return [], metadata
    except Exception as e:
        metadata["error"] = f"Validation error: {str(e)}"
        return [], metadata

def process_links_file(input_file: Path) -> List[Dict]:
    """
    Process an input file containing URLs.
    
    Returns:
        List of dictionaries with link information
    """
    links_data = []
    
    with open(input_file, 'r', encoding='utf-8') as f:
        urls = f.readlines()
    
    for idx, url in enumerate(urls, 1):
        pdf_urls, metadata = validate_and_resolve_link(url, idx)
        
        link_data = {
            "index": idx,
            "original_url": url.strip(),
            "resolved_url": metadata["resolved_url"],
            "is_valid": metadata["is_valid"],
            "is_pdf": metadata["is_pdf"],
            "is_html": metadata["is_html"],
            "pdf_urls": pdf_urls,
            "pdf_count": len(pdf_urls),
            "error": metadata["error"]
        }
        
        links_data.append(link_data)
    
    return links_data