"""
HTML utilities for extracting PDF links from web pages
"""

import re
from typing import List, Optional
from urllib.parse import urljoin, urlparse
import requests
from bs4 import BeautifulSoup

def extract_pdf_links_from_html(url: str, html_content: str = None) -> List[str]:
    """
    Extract PDF links from HTML content.
    
    Args:
        url: Base URL for resolving relative links
        html_content: HTML content (if None, will fetch from URL)
    
    Returns:
        List of PDF URLs found in the page
    """
    pdf_links = []
    
    try:
        if html_content is None:
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
            }
            response = requests.get(url, headers=headers, timeout=30)
            response.raise_for_status()
            html_content = response.text
        
        soup = BeautifulSoup(html_content, 'html.parser')
        
        # Find all links
        for link in soup.find_all('a', href=True):
            href = link['href']
            
            # Check if it's a PDF link
            if re.search(r'\.pdf($|\?|#)', href, re.IGNORECASE):
                # Resolve relative URLs
                full_url = urljoin(url, href)
                pdf_links.append(full_url)
        
        # Also check for direct PDF links in meta tags or scripts
        for tag in soup.find_all(['meta', 'script']):
            if tag.get('content'):
                content = tag.get('content')
                pdf_matches = re.findall(r'(https?://[^\s"\']+\.pdf)', content, re.IGNORECASE)
                pdf_links.extend(pdf_matches)
        
        # Remove duplicates while preserving order
        seen = set()
        unique_links = []
        for link in pdf_links:
            if link not in seen:
                seen.add(link)
                unique_links.append(link)
        
        return unique_links
        
    except Exception as e:
        print(f"Error extracting PDF links from {url}: {str(e)}")
        return []