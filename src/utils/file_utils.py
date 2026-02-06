"""
File utilities for high-fidelity pipeline
"""

import os
import re
from pathlib import Path
from datetime import datetime
from typing import Optional, Tuple
import hashlib
import unicodedata

def create_run_folder(base_dir: str = "runs") -> Path:
    """Create a new run folder with timestamp"""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_folder = Path(base_dir) / f"Run_{timestamp}"
    run_folder.mkdir(parents=True, exist_ok=True)
    
    # Create subdirectories
    subdirs = [
        "00_input",
        "01_downloaded_pdfs", 
        "02_pdf_to_word",
        "03_word_to_excel_raw",
        "04_processed_output",
        "05_logs"
    ]
    
    for subdir in subdirs:
        (run_folder / subdir).mkdir(exist_ok=True)
    
    return run_folder

def safe_filename(name: str, max_length: int = 80, keep_ext: bool = True) -> str:
    """
    Convert any string to a safe filename.
    
    Args:
        name: Original filename or string
        max_length: Maximum length of filename (default 80)
        keep_ext: Whether to preserve file extension
    
    Returns:
        Safe filename string
    """
    if keep_ext and '.' in name:
        name_part, ext = name.rsplit('.', 1)
        ext = '.' + ext
    else:
        name_part = name
        ext = ''
    
    # Normalize unicode characters
    name_part = unicodedata.normalize('NFKD', name_part)
    name_part = name_part.encode('ascii', 'ignore').decode('ascii')
    
    # Remove unsafe characters, keep only alphanumeric, underscores, hyphens, dots
    name_part = re.sub(r'[^\w\s\-\.]', '_', name_part)
    
    # Replace spaces with underscores
    name_part = re.sub(r'\s+', '_', name_part)
    
    # Remove multiple underscores
    name_part = re.sub(r'_+', '_', name_part)
    
    # Trim underscores from start/end
    name_part = name_part.strip('_')
    
    # Truncate to max length
    if len(name_part) > max_length - len(ext):
        name_part = name_part[:max_length - len(ext)]
    
    return name_part + ext

def get_unique_filename(folder: Path, base_name: str, index: int) -> Tuple[Path, str]:
    """
    Generate a unique filename with index prefix.
    
    Args:
        folder: Target directory
        base_name: Base filename
        index: Sequential index
    
    Returns:
        Tuple of (full_path, safe_name)
    """
    # Create safe name
    safe_base = safe_filename(base_name, keep_ext=False)
    safe_name = f"{index:03d}_{safe_base}"
    
    # Check for existing files and append version if needed
    version = 1
    original_safe_name = safe_name
    ext = Path(base_name).suffix if '.' in base_name else ''
    
    while True:
        if ext:
            candidate = folder / f"{safe_name}{ext}"
        else:
            candidate = folder / safe_name
        
        if not candidate.exists():
            return candidate, f"{safe_name}{ext}"
        
        # Append version suffix
        safe_name = f"{original_safe_name}_v{version}"
        version += 1

def calculate_file_hash(file_path: Path, algorithm: str = "md5") -> str:
    """Calculate file hash for verification"""
    hash_func = hashlib.new(algorithm)
    
    with open(file_path, 'rb') as f:
        # Read in chunks for large files
        for chunk in iter(lambda: f.read(4096), b''):
            hash_func.update(chunk)
    
    return hash_func.hexdigest()

def get_file_info(file_path: Path) -> dict:
    """Get file information dictionary"""
    stat = file_path.stat()
    return {
        "path": str(file_path),
        "size_bytes": stat.st_size,
        "size_mb": stat.st_size / (1024 * 1024),
        "created": datetime.fromtimestamp(stat.st_ctime).isoformat(),
        "modified": datetime.fromtimestamp(stat.st_mtime).isoformat(),
        "hash_md5": calculate_file_hash(file_path, "md5")
    }