"""
Utility functions for Number Extractor
"""

import os
from pathlib import Path
from typing import List, Tuple
import hashlib


def format_file_size(bytes_size: int) -> str:
    """Convert bytes to human-readable format"""
    for unit in ['B', 'KB', 'MB', 'GB']:
        if bytes_size < 1024.0:
            return f"{bytes_size:.1f} {unit}"
        bytes_size /= 1024.0
    return f"{bytes_size:.1f} TB"


def calculate_file_hash(file_path: Path) -> str:
    """Calculate SHA-256 hash of file"""
    sha256_hash = hashlib.sha256()
    with open(file_path, "rb") as f:
        for byte_block in iter(lambda: f.read(4096), b""):
            sha256_hash.update(byte_block)
    return sha256_hash.hexdigest()


def validate_files(file_paths: List[str], supported_exts: List[str]) -> Tuple[List[str], List[Tuple[str, str]], int]:
    """
    Validate selected files
    Returns: (valid_files, invalid_files, total_size)
    """
    from config import MAX_SINGLE_FILE_SIZE_MB, MAX_TOTAL_FILES_SIZE_MB, MAX_FILES_COUNT
    
    valid_files = []
    invalid_files = []
    total_size = 0
    
    # Check total file count limit
    if len(file_paths) > MAX_FILES_COUNT:
        # Don't fail, just warn - will be handled in UI
        pass
    
    for file_path in file_paths:
        path = Path(file_path)
        
        # Check if file exists
        if not path.exists():
            invalid_files.append((file_path, "File not found"))
            continue
        
        # Check extension
        if path.suffix.lower() not in supported_exts:
            invalid_files.append((file_path, "Unsupported file type"))
            continue
        
        # Check file size
        file_size_mb = path.stat().st_size / (1024 * 1024)
        if file_size_mb > MAX_SINGLE_FILE_SIZE_MB:
            invalid_files.append((file_path, f"File too large ({file_size_mb:.1f}MB > {MAX_SINGLE_FILE_SIZE_MB}MB)"))
            continue
        
        # Check if readable
        try:
            with open(path, 'rb') as f:
                f.read(1)
            valid_files.append(file_path)
            total_size += path.stat().st_size
        except Exception as e:
            invalid_files.append((file_path, f"Cannot read: {str(e)}"))
    
    return valid_files, invalid_files, total_size


def remove_duplicates(numbers: List[str]) -> List[str]:
    """Remove duplicates while preserving order"""
    return list(dict.fromkeys(numbers))


def format_duration(seconds: float) -> str:
    """Format duration in seconds to readable string"""
    if seconds < 60:
        return f"{seconds:.1f}s"
    elif seconds < 3600:
        minutes = int(seconds // 60)
        secs = int(seconds % 60)
        return f"{minutes}m {secs}s"
    else:
        hours = int(seconds // 3600)
        minutes = int((seconds % 3600) // 60)
        return f"{hours}h {minutes}m"