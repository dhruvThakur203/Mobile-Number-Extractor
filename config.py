"""
Configuration settings for Number Extractor
"""

# Processing settings
MAX_WORKERS = 4  # Number of concurrent worker processes
BATCH_SIZE = 5   # Files to process simultaneously
MEMORY_LIMIT_MB = 1024  # Memory limit per worker (1GB)
CHUNK_SIZE = 10000  # Excel chunk size for large files

# OCR Settings (add at the end)
OCR_DPI = 300  # DPI for PDF to image conversion (higher = better quality, slower)
OCR_LANGUAGE = 'eng'  # Tesseract language
ENABLE_OCR_FALLBACK = True  # Auto-use OCR if text extraction fails


# UI settings
WINDOW_WIDTH = 800
WINDOW_HEIGHT = 750
THEME = "flatly"  # ttkbootstrap theme

# File settings
CHECKPOINT_FILE = "extraction_checkpoint.json"
SUPPORTED_EXTENSIONS = [".pdf", ".xlsx", ".xls", ".csv", ".txt", ".docx"]

# File size limits (for safety and performance)
MAX_SINGLE_FILE_SIZE_MB = 200  # Maximum size for a single file
MAX_TOTAL_FILES_SIZE_MB = 800  # Maximum total size for all files combined (safe limit for 4 workers @ 1GB each)
MAX_FILES_COUNT = 100  # Maximum number of files to process at once

# Regex pattern for phone numbers (Indian format: 10 digits starting with 6-9)
# Enhanced pattern to catch all variations
PHONE_PATTERN = r'[6-9]\d{9}'

# Comprehensive patterns for all phone number formats
PHONE_PATTERNS = [
    # Context-aware patterns (after common labels)
    r'(?:Mob|Mobile|Phone|Contact|Call|Tel|Cell)[\s:]+(\+91[-\s.]?)?0?([6-9]\d{9})',
    
    # With country code variations
    r'\+91[-\s.]?[6-9]\d{2}[-\s.]?\d{3}[-\s.]?\d{4}',
    r'(?<!\d)91[-\s.]?[6-9]\d{2}[-\s.]?\d{3}[-\s.]?\d{4}(?!\d)',
    r'0091[-\s.]?[6-9]\d{2}[-\s.]?\d{3}[-\s.]?\d{4}',
    
    # With leading zero (landline style converted)
    r'\b0[6-9]\d{2}[-\s.]?\d{3}[-\s.]?\d{4}\b',
    
    # 10 digits with various separators
    r'\b[6-9]\d{2}[-\s.]\d{3}[-\s.]\d{4}\b',
    r'\b[6-9]\d{2}[-\s.]\d{2}[-\s.]\d{2}[-\s.]\d{3}\b',
    
    # With parentheses
    r'\([6-9]\d{2}\)[-\s.]?\d{3}[-\s.]?\d{4}',
    
    # Space-separated groups
    r'\b[6-9]\d{4}\s+\d{5}\b',
    r'\b[6-9]\d{2}\s+\d{3}\s+\d{4}\b',
    
    # 10 consecutive digits (word boundary)
    r'\b[6-9]\d{9}\b',
    
    # Flexible separator pattern
    r'[6-9]\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d',
]

# Timeouts
FILE_TIMEOUT_SECONDS = 600  # 10 minutes per file max
BATCH_TIMEOUT_SECONDS = 3600  # 1 hour total max

# Retry settings
MAX_RETRIES = 2
RETRY_DELAY_SECONDS = 1