"""
ULTIMATE Phone Number Extractor - Handles ALL Indian mobile formats
Now with: All worksheets support, Old Excel support, OCR for image PDFs
"""

import os
import gc
import sys
import psutil
import multiprocessing as mp
from multiprocessing import Pool, Manager, freeze_support
from pathlib import Path
import time
from typing import List, Tuple, Callable, Optional
import re
import json
from dataclasses import dataclass
from datetime import datetime

if __name__ != '__main__':
    mp.freeze_support()

# PDF Libraries
try:
    import fitz
    USE_PYMUPDF = True
except ImportError:
    try:
        from PyPDF2 import PdfReader
        USE_PYMUPDF = False
    except ImportError:
        USE_PYMUPDF = None

from docx import Document
import pandas as pd
from openpyxl import load_workbook

# OLD EXCEL SUPPORT
try:
    import xlrd
    HAS_XLRD = True
except ImportError:
    HAS_XLRD = False
    print("Warning: xlrd not installed. Old .xls files won't be supported. Install: pip install xlrd")

# OCR SUPPORT
try:
    from pdf2image import convert_from_path
    import pytesseract
    from PIL import Image
    HAS_OCR = True
    
    # Set Tesseract path for Windows (adjust if needed)
    if sys.platform == 'win32':
        tesseract_paths = [
            r'C:\Program Files\Tesseract-OCR\tesseract.exe',
            r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
        ]
        for path in tesseract_paths:
            if os.path.exists(path):
                pytesseract.pytesseract.tesseract_cmd = path
                break
except ImportError:
    HAS_OCR = False
    print("Warning: OCR not available. Install: pip install pdf2image pytesseract Pillow")

# ============= ULTIMATE PHONE NUMBER EXTRACTION =============

class UltimatePhoneExtractor:
    """Ultimate phone number extractor - handles ALL Indian mobile formats"""
    
    PATTERNS = [
        # PRIORITY 0: Multiple numbers separated by delimiters (HIGHEST PRIORITY)
        # These patterns capture multiple numbers in separate groups
        r'([6-9]\d{9})\s*,\s*([6-9]\d{9})',              # 9625891349,9625891344 or 9625891349 , 9625891344
        r'([6-9]\d{9})\s{2,}([6-9]\d{9})',               # 9625891349  9625891344 (2+ spaces)
        r'([6-9]\d{9})/+([6-9]\d{9})',                    # 9625891349/9625891344 or 9625891349//9625891344
        r'([6-9]\d{9})&([6-9]\d{9})',                     # 9625891349&9625891344
        r'([6-9]\d{9})\|([6-9]\d{9})',                   # 9625891349|9625891344 (pipe separator)
        r'([6-9]\d{9});([6-9]\d{9})',                     # 9625891349;9625891344 (semicolon)
        
        # PRIORITY 1: Complete 10-digit in parentheses
        r'\(([6-9]\d{9})\)',
        r'\(\s*([6-9]\d{9})\s*\)',
        
        # PRIORITY 2: Country code formats (including 12-digit with 91 prefix)
        r'\b91([6-9]\d{9})\b',                                    # 919818320379 (12-digit with 91 prefix) ⭐ NEW
        r'\+91[-\s]?([6-9]\d{2})[-\s]?(\d{3})[-\s]?(\d{4})',     # +91 9000000006
        r'\+91[-\s]?([6-9]\d{4})[-\s]?(\d{5})',                   # +91 90000 00007
        r'\+91[-\s]?([6-9]\d)[-\s]?(\d{4})[-\s]?(\d{4})',        # +91 90-0000-0004
        r'\+91[-\s.]?([6-9]\d{9})',                               # +91 9000000006 (no separators)
        r'\(91\)\s*([6-9]\d{9})',                                 # (91) 9000000011
        r'\(\+91\)\s*([6-9]\d{2})[-\s]?(\d{3})[-\s]?(\d{4})',   # (+91) 900-000-0012
        
        # PRIORITY 3: Leading zero formats (CRITICAL - THESE WERE MISSING)
        r'\b0\s*([6-9]\d)[\s](\d{4})[\s](\d{4})',                # 0 90 0000 0002 ⭐ ADDED
        r'\b0\s*([6-9]\d{4})[\s](\d{5})',                         # 0 90000 00009
        r'\b0([6-9]\d{9})\b',                                      # 09000000008
        r'\b0([6-9]\d{2})[-\s.]?(\d{3})[-\s.]?(\d{4})',          # 0900-000-0013
        r'\b91[-\s]*0([6-9]\d{9})\b',                                    # 91 09000000008 ⭐ ADDED 
        r'\b0([6-9]\d{4})-(\d{5})\b',                                    # 090000-00009 ⭐ ADDED
        
        # PRIORITY 4: 2-4-4 formats (CRITICAL - THESE WERE PARTIALLY MISSING)
        r'\b([6-9]\d)[\s](\d{4})[\s](\d{4})\b',                  # 90 0000 0002 ⭐ ADDED
        r'\b([6-9]\d)[-](\d{4})[-](\d{4})\b',                    # 90-0000-0004 ⭐ ADDED
        r'\b([6-9]\d)[.](\d{4})[.](\d{4})\b',                    # 90.0000.0005 ⭐ ADDED
        
        # PRIORITY 5: 5-5 formats (CRITICAL - THESE WERE PARTIALLY MISSING)
        r'\b([6-9]\d{4})[\s](\d{5})\b',
        r'\b([6-9]\d{4})[-](\d{5})\b',
        r'\b([6-9]\d{4})[.](\d{5})\b',

        # PRIORITY 6: 3-3-4 formats
        r'\b([6-9]\d{2})[\s](\d{3})[\s](\d{4})\b',              # 900 000 0012
        r'\b([6-9]\d{2})[-](\d{3})[-](\d{4})\b',                # 900-000-0013
        r'\b([6-9]\d{2})[.](\d{3})[.](\d{4})\b',                # 900.000.0014
        r'\b([6-9]\d{2})[\s/](\d{3})[\s/](\d{4})\b',            # 900/000/0014
        
        # PRIORITY 7: Plain 10-digit
        r'\b([6-9]\d{9})\b',                                      # 9000000000
        
        # PRIORITY 8: Context-aware patterns
        r'(?:Mob|Mobile|Phone|Contact|Call|Tel|Cell|M|Ph|Whatsapp|WA)[\s:.\-]*(\+91[-\s.]?)?0?([6-9]\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d[\s.-]?\d)',
        
        # PRIORITY 9: Flexible catch-all (last resort)
        r'([6-9]\d)[\s.\-/]?(\d)[\s.\-/]?(\d)[\s.\-/]?(\d)[\s.\-/]?(\d)[\s.\-/]?(\d)[\s.\-/]?(\d)[\s.\-/]?(\d)[\s.\-/]?(\d)[\s.\-/]?(\d)',
    ]
    
    @staticmethod
    def normalize_number(phone_str: str) -> Optional[str]:
        """
        Normalize phone number to standard 10-digit format
        STRICT: Only return valid 10-digit Indian mobile numbers
        """
        if isinstance(phone_str, tuple):
            phone_str = ''.join(str(p) for p in phone_str if p)
        
        phone_str = str(phone_str)
        
        # Extract only digits first
        digits = re.sub(r'\D', '', phone_str)
        
        # STRICT VALIDATION: Must be exactly 10 digits after normalization
        if len(digits) == 10 and digits[0] in '6789':
            # Already 10 digits and valid - return as-is
            return digits
        
        elif len(digits) == 11:
            # Could be: 0XXXXXXXXXX or 91XXXXXXXXXX
            if digits[0] == '0' and digits[1] in '6789':
                # Remove leading 0
                normalized = digits[1:]
                if len(normalized) == 10:  # Double-check
                    return normalized
            elif digits[:2] == '91' and digits[2] in '6789':
                # Remove country code
                normalized = digits[2:]
                if len(normalized) == 10:  # Double-check
                    return normalized
        
        elif len(digits) == 12:
            # Could be: 91XXXXXXXXXX (12 digits) or 0091XXXXXXXXXX
            if digits[:2] == '91' and digits[2] in '6789':
                # Remove country code 91
                normalized = digits[2:]
                if len(normalized) == 10:
                    return normalized
            elif digits[:4] == '0091' and digits[4] in '6789':
                # Remove country code 0091
                normalized = digits[4:]
                if len(normalized) == 10:
                    return normalized
        
        elif len(digits) == 13:
            # Could be: +91XXXXXXXXXX (13 digits with + captured as digit in some cases)
            if digits[:2] == '91' and digits[2] in '6789':
                normalized = digits[2:]
                if len(normalized) == 10:
                    return normalized
        
        # REJECT: If we can't normalize to exactly 10 digits
        return None

    @staticmethod
    def extract_all(text: str, debug: bool = False) -> List[str]:
        """Extract ALL phone numbers from text using comprehensive patterns"""
        found_numbers = set()
        
        if debug:
            print(f"\nDEBUG: Processing text (length: {len(text)})")
        
        # Try each pattern
        for i, pattern in enumerate(UltimatePhoneExtractor.PATTERNS):
            try:
                matches = re.findall(pattern, text, re.IGNORECASE | re.MULTILINE)
                
                if debug and matches:
                    print(f"\nPattern {i+1} matched: {len(matches)} results")
                
                for match in matches:
                    # Handle patterns that capture multiple numbers in separate groups
                    if isinstance(match, tuple) and len(match) > 1:
                        # Check if this tuple has multiple valid number groups
                        has_multiple = sum(1 for part in match if part and re.match(r'^[6-9]\d{9}$', str(part))) > 1
                        
                        if has_multiple:
                            # Process each captured group separately
                            for part in match:
                                if part:  # Skip empty groups
                                    normalized = UltimatePhoneExtractor.normalize_number(part)
                                    if normalized and len(normalized) == 10:
                                        found_numbers.add(normalized)
                                        if debug:
                                            print(f"  Normalized (multi): {part} → {normalized}")
                        else:
                            # Single number split across groups (like country code patterns)
                            normalized = UltimatePhoneExtractor.normalize_number(match)
                            if normalized and len(normalized) == 10:
                                found_numbers.add(normalized)
                                if debug:
                                    print(f"  Normalized: {match} → {normalized}")
                    else:
                        # Single match
                        normalized = UltimatePhoneExtractor.normalize_number(match)
                        if normalized and len(normalized) == 10:  # ⭐ EXTRA CHECK
                            found_numbers.add(normalized)
                            if debug:
                                print(f"  Normalized: {match} → {normalized}")
            
            except Exception as e:
                if debug:
                    print(f"Pattern {i+1} error: {e}")
                continue
        
        # FINAL VALIDATION: Remove any invalid numbers that slipped through
        valid_numbers = [num for num in found_numbers if len(num) == 10 and num[0] in '6789']
        
        if debug:
            print(f"\nTotal unique valid numbers: {len(valid_numbers)}")
        
        return sorted(valid_numbers)

    
    @staticmethod
    def extract_with_cleanup(text: str) -> List[str]:
        """Extract numbers after cleaning text"""
        # Clean PDF artifacts
        text = text.replace('\x00', '')
        text = text.replace('\uf0b7', '')
        text = text.replace('\u2022', '')
        text = text.replace('\n', ' ')
        text = re.sub(r'\s+', ' ', text)
        
        return UltimatePhoneExtractor.extract_all(text)


# ============= DATA CLASSES =============

@dataclass
class ExtractionResult:
    file_path: str
    success: bool
    numbers_found: int
    numbers: List[str]
    error: Optional[str]
    duration: float
    memory_peak_mb: float
    pages_processed: int

class MemoryMonitor:
    def __init__(self, max_memory_mb: int = 1024):
        self.max_memory_mb = max_memory_mb
        try:
            self.process = psutil.Process()
        except:
            self.process = None
    
    def check_limit(self) -> Tuple[bool, float]:
        if self.process:
            try:
                mem_mb = self.process.memory_info().rss / (1024 * 1024)
                return mem_mb < self.max_memory_mb, mem_mb
            except:
                pass
        return True, 0.0
    
    def force_gc(self):
        gc.collect()

# ============= FILE EXTRACTORS =============

class StreamingPDFExtractor:
    """PDF extractor with OCR support for image-based PDFs"""
    
    @staticmethod
    def is_image_based_pdf(file_path: Path) -> bool:
        """Check if PDF is image-based"""
        if not USE_PYMUPDF:
            return False
        
        try:
            doc = fitz.open(str(file_path))
            if doc.page_count == 0:
                doc.close()
                return False
            
            # Check first page
            page = doc.load_page(0)
            text = page.get_text("text").strip()
            doc.close()
            
            # If very little text, likely image-based
            return len(text) < 50
        except:
            return False
    
    @staticmethod
    def extract_with_ocr(file_path: Path, progress_callback: Optional[Callable] = None) -> Tuple[List[str], Optional[str], int]:
        """Extract from image-based PDF using OCR"""
        if not HAS_OCR:
            return [], "OCR libraries not installed (install: pip install pdf2image pytesseract Pillow)", 0
        
        numbers = []
        pages_processed = 0
        
        try:
            print(f"Using OCR for: {file_path.name}")
            
            # Convert PDF to images
            images = convert_from_path(str(file_path), dpi=300)
            total_pages = len(images)
            
            for i, image in enumerate(images):
                # OCR configuration
                custom_config = r'--oem 3 --psm 6'
                
                # Extract text
                text = pytesseract.image_to_string(image, lang='eng', config=custom_config)
                
                # Extract numbers
                page_numbers = UltimatePhoneExtractor.extract_with_cleanup(text)
                numbers.extend(page_numbers)
                
                pages_processed += 1
                
                if progress_callback:
                    try:
                        progress_callback(i + 1, total_pages)
                    except:
                        pass
                
                # Free memory
                del image
                if i % 10 == 0:
                    gc.collect()
            
            return numbers, None, pages_processed
            
        except Exception as e:
            return numbers, f"OCR Error: {str(e)}", pages_processed
    
    @staticmethod
    def extract_streaming(file_path: Path, progress_callback: Optional[Callable] = None,
                         memory_limit_mb: int = 512, debug: bool = False) -> Tuple[List[str], Optional[str], int]:
        """Extract numbers from PDF with OCR fallback"""
        
        if USE_PYMUPDF is None:
            return [], "PDF libraries not installed (install PyMuPDF: pip install PyMuPDF)", 0
        
        # Check if image-based PDF
        if StreamingPDFExtractor.is_image_based_pdf(file_path):
            print(f"Detected image-based PDF: {file_path.name}, using OCR...")
            return StreamingPDFExtractor.extract_with_ocr(file_path, progress_callback)
        
        mem_monitor = MemoryMonitor(memory_limit_mb)
        numbers = []
        pages_processed = 0
        
        try:
            if USE_PYMUPDF:
                doc = fitz.open(str(file_path))
                total_pages = doc.page_count
                
                if debug:
                    print(f"\nProcessing PDF: {file_path.name}")
                    print(f"Total pages: {total_pages}")
                
                for page_num in range(total_pages):
                    within_limit, mem_mb = mem_monitor.check_limit()
                    if not within_limit:
                        mem_monitor.force_gc()
                        within_limit, mem_mb = mem_monitor.check_limit()
                        if not within_limit:
                            doc.close()
                            return numbers, f"Memory limit exceeded: {mem_mb:.0f}MB", pages_processed
                    
                    page = doc.load_page(page_num)
                    
                    # Multiple extraction methods
                    text = page.get_text("text")
                    blocks = page.get_text("blocks")
                    block_text = " ".join([block[4] for block in blocks if len(block) > 4])
                    combined_text = text + " " + block_text
                    
                    page_numbers = UltimatePhoneExtractor.extract_with_cleanup(combined_text)
                    numbers.extend(page_numbers)
                    pages_processed += 1
                    
                    if progress_callback:
                        try:
                            progress_callback(page_num + 1, total_pages)
                        except:
                            pass
                    
                    page = None
                    if page_num % 50 == 0:
                        mem_monitor.force_gc()
                
                doc.close()
                
                # If no numbers found, try OCR as fallback
                if len(numbers) == 0 and HAS_OCR:
                    print(f"Text extraction yielded 0 numbers, trying OCR fallback...")
                    return StreamingPDFExtractor.extract_with_ocr(file_path, progress_callback)
            
            else:
                # PyPDF2 fallback
                reader = PdfReader(str(file_path))
                total_pages = len(reader.pages)
                
                for page_num, page in enumerate(reader.pages):
                    within_limit, mem_mb = mem_monitor.check_limit()
                    if not within_limit:
                        mem_monitor.force_gc()
                        within_limit, mem_mb = mem_monitor.check_limit()
                        if not within_limit:
                            return numbers, f"Memory limit exceeded", pages_processed
                    
                    text = page.extract_text() or ""
                    page_numbers = UltimatePhoneExtractor.extract_with_cleanup(text)
                    numbers.extend(page_numbers)
                    pages_processed += 1
                    
                    if progress_callback:
                        try:
                            progress_callback(page_num + 1, total_pages)
                        except:
                            pass
                    
                    if page_num % 50 == 0:
                        mem_monitor.force_gc()
            
            mem_monitor.force_gc()
            return numbers, None, pages_processed
            
        except Exception as e:
            return numbers, str(e), pages_processed

class ChunkedExcelExtractor:
    """Excel extractor with ALL worksheets support and old .xls format"""
    
    @staticmethod
    def extract_from_old_xls(file_path: Path, progress_callback: Optional[Callable] = None) -> Tuple[List[str], Optional[str]]:
        """Extract from old .xls format using xlrd"""
        if not HAS_XLRD:
            return [], "xlrd not installed (install: pip install xlrd)"
        
        numbers = []
        
        try:
            workbook = xlrd.open_workbook(str(file_path))
            total_sheets = workbook.nsheets
            
            print(f"Processing {total_sheets} worksheets from old Excel file: {file_path.name}")
            
            for sheet_index in range(total_sheets):
                sheet = workbook.sheet_by_index(sheet_index)
                print(f"  Worksheet {sheet_index + 1}/{total_sheets}: {sheet.name}")
                
                # Extract from all cells
                for row_idx in range(sheet.nrows):
                    row_text = []
                    for col_idx in range(sheet.ncols):
                        try:
                            cell_value = sheet.cell_value(row_idx, col_idx)
                            if cell_value:
                                row_text.append(str(cell_value))
                        except:
                            continue
                    
                    combined_text = " ".join(row_text)
                    sheet_numbers = UltimatePhoneExtractor.extract_with_cleanup(combined_text)
                    numbers.extend(sheet_numbers)
                
                if progress_callback:
                    try:
                        progress_callback(sheet_index + 1, total_sheets)
                    except:
                        pass
            
            return numbers, None
            
        except Exception as e:
            error_msg = str(e)
            # Check if it's actually an XML-based Excel file with wrong extension
            if "Expected BOF record" in error_msg or "<?xml" in error_msg:
                print(f"Warning: {file_path.name} has .xls extension but is XML-based (Excel 2003 XML). Trying pandas...")
                # Fall back to pandas which can handle Excel 2003 XML format
                try:
                    # Read first few bytes to check format
                    with open(file_path, 'rb') as f:
                        header = f.read(50)
                    
                    # Try different engines based on format
                    sheet_names = None
                    if b'<?xml' in header:
                        # Excel 2003 XML format - pandas doesn't have a direct engine for this
                        # We'll read it as regular XML and extract data
                        print(f"  Detected Excel 2003 XML format, parsing as XML...")
                        import xml.etree.ElementTree as ET
                        
                        try:
                            tree = ET.parse(file_path)
                            root = tree.getroot()
                            
                            # Extract all text content from the XML
                            all_text = []
                            for elem in root.iter():
                                if elem.text and elem.text.strip():
                                    all_text.append(elem.text.strip())
                            
                            combined_text = " ".join(all_text)
                            print(f"  Extracted {len(combined_text)} characters from XML")
                            numbers = UltimatePhoneExtractor.extract_with_cleanup(combined_text)
                            print(f"  Found {len(numbers)} numbers")
                            
                            if progress_callback:
                                try:
                                    progress_callback(1, 1)
                                except:
                                    pass
                            
                            return numbers, None
                            
                        except Exception as xml_error:
                            print(f"  XML parsing failed: {xml_error}")
                            # If XML parsing fails, return error
                            return numbers, f"Excel 2003 XML Error: {str(xml_error)}"
                    
                except Exception as fallback_error:
                    return numbers, f"Excel Error: Could not read file. Error: {str(fallback_error)}"
            
            return numbers, f"Old Excel Error: {error_msg}"
    
    @staticmethod
    def extract_chunked(file_path: Path, progress_callback: Optional[Callable] = None,
                       chunk_size: int = 10000) -> Tuple[List[str], Optional[str]]:
        """Extract from Excel with ALL worksheets support"""
        numbers = []
        
        try:
            # Handle old .xls format
            if file_path.suffix.lower() == '.xls':
                return ChunkedExcelExtractor.extract_from_old_xls(file_path, progress_callback)
            
            # Handle CSV
            if file_path.suffix.lower() == '.csv':
                for chunk_num, chunk in enumerate(pd.read_csv(file_path, chunksize=chunk_size, 
                                                               dtype=str, on_bad_lines='skip')):
                    text = " ".join(chunk.astype(str).fillna("").values.flatten())
                    chunk_numbers = UltimatePhoneExtractor.extract_with_cleanup(text)
                    numbers.extend(chunk_numbers)
                    
                    if progress_callback:
                        try:
                            progress_callback(chunk_num + 1, chunk_num + 1)
                        except:
                            pass
                    
                    del chunk
                    if chunk_num % 5 == 0:
                        gc.collect()
                
                return numbers, None
            
            # Handle modern .xlsx - EXTRACT FROM ALL WORKSHEETS
            wb = load_workbook(file_path, read_only=True, data_only=True)
            total_sheets = len(wb.sheetnames)
            
            print(f"Processing {total_sheets} worksheets from: {file_path.name}")
            
            for sheet_idx, sheet_name in enumerate(wb.sheetnames):
                print(f"  Worksheet {sheet_idx + 1}/{total_sheets}: {sheet_name}")
                ws = wb[sheet_name]
                
                # Extract from all cells
                for row in ws.iter_rows(values_only=True):
                    row_text = []
                    for cell in row:
                        if cell:
                            row_text.append(str(cell))
                    
                    combined_text = " ".join(row_text)
                    sheet_numbers = UltimatePhoneExtractor.extract_with_cleanup(combined_text)
                    numbers.extend(sheet_numbers)
                
                if progress_callback:
                    try:
                        progress_callback(sheet_idx + 1, total_sheets)
                    except:
                        pass
                
                if sheet_idx % 3 == 0:
                    gc.collect()
            
            wb.close()
            return numbers, None
            
        except Exception as e:
            return numbers, str(e)

# ============= WORKER FUNCTION =============

def process_single_file_worker(args: Tuple) -> ExtractionResult:
    """Worker function - MUST be at module level"""
    file_path, worker_id, progress_queue = args
    
    start_time = time.time()
    mem_monitor = MemoryMonitor(max_memory_mb=1024)
    
    path = Path(file_path)
    ext = path.suffix.lower()
    
    numbers = []
    error = None
    pages_processed = 0
    
    def progress_cb(current, total):
        if progress_queue:
            try:
                progress_queue.put({
                    'worker_id': worker_id,
                    'file': path.name,
                    'current': current,
                    'total': total
                })
            except:
                pass
    
    try:
        if ext == ".pdf":
            numbers, error, pages_processed = StreamingPDFExtractor.extract_streaming(
                path, progress_cb, memory_limit_mb=1024, debug=False
            )
        
        elif ext in [".xlsx", ".xls", ".csv"]:
            numbers, error = ChunkedExcelExtractor.extract_chunked(path, progress_cb)
            pages_processed = 1
        
        elif ext == ".txt":
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                text = f.read()
                numbers = UltimatePhoneExtractor.extract_with_cleanup(text)
            pages_processed = 1
        
        elif ext == ".docx":
            doc = Document(path)
            text_parts = [p.text for p in doc.paragraphs]
            full_text = " ".join(text_parts)
            numbers = UltimatePhoneExtractor.extract_with_cleanup(full_text)
            pages_processed = 1
        
        else:
            error = "Unsupported file type"
        
        # Remove duplicates
        numbers = list(dict.fromkeys(numbers))
        
    except Exception as e:
        error = str(e)
    
    finally:
        gc.collect()
    
    duration = time.time() - start_time
    _, peak_mem = mem_monitor.check_limit()
    
    return ExtractionResult(
        file_path=str(file_path),
        success=(error is None),
        numbers_found=len(numbers),
        numbers=numbers,
        error=error,
        duration=duration,
        memory_peak_mb=peak_mem,
        pages_processed=pages_processed
    )

# ============= BATCH PROCESSOR =============

class RobustBatchProcessor:
    """EXE-compatible batch processor with ultimate extraction"""
    
    def __init__(self, max_workers: int = None, checkpoint_file: str = "batch_checkpoint.json"):
        self.max_workers = max_workers or max(1, mp.cpu_count() - 1)
        self.checkpoint_file = checkpoint_file
        self.results: List[ExtractionResult] = []
        self.failed_files: List[str] = []
    
    def save_checkpoint(self, processed_files: List[str], all_numbers: List[str]):
        checkpoint = {
            'timestamp': datetime.now().isoformat(),
            'processed_files': processed_files,
            'numbers': all_numbers,
            'failed_files': self.failed_files
        }
        
        try:
            with open(self.checkpoint_file, 'w') as f:
                json.dump(checkpoint, f, indent=2)
        except Exception as e:
            print(f"Warning: Could not save checkpoint: {e}")
    
    def load_checkpoint(self) -> Optional[dict]:
        try:
            if Path(self.checkpoint_file).exists():
                with open(self.checkpoint_file, 'r') as f:
                    return json.load(f)
        except:
            pass
        return None
    
    def clear_checkpoint(self):
        try:
            Path(self.checkpoint_file).unlink(missing_ok=True)
        except:
            pass
    
    def process_batch(self, file_paths: List[str], 
                     progress_callback: Optional[Callable] = None,
                     batch_size: int = 5) -> Tuple[List[str], List[ExtractionResult]]:
        """Process files with ultimate extraction"""
        
        checkpoint = self.load_checkpoint()
        if checkpoint:
            processed_files = set(checkpoint['processed_files'])
            all_numbers = checkpoint['numbers']
            remaining_files = [f for f in file_paths if f not in processed_files]
            print(f"Resuming from checkpoint: {len(processed_files)} files already processed")
        else:
            remaining_files = file_paths
            all_numbers = []
            processed_files = set()
        
        total_files = len(file_paths)
        
        for batch_start in range(0, len(remaining_files), batch_size):
            batch = remaining_files[batch_start:batch_start + batch_size]
            
            try:
                ctx = mp.get_context('spawn')
                manager = ctx.Manager()
                progress_queue = manager.Queue()
                
                worker_args = [(f, i, progress_queue) for i, f in enumerate(batch)]
                
                with ctx.Pool(processes=min(self.max_workers, len(batch))) as pool:
                    results = pool.map_async(process_single_file_worker, worker_args)
                    batch_results = results.get(timeout=600 * len(batch))
                    
                    for result in batch_results:
                        self.results.append(result)
                        
                        if result.success:
                            all_numbers.extend(result.numbers)
                            processed_files.add(result.file_path)
                        else:
                            self.failed_files.append(result.file_path)
                            print(f"Failed: {Path(result.file_path).name} - {result.error}")
                        
                        if progress_callback:
                            try:
                                progress_callback(len(processed_files), total_files, result)
                            except:
                                pass
                        
                        self.save_checkpoint(list(processed_files), all_numbers)
            
            except Exception as e:
                print(f"Batch processing error: {e}")
            
            gc.collect()
            time.sleep(0.5)
        
        # Remove duplicates
        all_numbers = list(dict.fromkeys(all_numbers))
        
        return all_numbers, self.results
    
    def retry_failed(self, max_retries: int = 2) -> List[str]:
        if not self.failed_files:
            return []
        
        print(f"Retrying {len(self.failed_files)} failed files...")
        retry_numbers = []
        
        for retry_num in range(max_retries):
            files_to_retry = self.failed_files.copy()
            self.failed_files = []
            
            numbers, results = self.process_batch(files_to_retry, batch_size=1)
            retry_numbers.extend(numbers)
            
            if not self.failed_files:
                break
        
        return retry_numbers

# CRITICAL for PyInstaller
if __name__ == "__main__":
    freeze_support()
    
    print("=" * 80)
    print("ULTIMATE Phone Number Extractor Test")
    print("=" * 80)
    print(f"OCR Support: {'✓ Available' if HAS_OCR else '✗ Not Available'}")
    print(f"Old Excel Support: {'✓ Available' if HAS_XLRD else '✗ Not Available'}")
    print("=" * 80)
