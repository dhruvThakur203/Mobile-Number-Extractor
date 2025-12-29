"""
Universal Number Extractor - Main Application (Fixed Layout)
All buttons visible with proper scrolling
"""

import os
import sys
from pathlib import Path
from datetime import datetime
import time
from threading import Thread
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

import ttkbootstrap as tb
import pandas as pd
import multiprocessing
multiprocessing.freeze_support()

# Import our modules
from robustext import RobustBatchProcessor, ExtractionResult
from config import *
from utils import *

class NumberExtractorApp:
    """Main application class"""
    
    def __init__(self, root):
        self.root = root
        self.setup_window()
        
        # State variables
        self.selected_files = []
        self.output_format = tk.StringVar(value='xlsx')
        self.save_location = tk.StringVar(value="")
        self.is_extracting = False
        self.is_paused = False
        
        # Statistics
        self.total_numbers_found = 0
        self.files_processed = 0
        self.start_time = None
        
        # Processing engine
        self.processor = RobustBatchProcessor(
            max_workers=MAX_WORKERS,
            checkpoint_file=CHECKPOINT_FILE
        )
        
        # Build UI
        self.build_ui()
    
    def setup_window(self):
        """Configure main window"""
        self.root.title("📞 Universal Number Extractor")
        self.root.geometry("850x800")
        self.root.resizable(True, True)
        self.root.minsize(800, 750)
    
    def build_ui(self):
        """Build the complete user interface"""
        # Create canvas with scrollbar for overflow content
        canvas = tk.Canvas(self.root)
        scrollbar = tb.Scrollbar(self.root, orient="vertical", command=canvas.yview)
        
        # Main scrollable frame
        scrollable_frame = tb.Frame(canvas, padding=20)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Pack canvas and scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Enable mousewheel scrolling
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        
        # Build all sections
        self.build_header(scrollable_frame)
        self.build_input_section(scrollable_frame)
        self.build_output_section(scrollable_frame)
        self.build_progress_section(scrollable_frame)
        self.build_log_section(scrollable_frame)
        self.build_controls(scrollable_frame)
        self.build_status_bar(scrollable_frame)
    
    def build_header(self, parent):
        """Build header section"""
        tb.Label(parent, text="📞 Universal Number Extractor", 
                font=("Segoe UI", 18, "bold")).pack(pady=(0, 5))
        
        # Capabilities display
        capabilities = []
        try:
            import xlrd
            capabilities.append("✓ Old Excel (.xls)")
        except:
            capabilities.append("✗ Old Excel")
        
        try:
            import pytesseract
            capabilities.append("✓ OCR (Image PDFs)")
        except:
            capabilities.append("✗ OCR")
        
        cap_text = " | ".join(capabilities) + " | ✓ All Worksheets"
        tb.Label(parent, text=cap_text, 
                font=("Segoe UI", 9), bootstyle="info").pack(pady=(0, 3))
        
        tb.Label(parent, text="Extract mobile numbers from PDF, Excel, Word, and Text files", 
                font=("Segoe UI", 10), bootstyle="secondary").pack(pady=(0, 5))
        
        # File size limit info
        limit_text = f"⚠ Limits: Max {MAX_SINGLE_FILE_SIZE_MB}MB per file | {MAX_TOTAL_FILES_SIZE_MB}MB total | {MAX_FILES_COUNT} files max"
        tb.Label(parent, text=limit_text, 
                font=("Segoe UI", 9), bootstyle="warning").pack(pady=(0, 15))
    
    def build_input_section(self, parent):
        """Build file input section"""
        input_frame = tb.Labelframe(parent, text=" Input ", padding=15, bootstyle="primary")
        input_frame.pack(fill="x", pady=(0, 10))
        
        file_info_frame = tb.Frame(input_frame)
        file_info_frame.pack(fill="x")
        
        tb.Button(file_info_frame, text="Select Files", bootstyle="primary-outline", 
                 command=self.browse_files).pack(side="left", padx=(0, 10))
        
        self.file_label = tb.Label(file_info_frame, text="No files selected", font=("Segoe UI", 10))
        self.file_label.pack(side="left", fill="x", expand=True)
        
        self.file_size_label = tb.Label(input_frame, text="Total size: 0 MB", 
                                       font=("Segoe UI", 9), bootstyle="secondary")
        self.file_size_label.pack(anchor="w", pady=(5, 0))
    
    def build_output_section(self, parent):
        """Build output configuration section"""
        output_frame = tb.Labelframe(parent, text=" Output ", padding=15, bootstyle="primary")
        output_frame.pack(fill="x", pady=(0, 10))
        
        format_frame = tb.Frame(output_frame)
        format_frame.pack(fill="x", pady=(0, 10))
        tb.Label(format_frame, text="Format:", font=("Segoe UI", 10)).pack(side="left", padx=(0, 10))
        tb.Radiobutton(format_frame, text="Excel (.xlsx)", variable=self.output_format, 
                      value="xlsx", bootstyle="primary-toolbutton").pack(side="left", padx=5)
        tb.Radiobutton(format_frame, text="Text (.txt)", variable=self.output_format, 
                      value="txt", bootstyle="primary-toolbutton").pack(side="left", padx=5)
        
        save_frame = tb.Frame(output_frame)
        save_frame.pack(fill="x")
        tb.Button(save_frame, text="Choose Save Location", bootstyle="secondary-outline",
                 command=self.choose_save_location).pack(side="left", padx=(0, 10))
        self.save_label = tb.Label(save_frame, textvariable=self.save_location, font=("Segoe UI", 9))
        self.save_label.pack(side="left", fill="x", expand=True)
    
    def build_progress_section(self, parent):
        """Build progress indicators section"""
        progress_frame = tb.Labelframe(parent, text=" Progress ", padding=15, bootstyle="info")
        progress_frame.pack(fill="x", pady=(0, 10))
        
        # Current file progress
        self.current_file_label = tb.Label(progress_frame, text="Current: Ready to start", 
                                          font=("Segoe UI", 11, "bold"), foreground="#2C3E50")
        self.current_file_label.pack(anchor="w", pady=(0, 5))
        
        self.current_progress_bar = tb.Progressbar(progress_frame, mode="determinate", 
                                                   bootstyle="info-striped", length=400)
        self.current_progress_bar.pack(fill="x", pady=(0, 5))
        
        self.current_detail_label = tb.Label(progress_frame, text="0% (0/0 pages)", 
                                            font=("Segoe UI", 10, "bold"), foreground="#34495E")
        self.current_detail_label.pack(anchor="w", pady=(0, 10))
        
        # Overall progress
        tb.Label(progress_frame, text="Overall Progress", 
                font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 5))
        
        self.overall_progress_bar = tb.Progressbar(progress_frame, mode="determinate", 
                                                   bootstyle="success", length=400)
        self.overall_progress_bar.pack(fill="x", pady=(0, 5))
        
        self.overall_detail_label = tb.Label(progress_frame, 
                                            text="0% (0/0 files) | Found: 0 numbers | ETA: --",
                                            font=("Segoe UI", 9))
        self.overall_detail_label.pack(anchor="w")
    
    def build_log_section(self, parent):
        """Build activity log section"""
        log_frame = tb.Labelframe(parent, text=" Activity Log ", padding=10, bootstyle="secondary")
        log_frame.pack(fill="x", pady=(0, 10))
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=6, font=("Consolas", 9), 
                                                  wrap=tk.WORD, state="disabled")
        self.log_text.pack(fill="both", expand=True)
    
    def build_controls(self, parent):
        """Build control buttons - ALWAYS VISIBLE"""
        btn_container = tb.Labelframe(parent, text=" Controls ", padding=15, bootstyle="success")
        btn_container.pack(fill="x", pady=(0, 10))
        
        btn_frame = tb.Frame(btn_container)
        btn_frame.pack(fill="x")
        
        self.start_btn = tb.Button(btn_frame, text="▶ Start Extraction", bootstyle="success",
                                   width=18, command=self.start_extraction)
        self.start_btn.pack(side="left", padx=5)
        
        self.pause_btn = tb.Button(btn_frame, text="⏸ Pause", bootstyle="warning", 
                                   width=12, state="disabled", command=self.toggle_pause)
        self.pause_btn.pack(side="left", padx=5)
        
        self.cancel_btn = tb.Button(btn_frame, text="⏹ Cancel", bootstyle="danger",
                                    width=12, state="disabled", command=self.cancel_extraction)
        self.cancel_btn.pack(side="left", padx=5)
        
        self.dry_run_btn = tb.Button(btn_frame, text="🔍 Dry Run", bootstyle="info-outline",
                                     width=12, command=self.run_dry_run)
        self.dry_run_btn.pack(side="left", padx=5)
        
        tb.Button(btn_frame, text="Exit", bootstyle="secondary",
                 width=10, command=self.root.quit).pack(side="right", padx=5)
    
    def build_status_bar(self, parent):
        """Build status bar at bottom"""
        self.status_label = tb.Label(parent, text="✓ Ready to start", anchor="w", 
                                    font=("Segoe UI", 12, "bold"), 
                                    bootstyle="inverse-primary",
                                    padding=15)
        self.status_label.pack(fill="x")
    
    # Event handlers
    
    def browse_files(self):
        """Handle file selection"""
        files = filedialog.askopenfilenames(
            title='Select files',
            filetypes=[
                ("Supported files", " ".join(f"*{ext}" for ext in SUPPORTED_EXTENSIONS)),
                ("All files", "*.*")
            ]
        )
        
        if files:
            # Check file count limit first
            if len(files) > MAX_FILES_COUNT:
                messagebox.showwarning(
                    "Too Many Files",
                    f"You selected {len(files)} files, but the limit is {MAX_FILES_COUNT} files.\n\n"
                    f"Please select fewer files to ensure optimal performance."
                )
                return
            
            # Validate files
            valid_files, invalid_files, total_size = validate_files(list(files), SUPPORTED_EXTENSIONS)
            
            # Check total size limit
            total_size_mb = total_size / (1024 * 1024)
            if total_size_mb > MAX_TOTAL_FILES_SIZE_MB:
                messagebox.showwarning(
                    "Files Too Large",
                    f"Total file size is {total_size_mb:.1f}MB, but the safe limit is {MAX_TOTAL_FILES_SIZE_MB}MB.\n\n"
                    f"Please select fewer or smaller files to ensure stable processing."
                )
                return
            
            self.selected_files = valid_files
            self.file_label.config(text=f"{len(valid_files)} file(s) selected")
            
            # Color-code size warning
            size_color = "success" if total_size_mb < MAX_TOTAL_FILES_SIZE_MB * 0.8 else "warning"
            self.file_size_label.config(
                text=f"Total size: {format_file_size(total_size)} / {MAX_TOTAL_FILES_SIZE_MB}MB limit",
                bootstyle=size_color
            )
            
            self.log_message(f"Selected {len(valid_files)} file(s), {format_file_size(total_size)} total")
            
            if invalid_files:
                invalid_msg = "\n".join([f"{Path(f).name}: {reason}" for f, reason in invalid_files[:5]])
                if len(invalid_files) > 5:
                    invalid_msg += f"\n... and {len(invalid_files) - 5} more"
                self.log_message(f"Skipped {len(invalid_files)} invalid files", "warning")
                messagebox.showwarning("Invalid Files", f"The following files were skipped:\n\n{invalid_msg}")
    
    def choose_save_location(self):
        """Handle save location selection"""
        filetypes = [("Excel file", "*.xlsx")] if self.output_format.get() == "xlsx" else [("Text file", "*.txt")]
        default_ext = ".xlsx" if self.output_format.get() == "xlsx" else ".txt"
        
        path = filedialog.asksaveasfilename(
            title="Save Extracted Numbers As",
            defaultextension=default_ext,
            filetypes=filetypes,
            initialfile="mobile_numbers" + default_ext
        )
        
        if path:
            self.save_location.set(path)
            self.log_message(f"Save location set: {path}")
    
    def run_dry_run(self):
        """Estimate processing time and resources"""
        if not self.selected_files:
            messagebox.showwarning("No files", "Please select at least one file first.")
            return
        
        self.log_message("Running dry run analysis...", "info")
        self.status_label.config(text="⏳ Analyzing files...")
        self.root.update_idletasks()
        
        # Quick analysis
        total_size = sum(Path(f).stat().st_size for f in self.selected_files)
        
        # Rough estimates
        est_time_sec = (total_size / (1024 * 1024)) * 2  # ~2 seconds per MB
        est_memory_mb = min((total_size / (1024 * 1024)) * 0.3, 2000)
        
        msg = f"""Dry Run Analysis:

Files: {len(self.selected_files)}
Total Size: {format_file_size(total_size)}
Estimated Time: {format_duration(est_time_sec)}
Estimated Memory: {est_memory_mb:.0f} MB

Ready to proceed?"""
        
        self.log_message(f"Dry run complete: {len(self.selected_files)} files, ~{format_duration(est_time_sec)} estimated", "success")
        self.status_label.config(text="✓ Ready to start")
        messagebox.showinfo("Dry Run Results", msg)
    
    def toggle_pause(self):
        """Pause/resume extraction"""
        self.is_paused = not self.is_paused
        
        if self.is_paused:
            self.pause_btn.config(text="▶ Resume")
            self.status_label.config(text="⏸ Paused - click Resume to continue")
            self.log_message("Extraction paused", "warning")
        else:
            self.pause_btn.config(text="⏸ Pause")
            self.status_label.config(text="⏳ Resuming...")
            self.log_message("Extraction resumed", "info")
    
    def cancel_extraction(self):
        """Cancel ongoing extraction"""
        if messagebox.askyesno("Cancel", "Are you sure you want to cancel?"):
            self.is_extracting = False
            self.log_message("Extraction cancelled by user", "warning")
            self.status_label.config(text="⏹ Cancelled")
    
    def start_extraction(self):
        """Start the extraction process"""
        if not self.selected_files:
            messagebox.showwarning("No files", "Please select at least one file.")
            return
        
        if not self.save_location.get():
            messagebox.showwarning("No save location", "Please choose where to save the output.")
            return
        
        self.is_extracting = True
        self.start_time = time.time()
        self.total_numbers_found = 0
        self.files_processed = 0
        
        # Update UI state
        self.start_btn.config(state="disabled")
        self.pause_btn.config(state="normal")
        self.cancel_btn.config(state="normal")
        self.dry_run_btn.config(state="disabled")
        
        self.status_label.config(text="⏳ Starting extraction...")
        self.log_message("=== Extraction Started ===", "info")
        
        # Run in separate thread
        extraction_thread = Thread(target=self.extraction_worker, daemon=True)
        extraction_thread.start()
    
    def extraction_worker(self):
        """Worker thread for extraction"""
        def progress_callback(current, total, result: ExtractionResult):
            if not self.is_extracting:
                return
            self.root.after(0, lambda: self.update_progress(current, total, result))
        
        try:
            all_numbers, results = self.processor.process_batch(
                self.selected_files,
                progress_callback=progress_callback,
                batch_size=BATCH_SIZE
            )
            
            if self.is_extracting:
                if self.processor.failed_files:
                    self.root.after(0, lambda: self.log_message(
                        f"Retrying {len(self.processor.failed_files)} failed files...", "warning"))
                    retry_numbers = self.processor.retry_failed(max_retries=MAX_RETRIES)
                    all_numbers.extend(retry_numbers)
                
                all_numbers = remove_duplicates(all_numbers)
                self.save_results(all_numbers, results)
        
        except Exception as e:
            self.root.after(0, lambda: self.log_message(f"Fatal error: {str(e)}", "error"))
            self.root.after(0, lambda: messagebox.showerror("Error", f"Extraction failed:\n{str(e)}"))
        
        finally:
            self.root.after(0, self.reset_ui)
    
    def update_progress(self, current, total, result: ExtractionResult):
        """Update progress indicators"""
        self.current_file_label.config(
            text=f"Current: File {current} of {total} — {Path(result.file_path).name}")
        
        self.current_progress_bar.config(value=100)
        self.current_detail_label.config(text=f"100% (Complete)")
        
        overall_pct = int((current / total) * 100)
        self.overall_progress_bar.config(value=overall_pct)
        
        elapsed = time.time() - self.start_time
        if current > 0:
            avg_time = elapsed / current
            remaining = (total - current) * avg_time
            eta_str = format_duration(remaining)
        else:
            eta_str = "--"
        
        self.total_numbers_found += result.numbers_found
        
        self.overall_detail_label.config(
            text=f"{overall_pct}% ({current}/{total} files) | Found: {self.total_numbers_found:,} numbers | ETA: {eta_str}"
        )
        
        if result.success:
            self.log_message(
                f"✓ {Path(result.file_path).name} - {result.numbers_found} numbers ({result.duration:.1f}s)",
                "success"
            )
        else:
            self.log_message(
                f"✗ {Path(result.file_path).name} - {result.error}",
                "error"
            )
    
    def save_results(self, all_numbers, results):
        """Save extracted numbers to file with final validation"""
        out_file = Path(self.save_location.get())
        
        try:
            # FINAL VALIDATION: Remove invalid numbers before saving
            valid_numbers = []
            for num in all_numbers:
                # Ensure exactly 10 digits and starts with 6-9
                if isinstance(num, str) and len(num) == 10 and num[0] in '6789':
                    valid_numbers.append(num)
            
            # Remove duplicates while preserving order
            unique_numbers = list(dict.fromkeys(valid_numbers))
            
            self.log_message(f"Filtered: {len(all_numbers)} → {len(unique_numbers)} valid numbers")
            
            if self.output_format.get() == "txt":
                with open(out_file, 'w', encoding='utf-8') as f:
                    f.writelines(f"{n}\n" for n in unique_numbers)
            else:
                df = pd.DataFrame(unique_numbers, columns=["mobile_number"])
                df.to_excel(out_file, index=False)
            
            self.processor.clear_checkpoint()
            
            total_time = time.time() - self.start_time
            success_count = sum(1 for r in results if r.success)
            
            summary = f"""Extraction Complete!

Files Processed: {success_count}/{len(results)}
Numbers Found: {len(all_numbers):,}
Time Taken: {format_duration(total_time)}
Saved to: {out_file}
"""
            if self.processor.failed_files:
                summary += f"\nFailed Files: {len(self.processor.failed_files)}"
            
            self.root.after(0, lambda: self.log_message("=== Extraction Complete ===", "success"))
            self.root.after(0, lambda: messagebox.showinfo("Success", summary))
            self.root.after(0, lambda: self.status_label.config(
                text=f"✓ Complete - {len(all_numbers):,} numbers saved"))
        
        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("Save Error", f"Failed to save results:\n{str(e)}"))
    
    def reset_ui(self):
        """Reset UI after extraction"""
        self.start_btn.config(state="normal")
        self.pause_btn.config(state="disabled", text="⏸ Pause")
        self.cancel_btn.config(state="disabled")
        self.dry_run_btn.config(state="normal")
        self.is_extracting = False
        self.is_paused = False
    
    def log_message(self, msg, level="info"):
        """Add message to activity log"""
        self.log_text.config(state="normal")
        timestamp = datetime.now().strftime("%H:%M:%S")
        
        icon = "→"
        if level == "success":
            icon = "✓"
        elif level == "error":
            icon = "✗"
        elif level == "warning":
            icon = "⚠"
        
        self.log_text.insert(tk.END, f"[{timestamp}] {icon} {msg}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state="disabled")


def main():
    """Main entry point"""
    # CRITICAL for EXE with multiprocessing
    import multiprocessing
    multiprocessing.freeze_support()
    
    root = tb.Window(themename=THEME)
    app = NumberExtractorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
