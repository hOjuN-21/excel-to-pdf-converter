#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
PDF Verification and Conversion Validation Harness
Checks PDF file integrity using pure Python and runs CLI-based conversion tests.
"""

import os
import sys
import argparse
import importlib.util
import re
from typing import Tuple, List, Dict

# ==========================================
# 1. Pure-Python PDF Structural Validator
# ==========================================

def verify_pdf(pdf_path: str) -> Tuple[bool, str]:
    """
    Checks if the file at pdf_path is a structurally valid PDF.
    Validates:
    - Magic bytes (%PDF-) at offset 0
    - %%EOF marker near the end
    - startxref offset validation
    - obj/endobj presence
    - Pages verification
    """
    if not os.path.exists(pdf_path):
        return False, f"File does not exist: {pdf_path}"
    
    try:
        file_size = os.path.getsize(pdf_path)
        if file_size < 100:  # Absolute minimum size for a valid PDF structure
            return False, f"File is too small to be a valid PDF ({file_size} bytes)"
            
        with open(pdf_path, "rb") as f:
            content = f.read()
            
        # 1. Magic bytes at offset 0
        if not content.startswith(b"%PDF-"):
            return False, "Missing or invalid PDF magic bytes header (must start with %PDF-)"
            
        # 2. %%EOF marker near the end
        eof_index = content.rfind(b"%%EOF")
        if eof_index == -1:
            return False, "Missing %%EOF marker at the end of the file"
            
        # Allow trailing spaces, newlines, or small garbage bytes (max 256 bytes) after %%EOF
        trailing_length = file_size - eof_index - 5
        if trailing_length > 256:
            return False, f"Excessive trailing data ({trailing_length} bytes) after %%EOF marker"
            
        # 3. startxref offset validation
        startxref_index = content.rfind(b"startxref", 0, eof_index)
        if startxref_index == -1:
            return False, "Missing startxref keyword"
            
        # Extract the lines between startxref and %%EOF
        startxref_block = content[startxref_index:eof_index].strip()
        lines = startxref_block.split()
        if len(lines) < 2:
            return False, "Malformed startxref block"
            
        try:
            xref_offset = int(lines[1])
        except ValueError:
            return False, f"Invalid non-integer offset after startxref: {lines[1]}"
            
        if xref_offset < 0 or xref_offset >= file_size:
            return False, f"xref offset {xref_offset} is out of bounds (file size: {file_size})"
            
        # Verify xref table or PDF object exists at the specified offset
        target_chunk = content[xref_offset:xref_offset + 100]
        is_xref = target_chunk.startswith(b"xref")
        is_obj = bool(re.match(b'^\\d+\\s+\\d+\\s+obj', target_chunk))
        if not (is_xref or is_obj or b"obj" in target_chunk):
            return False, f"No xref table or object stream found at offset {xref_offset} (found: {repr(target_chunk[:15])})"
            
        # 4. obj/endobj presence
        obj_count = len(re.findall(b'\\d+\\s+\\d+\\s+obj', content))
        endobj_count = content.count(b"endobj")
        if obj_count == 0:
            return False, "No PDF objects ('obj') found in the file"
        if endobj_count == 0:
            return False, "No PDF end-objects ('endobj') found in the file"
            
        # 5. Pages verification
        page_matches = re.findall(b'/Type\s*/Page\\b', content)
        count_matches = re.findall(b'/Count\s+(\\d+)', content)
        
        parsed_counts = [int(m) for m in count_matches]
        max_parsed_count = max(parsed_counts) if parsed_counts else 0
        
        detected_pages = len(page_matches)
        if detected_pages == 0:
            detected_pages = max_parsed_count
            
        if detected_pages == 0:
            return False, "No pages found in the PDF (missing /Type /Page or /Count)"
            
        pdf_version = content[1:8].decode('ascii', errors='ignore').strip()
        return True, f"Valid PDF (Version: {pdf_version}, Size: {file_size} bytes, Pages: {detected_pages}, Objects: {obj_count})"
        
    except Exception as e:
        return False, f"Parsing exception: {str(e)}"

# ==========================================
# 2. Dynamic Conversion Core Loader
# ==========================================

def load_converter(converter_path_or_module: str) -> type:
    """
    Dynamically imports converter.py and returns the ExcelToPDFConverter class.
    Accepts either a file path (e.g., 'converter.py') or a module name (e.g., 'converter').
    """
    if converter_path_or_module.endswith(".py"):
        path = os.path.abspath(converter_path_or_module)
    else:
        # Check if it's a file in the current directory with .py suffix
        candidate = f"{converter_path_or_module}.py"
        if os.path.exists(candidate):
            path = os.path.abspath(candidate)
        else:
            path = None

    if path and os.path.exists(path):
        module_name = os.path.splitext(os.path.basename(path))[0]
        spec = importlib.util.spec_from_file_location(module_name, path)
        if spec is None or spec.loader is None:
            raise ImportError(f"Could not load specification for {path}")
        module = importlib.util.module_from_spec(spec)
        sys.modules[module_name] = module
        spec.loader.exec_module(module)
    else:
        # Try normal import if path is not a file
        module_name = converter_path_or_module
        module = importlib.import_module(module_name)
        
    if not hasattr(module, "ExcelToPDFConverter"):
        raise AttributeError(f"Module '{module_name}' does not define required 'ExcelToPDFConverter' class")
        
    return module.ExcelToPDFConverter

# ==========================================
# 3. Batch Verification Runner
# ==========================================

def verify_batch(excel_paths: List[str], output_dir: str, converter_module_name: str) -> Dict[str, Tuple[bool, str]]:
    """
    Converts a batch of Excel files and verifies the resulting PDFs.
    Returns a dictionary mapping each input Excel path to a (success, message) tuple.
    """
    try:
        ConverterClass = load_converter(converter_module_name)
    except Exception as e:
        # Return failure for all files if converter couldn't be loaded
        return {path: (False, f"Failed to load converter module '{converter_module_name}': {str(e)}") for path in excel_paths}
        
    os.makedirs(output_dir, exist_ok=True)
    converter = ConverterClass(output_dir=output_dir)
    
    # Define progress callback
    def progress_callback(completed_count: int, file_name: str):
        total = len(excel_paths)
        pct = int((completed_count / total) * 100)
        print(f"Batch Progress: [{pct}%] Completed conversion of {file_name}")
        
    print(f"Invoking convert_files on converter for {len(excel_paths)} files...")
    # Call convert_files as defined in PROJECT.md interface contracts
    conversion_results = converter.convert_files(
        input_paths=excel_paths,
        output_dir=output_dir,
        progress_callback=progress_callback
    )
    
    final_results = {}
    for excel_path in excel_paths:
        if excel_path not in conversion_results:
            final_results[excel_path] = (False, "Conversion result missing from converter output")
            continue
            
        success, msg = conversion_results[excel_path]
        if not success:
            final_results[excel_path] = (False, f"Conversion failed: {msg}")
            continue
            
        # Locate the expected output PDF path
        base_name = os.path.splitext(os.path.basename(excel_path))[0]
        output_pdf = os.path.join(output_dir, f"{base_name}.pdf")
        
        # Verify the generated PDF
        val_success, val_msg = verify_pdf(output_pdf)
        if val_success:
            final_results[excel_path] = (True, val_msg)
        else:
            final_results[excel_path] = (False, f"PDF Verification failed: {val_msg}")
            
    return final_results

# ==========================================
# 4. Main Executable Entry Point
# ==========================================

def main() -> int:
    parser = argparse.ArgumentParser(
        description="PDF Verification and Conversion Validation Tool"
    )
    
    # Task Modes (compatible with both synthesis and scope specs)
    parser.add_argument("--validate", "--pdf", dest="pdf_path", type=str,
                        help="Path to a PDF file to validate.")
    parser.add_argument("--convert", "--excel", dest="excel_path", type=str,
                        help="Path to a single Excel file (or comma-separated paths) to convert and validate.")
    parser.add_argument("--batch-dir", type=str,
                        help="Path to a folder of Excel files to convert and validate.")
    
    # Configuration Options
    parser.add_argument("--output-dir", "--out-dir", dest="output_dir", type=str, default=".",
                        help="Directory to save conversion outputs.")
    parser.add_argument("--converter-path", "--converter-module", dest="converter_module", type=str, default="converter.py",
                        help="Path or module name for converter.py.")
    
    args = parser.parse_args()
    
    # Ensure at least one mode is selected
    if not (args.pdf_path or args.excel_path or args.batch_dir):
        parser.print_help()
        print("\nError: You must specify one of --validate/--pdf, --convert/--excel, or --batch-dir.", file=sys.stderr)
        return 1
        
    # Mode 1: Validation-Only Mode
    if args.pdf_path:
        print(f"Validating PDF structure: {args.pdf_path}...")
        success, msg = verify_pdf(args.pdf_path)
        print(f"Validation Status: {'PASS' if success else 'FAIL'}")
        print(f"Details: {msg}")
        return 0 if success else 1
        
    # Mode 2: Single-File / Specific Files Conversion & Verification
    elif args.excel_path:
        # Check if the path contains commas to handle multiple files
        if "," in args.excel_path:
            excel_paths = [p.strip() for p in args.excel_path.split(",") if p.strip()]
            print(f"Running conversion & verification for: {excel_paths}")
            results = verify_batch(excel_paths, args.output_dir, args.converter_module)
            
            failed = 0
            for path, (success, msg) in results.items():
                status = "PASS" if success else "FAIL"
                print(f"File: {path} -> {status} ({msg})")
                if not success:
                    failed += 1
            return 0 if failed == 0 else 1
        else:
            excel_path = args.excel_path
            print(f"Running conversion & verification for single file: {excel_path}")
            try:
                ConverterClass = load_converter(args.converter_module)
            except Exception as e:
                print(f"Error: Failed to load converter module '{args.converter_module}': {str(e)}", file=sys.stderr)
                return 1
                
            os.makedirs(args.output_dir, exist_ok=True)
            converter = ConverterClass(output_dir=args.output_dir)
            
            print(f"Invoking convert_file on converter...")
            # Invoke convert_file interface
            success, msg = converter.convert_file(excel_path, output_dir=args.output_dir)
            if not success:
                print(f"Conversion failed: {msg}", file=sys.stderr)
                return 1
                
            base_name = os.path.splitext(os.path.basename(excel_path))[0]
            output_pdf = os.path.join(args.output_dir, f"{base_name}.pdf")
            
            val_success, val_msg = verify_pdf(output_pdf)
            print(f"Verification Status: {'PASS' if val_success else 'FAIL'}")
            print(f"Details: {val_msg}")
            return 0 if val_success else 1
        
    # Mode 3: Batch Conversion & Verification of a Directory
    elif args.batch_dir:
        if not os.path.isdir(args.batch_dir):
            print(f"Error: Batch directory does not exist: {args.batch_dir}", file=sys.stderr)
            return 1
            
        excel_files = []
        for root, _, files in os.walk(args.batch_dir):
            for f in files:
                if f.lower().endswith(('.xlsx', '.xls')):
                    excel_files.append(os.path.abspath(os.path.join(root, f)))
                    
        if not excel_files:
            print(f"No Excel files (.xlsx, .xls) found in directory: {args.batch_dir}", file=sys.stderr)
            return 1
            
        print(f"Found {len(excel_files)} Excel files in {args.batch_dir}. Starting batch conversion...")
        results = verify_batch(excel_files, args.output_dir, args.converter_module)
        
        print("\n--- Batch Verification Summary ---")
        failed = 0
        for path, (success, msg) in results.items():
            status = "PASS" if success else "FAIL"
            print(f"File: {os.path.basename(path)} -> {status} ({msg})")
            if not success:
                failed += 1
                
        print(f"\nTotal: {len(excel_files)}, Passed: {len(excel_files) - failed}, Failed: {failed}")
        return 0 if failed == 0 else 1
        
    return 0

if __name__ == "__main__":
    sys.exit(main())
