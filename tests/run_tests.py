#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
E2E Test Runner for Excel-to-PDF Converter.
Executes conversion tests across Tiers 1-4, utilizing verify_conversion.py's validation logic.
Supports targeting specific converters or running self-test mode with a built-in Mock.
"""

import os
import sys
import argparse
import subprocess
import time
from typing import List, Dict, Tuple, Any, Callable, Optional

# Ensure parent directory is in search path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

# Import verification logic
try:
    from verify_conversion import verify_pdf, load_converter
except ImportError:
    # Dynamic import fallback in case of execution context issues
    parent_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    sys.path.insert(0, parent_dir)
    from verify_conversion import verify_pdf, load_converter

# ==========================================
# Test Suite Definition (Tiers 1-4)
# ==========================================
TEST_SUITE = {
    1: [
        {"file": "tier1_single_sheet.xlsx", "expected_success": True},
        {"file": "tier1_single_sheet.xls", "expected_success": True},
        {"file": "tier1_multi_sheet.xlsx", "expected_success": True},
        {"file": "tier1_styles.xlsx", "expected_success": True},
        {"file": "tier1_borders_backgrounds.xlsx", "expected_success": True},
        {"file": "tier1_autoscaling.xlsx", "expected_success": True},
    ],
    2: [
        {"file": "tier2_empty_sheet.xlsx", "expected_success": False},
        {"file": "tier2_empty_sheet.xls", "expected_success": False},
        {"file": "tier2_large_cell_content.xlsx", "expected_success": True},
        {"file": "tier2_merged_cells.xlsx", "expected_success": True},
        {"file": "tier2_merged_cells.xls", "expected_success": True},
        {"file": "tier2_huge_numbers.xlsx", "expected_success": True},
        {"file": "tier2_corrupted_text.xlsx", "expected_success": False},
        {"file": "tier2_corrupted_zip.xlsx", "expected_success": False},
        {"file": "tier2_password_protected.xlsx", "expected_success": False},
    ],
    3: [
        {"file": "tier3_cross_feature.xlsx", "expected_success": True},
        {"file": "tier3_cross_feature.xls", "expected_success": True},
    ],
    4: [
        {"file": "tier4_invoice.xlsx", "expected_success": True},
        {"file": "tier4_financial_report.xlsx", "expected_success": True},
        {"file": "tier4_large_dataset.xlsx", "expected_success": True},
        {"file": "tier4_invoice.xls", "expected_success": True},
    ]
}

# ==========================================
# Mock PDF Generator for Self-testing
# ==========================================
def write_mock_pdf(pdf_path: str):
    """Writes a structurally valid minimal dummy PDF that passes verify_pdf checks."""
    body = []
    body.append(b"%PDF-1.4\n")
    
    # Catalog
    obj1_pos = sum(len(x) for x in body)
    body.append(b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")
    
    # Pages
    obj2_pos = sum(len(x) for x in body)
    body.append(b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n")
    
    # Page
    obj3_pos = sum(len(x) for x in body)
    body.append(b"3 0 obj\n<< /Type /Page /Parent 2 0 R >>\nendobj\n")
    
    # Xref Table
    xref_pos = sum(len(x) for x in body)
    body.append(b"xref\n")
    body.append(b"0 4\n")
    body.append(b"0000000000 65535 f \n")
    body.append(f"{obj1_pos:010d} 00000 n \n".encode('ascii'))
    body.append(f"{obj2_pos:010d} 00000 n \n".encode('ascii'))
    body.append(f"{obj3_pos:010d} 00000 n \n".encode('ascii'))
    
    # Trailer & EOF
    body.append(b"trailer\n<< /Size 4 /Root 1 0 R >>\n")
    body.append(b"startxref\n")
    body.append(f"{xref_pos}\n".encode('ascii'))
    body.append(b"%%EOF\n")
    
    with open(pdf_path, "wb") as f:
        f.write(b"".join(body))


class MockConverter:
    """Built-in stub converter class to test the runner framework itself."""
    def __init__(self, output_dir=None):
        self.output_dir = output_dir

    def convert_file(self, input_path: str, output_dir: str = None) -> Tuple[bool, str]:
        filename = os.path.basename(input_path).lower()
        target_dir = output_dir or self.output_dir or os.path.dirname(input_path)
        
        # Graceful failure cases
        if any(kw in filename for kw in ["empty", "corrupted", "password"]):
            return False, "Mocked conversion failure for expected edge cases"
            
        base_name = os.path.splitext(os.path.basename(input_path))[0]
        output_pdf = os.path.join(target_dir, f"{base_name}.pdf")
        
        try:
            write_mock_pdf(output_pdf)
            return True, f"Mocked success. Created {output_pdf}"
        except Exception as e:
            return False, f"Mocked write exception: {str(e)}"

    def convert_files(self, input_paths: List[str], output_dir: str, 
                      progress_callback=None) -> Dict[str, Tuple[bool, str]]:
        results = {}
        for idx, path in enumerate(input_paths):
            res = self.convert_file(path, output_dir)
            results[path] = res
            if progress_callback:
                progress_callback(idx + 1, os.path.basename(path))
        return results


# ==========================================
# Helper Utilities
# ==========================================
def ensure_test_data(data_dir: str):
    """Automatically calls generate_test_data.py if test data files are missing."""
    os.makedirs(data_dir, exist_ok=True)
    all_files_exist = True
    
    for tier, cases in TEST_SUITE.items():
        for case in cases:
            file_path = os.path.join(data_dir, case["file"])
            if not os.path.exists(file_path):
                all_files_exist = False
                break
                
    if not all_files_exist:
        print("Test data incomplete or missing. Generating data...")
        gen_script = os.path.join(os.path.dirname(__file__), "generate_test_data.py")
        if not os.path.exists(gen_script):
            print(f"Error: Generator script not found at {gen_script}", file=sys.stderr)
            sys.exit(1)
            
        cmd = [sys.executable, gen_script, "--out-dir", data_dir]
        result = subprocess.run(cmd, capture_output=True, text=True)
        if result.returncode != 0:
            print("Error: Test data generation failed!", file=sys.stderr)
            print(result.stderr, file=sys.stderr)
            sys.exit(1)
        print("Test data generated successfully.\n")


# ==========================================
# Main Test Execution Flow
# ==========================================
def run_tests() -> int:
    parser = argparse.ArgumentParser(description="Excel-to-PDF Conversion Test Runner")
    parser.add_argument("--converter-path", "--converter-module", dest="converter_module", type=str, default="converter.py",
                        help="Path or module name for converter implementation.")
    parser.add_argument("--data-dir", type=str, default="tests/test_data",
                        help="Path to folder containing test Excel files.")
    parser.add_argument("--out-dir", type=str, default="tests/test_output",
                        help="Directory to save conversion PDF outputs.")
    parser.add_argument("--mock", action="store_true",
                        help="Run tests in self-validation mode using the built-in Mock converter.")
    parser.add_argument("--tier", type=int, choices=[1, 2, 3, 4], default=None,
                        help="Execute a specific tier of tests. Default runs all.")
    
    args = parser.parse_args()
    
    data_dir = os.path.abspath(args.data_dir)
    out_dir = os.path.abspath(args.out_dir)
    os.makedirs(out_dir, exist_ok=True)
    
    # 1. Ensure test data exists
    ensure_test_data(data_dir)
    
    # 2. Load Converter
    if args.mock:
        print("[SELF-TEST MODE] Using built-in MockConverter class.")
        ConverterClass = MockConverter
    else:
        print(f"Loading converter implementation from: {args.converter_module}...")
        try:
            ConverterClass = load_converter(args.converter_module)
        except Exception as e:
            print(f"Error loading converter '{args.converter_module}': {str(e)}", file=sys.stderr)
            return 2
            
    print(f"Test Outputs will be written to: {out_dir}\n")
    
    # Determine which tiers to run
    tiers_to_run = [args.tier] if args.tier is not None else [1, 2, 3, 4]
    
    summary_stats = {}
    total_run = 0
    total_passed = 0
    total_skipped = 0
    batch_api_ok = True
    
    start_time = time.time()
    
    # Run tests tier by tier
    for tier in sorted(tiers_to_run):
        print(f"==================================================")
        print(f" RUNNING TIER {tier} TESTS")
        print(f"==================================================")
        
        tier_cases = TEST_SUITE[tier]
        tier_passed = 0
        tier_skipped = 0
        tier_run = 0
        
        for case in tier_cases:
            excel_name = case["file"]
            excel_path = os.path.join(data_dir, excel_name)
            expected_success = case["expected_success"]
            
            # Skip if generated data doesn't exist
            if not os.path.exists(excel_path):
                print(f"[{excel_name}] SKIPPED (File not found in test data folder)")
                tier_skipped += 1
                continue
                
            tier_run += 1
            base_name = os.path.splitext(excel_name)[0]
            output_pdf = os.path.join(out_dir, f"{base_name}.pdf")
            
            # Clean up old output PDF
            if os.path.exists(output_pdf):
                try:
                    os.remove(output_pdf)
                except Exception:
                    pass
            
            print(f"[{excel_name}] Testing... ", end="", flush=True)
            
            converter = ConverterClass(output_dir=out_dir)
            t0 = time.time()
            
            try:
                success, msg = converter.convert_file(excel_path, output_dir=out_dir)
                t_elapsed = time.time() - t0
                
                # Check results
                if expected_success:
                    if not success:
                        print(f"FAIL\n  - Detail: Conversion failed: {msg}")
                    elif not os.path.exists(output_pdf):
                        print(f"FAIL\n  - Detail: Success returned, but PDF was not created at {output_pdf}")
                    else:
                        # Verify PDF structure
                        pdf_ok, pdf_msg = verify_pdf(output_pdf)
                        if pdf_ok:
                            print(f"PASS ({t_elapsed:.2f}s)\n  - Detail: {pdf_msg}")
                            tier_passed += 1
                        else:
                            print(f"FAIL\n  - Detail: PDF structure validation failed: {pdf_msg}")
                else:
                    # Expected Failure case
                    if success:
                        print(f"FAIL\n  - Detail: Conversion succeeded but expected failure. Msg: {msg}")
                    else:
                        # Verify no valid PDF is left
                        pdf_ok = False
                        if os.path.exists(output_pdf):
                            pdf_ok, _ = verify_pdf(output_pdf)
                            
                        if pdf_ok:
                            print(f"FAIL\n  - Detail: Expected failure, but a valid PDF was generated: {output_pdf}")
                        else:
                            print(f"PASS ({t_elapsed:.2f}s)\n  - Detail: Failed gracefully as expected. Msg: {msg}")
                            tier_passed += 1
                            
            except Exception as e:
                import traceback
                print(f"CRASH\n  - Detail: Exception raised during execution: {e}")
                print(traceback.format_exc())
                
        # Batch test execution check in Tier 1 as required by FEAT-03
        if tier == 1 and tier_run > 0:
            print(f"\n[{tier}] Running Batch Conversion API check...")
            valid_excel_paths = [os.path.join(data_dir, c["file"]) for c in tier_cases if os.path.exists(os.path.join(data_dir, c["file"]))]
            
            progress_calls = []
            def progress_cb(cnt, name):
                progress_calls.append((cnt, name))
                
            try:
                converter_inst = ConverterClass(output_dir=out_dir)
                batch_res = converter_inst.convert_files(
                    input_paths=valid_excel_paths,
                    output_dir=out_dir,
                    progress_callback=progress_cb
                )
                
                batch_ok = True
                if not isinstance(batch_res, dict):
                    print("  - Batch Conversion FAIL: expected dictionary result.")
                    batch_ok = False
                elif len(progress_calls) != len(valid_excel_paths):
                    print(f"  - Batch Conversion FAIL: progress callback invoked {len(progress_calls)} times, expected {len(valid_excel_paths)}.")
                    batch_ok = False
                else:
                    for p in valid_excel_paths:
                        if p not in batch_res or not batch_res[p][0]:
                            print(f"  - Batch Conversion FAIL: conversion failure or missing status for {os.path.basename(p)}")
                            batch_ok = False
                            break
                if batch_ok:
                    print("  - Batch Conversion API: PASS")
                else:
                    print("  - Batch Conversion API: FAIL")
                    batch_api_ok = False
            except Exception as e:
                print(f"  - Batch Conversion API: CRASH ({str(e)})")
                batch_api_ok = False
        
        summary_stats[tier] = {
            "run": tier_run,
            "passed": tier_passed,
            "skipped": tier_skipped,
        }
        total_run += tier_run
        total_passed += tier_passed
        total_skipped += tier_skipped
        print()
        
    duration = time.time() - start_time
    
    # 3. Print Summary Statistics
    print(f"==================================================")
    print(f" TEST RUN SUMMARY")
    print(f"==================================================")
    print(f"Total time elapsed: {duration:.2f} seconds")
    print(f"Total Test Cases: {total_run + total_skipped} | Run: {total_run} | Passed: {total_passed} | Skipped: {total_skipped}")
    
    for tier, stats in sorted(summary_stats.items()):
        run = stats["run"]
        passed = stats["passed"]
        skipped = stats["skipped"]
        rate = (passed / run * 100) if run > 0 else 0
        print(f"  Tier {tier}: {passed}/{run} passed ({rate:.1f}%) | {skipped} skipped")
        
    print(f"Batch Conversion API Status: {'PASS' if batch_api_ok else 'FAIL'}")
    print(f"==================================================")
    
    # Exit with code 0 if all executed tests pass and batch API check passes
    if total_passed == total_run and total_run > 0 and batch_api_ok:
        print("Overall Status: SUCCESS")
        return 0
    else:
        print("Overall Status: FAILURE")
        return 1

if __name__ == "__main__":
    sys.exit(run_tests())
