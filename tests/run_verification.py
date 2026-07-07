#!/usr/bin/env python
# -*- coding: utf-8 -*-

import os
import sys
import subprocess

class Tee(object):
    def __init__(self, *files):
        self.files = files
    def write(self, obj):
        for f in self.files:
            f.write(obj)
            f.flush()
    def flush(self):
        for f in self.files:
            f.flush()

def main():
    workspace_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    log_file_path = os.path.join(workspace_dir, "tests", "verification_output.txt")
    
    with open(log_file_path, "w", encoding="utf-8") as log_file:
        # Redirect stdout and stderr to both console and file
        original_stdout = sys.stdout
        original_stderr = sys.stderr
        sys.stdout = Tee(sys.stdout, log_file)
        sys.stderr = Tee(sys.stderr, log_file)
        
        try:
            print(f"Workspace directory: {workspace_dir}")
            
            # 1. Install dependencies
            print("Step 1: Installing dependencies from requirements.txt...")
            req_file = os.path.join(workspace_dir, "requirements.txt")
            cmd_pip = [sys.executable, "-m", "pip", "install", "-r", req_file]
            res_pip = subprocess.run(cmd_pip, cwd=workspace_dir, capture_output=True, text=True)
            print(res_pip.stdout)
            print(res_pip.stderr)
            if res_pip.returncode != 0:
                print("Warning: pip install returned non-zero code. Proceeding anyway.")
            else:
                print("Dependencies installed successfully.")
                
            # 2. Generate test data
            print("\nStep 2: Generating test data...")
            gen_script = os.path.join(workspace_dir, "tests", "generate_test_data.py")
            cmd_gen = [sys.executable, gen_script]
            res_gen = subprocess.run(cmd_gen, cwd=workspace_dir, capture_output=True, text=True)
            print(res_gen.stdout)
            print(res_gen.stderr)
            if res_gen.returncode != 0:
                print("Error: Test data generation failed.")
                sys.exit(res_gen.returncode)
            print("Test data generated successfully.")
            
            # 3. Run tests
            print("\nStep 3: Running E2E test suite...")
            run_script = os.path.join(workspace_dir, "tests", "run_tests.py")
            cmd_run = [sys.executable, run_script]
            res_run = subprocess.run(cmd_run, cwd=workspace_dir, capture_output=True, text=True)
            print(res_run.stdout)
            print(res_run.stderr)
            if res_run.returncode != 0:
                print("Error: E2E test suite failed.")
                sys.exit(res_run.returncode)
            print("E2E test suite completed successfully.")
            
        finally:
            sys.stdout = original_stdout
            sys.stderr = original_stderr
            
    sys.exit(0)

if __name__ == "__main__":
    main()
