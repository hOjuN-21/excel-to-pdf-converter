@echo off
cd /d "%~dp0"
echo Starting Excel to PDF Converter...
echo.
pip install "openpyxl" "reportlab" "PyQt6" "xlwt" "xlrd==1.2.0" --quiet
echo Packages ready. Launching app...
echo.
python main.py
if errorlevel 1 (
    echo.
    echo ERROR: App failed to start. See message above.
    pause
)
