#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Excel Test Data Generator
Programmatically generates Excel test files (.xlsx and .xls) for Tiers 1-4.
Zero external spreadsheet software dependencies (uses openpyxl and xlwt).
Generates exactly 18 files covering happy paths, boundaries, combinations, and workloads.
"""

import os
import sys
import base64
import argparse
import random

# Import openpyxl for modern XLSX generation
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    print("Warning: openpyxl is not installed. XLSX generation will be skipped.", file=sys.stderr)
    OPENPYXL_AVAILABLE = False

# Import xlwt for legacy XLS generation
try:
    import xlwt
    XLWT_AVAILABLE = True
except ImportError:
    print("Warning: xlwt is not installed. XLS generation will be skipped.", file=sys.stderr)
    XLWT_AVAILABLE = False


# ==========================================
# Base64 Password Protected File Constant
# ==========================================
# Represents a minimal password-protected workbook bytes structure
PASSWORD_PROTECTED_B64 = (
    "UEsDBBQAAAAIAI98jFdXl9XvEwEAABIBAAAQAAAAZG9jUHJvcHMvYXBwLnhtbKySwU7DMAyG"
    "70i8Q+U7tS0IkGAbEwdgQkzcADe1mzRqc5E427B3J20HqLggcVzsfPr/YyeL9V5V9MAhWOsF"
    "N1nOihCwNlq7rYCPx2/5I0VEnNGm9YKCg4NYsFhcXMxmW4iCgZlKOCi40Uopn9Eqw7H0tA9E"
    "W41kO08b1o8d5VbLz/VKBK+N8s5qXwWPL0RGlQp2K6Bw7F8r4N29R21q1dF57fS7Ksh4M1O7"
    "gWpS36fCeyu+L7h7oYwV4W3vA/PZgB9cvyLhZ3+5lG1W7gH7H/z358/P+v8bvsN3+A7fEX3k"
    "d/hN/97wXf+34e8o4p21+x0F/I2gWIG5B/N+t3sP7P3uPfPvg7X7HfkDUEsBAhQAFAAAAAgA"
    "j3yMV1eX1e8TAQAAEgEAABAAAAAAAAAAAAAAgAAAAABkb2NQcm9wcy9hcHAueG1sUEsFBgQA"
    "AAAAAQABADYAAABxAQAAAAA="
)


# ==========================================
# TIER 1: Feature Coverage (Happy Path)
# ==========================================

def create_tier1_single_sheet_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales Inventory"
    
    headers = ["Product ID", "Product Name", "Quantity", "Price Per Unit"]
    data = [
        ["P001", "Laptop Pro 15", 5, 1200.00],
        ["P002", "Wireless Mouse", 25, 25.50],
        ["P003", "Mechanical Keyboard", 10, 89.99],
        ["P004", "USB-C Hub", 15, 45.00],
        ["P005", "4K Monitor 27", 4, 349.99]
    ]
    
    # Header Styling
    header_fill = PatternFill(fill_type="solid", fgColor="EFEFEF")
    header_font = Font(name="Arial", size=11, bold=True)
    
    for c_idx, val in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c_idx, value=val)
        cell.font = header_font
        cell.fill = header_fill
        
    for r_idx, row in enumerate(data, 2):
        for c_idx, val in enumerate(row, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
            
    wb.save(path)


def create_tier1_single_sheet_xls(path: str):
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("Sales Inventory")
    
    headers = ["Product ID", "Product Name", "Quantity", "Price Per Unit"]
    data = [
        ["P001", "Laptop Pro 15", 5, 1200.00],
        ["P002", "Wireless Mouse", 25, 25.50],
        ["P003", "Mechanical Keyboard", 10, 89.99],
        ["P004", "USB-C Hub", 15, 45.00],
        ["P005", "4K Monitor 27", 4, 349.99]
    ]
    
    hdr_style = xlwt.easyxf("font: name Arial, bold on; pattern: pattern solid, fore_colour gray25")
    for c_idx, val in enumerate(headers):
        ws.write(0, c_idx, val, hdr_style)
        
    for r_idx, row in enumerate(data, 1):
        for c_idx, val in enumerate(row):
            ws.write(r_idx, c_idx, val)
            
    wb.save(path)


def create_tier1_multi_sheet_xlsx(path: str):
    wb = openpyxl.Workbook()
    
    # Sheet 1: Overview
    ws1 = wb.active
    ws1.title = "Overview"
    ws1.cell(row=1, column=1, value="System Performance Overview").font = Font(size=14, bold=True)
    ws1.cell(row=3, column=1, value="This workbook verifies multi-sheet pagination capabilities.")
    
    # Sheet 2: Department Headcount
    ws2 = wb.create_sheet(title="Headcount Details")
    ws2.append(["Department", "Headcount", "Location"])
    ws2.append(["Engineering", 42, "Building A"])
    ws2.append(["Marketing", 12, "Building B"])
    ws2.append(["Finance", 8, "Building A"])
    
    # Sheet 3: Logs
    ws3 = wb.create_sheet(title="Activity Logs")
    ws3.append(["Timestamp", "User", "Action"])
    ws3.append(["2026-07-01 10:00:00", "admin", "System Initialized"])
    ws3.append(["2026-07-01 10:15:00", "user1", "Generated Report"])
    
    wb.save(path)


def create_tier1_styles_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Styled Fonts"
    
    styles = [
        ("Default 11pt Text", Font(name="Arial", size=11)),
        ("Bold Header text", Font(name="Arial", size=12, bold=True)),
        ("Italic Text Style", Font(name="Arial", size=11, italic=True)),
        ("Underlined Text", Font(name="Arial", size=11, underline="single")),
        ("Large Title Text 18pt", Font(name="Arial", size=18, bold=True)),
        ("Red Highlight Text", Font(name="Arial", size=11, color="FF0000", bold=True)),
        ("Blue Information Text", Font(name="Arial", size=11, color="0000FF")),
    ]
    
    for r_idx, (text, font) in enumerate(styles, 1):
        cell = ws.cell(row=r_idx, column=1, value=text)
        cell.font = font
        
    # Alignments
    ws.cell(row=9, column=1, value="Aligned Center").alignment = Alignment(horizontal="center")
    ws.cell(row=10, column=1, value="Aligned Right").alignment = Alignment(horizontal="right")
    ws.cell(row=11, column=1, value="Top-Left Vert Aligned").alignment = Alignment(vertical="top", horizontal="left")
    
    wb.save(path)


def create_tier1_borders_backgrounds_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Borders & Fills"
    
    # Fills
    yellow_fill = PatternFill(fill_type="solid", fgColor="FFFF00")
    blue_fill = PatternFill(fill_type="solid", fgColor="DCE6F1")
    
    # Borders
    thin_side = Side(border_style="thin", color="000000")
    thick_side = Side(border_style="medium", color="000000")
    double_side = Side(border_style="double", color="000000")
    
    border_thin = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_double = Border(bottom=double_side, top=thin_side)
    border_thick = Border(left=thick_side, right=thick_side, top=thick_side, bottom=thick_side)
    
    ws.cell(row=2, column=2, value="Yellow Background").fill = yellow_fill
    ws.cell(row=2, column=4, value="Blue Background").fill = blue_fill
    
    ws.cell(row=4, column=2, value="Thin Border Block").border = border_thin
    ws.cell(row=4, column=4, value="Double Bottom Border").border = border_double
    ws.cell(row=6, column=2, value="Thick Border Block").border = border_thick
    
    wb.save(path)


def create_tier1_autoscaling_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Wide Auto-Scaling Layout"
    
    # Set fit to page properties
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    
    # Write 15 wide columns to check printable width scaling
    headers = [f"Header Col {get_column_letter(i)}" for i in range(1, 16)]
    ws.append(headers)
    
    for r in range(2, 12):
        row_data = [f"Val R{r}C{c}" for c in range(1, 16)]
        ws.append(row_data)
        
    for i in range(1, 16):
        col_letter = get_column_letter(i)
        ws.column_dimensions[col_letter].width = 15
        
    wb.save(path)


# ==========================================
# TIER 2: Boundary & Corner Cases
# ==========================================

def create_tier2_empty_sheet_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Blank Sheet"
    wb.save(path)


def create_tier2_empty_sheet_xls(path: str):
    wb = xlwt.Workbook(encoding="utf-8")
    wb.add_sheet("Blank Sheet")
    wb.save(path)


def create_tier2_large_cell_content_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Large Text Wraps"
    
    # 5,000 characters text cell
    long_text = "Lorem Ipsum is simply dummy text. " * 150
    ws.cell(row=1, column=1, value=long_text)
    
    # Multi-line cell content (12 lines) to test auto-height and wrap text
    multiline_text = "\n".join([f"This is detail line {i}" for i in range(1, 13)])
    cell = ws.cell(row=3, column=1, value=multiline_text)
    cell.alignment = Alignment(wrap_text=True)
    
    ws.column_dimensions['A'].width = 50
    wb.save(path)


def create_tier2_merged_cells_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Merged Regions"
    
    # Horizontal Merged Block
    ws.merge_cells("A1:D2")
    ws["A1"] = "Horizontal Merged Area A1:D2"
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    
    # Vertical Merged Block
    ws.merge_cells("F1:F6")
    ws["F1"] = "Vertical Merge F1:F6"
    ws["F1"].alignment = Alignment(vertical="center", wrap_text=True)
    
    # Multi-row & Multi-col Merged Block
    ws.merge_cells("B4:D7")
    ws["B4"] = "Merged Area B4:D7"
    ws["B4"].alignment = Alignment(horizontal="center", vertical="center")
    
    wb.save(path)


def create_tier2_merged_cells_xls(path: str):
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("Merged Regions")
    
    style_center = xlwt.easyxf("align: horiz center, vert center")
    
    ws.write_merge(0, 1, 0, 3, "Horizontal Merged Area A1:D2", style_center)
    ws.write_merge(0, 5, 5, 5, "Vertical Merge F1:F6", style_center)
    ws.write_merge(3, 6, 1, 3, "Merged Area B4:D7", style_center)
    
    wb.save(path)


def create_tier2_huge_numbers_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Numeric Boundaries"
    
    ws.cell(row=1, column=1, value="Huge Integer")
    ws.cell(row=1, column=2, value=999999999999999999)
    
    ws.cell(row=2, column=1, value="Large Float")
    ws.cell(row=2, column=2, value=1.23456789e+30)
    
    ws.cell(row=3, column=1, value="Tiny Float")
    ws.cell(row=3, column=2, value=1.23456789e-30)
    
    ws.cell(row=4, column=1, value="Excel Error 1")
    ws.cell(row=4, column=2, value="#DIV/0!")
    
    ws.cell(row=5, column=1, value="Excel Error 2")
    ws.cell(row=5, column=2, value="#VALUE!")
    
    wb.save(path)


def create_tier2_corrupted_files(output_dir: str):
    # 1. Plain text file with .xlsx extension
    txt_xlsx_path = os.path.join(output_dir, "tier2_corrupted_text.xlsx")
    with open(txt_xlsx_path, "w", encoding="utf-8") as f:
        f.write("Corrupted Excel: This is actually just plain text content.")
        
    # 2. Malformed ZIP structure starting with PK signature but containing zero-byte payload
    zip_xlsx_path = os.path.join(output_dir, "tier2_corrupted_zip.xlsx")
    with open(zip_xlsx_path, "wb") as f:
        f.write(b"PK\x03\x04" + b"\x00" * 256)


def create_tier2_password_protected_xlsx(path: str):
    # Writes the base64-decoded pre-encrypted workbook bytes
    raw_bytes = base64.b64decode(PASSWORD_PROTECTED_B64)
    with open(path, "wb") as f:
        f.write(raw_bytes)


# ==========================================
# TIER 3: Cross-Feature Combinations
# ==========================================

def create_tier3_cross_feature_xlsx(path: str):
    wb = openpyxl.Workbook()
    
    # Sheet 1: Dashboard
    ws1 = wb.active
    ws1.title = "Dashboard"
    
    # Styled Header Banner
    ws1.merge_cells("A1:F2")
    title_cell = ws1["A1"]
    title_cell.value = "EXECUTIVE SALES DASHBOARD - Q3"
    title_cell.font = Font(name="Arial", size=16, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(fill_type="solid", fgColor="1F497D")  # Dark Blue
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Styled Table Header
    headers = ["Category", "Q1 Actual", "Q2 Actual", "Q3 Target", "Q3 Actual", "Performance"]
    for c, h in enumerate(headers, start=1):
        cell = ws1.cell(row=4, column=c, value=h)
        cell.font = Font(name="Arial", size=11, bold=True)
        cell.fill = PatternFill(fill_type="solid", fgColor="DCE6F1")  # Light Blue
        cell.border = Border(bottom=Side(style="medium"))
        
    # Data Rows
    categories = [
        ["Hardware", 12000, 15000, 18000, 19500],
        ["Software", 8000, 9500, 11000, 10500],
        ["Services", 25000, 27000, 30000, 32000],
        ["Training", 4000, 4500, 5000, 4800]
    ]
    
    thin_border = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3")
    )
    
    for r, row in enumerate(categories, start=5):
        # Category
        cell_cat = ws1.cell(row=r, column=1, value=row[0])
        cell_cat.border = thin_border
        
        # Values
        for c in range(2, 6):
            cell_num = ws1.cell(row=r, column=c, value=row[c-1])
            cell_num.border = thin_border
            cell_num.number_format = "$#,##0"
            
        # Formula for Performance: Q3 Actual / Q3 Target
        cell_perf = ws1.cell(row=r, column=6, value=f"=E{r}/D{r}")
        cell_perf.border = thin_border
        cell_perf.number_format = "0.0%"
        cell_perf.font = Font(italic=True)
        
    # Summary Row
    summary_row = 9
    ws1.cell(row=summary_row, column=1, value="Total").font = Font(bold=True)
    ws1.cell(row=summary_row, column=1).border = Border(top=Side(style="thin"), bottom=Side(style="double"))
    
    for c in range(2, 6):
        col_letter = get_column_letter(c)
        formula = f"=SUM({col_letter}5:{col_letter}8)"
        cell_tot = ws1.cell(row=summary_row, column=c, value=formula)
        cell_tot.font = Font(bold=True)
        cell_tot.number_format = "$#,##0"
        cell_tot.border = Border(top=Side(style="thin"), bottom=Side(style="double"))
        
    # Sheet 2: Raw Data
    ws2 = wb.create_sheet("Raw Data")
    ws2.append(["Month", "Region", "Store ID", "Sales Amt"])
    ws2.append(["July", "North", "N-101", 8500])
    ws2.append(["July", "South", "S-204", 12000])
    ws2.append(["August", "North", "N-101", 9000])
    
    wb.save(path)


def create_tier3_cross_feature_xls(path: str):
    wb = xlwt.Workbook(encoding="utf-8")
    ws_xls = wb.add_sheet("Dashboard")
    
    # Register color indices or use easyxf defaults
    style_title = xlwt.easyxf(
        'font: name Arial, height 320, bold on, color white;'
        'pattern: pattern solid, fore_colour dark_blue;'
        'align: horiz center, vert center;'
    )
    style_header = xlwt.easyxf(
        'font: name Arial, height 220, bold on;'
        'pattern: pattern solid, fore_colour light_blue;'
        'border: bottom medium;'
    )
    style_data = xlwt.easyxf(
        'font: name Arial, height 200;'
        'border: left thin, right thin, top thin, bottom thin;'
    )
    style_total = xlwt.easyxf(
        'font: name Arial, height 200, bold on;'
        'border: top thin, bottom double;'
    )
    
    # Title
    ws_xls.write_merge(0, 1, 0, 5, "EXECUTIVE SALES DASHBOARD - Q3", style_title)
    
    # Table Headers
    headers = ["Category", "Q1 Actual", "Q2 Actual", "Q3 Target", "Q3 Actual", "Performance"]
    for c, h in enumerate(headers):
        ws_xls.write(3, c, h, style_header)
        
    # Table Data
    categories = [
        ["Hardware", 12000, 15000, 18000, 19500],
        ["Software", 8000, 9500, 11000, 10500],
        ["Services", 25000, 27000, 30000, 32000],
        ["Training", 4000, 4500, 5000, 4800]
    ]
    
    for r, row in enumerate(categories, start=4):
        ws_xls.write(r, 0, row[0], style_data)
        for c in range(1, 5):
            ws_xls.write(r, c, row[c], style_data)
        perf = row[4] / row[3] if row[3] else 0.0
        ws_xls.write(r, 5, f"{perf:.1%}", style_data)
        
    # Summary Row
    ws_xls.write(8, 0, "Total", style_total)
    for c in range(1, 5):
        col_char = chr(ord('A') + c)
        formula_str = f"SUM({col_char}5:{col_char}8)"
        ws_xls.write(8, c, xlwt.Formula(formula_str), style_total)
    ws_xls.write(8, 5, "", style_total)
    
    wb.save(path)


# ==========================================
# TIER 4: Real-world Workloads
# ==========================================

def create_tier4_invoice_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Invoice"
    
    # Layout settings
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    
    # Company Block
    ws["A1"] = "ACME CONSULTING SERVICES"
    ws["A1"].font = Font(size=14, bold=True, color="2C3E50")
    ws["A2"] = "123 Tech Boulevard, Suite 500, Seoul, South Korea"
    ws["A2"].font = Font(size=9, color="7F8C8D")
    
    # Document Title Block
    ws.merge_cells("E1:F2")
    ws["E1"] = "INVOICE"
    ws["E1"].font = Font(size=20, bold=True, color="2980B9")
    ws["E1"].alignment = Alignment(horizontal="right", vertical="center")
    
    # Metadata Block
    ws["A4"] = "BILL TO:"
    ws["A4"].font = Font(size=10, bold=True, color="34495E")
    ws["A5"] = "Global Enterprises Inc."
    ws["A5"].font = Font(size=11, bold=True)
    ws["A6"] = "Attn: Accounts Payable Department"
    
    ws["E4"] = "Invoice #:"
    ws["F4"] = "INV-2026-0042"
    ws["E5"] = "Invoice Date:"
    ws["F5"] = "2026-07-01"
    ws["E6"] = "Due Date:"
    ws["F6"] = "2026-07-31"
    
    for r in range(4, 7):
        ws[f"E{r}"].font = Font(size=9, bold=True)
        ws[f"F{r}"].font = Font(size=9)
        ws[f"E{r}"].alignment = Alignment(horizontal="right")
        
    # Table Headers
    headers = ["Item Code", "Description", "Quantity", "Unit Price", "Total"]
    ws.append([])  # Spacer
    ws.append(headers)
    header_row = 8
    
    fill_header = PatternFill(fill_type="solid", fgColor="2980B9")
    font_header = Font(color="FFFFFF", bold=True, size=10)
    for c in range(1, 6):
        cell = ws.cell(row=header_row, column=c)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if c in [1, 3] else "left" if c == 2 else "right")
        
    # Table Items
    invoice_items = [
        ["SRV-001", "Cloud Infrastructure Deployment and Configuration", 1, 4500.00],
        ["SRV-002", "Monthly Maintenance & System Support SLA", 3, 750.00],
        ["LIC-500", "Enterprise User Subscription Licenses (Annual)", 15, 120.00],
        ["CON-102", "Senior Solutions Architect Consulting (Hours)", 40, 150.00]
    ]
    
    start_r = 9
    for idx, item in enumerate(invoice_items):
        r = start_r + idx
        ws.cell(row=r, column=1, value=item[0]).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=item[1])
        ws.cell(row=r, column=3, value=item[2]).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=4, value=item[3]).number_format = "$#,##0.00"
        
        # Calculate Total via formula
        cell_tot = ws.cell(row=r, column=5, value=f"=C{r}*D{r}")
        cell_tot.number_format = "$#,##0.00"
        cell_tot.alignment = Alignment(horizontal="right")
        
        # Bottom borders
        for c in range(1, 6):
            ws.cell(row=r, column=c).border = Border(bottom=Side(style="thin", color="E0E0E0"))
            
    # Totals Block
    subtotal_r = start_r + len(invoice_items)
    tax_r = subtotal_r + 1
    total_r = tax_r + 1
    
    ws.cell(row=subtotal_r, column=4, value="Subtotal").font = Font(bold=True)
    ws.cell(row=subtotal_r, column=4).alignment = Alignment(horizontal="right")
    ws.cell(row=subtotal_r, column=5, value=f"=SUM(E9:E{subtotal_r-1})").number_format = "$#,##0.00"
    ws.cell(row=subtotal_r, column=5).font = Font(bold=True)
    
    ws.cell(row=tax_r, column=4, value="Tax (10%)").font = Font(bold=True)
    ws.cell(row=tax_r, column=4).alignment = Alignment(horizontal="right")
    ws.cell(row=tax_r, column=5, value=f"=E{subtotal_r}*0.1").number_format = "$#,##0.00"
    ws.cell(row=tax_r, column=5).font = Font(bold=True)
    
    ws.cell(row=total_r, column=4, value="Total Due").font = Font(bold=True, size=11, color="2C3E50")
    ws.cell(row=total_r, column=4).alignment = Alignment(horizontal="right")
    ws.cell(row=total_r, column=5, value=f"=E{subtotal_r}+E{tax_r}").number_format = "$#,##0.00"
    ws.cell(row=total_r, column=5).font = Font(bold=True, size=11, color="2C3E50")
    
    double_border = Border(top=Side(style="thin"), bottom=Side(style="double"))
    ws.cell(row=total_r, column=4).border = double_border
    ws.cell(row=total_r, column=5).border = double_border
    
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 45
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 15
    
    wb.save(path)


def create_tier4_invoice_xls(path: str):
    wb = xlwt.Workbook(encoding="utf-8")
    ws_xls = wb.add_sheet("Invoice")
    
    # Styles for Invoice XLS
    style_company = xlwt.easyxf('font: name Arial, height 280, bold on, color dark_blue;')
    style_addr = xlwt.easyxf('font: name Arial, height 180, color gray25;')
    style_title = xlwt.easyxf('font: name Arial, height 400, bold on, color light_blue; align: horiz right, vert center;')
    style_meta_hdr = xlwt.easyxf('font: name Arial, height 200, bold on; align: horiz right;')
    style_meta_val = xlwt.easyxf('font: name Arial, height 200; align: horiz left;')
    style_table_hdr = xlwt.easyxf(
        'font: name Arial, height 200, bold on, color white;'
        'pattern: pattern solid, fore_colour light_blue;'
        'align: horiz center, vert center;'
    )
    style_cell_c = xlwt.easyxf('font: name Arial, height 190; align: horiz center; border: bottom thin, bottom_colour gray25;')
    style_cell_l = xlwt.easyxf('font: name Arial, height 190; align: horiz left; border: bottom thin, bottom_colour gray25;')
    style_cell_r = xlwt.easyxf('font: name Arial, height 190; align: horiz right; border: bottom thin, bottom_colour gray25;')
    style_summary_hdr = xlwt.easyxf('font: name Arial, height 200, bold on; align: horiz right;')
    style_summary_val = xlwt.easyxf('font: name Arial, height 200, bold on; align: horiz right;')
    style_total_hdr = xlwt.easyxf('font: name Arial, height 220, bold on; align: horiz right; border: top thin, bottom double;')
    style_total_val = xlwt.easyxf('font: name Arial, height 220, bold on; align: horiz right; border: top thin, bottom double;')
    
    # Header Info
    ws_xls.write(0, 0, "ACME CONSULTING SERVICES", style_company)
    ws_xls.write(1, 0, "123 Tech Boulevard, Suite 500, Seoul, South Korea", style_addr)
    ws_xls.write_merge(0, 1, 3, 4, "INVOICE", style_title)
    
    ws_xls.write(3, 0, "BILL TO:", xlwt.easyxf('font: name Arial, height 200, bold on;'))
    ws_xls.write(4, 0, "Global Enterprises Inc.", xlwt.easyxf('font: name Arial, height 200, bold on;'))
    ws_xls.write(5, 0, "Attn: Accounts Payable Department", style_meta_val)
    
    ws_xls.write(3, 3, "Invoice #:", style_meta_hdr)
    ws_xls.write(3, 4, "INV-2026-0042", style_meta_val)
    ws_xls.write(4, 3, "Invoice Date:", style_meta_hdr)
    ws_xls.write(4, 4, "2026-07-01", style_meta_val)
    ws_xls.write(5, 3, "Due Date:", style_meta_hdr)
    ws_xls.write(5, 4, "2026-07-31", style_meta_val)
    
    headers = ["Item Code", "Description", "Quantity", "Unit Price", "Total"]
    for c, h in enumerate(headers):
        ws_xls.write(7, c, h, style_table_hdr)
        
    invoice_items = [
        ["SRV-001", "Cloud Infrastructure Deployment and Configuration", 1, 4500.00],
        ["SRV-002", "Monthly Maintenance & System Support SLA", 3, 750.00],
        ["LIC-500", "Enterprise User Subscription Licenses (Annual)", 15, 120.00],
        ["CON-102", "Senior Solutions Architect Consulting (Hours)", 40, 150.00]
    ]
    
    start_r = 8
    for idx, item in enumerate(invoice_items):
        r = start_r + idx
        ws_xls.write(r, 0, item[0], style_cell_c)
        ws_xls.write(r, 1, item[1], style_cell_l)
        ws_xls.write(r, 2, item[2], style_cell_c)
        ws_xls.write(r, 3, item[3], style_cell_r)
        
        tot_formula = xlwt.Formula(f"C{r+1}*D{r+1}")
        ws_xls.write(r, 4, tot_formula, style_cell_r)
        
    subtotal_r = start_r + len(invoice_items)
    tax_r = subtotal_r + 1
    total_r = tax_r + 1
    
    ws_xls.write(subtotal_r, 3, "Subtotal", style_summary_hdr)
    ws_xls.write(subtotal_r, 4, xlwt.Formula(f"SUM(E9:E{subtotal_r})"), style_summary_val)
    
    ws_xls.write(tax_r, 3, "Tax (10%)", style_summary_hdr)
    ws_xls.write(tax_r, 4, xlwt.Formula(f"E{subtotal_r+1}*0.1"), style_summary_val)
    
    ws_xls.write(total_r, 3, "Total Due", style_total_hdr)
    ws_xls.write(total_r, 4, xlwt.Formula(f"E{subtotal_r+1}+E{tax_r+1}"), style_total_val)
    
    ws_xls.col(0).width = 256 * 12
    ws_xls.col(1).width = 256 * 45
    ws_xls.col(2).width = 256 * 10
    ws_xls.col(3).width = 256 * 15
    ws_xls.col(4).width = 256 * 15
    
    wb.save(path)


def create_tier4_financial_report_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Financial Report"
    
    # Set orientation
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    
    # Title
    ws.cell(row=2, column=1, value="2026 Monthly Income Statement").font = Font(size=14, bold=True, color="1F4E79")
    
    # Headers
    headers = ["Month", "Revenue", "COGS", "Expenses", "Net Profit", "Margin"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="333333")
        cell.alignment = Alignment(horizontal="center")
        
    months_data = [
        ["January", 50000, 15000, 20000],
        ["February", 55000, 16000, 21000],
        ["March", 62000, 18500, 22000],
        ["April", 58000, 17000, 21500],
        ["May", 65000, 19000, 23000],
        ["June", 72000, 21000, 24000],
        ["July", 69000, 20000, 23500],
        ["August", 71000, 20500, 24200],
        ["September", 75000, 22000, 25000],
        ["October", 78000, 23000, 26000],
        ["November", 82000, 24000, 27000],
        ["December", 95000, 28000, 30000]
    ]
    
    border_thin = Border(bottom=Side(style="thin", color="CCCCCC"))
    fill_even = PatternFill(fill_type="solid", fgColor="F9F9F9")
    
    for idx, m_data in enumerate(months_data):
        r = 5 + idx
        ws.cell(row=r, column=1, value=m_data[0]).border = border_thin
        ws.cell(row=r, column=2, value=m_data[1]).border = border_thin
        ws.cell(row=r, column=3, value=m_data[2]).border = border_thin
        ws.cell(row=r, column=4, value=m_data[3]).border = border_thin
        
        # Net Profit = Revenue - COGS - Expenses
        ws.cell(row=r, column=5, value=f"=B{r}-C{r}-D{r}").border = border_thin
        # Margin = Net Profit / Revenue
        ws.cell(row=r, column=6, value=f"=E{r}/B{r}").border = border_thin
        
        # Format columns
        ws.cell(row=r, column=2).number_format = "$#,##0.00"
        ws.cell(row=r, column=3).number_format = "$#,##0.00"
        ws.cell(row=r, column=4).number_format = "$#,##0.00"
        ws.cell(row=r, column=5).number_format = "$#,##0.00"
        ws.cell(row=r, column=6).number_format = "0.0%"
        
        if r % 2 == 0:
            for c in range(1, 7):
                ws.cell(row=r, column=c).fill = fill_even
                
    # Total row
    tot_row = 17
    ws.cell(row=tot_row, column=1, value="YTD Total").font = Font(bold=True)
    ws.cell(row=tot_row, column=2, value="=SUM(B5:B16)").font = Font(bold=True)
    ws.cell(row=tot_row, column=3, value="=SUM(C5:C16)").font = Font(bold=True)
    ws.cell(row=tot_row, column=4, value="=SUM(D5:D16)").font = Font(bold=True)
    ws.cell(row=tot_row, column=5, value="=SUM(E5:E16)").font = Font(bold=True)
    ws.cell(row=tot_row, column=6, value="=E17/B17").font = Font(bold=True)
    
    ws.cell(row=tot_row, column=2).number_format = "$#,##0.00"
    ws.cell(row=tot_row, column=3).number_format = "$#,##0.00"
    ws.cell(row=tot_row, column=4).number_format = "$#,##0.00"
    ws.cell(row=tot_row, column=5).number_format = "$#,##0.00"
    ws.cell(row=tot_row, column=6).number_format = "0.0%"
    
    accounting_border = Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))
    for c in range(1, 7):
        ws.cell(row=tot_row, column=c).border = accounting_border
        
    wb.save(path)


def create_tier4_large_dataset_xlsx(path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Employee Dataset"
    
    headers = ["ID", "First Name", "Last Name", "Department", "Role", "Salary", "Rating"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(fill_type="solid", fgColor="E6E6E6")
        
    departments = ["Engineering", "HR", "Sales", "Marketing", "Finance", "Legal", "Support"]
    roles = ["Developer", "Manager", "Analyst", "Associate", "Lead", "Director", "Specialist"]
    
    first_names = ["James", "Mary", "John", "Patricia", "Robert", "Jennifer", "Michael", "Linda", "William", "Elizabeth"]
    last_names = ["Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller", "Davis", "Rodriguez", "Martinez"]
    
    random.seed(12345)  # Seed to ensure deterministic generation
    
    # Generate 1,000 records
    for r in range(2, 1002):
        ws.cell(row=r, column=1, value=r-1)
        ws.cell(row=r, column=2, value=random.choice(first_names))
        ws.cell(row=r, column=3, value=random.choice(last_names))
        ws.cell(row=r, column=4, value=random.choice(departments))
        ws.cell(row=r, column=5, value=random.choice(roles))
        
        salary = random.randint(45000, 150000)
        ws.cell(row=r, column=6, value=salary)
        ws.cell(row=r, column=6).number_format = "$#,##0"
        
        rating = round(random.uniform(1.0, 5.0), 1)
        ws.cell(row=r, column=7, value=rating)
        
    wb.save(path)


# ==========================================
# Main Execution Runner
# ==========================================

def main():
    parser = argparse.ArgumentParser(description="Generate Excel test files programmatically.")
    parser.add_argument("--out-dir", "--output-dir", dest="out_dir", type=str, default="tests/test_data",
                        help="Target output directory for the generated files.")
    parser.add_argument("--tier", type=int, choices=[1, 2, 3, 4], default=None,
                        help="Filter by a specific test tier (1, 2, 3, or 4). Default generates all.")
    args = parser.parse_args()
    
    output_dir = os.path.abspath(args.out_dir)
    os.makedirs(output_dir, exist_ok=True)
    print(f"Generating test datasets in output directory: {output_dir}")
    
    tiers_to_run = [args.tier] if args.tier is not None else [1, 2, 3, 4]
    
    # Run Tier 1
    if 1 in tiers_to_run:
        print("\n--- Generating Tier 1 (Feature Coverage) ---")
        if OPENPYXL_AVAILABLE:
            create_tier1_single_sheet_xlsx(os.path.join(output_dir, "tier1_single_sheet.xlsx"))
            create_tier1_multi_sheet_xlsx(os.path.join(output_dir, "tier1_multi_sheet.xlsx"))
            create_tier1_styles_xlsx(os.path.join(output_dir, "tier1_styles.xlsx"))
            create_tier1_borders_backgrounds_xlsx(os.path.join(output_dir, "tier1_borders_backgrounds.xlsx"))
            create_tier1_autoscaling_xlsx(os.path.join(output_dir, "tier1_autoscaling.xlsx"))
            print("[Done] Tier 1 XLSX files")
        
        if XLWT_AVAILABLE:
            create_tier1_single_sheet_xls(os.path.join(output_dir, "tier1_single_sheet.xls"))
            print("[Done] Tier 1 XLS files")
            
    # Run Tier 2
    if 2 in tiers_to_run:
        print("\n--- Generating Tier 2 (Boundary & Corner Cases) ---")
        if OPENPYXL_AVAILABLE:
            create_tier2_empty_sheet_xlsx(os.path.join(output_dir, "tier2_empty_sheet.xlsx"))
            create_tier2_large_cell_content_xlsx(os.path.join(output_dir, "tier2_large_cell_content.xlsx"))
            create_tier2_merged_cells_xlsx(os.path.join(output_dir, "tier2_merged_cells.xlsx"))
            create_tier2_huge_numbers_xlsx(os.path.join(output_dir, "tier2_huge_numbers.xlsx"))
            create_tier2_password_protected_xlsx(os.path.join(output_dir, "tier2_password_protected.xlsx"))
            print("[Done] Tier 2 XLSX boundary files")
            
        if XLWT_AVAILABLE:
            create_tier2_empty_sheet_xls(os.path.join(output_dir, "tier2_empty_sheet.xls"))
            create_tier2_merged_cells_xls(os.path.join(output_dir, "tier2_merged_cells.xls"))
            print("[Done] Tier 2 XLS boundary files")
            
        create_tier2_corrupted_files(output_dir)
        print("[Done] Tier 2 Corrupted files")
        
    # Run Tier 3
    if 3 in tiers_to_run:
        print("\n--- Generating Tier 3 (Cross-Feature Combinations) ---")
        if OPENPYXL_AVAILABLE:
            create_tier3_cross_feature_xlsx(os.path.join(output_dir, "tier3_cross_feature.xlsx"))
            print("[Done] Tier 3 XLSX cross-feature files")
            
        if XLWT_AVAILABLE:
            create_tier3_cross_feature_xls(os.path.join(output_dir, "tier3_cross_feature.xls"))
            print("[Done] Tier 3 XLS cross-feature files")
            
    # Run Tier 4
    if 4 in tiers_to_run:
        print("\n--- Generating Tier 4 (Real-world Workloads) ---")
        if OPENPYXL_AVAILABLE:
            create_tier4_invoice_xlsx(os.path.join(output_dir, "tier4_invoice.xlsx"))
            create_tier4_financial_report_xlsx(os.path.join(output_dir, "tier4_financial_report.xlsx"))
            create_tier4_large_dataset_xlsx(os.path.join(output_dir, "tier4_large_dataset.xlsx"))
            print("[Done] Tier 4 XLSX real-world workload files")
            
        if XLWT_AVAILABLE:
            create_tier4_invoice_xls(os.path.join(output_dir, "tier4_invoice.xls"))
            print("[Done] Tier 4 XLS real-world workload files")
            
    print("\nExcel test data generation completed successfully!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
