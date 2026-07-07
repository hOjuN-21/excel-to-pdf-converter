import os
import sys
import subprocess
import shutil
import html
import tempfile
from typing import List, Dict, Tuple, Callable, Optional

# Attempt to import winreg on Windows systems
try:
    import winreg
except ImportError:
    winreg = None

# Attempt to import openpyxl and xlrd
try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

try:
    import xlrd
except ImportError:
    xlrd = None

# Attempt to import ReportLab
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, PageBreak, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.pdfmetrics import registerFontFamily
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False


def detect_libreoffice() -> Optional[str]:
    """
    Detects the path to LibreOffice (soffice.exe) on Windows.
    Checks:
    1. User-defined environment variable (LIBREOFFICE_PATH or SOFFICE_PATH).
    2. PATH environment variable.
    3. Windows Registry (App Paths for soffice.exe).
    4. Common default installation directories on Windows.
    
    Returns:
        The absolute path to soffice.exe, or None if not found.
    """
    # 1. Check custom environment variables
    env_paths = ["LIBREOFFICE_PATH", "SOFFICE_PATH"]
    for env_var in env_paths:
        path = os.environ.get(env_var)
        if path and os.path.isfile(path):
            return os.path.abspath(path)
        elif path and os.path.isdir(path):
            soffice_exe = os.path.join(path, "soffice.exe")
            if os.path.isfile(soffice_exe):
                return os.path.abspath(soffice_exe)
            soffice_bin = os.path.join(path, "program", "soffice.exe")
            if os.path.isfile(soffice_bin):
                return os.path.abspath(soffice_bin)

    # 2. Check PATH environment variable
    soffice_path = shutil.which("soffice") or shutil.which("soffice.exe")
    if soffice_path:
        return os.path.abspath(soffice_path)

    # 3. Check Windows Registry (App Paths)
    if winreg is not None:
        registry_paths = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\LibreOffice\UNO\InstallPath"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath")
        ]
        for hkey, subkey in registry_paths:
            try:
                with winreg.OpenKey(hkey, subkey) as key:
                    try:
                        # For App Paths, the default value contains the path to the executable
                        # For InstallPath, the default value contains the path to the program directory
                        path, _ = winreg.QueryValueEx(key, "")
                        if path:
                            path = os.path.expandvars(str(path))
                            if os.path.isdir(path):
                                soffice_exe = os.path.join(path, "soffice.exe")
                                if os.path.isfile(soffice_exe):
                                    return os.path.abspath(soffice_exe)
                            elif os.path.isfile(path):
                                return os.path.abspath(path)
                    except FileNotFoundError:
                        continue
            except OSError:
                continue

    # 4. Check common default installation paths
    program_files = os.environ.get("ProgramFiles", r"C:\Program Files")
    program_files_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    local_app_data = os.environ.get("LocalAppData", os.path.expanduser(r"~\AppData\Local"))

    common_paths = [
        os.path.join(program_files, "LibreOffice", "program", "soffice.exe"),
        os.path.join(program_files_x86, "LibreOffice", "program", "soffice.exe"),
        os.path.join(local_app_data, "Programs", "LibreOffice", "program", "soffice.exe"),
    ]
    for path in common_paths:
        if os.path.isfile(path):
            return os.path.abspath(path)

    return None


def register_korean_fonts() -> str:
    """
    Finds and registers Korean fonts in ReportLab.
    Returns the name of the registered font to be used as the default font,
    or 'Helvetica' if no Korean font is found.
    """
    if not REPORTLAB_AVAILABLE:
        return "Helvetica"

    win_dir = os.environ.get("SystemRoot") or os.environ.get("windir") or "C:\\Windows"
    fonts_dir = os.path.join(win_dir, "Fonts")
    
    candidates = [
        ("MalgunGothic", "malgun.ttf", "malgunbd.ttf"),
        ("Gulim", "gulim.ttc", None),
        ("Batang", "batang.ttc", None),
    ]
    
    for family, normal_file, bold_file in candidates:
        normal_path = os.path.join(fonts_dir, normal_file)
        if os.path.isfile(normal_path):
            try:
                # Register normal font
                if normal_path.lower().endswith('.ttc'):
                    pdfmetrics.registerFont(TTFont(family, normal_path, subfontIndex=0))
                else:
                    pdfmetrics.registerFont(TTFont(family, normal_path))
                
                # Check for bold version if specified
                bold_registered = False
                if bold_file:
                    bold_path = os.path.join(fonts_dir, bold_file)
                    if os.path.isfile(bold_path):
                        bold_family = f"{family}-Bold"
                        try:
                            if bold_path.lower().endswith('.ttc'):
                                pdfmetrics.registerFont(TTFont(bold_family, bold_path, subfontIndex=0))
                            else:
                                pdfmetrics.registerFont(TTFont(bold_family, bold_path))
                            bold_registered = True
                        except Exception:
                            pass
                
                if bold_registered:
                    registerFontFamily(family, normal=family, bold=f"{family}-Bold", italic=family, boldItalic=f"{family}-Bold")
                else:
                    registerFontFamily(family, normal=family, bold=family, italic=family, boldItalic=family)
                
                return family
            except Exception as e:
                print(f"Failed to register Korean font family {family}: {e}", file=sys.stderr)
                continue
                
    return "Helvetica"


def get_horizontal_alignment(cell_value, alignment_obj) -> int:
    """
    Returns ReportLab alignment integer: 0=Left, 1=Center, 2=Right.
    """
    if alignment_obj and alignment_obj.horizontal:
        horiz = alignment_obj.horizontal
        if horiz == 'center':
            return 1
        elif horiz == 'right':
            return 2
        elif horiz == 'left':
            return 0
            
    # Default alignment based on type
    if isinstance(cell_value, (int, float)) and not isinstance(cell_value, bool):
        return 2 # Right
    elif isinstance(cell_value, bool):
        return 1 # Center
    return 0 # Left


class ExcelToPDFConverter:
    """
    Hybrid Excel to PDF Converter.
    Tries Tier 1 (LibreOffice CLI) first. If not available or fails,
    falls back to Tier 2 (Pure-Python ReportLab renderer using openpyxl and xlrd).
    """
    def __init__(self, output_dir: Optional[str] = None):
        """
        Initializes the converter.
        
        Args:
            output_dir: Optional default directory to save output PDFs.
        """
        self.output_dir = output_dir
        self.soffice_path = detect_libreoffice()

    def convert_file(self, input_path: str, output_dir: Optional[str] = None) -> Tuple[bool, str]:
        """
        Converts a single Excel file to PDF.
        
        Args:
            input_path: Absolute path of the input Excel file (.xlsx or .xls).
            output_dir: Optional override for the output directory.
            
        Returns:
            A tuple of (success_boolean, message_string).
        """
        # 1. Validation
        if not os.path.isfile(input_path):
            return False, f"Input file does not exist: {input_path}"

        ext = os.path.splitext(input_path)[1].lower()
        if ext not in [".xlsx", ".xls"]:
            return False, f"Unsupported file format: {ext}. Only .xlsx and .xls are supported."

        # 2. Output directory determination
        target_dir = output_dir or self.output_dir or os.path.dirname(input_path)
        os.makedirs(target_dir, exist_ok=True)

        # 3. Tier 1: LibreOffice Headless Subprocess
        if self.soffice_path:
            success, msg = self._convert_via_libreoffice(input_path, target_dir)
            if success:
                return True, f"Success: {msg}"
            # Log failure and fall through to fallback
            print(f"LibreOffice conversion failed, falling back to pure-Python. Error: {msg}", file=sys.stderr)

        # 4. Tier 2: Pure-Python Fallback (openpyxl/xlrd + ReportLab)
        success, msg = self._convert_via_fallback(input_path, target_dir)
        if success:
            return True, f"Success (fallback): {msg}"
        else:
            return False, f"Conversion failed: {msg}"

    def convert_files(self, input_paths: List[str], output_dir: str, 
                      progress_callback: Optional[Callable[[int, str], None]] = None) -> Dict[str, Tuple[bool, str]]:
        """
        Converts a list of Excel files to PDFs.
        
        Args:
            input_paths: List of absolute file paths to convert.
            output_dir: Target output directory.
            progress_callback: Optional callback receiving (completed_count, current_file_name).
            
        Returns:
            A dictionary mapping input paths to (success, message).
        """
        results = {}
        total = len(input_paths)
        
        for idx, path in enumerate(input_paths):
            success, msg = self.convert_file(path, output_dir)
            results[path] = (success, msg)
            if progress_callback:
                try:
                    progress_callback(idx + 1, os.path.basename(path))
                except Exception as e:
                    print(f"Error in progress callback: {e}", file=sys.stderr)
                    
        return results

    def _convert_via_libreoffice(self, input_path: str, output_dir: str) -> Tuple[bool, str]:
        """
        Runs headless LibreOffice to perform high-fidelity PDF conversion.
        """
        try:
            with tempfile.TemporaryDirectory() as temp_profile_dir:
                profile_path = temp_profile_dir.replace(os.sep, '/')
                if not profile_path.startswith('/'):
                    profile_path = '/' + profile_path
                profile_uri = f"file://{profile_path}"
                
                cmd = [
                    self.soffice_path,
                    "--headless",
                    f"-env:UserInstallation={profile_uri}",
                    "--convert-to", "pdf",
                    "--outdir", output_dir,
                    input_path
                ]
                
                # Run subprocess with a timeout of 60 seconds to prevent hanging
                result = subprocess.run(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    timeout=60,
                    check=False
                )
                
                if result.returncode == 0:
                    # Verify that output file actually exists
                    base_name = os.path.splitext(os.path.basename(input_path))[0]
                    expected_pdf = os.path.join(output_dir, f"{base_name}.pdf")
                    if os.path.isfile(expected_pdf) and os.path.getsize(expected_pdf) > 0:
                        return True, f"Converted via LibreOffice to {expected_pdf}"
                    else:
                        return False, "LibreOffice returned success but output PDF is missing or empty."
                else:
                    return False, f"soffice exited with code {result.returncode}. Stderr: {result.stderr.strip()}"
                
        except subprocess.TimeoutExpired:
            return False, "LibreOffice conversion timed out."
        except Exception as e:
            return False, f"Exception during LibreOffice invocation: {str(e)}"

    def _convert_via_fallback(self, input_path: str, output_dir: str) -> Tuple[bool, str]:
        """
        Pure-Python fallback rendering using openpyxl/xlrd + ReportLab.
        """
        ext = os.path.splitext(input_path)[1].lower()
        base_name = os.path.splitext(os.path.basename(input_path))[0]
        output_pdf_path = os.path.join(output_dir, f"{base_name}.pdf")

        # Dynamically check for ReportLab import
        if not REPORTLAB_AVAILABLE:
            return False, "ReportLab library is not installed."

        try:
            story = []
            registered_font = register_korean_fonts()
            
            # Determine pagesize, margins, and load worksheets
            is_landscape = False
            margin_left = 36
            margin_right = 36
            margin_top = 36
            margin_bottom = 36
            
            if ext == ".xlsx":
                if openpyxl is None:
                    return False, "openpyxl library is not installed."
                
                # Load workbook with data_only=True to evaluate formulas
                wb = openpyxl.load_workbook(input_path, data_only=True, read_only=False)
                
                # Layout selection
                for ws in wb.worksheets:
                    max_col = ws.max_column or 0
                    if max_col > 8:
                        is_landscape = True
                        break
                    
                    # Calculate total width of columns for this sheet
                    col_widths = []
                    for c in range(max_col):
                        col_letter = get_column_letter(c + 1)
                        col_dim = ws.column_dimensions.get(col_letter)
                        width_chars = col_dim.width if col_dim and col_dim.width else 10.0
                        col_widths.append(width_chars * 7.2)
                    if sum(col_widths) > 523.27:
                        is_landscape = True
                        break
                
                # Extract page margins from the first worksheet if available
                if wb.worksheets:
                    first_ws = wb.worksheets[0]
                    if first_ws.page_margins:
                        if first_ws.page_margins.left is not None:
                            margin_left = first_ws.page_margins.left * 72
                        if first_ws.page_margins.right is not None:
                            margin_right = first_ws.page_margins.right * 72
                        if first_ws.page_margins.top is not None:
                            margin_top = first_ws.page_margins.top * 72
                        if first_ws.page_margins.bottom is not None:
                            margin_bottom = first_ws.page_margins.bottom * 72

                sheet_names = wb.sheetnames
                for idx, name in enumerate(sheet_names):
                    ws = wb[name]
                    flowables = self._render_xlsx_sheet_to_flowables(ws, registered_font, is_landscape, margin_left, margin_right)
                    if flowables:
                        story.extend(flowables)
                        if idx < len(sheet_names) - 1:
                            story.append(PageBreak())
                wb.close()
                
            elif ext == ".xls":
                if xlrd is None:
                    return False, "xlrd library is not installed."
                
                # Load workbook with formatting_info=True for styling
                wb = xlrd.open_workbook(input_path, formatting_info=True)
                
                # Layout selection
                for ws in wb.sheets():
                    if ws.ncols > 8:
                        is_landscape = True
                        break
                    col_widths = []
                    for c in range(ws.ncols):
                        width_val = ws.colinfo_map[c].width if c in getattr(ws, 'colinfo_map', {}) else (getattr(ws, 'standard_width', None) or 2925)
                        char_width = width_val / 256.0
                        col_widths.append(max(char_width, 1.0) * 7.2)
                    if sum(col_widths) > 523.27:
                        is_landscape = True
                        break

                sheet_names = wb.sheet_names()
                for idx, name in enumerate(sheet_names):
                    ws = wb.sheet_by_name(name)
                    flowables = self._render_xls_sheet_to_flowables(wb, ws, registered_font, is_landscape, margin_left, margin_right)
                    if flowables:
                        story.extend(flowables)
                        if idx < len(sheet_names) - 1:
                            story.append(PageBreak())
            else:
                return False, f"Unsupported file type: {ext}"

            if not story:
                return False, "Excel file is empty or contains no renderable sheets."

            page_width, page_height = A4
            if is_landscape:
                page_width, page_height = page_height, page_width # Landscape

            doc = SimpleDocTemplate(
                output_pdf_path,
                pagesize=(page_width, page_height),
                leftMargin=margin_left,
                rightMargin=margin_right,
                topMargin=margin_top,
                bottomMargin=margin_bottom
            )
            
            doc.build(story)
            return True, f"Converted via ReportLab fallback to {output_pdf_path}"

        except Exception as e:
            import traceback
            traceback.print_exc()
            return False, f"Fallback rendering error: {str(e)}"

    def _render_xlsx_sheet_to_flowables(self, ws, registered_font: str, is_landscape: bool, margin_left: float, margin_right: float) -> List:
        """
        Renders an openpyxl Worksheet to a list of ReportLab Flowables.
        """
        max_row = ws.max_row
        max_col = ws.max_column

        if not max_row or not max_col or (max_row == 1 and max_col == 1 and ws.cell(row=1, column=1).value is None):
            return []

        # 1. Map merged cells for quick lookup
        merged_lookup = {}
        span_commands = []
        for merged_range in ws.merged_cells.ranges:
            min_col, min_row, max_col_range, max_row_range = (
                merged_range.min_col, merged_range.min_row, merged_range.max_col, merged_range.max_row
            )
            # Clamp to actual max bounds
            max_col_range = min(max_col_range, max_col)
            max_row_range = min(max_row_range, max_row)
            
            rlo, rhi, clo, chi = min_row - 1, max_row_range - 1, min_col - 1, max_col_range - 1
            if rhi >= rlo and chi >= clo:
                span_commands.append(('SPAN', (clo, rlo), (chi, rhi)))
                for r in range(rlo, rhi + 1):
                    for c in range(clo, chi + 1):
                        merged_lookup[(r, c)] = (rlo, clo)

        # 2. Extract column widths
        col_widths = []
        for c in range(max_col):
            col_letter = get_column_letter(c + 1)
            col_dim = ws.column_dimensions.get(col_letter)
            width_chars = col_dim.width if col_dim and col_dim.width else 10.0
            col_widths.append(width_chars * 7.2)  # Approximately 7.2 points per character

        # 3. Calculate page scaling
        page_width = 841.89 if is_landscape else 595.27
        printable_width = page_width - (margin_left + margin_right)
        total_width = sum(col_widths)
        scale_factor = min(1.0, printable_width / total_width) if total_width > 0 else 1.0

        # Scale column widths
        scaled_col_widths = [w * scale_factor for w in col_widths]

        # 4. Prepare data grid and cell styles
        table_data = [[None for _ in range(max_col)] for _ in range(max_row)]
        t_styles = [
            ('VALIGN', (0, 0), (-1, -1), 'BOTTOM'),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 4 * scale_factor),
            ('TOPPADDING', (0, 0), (-1, -1), 4 * scale_factor),
            ('LEFTPADDING', (0, 0), (-1, -1), 4 * scale_factor),
            ('RIGHTPADDING', (0, 0), (-1, -1), 4 * scale_factor),
        ]
        t_styles.extend(span_commands)

        # Helper to convert openpyxl color to ReportLab HexColor
        def get_rl_color(openpyxl_color):
            if not openpyxl_color:
                return None
            color_val = getattr(openpyxl_color, 'rgb', None) or getattr(openpyxl_color, 'value', None)
            if not color_val or not isinstance(color_val, str):
                return None
            if color_val.startswith('Theme') or len(color_val) not in [6, 8]:
                try:
                    int(color_val, 16)
                except ValueError:
                    return None
            
            # If ARGB (8 chars), strip alpha
            if len(color_val) == 8:
                color_val = color_val[2:]
            elif len(color_val) == 6:
                pass
            else:
                return None
            return colors.HexColor(f"#{color_val}")

        for r in range(max_row):
            for c in range(max_col):
                cell = ws.cell(row=r + 1, column=c + 1)
                
                # Check merge
                is_merged = (r, c) in merged_lookup
                is_child_merged = False
                if is_merged:
                    rlo, clo = merged_lookup[(r, c)]
                    if (r, c) != (rlo, clo):
                        is_child_merged = True
                        table_data[r][c] = ""

                # Background fill
                if cell.fill and cell.fill.fill_type == 'solid':
                    bg_color = get_rl_color(cell.fill.fgColor)
                    if bg_color:
                        t_styles.append(('BACKGROUND', (c, r), (c, r), bg_color))

                # Borders
                border = cell.border
                if border:
                    borders_to_check = [
                        ('top', 'LINEABOVE'),
                        ('bottom', 'LINEBELOW'),
                        ('left', 'LINEBEFORE'),
                        ('right', 'LINEAFTER')
                    ]
                    for border_attr, command in borders_to_check:
                        b_side = getattr(border, border_attr, None)
                        if b_side and b_side.style:
                            weight = 0.5
                            if b_side.style in ['medium', 'dashed']:
                                weight = 1.0
                            elif b_side.style in ['thick', 'double']:
                                weight = 2.0
                            b_color = get_rl_color(b_side.color) or colors.black
                            t_styles.append((command, (c, r), (c, r), weight * scale_factor, b_color))

                if is_child_merged:
                    continue

                # Content extraction
                val = cell.value
                val_str = "" if val is None else str(val)
                escaped_val = html.escape(val_str).replace("\n", "<br/>")

                # Style extraction
                cell_font = cell.font
                font_size = 10.0
                font_color = colors.black
                
                if cell_font:
                    font_size = cell_font.size if cell_font.size else 10.0
                    font_color = get_rl_color(cell_font.color) or colors.black
                    if cell_font.bold:
                        escaped_val = f"<b>{escaped_val}</b>"
                    if cell_font.italic:
                        escaped_val = f"<i>{escaped_val}</i>"

                scaled_font_size = max(6.0, font_size * scale_factor)

                # Alignment
                align = get_horizontal_alignment(val, cell.alignment)
                if cell.alignment and cell.alignment.vertical in ['top', 'center', 'bottom']:
                    valign_map = {'top': 'TOP', 'center': 'MIDDLE', 'bottom': 'BOTTOM'}
                    t_styles.append(('VALIGN', (c, r), (c, r), valign_map[cell.alignment.vertical]))
                else:
                    t_styles.append(('VALIGN', (c, r), (c, r), 'BOTTOM'))

                # Create specific paragraph style for this cell
                p_style_name = f"cell_{r}_{c}"
                p_style = ParagraphStyle(
                    name=p_style_name,
                    fontName=registered_font,
                    fontSize=scaled_font_size,
                    leading=scaled_font_size * 1.2,
                    textColor=font_color,
                    alignment=align
                )
                
                table_data[r][c] = Paragraph(escaped_val, p_style)
                            
        # Standard fallback grid style (light gray lines) for cells with no custom borders
        t_styles.append(('GRID', (0, 0), (-1, -1), 0.25, colors.lightgrey))

        t = Table(table_data, colWidths=scaled_col_widths)
        t.setStyle(TableStyle(t_styles))
        
        # Add Sheet title as a flowable header
        title_style = ParagraphStyle(
            name=f"title_{ws.title}",
            fontName=registered_font,
            fontSize=14,
            leading=18,
            spaceAfter=10
        )
        return [Paragraph(f"<b>{html.escape(ws.title)}</b>", title_style), Spacer(1, 10), t]

    def _render_xls_sheet_to_flowables(self, wb, ws, registered_font: str, is_landscape: bool, margin_left: float, margin_right: float) -> List:
        """
        Renders a xlrd Sheet to a list of ReportLab Flowables.
        """
        nrows = ws.nrows
        ncols = ws.ncols

        if not nrows or not ncols:
            return []

        # 1. Map merged cells
        merged_lookup = {}
        span_commands = []
        for rlo, rhi, clo, chi in ws.merged_cells:
            rhi_idx = rhi - 1
            chi_idx = chi - 1
            
            # Clamp bounds
            rhi_idx = min(rhi_idx, nrows - 1)
            chi_idx = min(chi_idx, ncols - 1)
            
            if rhi_idx >= rlo and chi_idx >= clo:
                span_commands.append(('SPAN', (clo, rlo), (chi_idx, rhi_idx)))
                for r in range(rlo, rhi_idx + 1):
                    for c in range(clo, chi_idx + 1):
                        merged_lookup[(r, c)] = (rlo, clo)

        # 2. Extract column widths
        col_widths = []
        for c in range(ncols):
            width_val = ws.colinfo_map[c].width if c in getattr(ws, 'colinfo_map', {}) else (getattr(ws, 'standard_width', None) or 2925)
            char_width = width_val / 256.0
            col_widths.append(max(char_width, 1.0) * 7.2)

        # 3. Calculate page scaling
        page_width = 841.89 if is_landscape else 595.27
        printable_width = page_width - (margin_left + margin_right)
        total_width = sum(col_widths)
        scale_factor = min(1.0, printable_width / total_width) if total_width > 0 else 1.0

        scaled_col_widths = [w * scale_factor for w in col_widths]

        # 4. Prepare data grid and cell styles
        table_data = [[None for _ in range(ncols)] for _ in range(nrows)]
        t_styles = [
            ('VALIGN', (0, 0), (-1, -1), 'BOTTOM'),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 4 * scale_factor),
            ('TOPPADDING', (0, 0), (-1, -1), 4 * scale_factor),
            ('LEFTPADDING', (0, 0), (-1, -1), 4 * scale_factor),
            ('RIGHTPADDING', (0, 0), (-1, -1), 4 * scale_factor),
        ]
        t_styles.extend(span_commands)

        # Helper to convert xlrd color index to ReportLab Color
        def get_rl_color(color_index):
            if not color_index or color_index not in wb.colour_map:
                return None
            color_tuple = wb.colour_map[color_index]
            if color_tuple is None:
                return None
            r, g, b = color_tuple
            return colors.Color(r/255.0, g/255.0, b/255.0)

        for r in range(nrows):
            for c in range(ncols):
                # Check merge
                is_merged = (r, c) in merged_lookup
                is_child_merged = False
                if is_merged:
                    rlo, clo = merged_lookup[(r, c)]
                    if (r, c) != (rlo, clo):
                        is_child_merged = True
                        table_data[r][c] = ""

                cell = ws.cell(r, c)
                xf_idx = cell.xf_index
                
                # Retrieve style format from xf
                if xf_idx < len(wb.xf_list):
                    xf = wb.xf_list[xf_idx]
                    
                    # Background fill info
                    background = xf.background
                    if background and background.fill_pattern == 1:  # Solid pattern
                        bg_color = get_rl_color(background.pattern_colour_index)
                        if bg_color:
                            t_styles.append(('BACKGROUND', (c, r), (c, r), bg_color))

                    # Borders info
                    border = xf.border
                    if border:
                        if border.left_line_style > 0:
                            weight = 0.5
                            if border.left_line_style in [2, 5]: # Medium
                                weight = 1.0
                            elif border.left_line_style in [3, 6]: # Thick
                                weight = 2.0
                            b_color = get_rl_color(border.left_colour_index) or colors.black
                            t_styles.append(('LINEBEFORE', (c, r), (c, r), weight * scale_factor, b_color))
                        if border.right_line_style > 0:
                            weight = 0.5
                            if border.right_line_style in [2, 5]:
                                weight = 1.0
                            elif border.right_line_style in [3, 6]:
                                weight = 2.0
                            b_color = get_rl_color(border.right_colour_index) or colors.black
                            t_styles.append(('LINEAFTER', (c, r), (c, r), weight * scale_factor, b_color))
                        if border.top_line_style > 0:
                            weight = 0.5
                            if border.top_line_style in [2, 5]:
                                weight = 1.0
                            elif border.top_line_style in [3, 6]:
                                weight = 2.0
                            b_color = get_rl_color(border.top_colour_index) or colors.black
                            t_styles.append(('LINEABOVE', (c, r), (c, r), weight * scale_factor, b_color))
                        if border.bottom_line_style > 0:
                            weight = 0.5
                            if border.bottom_line_style in [2, 5]:
                                weight = 1.0
                            elif border.bottom_line_style in [3, 6]:
                                weight = 2.0
                            b_color = get_rl_color(border.bottom_colour_index) or colors.black
                            t_styles.append(('LINEBELOW', (c, r), (c, r), weight * scale_factor, b_color))

                if is_child_merged:
                    continue

                val = cell.value
                val_str = "" if val is None else str(val)
                escaped_val = html.escape(val_str).replace("\n", "<br/>")

                font_size = 10.0
                font_color = colors.black
                bold = False
                italic = False
                align = 0  # Left
                
                if xf_idx < len(wb.xf_list):
                    xf = wb.xf_list[xf_idx]
                    
                    # Font info
                    if xf.font_index < len(wb.font_list):
                        font_obj = wb.font_list[xf.font_index]
                        font_size = font_obj.height / 20.0 if font_obj.height else 10.0
                        bold = font_obj.bold or font_obj.weight >= 700
                        italic = font_obj.italic
                        font_color = get_rl_color(font_obj.colour_index) or colors.black

                    # Alignment info
                    alignment = xf.alignment
                    if alignment:
                        if alignment.hor_align == 2:
                            align = 1
                        elif alignment.hor_align == 3:
                            align = 2
                        elif alignment.hor_align == 1:
                            align = 0
                        else:
                            # Default based on value type
                            align = get_horizontal_alignment(val, None)
                                
                        if alignment.vert_align in [0, 1, 2]:
                            valign_map = {0: 'TOP', 1: 'MIDDLE', 2: 'BOTTOM'}
                            t_styles.append(('VALIGN', (c, r), (c, r), valign_map[alignment.vert_align]))
                        else:
                            t_styles.append(('VALIGN', (c, r), (c, r), 'BOTTOM'))
                    else:
                        align = get_horizontal_alignment(val, None)
                        t_styles.append(('VALIGN', (c, r), (c, r), 'BOTTOM'))
                else:
                    align = get_horizontal_alignment(val, None)
                    t_styles.append(('VALIGN', (c, r), (c, r), 'BOTTOM'))

                # Apply bold / italic tags
                if bold:
                    escaped_val = f"<b>{escaped_val}</b>"
                if italic:
                    escaped_val = f"<i>{escaped_val}</i>"

                scaled_font_size = max(6.0, font_size * scale_factor)

                p_style_name = f"cell_{r}_{c}"
                p_style = ParagraphStyle(
                    name=p_style_name,
                    fontName=registered_font,
                    fontSize=scaled_font_size,
                    leading=scaled_font_size * 1.2,
                    textColor=font_color,
                    alignment=align
                )
                
                table_data[r][c] = Paragraph(escaped_val, p_style)

        # Standard fallback grid
        t_styles.append(('GRID', (0, 0), (-1, -1), 0.25, colors.lightgrey))

        t = Table(table_data, colWidths=scaled_col_widths)
        t.setStyle(TableStyle(t_styles))

        title_style = ParagraphStyle(
            name=f"title_{ws.name}",
            fontName=registered_font,
            fontSize=14,
            leading=18,
            spaceAfter=10
        )
        return [Paragraph(f"<b>{html.escape(ws.name)}</b>", title_style), Spacer(1, 10), t]
