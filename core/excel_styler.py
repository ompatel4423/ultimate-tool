"""
Excel Styling & Formatting Utility using OpenPyXL.
Produces publication-grade, professional spreadsheets with:
- Corporate Navy / Slate header styling
- Subtle alternating row zebra-striping
- Automatic cell type inference (numbers, currency, integers, dates)
- Dynamic auto-fit column widths
- Frozen top header rows and active auto-filters
"""

import re
from datetime import datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


HEADER_FILL = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")  # Slate 800
HEADER_FONT = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")   # Slate 50
TOTAL_FILL = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")   # Slate 100

THIN_BORDER_SIDE = Side(border_style="thin", color="CBD5E1")
CELL_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE
)

TOTAL_TOP_SIDE = Side(border_style="thin", color="475569")
TOTAL_BOTTOM_SIDE = Side(border_style="double", color="0F172A")
TOTAL_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=TOTAL_TOP_SIDE,
    bottom=TOTAL_BOTTOM_SIDE
)

BODY_FONT = Font(name="Segoe UI", size=10, color="0F172A")
BODY_FONT_BOLD = Font(name="Segoe UI", size=10, bold=True, color="0F172A")


def parse_cell_value(val):
    """
    Intelligently infer data types from strings so Excel treats numbers as numbers.
    Preserves leading-zero codes (like GSTINs, PIN codes, serial numbers).
    """
    if val is None:
        return None, None
    
    if isinstance(val, (int, float, bool, datetime)):
        return val, None
    
    s = str(val).strip()
    if not s or s.lower() in ("none", "null", "n/a", "-"):
        if s == "-":
            return "-", "center"
        return s, None

    # Replace currency symbols
    clean_num = re.sub(r'^[₹$€£]\s*', '', s).replace(',', '').strip()

    # Check for integer (without leading zero unless value is 0)
    if re.match(r'^-?\d+$', clean_num):
        if len(clean_num) > 1 and clean_num.startswith('0'):
            # Identifier like 00123 -> keep as text
            return s, "left"
        try:
            num = int(clean_num)
            return num, "#,##0"
        except ValueError:
            pass

    # Check for floating point number
    if re.match(r'^-?\d+\.\d+$', clean_num):
        try:
            num = float(clean_num)
            return num, "#,##0.00"
        except ValueError:
            pass

    # Check for percentage
    if re.match(r'^-?\d+(\.\d+)?%$', clean_num):
        try:
            p_val = float(clean_num.replace('%', '')) / 100.0
            return p_val, "0.00%"
        except ValueError:
            pass

    # Clean multi-line breaks for cleaner cell display
    cleaned_text = re.sub(r'[ \t]+', ' ', s)
    return cleaned_text, None


def apply_professional_style(ws, freeze_header=True, enable_filter=True):
    """
    Applies corporate formatting, auto column widths, borders, zebra striping,
    and number formats to an openpyxl worksheet.
    """
    ws.views.sheetView[0].showGridLines = True
    
    max_row = ws.max_row
    max_col = ws.max_column
    
    if max_row < 1 or max_col < 1:
        return

    # Track column widths
    col_widths = {}

    for row_idx in range(1, max_row + 1):
        is_header = (row_idx == 1)
        # Check if row looks like a total summary row
        first_cell_val = str(ws.cell(row=row_idx, column=1).value or "").lower()
        is_total_row = any(t in first_cell_val for t in ("total", "sum", "grand total", "net total"))

        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            val = cell.value

            parsed_val, num_fmt = parse_cell_value(val)
            if parsed_val is not None and parsed_val != val:
                cell.value = parsed_val

            if is_header:
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = CELL_BORDER
            elif is_total_row:
                cell.fill = TOTAL_FILL
                cell.font = BODY_FONT_BOLD
                cell.border = TOTAL_BORDER
                if isinstance(cell.value, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if num_fmt:
                        cell.number_format = num_fmt
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.font = BODY_FONT
                cell.border = CELL_BORDER
                
                # Alternating row colors
                if row_idx % 2 == 1:
                    cell.fill = ZEBRA_FILL
                
                # Alignment & number format
                if isinstance(cell.value, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if num_fmt:
                        cell.number_format = num_fmt
                elif num_fmt == "center":
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

            # Column width calculation
            str_repr = str(cell.value or "")
            col_letter = get_column_letter(col_idx)
            # Take longest line if multiple lines
            lines = str_repr.split('\n')
            max_line_len = max([len(l) for l in lines]) if lines else len(str_repr)
            current_max = col_widths.get(col_letter, 8)
            col_widths[col_letter] = max(current_max, min(max_line_len + 3, 50))

        if is_header:
            ws.row_dimensions[row_idx].height = 28
        else:
            ws.row_dimensions[row_idx].height = 20

    # Set adjusted column widths
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = max(width, 11)

    # Freeze header row
    if freeze_header and max_row > 1:
        ws.freeze_panes = "A2"

    # Auto filter
    if enable_filter and max_row > 1:
        last_col_letter = get_column_letter(max_col)
        ws.auto_filter.ref = f"A1:{last_col_letter}{max_row}"
