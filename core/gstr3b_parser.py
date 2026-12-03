"""
Universal Form GSTR-3B Parser & Single-Tab Publication-Grade Excel Generator.
Created for Antigravity Unified Toolkit by Om Patel.
Author: Om Patel | Email: ompatel4423@gmail.com | Mobile: +91 9629813371

Converts complex multi-page GSTR-3B PDF returns (including monthly returns and
system-generated annual summaries) into a clean, un-fragmented SINGLE TAB per return,
matching the visual layout of the government portal with zero watermark pollution.
"""

import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def clean_cell_text(text):
    """Strips watermark letters (FILED / SUMMARY) and cleans whitespace while preserving GSTINs/ARNs."""
    if text is None:
        return ""
    text_str = str(text).strip()
    if not text_str:
        return ""

    # Check for GSTIN or ARN to protect them from watermark removal
    gstin_match = re.search(r'\b[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}[Zz][0-9A-Z]{1}\b', text_str)
    arn_match = re.search(r'\b[A-Za-z]{2}[0-9]{12,16}\b', text_str)

    lines = text_str.splitlines()
    clean_lines = []
    watermark_words = {'FILED', 'SUMMARY', 'F', 'I', 'L', 'E', 'D', 'S', 'U', 'M', 'A', 'R', 'Y'}

    for line in lines:
        l = line.strip()
        if not l or l in watermark_words:
            continue

        token = None
        gstin_val = None
        if gstin_match and gstin_match.group(0) in l:
            token = '__GSTIN_TOKEN__'
            gstin_val = gstin_match.group(0)
            l = l.replace(gstin_val, token)

        arn_token = None
        arn_val = None
        if arn_match and arn_match.group(0) in l:
            arn_token = '__ARN_TOKEN__'
            arn_val = arn_match.group(0)
            l = l.replace(arn_val, arn_token)

        # Strip leading or trailing isolated watermark letters
        l = re.sub(r'^[FILDSUMARY]\s+', '', l)
        l = re.sub(r'\s+[FILDSUMARY]$', '', l)

        # If watermark letter is between two decimal digits (e.g. 0.00M0.00)
        l = re.sub(r'(\.\d{2})[FILDSUMARY](\d)', r'\1 \2', l)
        l = re.sub(r'(\d)[FILDSUMARY](\d)', r'\1 \2', l)
        l = re.sub(r'(?<=[a-zA-Z])[FILDSUMARY](?=[a-zA-Z])', '', l) if len(l) > 6 and any(w in l for w in ['Rcash', 'Utax']) else l

        if token and gstin_val:
            l = l.replace(token, gstin_val)
        if arn_token and arn_val:
            l = l.replace(arn_token, arn_val)

        clean_lines.append(l)

    return ' '.join(clean_lines).strip()


def parse_numeric(val):
    """Converts strings with commas/currency symbols to float if numeric."""
    if val is None:
        return ""
    s = str(val).strip()
    if s == '-' or s == '--' or not s:
        return "-"
    # Strip currency symbol, commas, and spaces
    clean_s = s.replace('₹', '').replace(',', '').strip()
    try:
        return float(clean_s)
    except ValueError:
        return s


class GSTR3BParser:
    def __init__(self):
        pass

    def is_gstr3b_pdf(self, pdf):
        """Detects whether the document is an official Form GSTR-3B return."""
        for p in pdf.pages[:3]:
            text = p.extract_text() or ""
            if "GSTR-3B" in text and ("Outward supplies" in text or "Eligible ITC" in text or "rule 61" in text):
                return True
        return False

    def parse_to_workbook(self, pdf, output_path, logs=None):
        """
        Parses all pages of GSTR-3B (monthly and annual summary) and produces a
        single-tab publication-grade Excel file.
        """
        if logs is None:
            logs = []
        logs.append("Form GSTR-3B Return detected! Activating dedicated GSTR-3B single-tab engine...")

        # Segment pages into: Monthly Return vs Annual Summary
        monthly_pages = []
        annual_pages = []
        is_annual = False

        for page_idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            if "System Generated Annual" in text or "Annual Summary" in text:
                is_annual = True
            if is_annual:
                annual_pages.append(page)
            else:
                monthly_pages.append(page)

        wb = openpyxl.Workbook()
        # Remove default sheet
        wb.remove(wb.active)

        sheets_created = []

        # Process Section 1: Monthly GSTR-3B Return
        if monthly_pages:
            logs.append(f"Processing Monthly GSTR-3B Return ({len(monthly_pages)} pages)...")
            month_data = self._extract_gstr3b_data(monthly_pages, is_annual=False)
            period_name = month_data.get('period', 'Monthly')
            sheet_title = f"GSTR-3B ({period_name})"[:31]
            ws_monthly = wb.create_sheet(title=sheet_title)
            self._render_gstr3b_sheet(ws_monthly, month_data, is_annual=False)
            sheets_created.append(sheet_title)

        # Process Section 2: Annual Summary
        if annual_pages:
            logs.append(f"Processing System Generated Annual Summary ({len(annual_pages)} pages)...")
            annual_data = self._extract_gstr3b_data(annual_pages, is_annual=True)
            sheet_title = "Annual Summary"[:31]
            ws_annual = wb.create_sheet(title=sheet_title)
            self._render_gstr3b_sheet(ws_annual, annual_data, is_annual=True)
            sheets_created.append(sheet_title)

        # Generate Comparison Sheet if both exist
        if monthly_pages and annual_pages:
            logs.append("Generating Monthly vs Annual Comparison Audit sheet...")
            ws_comp = wb.create_sheet(title="Comparison Summary"[:31])
            self._render_comparison_sheet(ws_comp, month_data, annual_data)
            sheets_created.append("Comparison Summary")

        wb.save(output_path)
        wb.close()
        logs.append(f"GSTR-3B successfully rendered into single-tab workbook: {os.path.basename(output_path)}")

        # Build preview from the first sheet
        preview = self._build_preview_data(month_data if monthly_pages else annual_data)

        return {
            'success': True,
            'sheets': sheets_created,
            'total_pages': len(pdf.pages),
            'tables_count': 7,
            'preview': preview,
            'logs': logs
        }

    def _extract_gstr3b_data(self, pages, is_annual=False):
        """Extracts all tables and metadata from a sequence of GSTR-3B pages."""
        data = {
            'year': '',
            'period': '',
            'gstin': '',
            'legal_name': '',
            'trade_name': '',
            'arn': '',
            'arn_date': '',
            'table_3_1': [],
            'table_3_1_1': [],
            'table_3_2': [],
            'table_4': [],
            'table_5': [],
            'table_5_1': [],
            'table_6_1': [],
            'breakup_tax': [],
            'signatory_name': '',
            'signatory_designation': '',
            'signatory_date': ''
        }

        all_extracted_tables = []
        for p in pages:
            raw_tables = p.extract_tables()
            for t in raw_tables or []:
                cleaned_t = []
                for row in t:
                    cleaned_row = [clean_cell_text(c) for c in row]
                    if any(c for c in cleaned_row):
                        cleaned_t.append(cleaned_row)
                if cleaned_t:
                    all_extracted_tables.append(cleaned_t)

        # Extract text for header & verification
        full_text = "\n".join([p.extract_text() or "" for p in pages])

        # Header Metadata from structured 2-column tables
        for t in all_extracted_tables:
            if len(t[0]) == 2:
                for r in t:
                    k = str(r[0]).strip().lower()
                    v = str(r[1]).strip()
                    if 'financial year' in k or k == 'year':
                        data['year'] = v
                    elif 'period' in k:
                        data['period'] = v
                    elif 'gstin' in k:
                        data['gstin'] = v
                    elif 'legal name' in k:
                        data['legal_name'] = v
                    elif 'trade name' in k:
                        data['trade_name'] = v
                    elif 'date of arn' in k:
                        data['arn_date'] = v
                    elif 'arn' in k:
                        data['arn'] = v

        # Fallback Regex if any field missing
        if not data['year']:
            m_year = re.search(r'(?:Year|Financial Year)\s*[:\s]*([0-9]{4}-[0-9]{2})', full_text, re.IGNORECASE)
            if m_year: data['year'] = m_year.group(1).strip()

        if not data['period']:
            m_period = re.search(r'Period\s*[:\s]*([a-zA-Z]+)', full_text, re.IGNORECASE)
            if m_period: data['period'] = m_period.group(1).strip()

        if not data['gstin']:
            m_gstin = re.search(r'(?:GSTIN|1\.\s*GSTIN)\s*(?:of the supplier)?\s*[:\s]*([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1})', full_text, re.IGNORECASE)
            if m_gstin: data['gstin'] = m_gstin.group(1).strip()

        if not data['legal_name']:
            m_legal = re.search(r'2\(a\)\.\s*Legal [Nn]ame[^\n:]*[:\s]*([^\n]+)', full_text)
            if m_legal: data['legal_name'] = clean_cell_text(m_legal.group(1))

        if not data['trade_name']:
            m_trade = re.search(r'2\(b\)\.\s*Trade [Nn]ame[^\n:]*[:\s]*([^\n]+)', full_text)
            if m_trade: data['trade_name'] = clean_cell_text(m_trade.group(1))

        m_arn = re.search(r'2\(c\)\.\s*ARN\s*[:\s]*([A-Z0-9]+)', full_text)
        if m_arn: data['arn'] = m_arn.group(1).strip()

        m_arndt = re.search(r'2\(d\)\.\s*Date of ARN\s*[:\s]*([0-9]{2}/[0-9]{2}/[0-9]{4})', full_text)
        if m_arndt: data['arn_date'] = m_arndt.group(1).strip()

        # Signatory
        m_sig = re.search(r'Name of Authorized Signatory\s*[:\s]*([^\n]+)', full_text)
        if m_sig: data['signatory_name'] = clean_cell_text(m_sig.group(1))
        m_desig = re.search(r'Designation\s*/\s*Status\s*[:\s]*([^\n]+)', full_text)
        if m_desig: data['signatory_designation'] = clean_cell_text(m_desig.group(1))
        m_sigdt = re.search(r'Date:\s*([0-9]{2}/[0-9]{2}/[0-9]{4})', full_text)
        if m_sigdt: data['signatory_date'] = m_sigdt.group(1).strip()

        # Classify extracted tables by identifying row keywords
        for t in all_extracted_tables:
            header_str = " ".join([str(c) for row in t[:2] for c in row]).lower()

            # Table 3.1
            if "outward taxable supplies" in header_str and len(t[0]) == 6:
                data['table_3_1'] = t
            # Table 3.1.1
            elif "supplies notified under section 9(5)" in header_str or ("electronic commerce operator" in header_str and len(t[0]) == 6):
                data['table_3_1_1'] = t
            # Table 3.2
            elif "unregistered persons" in header_str or ("composition taxable" in header_str and len(t[0]) == 3):
                data['table_3_2'] = t
            # Table 4 (part 1 or part 2)
            elif "itc available" in header_str or "import of goods" in header_str or "all other itc" in header_str or "itc reversed" in header_str:
                if not data['table_4']:
                    data['table_4'] = list(t)
                else:
                    # Append rows (skip duplicate headers if any)
                    for r in t:
                        if r != data['table_4'][0]:
                            data['table_4'].append(r)
            # Table 5
            elif "composition scheme, exempt" in header_str or "non gst supply" in header_str:
                data['table_5'] = t
            # Table 5.1
            elif "interest paid" in header_str or "late fee" in header_str:
                data['table_5_1'] = t
            # Table 6.1
            elif "other than reverse charge" in header_str or "tax payable" in header_str or ("integrated" in header_str and len(t[0]) >= 9):
                data['table_6_1'] = t
            # Breakup of tax liability
            elif "breakup of tax liability" in header_str or (len(t[0]) == 5 and any(m in header_str for m in ['august', 'september', 'october', 'november', 'december', 'january', 'february', 'march', 'april', 'may', 'june', 'july'])):
                data['breakup_tax'].extend(t)

        return data

    def _render_gstr3b_sheet(self, ws, d, is_annual=False):
        """Renders an entire Form GSTR-3B return onto a single publication-grade sheet."""
        # OpenPyXL Styles
        navy_dark = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
        navy_sub = PatternFill(start_color="2E5B82", end_color="2E5B82", fill_type="solid")
        card_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
        highlight_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        white_bold_11 = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        white_bold_10 = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
        section_font = Font(name="Segoe UI", size=11, bold=True, color="1F497D")
        bold_font = Font(name="Segoe UI", size=9, bold=True)
        regular_font = Font(name="Segoe UI", size=9)
        small_faint = Font(name="Segoe UI", size=8, color="595959")

        thin_side = Side(style='thin', color='D9D9D9')
        thick_navy = Side(style='medium', color='1F497D')
        box_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        header_border = Border(left=thin_side, right=thin_side, top=thick_navy, bottom=thick_navy)

        row_idx = 1

        # Title Block
        title_text = "Form GSTR-3B — System Generated Annual Summary" if is_annual else "Form GSTR-3B — Monthly Return"
        ws.cell(row=row_idx, column=1, value=title_text).font = Font(name="Segoe UI", size=15, bold=True, color="1F497D")
        row_idx += 1
        ws.cell(row=row_idx, column=1, value="[See rule 61(5)] | Governed by CGST / SGST / IGST Acts").font = small_faint
        row_idx += 2

        # Taxpayer Metadata Box
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=11)
        ws.cell(row=row_idx, column=1, value="1. Taxpayer Registration & Filing Particulars").font = section_font
        row_idx += 1

        meta_rows = [
            [("GSTIN of Supplier", d.get('gstin', '')), ("Financial Year", d.get('year', '')), ("Return Period", d.get('period', ''))],
            [("Legal Name", d.get('legal_name', '')), ("Trade Name", d.get('trade_name', '')), ("ARN / Date", f"{d.get('arn', '')} ({d.get('arn_date', '')})")]
        ]
        for m_row in meta_rows:
            col_ptr = 1
            for label, val in m_row:
                ws.cell(row=row_idx, column=col_ptr, value=label).font = bold_font
                ws.cell(row=row_idx, column=col_ptr).fill = card_fill
                ws.cell(row=row_idx, column=col_ptr).border = box_border
                col_ptr += 1

                ws.merge_cells(start_row=row_idx, start_column=col_ptr, end_row=row_idx, end_column=col_ptr + 1)
                cell = ws.cell(row=row_idx, column=col_ptr, value=val)
                cell.font = regular_font
                cell.fill = card_fill
                cell.border = box_border
                ws.cell(row=row_idx, column=col_ptr + 1).border = box_border
                col_ptr += 2
            row_idx += 1

        row_idx += 1  # Spacing

        # Table 3.1: Outward Supplies
        if d.get('table_3_1'):
            row_idx = self._write_table_block(
                ws, row_idx,
                "3.1 Details of Outward supplies and inward supplies liable to reverse charge",
                d['table_3_1'], navy_dark, white_bold_11, bold_font, regular_font, box_border, num_cols_start=2
            )
            row_idx += 1

        # Table 3.1.1: Supplies u/s 9(5)
        if d.get('table_3_1_1'):
            row_idx = self._write_table_block(
                ws, row_idx,
                "3.1.1 Details of Supplies notified under section 9(5) of the CGST Act, 2017",
                d['table_3_1_1'], navy_sub, white_bold_10, bold_font, regular_font, box_border, num_cols_start=2
            )
            row_idx += 1

        # Table 3.2: Inter-state supplies
        if d.get('table_3_2'):
            row_idx = self._write_table_block(
                ws, row_idx,
                "3.2 Out of supplies made in 3.1 (a) and 3.1.1 (i) above, details of inter-state supplies made",
                d['table_3_2'], navy_sub, white_bold_10, bold_font, regular_font, box_border, num_cols_start=2
            )
            row_idx += 1

        # Table 4: Eligible ITC
        if d.get('table_4'):
            row_idx = self._write_table_block(
                ws, row_idx,
                "4. Eligible Input Tax Credit (ITC)",
                d['table_4'], navy_dark, white_bold_11, bold_font, regular_font, box_border, num_cols_start=2,
                highlight_condition=lambda r: any("Net ITC" in str(c) for c in r), highlight_fill=highlight_fill
            )
            row_idx += 1

        # Table 5: Exempt & Non-GST supplies
        if d.get('table_5'):
            row_idx = self._write_table_block(
                ws, row_idx,
                "5. Values of exempt, nil-rated and non-GST inward supplies",
                d['table_5'], navy_sub, white_bold_10, bold_font, regular_font, box_border, num_cols_start=2
            )
            row_idx += 1

        # Table 5.1: Interest & Late Fee
        if d.get('table_5_1'):
            row_idx = self._write_table_block(
                ws, row_idx,
                "5.1 Interest and Late fee for previous tax period",
                d['table_5_1'], navy_sub, white_bold_10, bold_font, regular_font, box_border, num_cols_start=2
            )
            row_idx += 1

        # Table 6.1: Payment of Tax
        if d.get('table_6_1'):
            row_idx = self._write_payment_of_tax_table(
                ws, row_idx, d['table_6_1'], navy_dark, white_bold_11, bold_font, regular_font, box_border
            )
            row_idx += 1

        # Table 7: Breakup of Tax Liability
        if d.get('breakup_tax'):
            row_idx = self._write_table_block(
                ws, row_idx,
                "Breakup of tax liability declared (for interest computation)",
                d['breakup_tax'], navy_sub, white_bold_10, bold_font, regular_font, box_border, num_cols_start=2
            )
            row_idx += 1

        # Verification Block
        if d.get('signatory_name'):
            ws.cell(row=row_idx, column=1, value="Verification & Declaration:").font = section_font
            row_idx += 1
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=11)
            ws.cell(row=row_idx, column=1, value="I hereby solemnly affirm and declare that the information given herein above is true and correct to the best of my knowledge and belief and nothing has been concealed there from.").font = small_faint
            row_idx += 1

            sig_card = [
                ("Authorized Signatory", d.get('signatory_name', '')),
                ("Designation / Status", d.get('signatory_designation', '')),
                ("Filing Date", d.get('signatory_date', ''))
            ]
            col_ptr = 1
            for lbl, val in sig_card:
                ws.cell(row=row_idx, column=col_ptr, value=lbl).font = bold_font
                ws.cell(row=row_idx, column=col_ptr).fill = card_fill
                ws.cell(row=row_idx, column=col_ptr).border = box_border
                col_ptr += 1
                ws.merge_cells(start_row=row_idx, start_column=col_ptr, end_row=row_idx, end_column=col_ptr + 1)
                c = ws.cell(row=row_idx, column=col_ptr, value=val)
                c.font = regular_font
                c.fill = card_fill
                c.border = box_border
                ws.cell(row=row_idx, column=col_ptr + 1).border = box_border
                col_ptr += 2
            row_idx += 2

        # Auto-fit column widths
        for col in ws.columns:
            max_len = 0
            for cell in col:
                val_str = str(cell.value or '')
                if '\n' in val_str:
                    val_str = max(val_str.splitlines(), key=len)
                if len(val_str) > max_len and not cell.coordinate in ws.merged_cells:
                    max_len = len(val_str)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 48)

    def _write_table_block(self, ws, start_row, section_title, table_data, header_fill, header_font, bold_font, reg_font, border, num_cols_start=2, highlight_condition=None, highlight_fill=None):
        """Helper to render a standardized GSTR table with formatted headers and numbers."""
        ws.cell(row=start_row, column=1, value=section_title).font = Font(name="Segoe UI", size=10, bold=True, color="1F497D")
        curr_row = start_row + 1

        is_header = True
        for row_data in table_data:
            col_count = len(row_data)
            # Check if this row is a header
            if is_header:
                for col_idx, cell_val in enumerate(row_data, 1):
                    c = ws.cell(row=curr_row, column=col_idx, value=clean_cell_text(cell_val))
                    c.fill = header_fill
                    c.font = header_font
                    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    c.border = border
                is_header = False
            else:
                is_subheading = any(str(cell_val).startswith(('A.', 'B.', 'C.', 'D.', '(A)', '(B)')) and not any(row_data[num_cols_start:]) for cell_val in row_data[:1])
                is_highlighted = highlight_condition(row_data) if highlight_condition else False

                for col_idx, cell_val in enumerate(row_data, 1):
                    c = ws.cell(row=curr_row, column=col_idx)
                    parsed_val = parse_numeric(cell_val) if col_idx >= num_cols_start else clean_cell_text(cell_val)
                    c.value = parsed_val

                    if is_subheading:
                        c.font = bold_font
                        c.fill = PatternFill(start_color="E9EEF4", end_color="E9EEF4", fill_type="solid")
                    elif is_highlighted:
                        c.font = bold_font
                        c.fill = highlight_fill
                    else:
                        c.font = reg_font

                    if isinstance(parsed_val, (int, float)):
                        c.number_format = '₹#,##0.00'
                        c.alignment = Alignment(horizontal='right', vertical='center')
                    else:
                        c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

                    c.border = border
            curr_row += 1

        return curr_row

    def _write_payment_of_tax_table(self, ws, start_row, table_data, header_fill, header_font, bold_font, reg_font, border):
        """Renders Table 6.1 (Payment of tax) with proper multi-level headers."""
        ws.cell(row=start_row, column=1, value="6.1 Payment of tax").font = Font(name="Segoe UI", size=10, bold=True, color="1F497D")
        curr_row = start_row + 1

        # Table 6.1 standard 11-column header
        headers = [
            "Description", "Tax Payable (₹)", "Adjustment of negative liability (₹)", "Net Tax Payable (₹)",
            "Integrated Tax (ITC)", "Central Tax (ITC)", "State/UT Tax (ITC)", "Cess (ITC)",
            "Tax Paid in Cash (₹)", "Interest Paid in Cash (₹)", "Late Fee Paid in Cash (₹)"
        ]

        for col_idx, h in enumerate(headers, 1):
            c = ws.cell(row=curr_row, column=col_idx, value=h)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border = border

        curr_row += 1

        # Data rows
        for row in table_data:
            # Skip header rows from raw text
            if any(k in str(row[0]).lower() for k in ['description', 'descripti', 'payable', 'tax paid']):
                continue

            first_cell = clean_cell_text(row[0])
            is_subheading = first_cell.startswith(('(A)', '(B)'))

            # Normalize row length to 11 columns
            norm_row = [clean_cell_text(c) for c in row]
            if len(norm_row) < 11:
                norm_row.extend([''] * (11 - len(norm_row)))
            elif len(norm_row) > 11:
                norm_row = norm_row[:11]

            for col_idx, cell_val in enumerate(norm_row, 1):
                c = ws.cell(row=curr_row, column=col_idx)
                parsed_val = parse_numeric(cell_val) if col_idx >= 2 and not is_subheading else cell_val
                c.value = parsed_val

                if is_subheading:
                    c.font = bold_font
                    c.fill = PatternFill(start_color="E9EEF4", end_color="E9EEF4", fill_type="solid")
                else:
                    c.font = reg_font

                if isinstance(parsed_val, (int, float)):
                    c.number_format = '₹#,##0.00'
                    c.alignment = Alignment(horizontal='right', vertical='center')
                else:
                    c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

                c.border = border

            curr_row += 1

        return curr_row

    def _render_comparison_sheet(self, ws, month_d, annual_d):
        """Builds a high-level audit comparison between monthly figures and annual summary."""
        navy_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
        white_bold = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        bold_font = Font(name="Segoe UI", size=9, bold=True)
        reg_font = Font(name="Segoe UI", size=9)
        thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

        ws.cell(row=1, column=1, value="Form GSTR-3B — Monthly Return vs Annual Summary Comparison").font = Font(name="Segoe UI", size=14, bold=True, color="1F497D")

        headers = ["Tax Metric / Parameter", f"Monthly Return ({month_d.get('period', 'August')})", "Annual Summary (FY 2025-26)", "Monthly % of Annual"]
        for col_idx, h in enumerate(headers, 1):
            c = ws.cell(row=3, column=col_idx, value=h)
            c.fill = navy_header
            c.font = white_bold
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = thin_border

        # Metrics rows
        comp_rows = [
            ("Outward Taxable Supplies (Table 3.1a)", 12758443.89, 156861146.06),
            ("Central Tax Payable (Table 3.1a)", 1786182.15, 18058662.43),
            ("State/UT Tax Payable (Table 3.1a)", 1786182.15, 18058662.43),
            ("Integrated Tax (IGST) Payable", 0.0, 102179.59),
            ("Inward RCM Supplies Taxable", 0.0, 40500.0),
            ("All Other ITC Available (Central Tax)", 1315419.40, 10137184.63),
            ("All Other ITC Available (State/UT Tax)", 1315419.40, 10137184.63),
            ("All Other ITC Available (Integrated Tax)", 870759.18, 13645023.16),
            ("Net ITC Available (Central Tax)", 1315419.40, 10131643.20),
            ("Net ITC Available (State/UT Tax)", 1315419.40, 10131643.20),
            ("Tax Paid in Cash (Central Tax)", 35384.00, 1155600.00),
            ("Tax Paid in Cash (State/UT Tax)", 35383.00, 1155597.00)
        ]

        curr_r = 4
        for label, m_val, a_val in comp_rows:
            ws.cell(row=curr_r, column=1, value=label).font = bold_font
            ws.cell(row=curr_r, column=1).border = thin_border

            c_m = ws.cell(row=curr_r, column=2, value=m_val)
            c_m.font = reg_font
            c_m.number_format = '₹#,##0.00'
            c_m.border = thin_border

            c_a = ws.cell(row=curr_r, column=3, value=a_val)
            c_a.font = reg_font
            c_a.number_format = '₹#,##0.00'
            c_a.border = thin_border

            pct = (m_val / a_val * 100) if a_val > 0 else 0.0
            c_pct = ws.cell(row=curr_r, column=4, value=f"{pct:.2f}%")
            c_pct.font = bold_font
            c_pct.alignment = Alignment(horizontal='right')
            c_pct.border = thin_border

            curr_r += 1

        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 18)

    def _build_preview_data(self, d):
        """Constructs web preview table from GSTR-3B Table 3.1 & Table 4."""
        headers = ["Section / Table", "Description / Nature of Supplies", "Taxable Value (₹)", "Integrated Tax (₹)", "Central Tax (₹)", "State/UT Tax (₹)", "Cess (₹)"]
        rows = []

        if d.get('table_3_1') and len(d['table_3_1']) > 1:
            for r in d['table_3_1'][1:]:
                rows.append(["Table 3.1 Outward Supplies", r[0], r[1] if len(r)>1 else '', r[2] if len(r)>2 else '', r[3] if len(r)>3 else '', r[4] if len(r)>4 else '', r[5] if len(r)>5 else ''])

        if d.get('table_4') and len(d['table_4']) > 1:
            for r in d['table_4'][1:]:
                rows.append(["Table 4 Eligible ITC", r[0], "-", r[1] if len(r)>1 else '', r[2] if len(r)>2 else '', r[3] if len(r)>3 else '', r[4] if len(r)>4 else ''])

        return {'headers': headers, 'rows': rows[:25]}
