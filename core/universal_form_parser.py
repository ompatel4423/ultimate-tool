import pdfplumber
import re
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

class UniversalFormParser:
    """
    Parses multi-page forms, certificates, returns, applications, and legal forms
    into a single, publication-grade Excel sheet with unified sections, clean key-value
    alignment, and no fragmented P1_Table1 tabs.
    """

    def is_form_pdf(self, pdf):
        """
        Determines whether the PDF is a structured form (e.g. Form 146, 15CB, 15CA, 
        ITR, Return, Application, Certificate, Challan, Survey, or general government form).
        """
        first_pages_text = ""
        for p in pdf.pages[:min(3, len(pdf.pages))]:
            first_pages_text += (p.extract_text() or "") + "\n"

        form_indicators = [
            r'Form\s*(?:No\.?)?\s*\w+',
            r'Certificate\s+of\b',
            r'Particulars\s+of\b',
            r'Tax\s+Year\b',
            r'Assessment\s+Year\b',
            r'Permanent\s+Account\s+Number\b',
            r'Remitter\b',
            r'Remittee\b',
            r'Verification\b',
            r'Declaration\b',
            r'Details\s+of\s+Accountant\b',
            r'\[See\s+rule\b',
            r'Challan\s+No\b',
            r'Application\s+for\b'
        ]
        matches = sum(1 for pat in form_indicators if re.search(pat, first_pages_text, re.I))
        return matches >= 2

    def clean_watermarks_and_artifacts(self, words):
        cleaned = []
        for w in words:
            width = w['x1'] - w['x0']
            text = w['text'].strip()
            if not text:
                continue
            # Filter huge diagonal translucent watermark characters (e.g. 'Preview' watermark)
            if width > 140 and len(text) <= 2:
                continue
            if width > 170 and text.lower() in ['w', 'e', 'i', 'v', 'r', 'p', 'preview']:
                continue
            # Strip embedded watermark letter prefixes
            if width > 160:
                m = re.match(r'^[PreviwPREVIW]+(\d+\..*)$', text)
                if m:
                    text = m.group(1)
                else:
                    text = re.sub(r'^[PreviwPREVIW]\b', '', text).strip()
                    if not text:
                        continue
            # Common watermark artifact corrections
            if text == 'iTAMIL':
                text = 'TAMIL'
            elif text == 'Particrulars':
                text = 'Particulars'
            elif text == 'Taxabrility':
                text = 'Taxability'
            elif text == 'interestis':
                text = 'interest is'

            w_copy = dict(w)
            w_copy['text'] = text
            cleaned.append(w_copy)
        return cleaned

    def extract_clean_lines(self, page):
        words = self.clean_watermarks_and_artifacts(page.extract_words())
        words.sort(key=lambda w: (w['top'], w['x0']))
        lines = []
        current_line = []
        current_top = None
        for w in words:
            if current_top is None or abs(w['top'] - current_top) < 4.5:
                current_line.append(w)
                current_top = w['top'] if current_top is None else (current_top + w['top']) / 2.0
            else:
                lines.append(current_line)
                current_line = [w]
                current_top = w['top']
        if current_line:
            lines.append(current_line)
        return lines

    def parse_form_data(self, pdf):
        doc_header = []
        sections = []
        current_section = None

        section_patterns = [
            r'^(Particulars\s+of\s+.*)',
            r'^(Taxability\s+under\s+.*)',
            r'^(Details\s+of\s+Accountant\b.*)',
            r'^(Details\s+of\s+.*)',
            r'^(Verification\b.*)',
            r'^(Declaration\b.*)',
            r'^(Signatures?\b.*)',
            r'^(Schedule\s+[A-Z0-9]+.*)',
            r'^(Part\s+[A-Z0-9]+.*)',
            r'^(Section\s+[A-Z0-9]+.*)',
            r'^(Accounting\s+and\s+Other\s+Details.*)',
            r'^(Tax\s+Computation.*)'
        ]

        field_num_pattern = re.compile(r'^(\d+\.|\([a-z0-9]+\)\.?|[A-Z]\.|\([i|v|x]+\))\s*(.*)')
        split_x_threshold = 360

        # Inline key-value split patterns for sections where label and value are on the same side
        inline_key_patterns = [
            (r'^(Name\s+of\s+the\s+proprietorship/firm)\s+(.*)$', r'\1', r'\2'),
            (r'^(Name)\s+([A-Z\s]+)$', r'\1', r'\2'),
            (r'^(Permanent\s+Account\s+Number)\s+([A-Z0-9]+)$', r'\1', r'\2'),
            (r'^(Member\s+Registration\s+Number)\s+([A-Z0-9]+)$', r'\1', r'\2'),
            (r'^(Unique\s+document\s+identification\s+Number\s*\(UDIN\))\s*(.*)$', r'\1', r'\2'),
            (r'^(Firm\s+Registration\s+Number)\s+([A-Z0-9]+)$', r'\1', r'\2'),
            (r'^(Address)\s+(.*)$', r'\1', r'\2'),
            (r'^(Place)\s+([A-Za-z\s]+)$', r'\1', r'\2'),
            (r'^(Date)\s+([0-9A-Za-z\s\-_]+)$', r'\1', r'\2'),
            (r'^(IP\s+Address)\s+([0-9\.]+)$', r'\1', r'\2'),
            (r'^(Tax\s+Year)\s+([0-9\-_/]+)$', r'\1', r'\2'),
        ]

        found_first_section = False

        for page_idx, page in enumerate(pdf.pages):
            lines = self.extract_clean_lines(page)
            for line_words in lines:
                full_text = " ".join(w['text'] for w in line_words).strip()
                if not full_text:
                    continue

                # Header of document before the first section
                if not found_first_section:
                    is_sec_match = False
                    for sp in section_patterns:
                        if re.match(sp, full_text, re.I):
                            is_sec_match = True
                            break
                    if not is_sec_match:
                        doc_header.append(full_text)
                        continue
                    else:
                        found_first_section = True

                # Section Header
                is_section = False
                for sp in section_patterns:
                    m = re.match(sp, full_text, re.I)
                    if m and len(full_text.split()) < 18:
                        if current_section and current_section["items"]:
                            sections.append(current_section)
                        cleaned_title = full_text.strip()
                        current_section = {"title": cleaned_title, "items": []}
                        is_section = True
                        break
                if is_section:
                    continue

                if current_section is None:
                    current_section = {"title": "General Particulars", "items": []}

                # Verification statement block
                if current_section["title"].lower().startswith("verification"):
                    if re.match(r'^Details\s+of\s+Accountant\b', full_text, re.I):
                        sections.append(current_section)
                        current_section = {"title": "Details of Accountant", "items": []}
                        continue
                    if current_section["items"] and current_section["items"][-1]["type"] == "paragraph":
                        current_section["items"][-1]["text"] += " " + full_text
                    else:
                        current_section["items"].append({"type": "paragraph", "text": full_text})
                    continue

                # Check inline key patterns
                matched_inline = False
                for pat, k_grp, v_grp in inline_key_patterns:
                    m = re.match(pat, full_text, re.I)
                    if m:
                        k_val = m.expand(k_grp).strip()
                        v_val = m.expand(v_grp).strip()
                        current_section["items"].append({
                            "type": "field",
                            "num": "",
                            "label": k_val,
                            "value": v_val
                        })
                        matched_inline = True
                        break
                if matched_inline:
                    continue

                # Split left words vs right words
                left_words = [w['text'] for w in line_words if w['x0'] < split_x_threshold]
                right_words = [w['text'] for w in line_words if w['x0'] >= split_x_threshold]
                left_str = " ".join(left_words).strip()
                right_str = " ".join(right_words).strip()

                if left_str and right_str:
                    num_match = field_num_pattern.match(left_str)
                    if num_match:
                        f_num = num_match.group(1)
                        f_label = num_match.group(2)
                    else:
                        f_num = ""
                        f_label = left_str
                    current_section["items"].append({
                        "type": "field",
                        "num": f_num,
                        "label": f_label,
                        "value": right_str
                    })
                elif left_str and not right_str:
                    num_match = field_num_pattern.match(left_str)
                    if num_match:
                        current_section["items"].append({
                            "type": "field",
                            "num": num_match.group(1),
                            "label": num_match.group(2),
                            "value": ""
                        })
                    else:
                        if current_section["items"] and current_section["items"][-1]["type"] == "field" and not current_section["items"][-1]["value"]:
                            current_section["items"][-1]["label"] += " " + left_str
                        else:
                            current_section["items"].append({
                                "type": "note",
                                "text": left_str
                            })
                elif right_str and not left_str:
                    if current_section["items"] and current_section["items"][-1]["type"] == "field":
                        if current_section["items"][-1]["value"]:
                            current_section["items"][-1]["value"] += " " + right_str
                        else:
                            current_section["items"][-1]["value"] = right_str
                    else:
                        current_section["items"].append({
                            "type": "note",
                            "text": right_str
                        })

        if current_section and current_section["items"]:
            sections.append(current_section)

        # Merge continuation notes if any section title was split across lines
        merged_sections = []
        for s in sections:
            if s["title"].endswith("Double") and s["items"] and s["items"][0]["type"] == "note":
                s["title"] += " " + s["items"][0]["text"]
                s["items"].pop(0)
            merged_sections.append(s)

        form_title = " ".join(doc_header).strip() if doc_header else "Form Return Statement"
        return {
            "title": form_title,
            "header_lines": doc_header,
            "sections": merged_sections
        }

    def parse_to_workbook(self, pdf, output_path, logs):
        parsed = self.parse_form_data(pdf)
        wb = openpyxl.Workbook()
        ws = wb.active

        # Clean title for worksheet
        sheet_title = "Form Details"
        m = re.search(r'Form\s*(?:No\.?)?\s*(\d+[A-Za-z]*)', parsed['title'], re.I)
        if m:
            sheet_title = f"Form {m.group(1)} Details"
        ws.title = sheet_title

        # Set up styles (Mesa editorial / publication standard)
        navy_dark = "111827"       # Ink Black / Slate
        accent_bar = "D9541E"      # Burnt Orange
        section_bg = "1E293B"      # Deep Slate Section Header
        header_bg = "F1F5F9"       # Soft Light Gray
        zebra_bg = "F8FAFC"        # Warm White / Zebra
        white_bg = "FFFFFF"

        title_font = Font(name="Segoe UI", size=13, bold=True, color="FFFFFF")
        subtitle_font = Font(name="Segoe UI", size=9.5, italic=True, color="FFFFFF")
        section_font = Font(name="Segoe UI", size=10.5, bold=True, color="FFFFFF")
        col_hdr_font = Font(name="Segoe UI", size=9.5, bold=True, color="0F172A")
        regular_font = Font(name="Segoe UI", size=9.5, color="111827")
        bold_font = Font(name="Segoe UI", size=9.5, bold=True, color="111827")
        italic_font = Font(name="Segoe UI", size=9, italic=True, color="475569")

        border_thin = Border(
            left=Side(style='thin', color='CBD5E1'),
            right=Side(style='thin', color='CBD5E1'),
            top=Side(style='thin', color='CBD5E1'),
            bottom=Side(style='thin', color='CBD5E1')
        )

        align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

        current_row = 1

        # 1. Document Title Banner
        main_title = parsed['header_lines'][0] if parsed['header_lines'] else parsed['title']
        sub_title = " — ".join(parsed['header_lines'][1:]) if len(parsed['header_lines']) > 1 else "Certified Statutory Form Submission • Consolidated Single-Sheet Audit Record"

        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
        c_title = ws.cell(row=current_row, column=1, value=main_title.upper())
        c_title.font = title_font
        c_title.fill = PatternFill(start_color=navy_dark, end_color=navy_dark, fill_type="solid")
        c_title.alignment = align_center
        ws.row_dimensions[current_row].height = 28
        current_row += 1

        # Subtitle banner (Burnt Orange accent)
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
        c_sub = ws.cell(row=current_row, column=1, value=sub_title)
        c_sub.font = subtitle_font
        c_sub.fill = PatternFill(start_color=accent_bar, end_color=accent_bar, fill_type="solid")
        c_sub.alignment = align_center
        ws.row_dimensions[current_row].height = 20
        current_row += 2  # Blank separator

        total_items_rendered = 0
        for s_idx, section in enumerate(parsed['sections']):
            s_title = section['title'].strip()
            if not s_title or not section['items']:
                continue

            # Section Header Bar
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
            c_sec = ws.cell(row=current_row, column=1, value=f"{s_idx+1}. {s_title}")
            c_sec.font = section_font
            c_sec.fill = PatternFill(start_color=section_bg, end_color=section_bg, fill_type="solid")
            c_sec.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws.row_dimensions[current_row].height = 23
            current_row += 1

            # Column Headers
            headers = ["Item #", "Particulars & Description", "Value & Entered Details", "Audit Status"]
            for col_idx, h_text in enumerate(headers, start=1):
                cell = ws.cell(row=current_row, column=col_idx, value=h_text)
                cell.font = col_hdr_font
                cell.fill = PatternFill(start_color=header_bg, end_color=header_bg, fill_type="solid")
                cell.alignment = align_center if col_idx == 1 else align_left
                cell.border = border_thin
            ws.row_dimensions[current_row].height = 20
            current_row += 1

            # Render Items
            for item_idx, item in enumerate(section['items']):
                fill_color = zebra_bg if item_idx % 2 == 1 else white_bg
                row_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")

                if item['type'] == 'field':
                    num_val = item['num']
                    label_val = item['label']
                    value_val = item['value']

                    c_num = ws.cell(row=current_row, column=1, value=num_val)
                    c_num.font = bold_font
                    c_num.alignment = align_center
                    c_num.border = border_thin
                    c_num.fill = row_fill

                    c_label = ws.cell(row=current_row, column=2, value=label_val)
                    c_label.font = regular_font
                    c_label.alignment = align_left
                    c_label.border = border_thin
                    c_label.fill = row_fill

                    c_val = ws.cell(row=current_row, column=3, value=value_val)
                    c_val.font = bold_font if value_val in ['Yes', 'No', 'Resident'] or '₹' in value_val else regular_font
                    c_val.alignment = align_left
                    c_val.border = border_thin
                    c_val.fill = row_fill

                    c_note = ws.cell(row=current_row, column=4, value="Recorded" if value_val and value_val != "-" else "")
                    c_note.font = italic_font
                    c_note.alignment = align_center
                    c_note.border = border_thin
                    c_note.fill = row_fill

                    ws.row_dimensions[current_row].height = 20
                    current_row += 1
                    total_items_rendered += 1

                elif item['type'] == 'paragraph':
                    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
                    c_para = ws.cell(row=current_row, column=1, value=item['text'])
                    c_para.font = italic_font
                    c_para.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                    c_para.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
                    for col_i in range(1, 5):
                        ws.cell(row=current_row, column=col_i).border = border_thin
                    ws.row_dimensions[current_row].height = 55
                    current_row += 1
                    total_items_rendered += 1

                elif item['type'] == 'note':
                    ws.merge_cells(start_row=current_row, start_column=2, end_row=current_row, end_column=4)
                    c_note_lbl = ws.cell(row=current_row, column=1, value="")
                    c_note_lbl.border = border_thin
                    c_note_lbl.fill = row_fill
                    c_note_val = ws.cell(row=current_row, column=2, value=item['text'])
                    c_note_val.font = italic_font
                    c_note_val.alignment = align_left
                    for col_i in range(2, 5):
                        ws.cell(row=current_row, column=col_i).border = border_thin
                        ws.cell(row=current_row, column=col_i).fill = row_fill
                    ws.row_dimensions[current_row].height = 19
                    current_row += 1
                    total_items_rendered += 1

            current_row += 1  # Blank separator between sections

        # Column dimensions
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 50
        ws.column_dimensions['C'].width = 46
        ws.column_dimensions['D'].width = 16

        ws.freeze_panes = 'A4'

        wb.save(output_path)
        logs.append(f"Successfully generated single-tab Form workbook: {sheet_title} ({total_items_rendered} fields)")

        preview_rows = []
        for r in range(4, min(current_row, 35)):
            preview_rows.append([str(ws.cell(r, c).value or '') for c in range(1, 5)])

        return {
            'success': True,
            'output_file': output_path,
            'output_path': os.path.abspath(output_path),
            'total_pages': len(pdf.pages),
            'tables_count': 1,
            'images_count': 0,
            'text_blocks_count': total_items_rendered,
            'sheets': [sheet_title],
            'preview': {
                sheet_title: {
                    'headers': ["Item #", "Particulars & Description", "Value & Entered Details", "Audit Status"],
                    'rows': preview_rows,
                    'total_rows': current_row - 1,
                    'total_cols': 4
                }
            },
            'logs': logs
        }
