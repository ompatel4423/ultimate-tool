import pdfplumber
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

class UniversalFormParser:
    """
    Parses multi-page forms, certificates, returns, applications, and legal forms
    into a single, publication-grade Excel sheet with unified sections, clean key-value
    alignment, and no fragmented P1_Table1 tabs.
    """
    def __init__(self):
        pass

    def clean_watermarks_and_artifacts(self, words):
        cleaned = []
        for w in words:
            width = w['x1'] - w['x0']
            text = w['text'].strip()
            if not text:
                continue
            # Filter huge diagonal translucent watermark characters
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

    def parse_form(self, pdf):
        """
        Parses all pages of a form document into a structured hierarchy of:
        - Document Header / Title
        - Sections (each with section title, fields, text paragraphs, or tables)
        """
        doc_header = []
        sections = []
        current_section = {"title": "General Particulars", "items": []}

        # Detection patterns
        section_patterns = [
            r'^(Particulars\s+of\s+.*)',
            r'^(Taxability\s+under\s+.*)',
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

        split_x_threshold = 370  # Standard form label vs value split boundary

        for page_idx, page in enumerate(pdf.pages):
            lines = self.extract_clean_lines(page)
            for line_words in lines:
                full_text = " ".join(w['text'] for w in line_words).strip()
                if not full_text:
                    continue

                # Top document title (e.g. Form No. 146 ...)
                if page_idx == 0 and len(sections) == 0 and (
                    re.search(r'Form\s*(?:No\.?)?\s*\d+', full_text, re.I) or
                    re.search(r'Certificate\s+of\b', full_text, re.I) or
                    re.search(r'\[See\s+rule\b', full_text, re.I)
                ):
                    doc_header.append(full_text)
                    continue

                # Check if this line is a Section Header
                is_section = False
                for sp in section_patterns:
                    m = re.match(sp, full_text, re.I)
                    if m and len(full_text.split()) < 18:
                        if current_section["items"]:
                            sections.append(current_section)
                        current_section = {"title": full_text.strip(), "items": []}
                        is_section = True
                        break
                if is_section:
                    continue

                # Check if it's a verification / declaration paragraph block
                if current_section["title"].lower().startswith("verification") and (
                    "having permanent account" in full_text.lower() or 
                    "hereby certify" in full_text.lower() or
                    "examined the agreement" in full_text.lower()
                ):
                    current_section["items"].append({"type": "paragraph", "text": full_text})
                    continue

                # Check left vs right words
                left_words = [w['text'] for w in line_words if w['x0'] < split_x_threshold]
                right_words = [w['text'] for w in line_words if w['x0'] >= split_x_threshold]
                left_str = " ".join(left_words).strip()
                right_str = " ".join(right_words).strip()

                # If left has text and right has text: Key-Value Field!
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
                    # Check if it's a continuation of previous field label or a standalone sub-header
                    num_match = field_num_pattern.match(left_str)
                    if num_match:
                        current_section["items"].append({
                            "type": "field",
                            "num": num_match.group(1),
                            "label": num_match.group(2),
                            "value": ""
                        })
                    else:
                        # Append to previous field if previous field exists and was missing value
                        if current_section["items"] and current_section["items"][-1]["type"] == "field" and not current_section["items"][-1]["value"]:
                            current_section["items"][-1]["label"] += " " + left_str
                        else:
                            current_section["items"].append({
                                "type": "note",
                                "text": left_str
                            })
                elif right_str and not left_str:
                    # Continuation of previous field's value! (e.g. multi-line address or company name)
                    if current_section["items"] and current_section["items"][-1]["type"] == "field":
                        current_section["items"][-1]["value"] += " " + right_str
                    else:
                        current_section["items"].append({
                            "type": "note",
                            "text": right_str
                        })

        if current_section["items"] or current_section["title"] != "General Particulars":
            sections.append(current_section)

        return {
            "title": " ".join(doc_header) if doc_header else "Form Return Statement",
            "header_lines": doc_header,
            "sections": sections
        }

parser = UniversalFormParser()
with pdfplumber.open(r'C:\Users\ompat\Downloads\Form 146_Filed Form_Workday.pdf') as pdf:
    res = parser.parse_form(pdf)
    print("Parsed Title:", res["title"])
    print(f"Total Sections: {len(res['sections'])}")
    for s_idx, s in enumerate(res['sections']):
        print(f"\n[{s_idx+1}] SECTION: {s['title']} ({len(s['items'])} items)")
        for item in s['items'][:8]:
            if item['type'] == 'field':
                print(f"   {item['num']:<6} | {item['label']:<45} | {item['value']}")
            elif item['type'] == 'paragraph':
                print(f"   [PARA]: {item['text'][:80]}...")
            elif item['type'] == 'note':
                print(f"   [NOTE]: {item['text']}")
