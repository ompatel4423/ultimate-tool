"""
Document Text & Paragraph Parser.
Converts any text-heavy PDF (articles, essays, contracts, policies, memos,
notices, research papers, letters) into structured, readable Excel worksheets.
"""

import re
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
try:
    from .excel_styler import apply_professional_style
except ImportError:
    from core.excel_styler import apply_professional_style


class DocumentTextParser:
    def __init__(self):
        pass

    def extract_document_paragraphs(self, pdf):
        """
        Extracts structured paragraphs, headings, bullet items, and text blocks
        across all pages of a PDF document.

        Args:
            pdf: pdfplumber PDF instance.

        Returns:
            list: List of structured text block dictionaries.
        """
        all_blocks = []
        global_block_id = 0

        for p_idx, page in enumerate(pdf.pages):
            page_num = p_idx + 1
            raw_text = page.extract_text(layout=False) or ""
            if not raw_text.strip():
                # Attempt word-based text extraction if extract_text is empty
                words = page.extract_words()
                if words:
                    # Group by vertical line
                    lines_dict = {}
                    for w in words:
                        k = round(w['top'] / 5.0) * 5.0
                        lines_dict.setdefault(k, []).append(w)
                    line_strs = []
                    for k in sorted(lines_dict.keys()):
                        line_strs.append(" ".join(w['text'] for w in sorted(lines_dict[k], key=lambda x: x['x0'])))
                    raw_text = "\n".join(line_strs)

            if not raw_text.strip():
                continue

            # Split raw text into natural paragraphs / sections
            paragraphs = [p.strip() for p in re.split(r'\n{2,}', raw_text) if p.strip()]

            for para_idx, para in enumerate(paragraphs):
                # Clean up interior single line breaks within a paragraph while preserving words
                lines = [l.strip() for l in para.split('\n') if l.strip()]
                clean_para = " ".join(lines)
                clean_para = re.sub(r'[ \t]+', ' ', clean_para)

                if not clean_para:
                    continue

                global_block_id += 1

                # Classify block type
                if len(clean_para) < 80 and (clean_para.isupper() or clean_para.istitle() or clean_para.endswith(':')):
                    block_type = "Heading / Title"
                elif re.match(r'^(?:[•\-\*]|\d+[\.\)])\s+', clean_para):
                    block_type = "List / Bullet Item"
                elif ":" in clean_para and len(clean_para.split(":")[0]) < 30:
                    block_type = "Key-Value Attribute"
                else:
                    block_type = "Text Paragraph"

                all_blocks.append({
                    'id': global_block_id,
                    'page': page_num,
                    'type': block_type,
                    'text': clean_para,
                    'word_count': len(clean_para.split())
                })

        return all_blocks

    def write_to_worksheet(self, ws, blocks_list, doc_title="Document"):
        """
        Formats and writes extracted paragraphs to an openpyxl worksheet.

        Args:
            ws: openpyxl Worksheet object.
            blocks_list (list): Output from extract_document_paragraphs.
            doc_title (str): Document display name.
        """
        ws.title = "Document Content & Text"
        ws.views.sheetView[0].showGridLines = True

        # Header Title
        ws["A1"] = f"DOCUMENT CONTENT & EXTRACTED TEXT: {doc_title.upper()}"
        ws["A1"].font = Font(name="Segoe UI", size=13, bold=True, color="1E3A8A")
        ws["A2"] = f"Total structured paragraphs/sections extracted: {len(blocks_list)}"
        ws["A2"].font = Font(name="Segoe UI", size=10, italic=True, color="64748B")

        headers = ["Page #", "Section #", "Content Type", "Text Content & Paragraphs", "Word Count"]
        ws.append([])
        ws.append(headers)
        header_row_idx = 4

        header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        thin_border = Border(
            left=Side(style='thin', color='CBD5E1'),
            right=Side(style='thin', color='CBD5E1'),
            top=Side(style='thin', color='CBD5E1'),
            bottom=Side(style='thin', color='CBD5E1')
        )
        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=header_row_idx, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        ws.row_dimensions[header_row_idx].height = 25

        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 24
        ws.column_dimensions["D"].width = 85
        ws.column_dimensions["E"].width = 14

        current_row = 5
        for b in blocks_list:
            is_heading = b['type'] == "Heading / Title"

            c1 = ws.cell(row=current_row, column=1, value=f"Page {b['page']}")
            c1.alignment = Alignment(horizontal="center", vertical="top")

            c2 = ws.cell(row=current_row, column=2, value=b['id'])
            c2.alignment = Alignment(horizontal="center", vertical="top")

            c3 = ws.cell(row=current_row, column=3, value=b['type'])
            c3.alignment = Alignment(horizontal="center", vertical="top")

            c4 = ws.cell(row=current_row, column=4, value=b['text'])
            c4.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            c5 = ws.cell(row=current_row, column=5, value=b['word_count'])
            c5.alignment = Alignment(horizontal="center", vertical="top")

            row_font = Font(name="Segoe UI", size=10, bold=is_heading, color="1E3A8A" if is_heading else "0F172A")
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.font = row_font
                cell.border = thin_border
                if current_row % 2 == 0 and not is_heading:
                    cell.fill = zebra_fill
                elif is_heading:
                    cell.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")

            # Adjust row height dynamically for wrapped paragraph text
            lines_estimate = max(len(b['text']) // 80, 1)
            ws.row_dimensions[current_row].height = max(lines_estimate * 18, 22)

            current_row += 1

        # Freeze headers below row 4
        ws.freeze_panes = "A5"
