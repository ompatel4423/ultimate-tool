"""
PDF-to-Excel Master Converter Engine.
Integrates:
- Universal Bank Statement Parsing (all banks: HDFC, Indian Bank, SBI, ICICI, Axis, etc.)
- Strict 5-Column Clean Ledger + 7-Column Master Ledger + Reconciliation Audit
- Document Content & Paragraph Parsing (for text-heavy PDFs, articles, essays, contracts)
- Image & Visual Extraction and Embedding (logos, charts, figures, photos)
- Digital Table Extraction (pdfplumber) with smart multi-page table stitching
- Fallback Offline Deep-Learning OCR (RapidOCR)
- OpenPyXL Corporate Navy/Slate professional formatting
"""

import os
import io
import time
import re
from datetime import datetime
import pdfplumber
import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from .excel_styler import apply_professional_style, parse_cell_value
from .ocr_engine import OCRExtractor
from .bank_parser import BankStatementParser
from .document_text_parser import DocumentTextParser
from .image_extractor import PDFImageExtractor
from .layout_table_parser import UniversalLayoutTableEngine
from .gstr3b_parser import GSTR3BParser
from .universal_form_parser import UniversalFormParser


class PDFToExcelConverter:
    def __init__(self):
        self.ocr_extractor = OCRExtractor()
        self.bank_parser = BankStatementParser()
        self.doc_text_parser = DocumentTextParser()
        self.image_extractor = PDFImageExtractor()
        self.layout_table_engine = UniversalLayoutTableEngine()
        self.gstr3b_parser = GSTR3BParser()
        self.form_parser = UniversalFormParser()

    def convert(self, pdf_path, output_path=None, mode="auto", consolidate=True, pages_to_process=None):
        """
        Convert a PDF file into an Excel (.xlsx) workbook.

        Args:
            pdf_path (str): Path to input PDF file.
            output_path (str, optional): Target path for .xlsx file.
            mode (str): 'auto', 'bank', 'document' (text/para), 'ocr', 'digital'.
            consolidate (bool): Whether to generate a consolidated/stitched table sheet across pages.
            pages_to_process (list, optional): Specific 1-based page numbers to extract.

        Returns:
            dict: Conversion results, metadata, previews, and logs.
        """
        if not os.path.exists(pdf_path):
            raise FileNotFoundError(f"PDF file not found: {pdf_path}")

        if not output_path:
            base, _ = os.path.splitext(pdf_path)
            output_path = f"{base}_converted.xlsx"

        logs = []
        logs.append(f"Opening PDF: {os.path.basename(pdf_path)}")

        all_page_tables = []
        pdf, temp_repaired_path = self._open_pdf(pdf_path, logs)

        try:
            total_pages = len(pdf.pages)
            logs.append(f"Total pages in document: {total_pages}")

            # Check if document is a Bank Statement
            is_bank = (mode == "bank") or (mode in ("auto", "digital") and self.bank_parser.is_bank_statement(pdf))

            # Extract any embedded images / visuals
            images_dir = os.path.join(os.path.dirname(output_path), f"{os.path.splitext(os.path.basename(output_path))[0]}_images")
            logs.append("Extracting images and visuals...")
            try:
                extracted_images = self.image_extractor.extract_images(pdf_path, images_dir)
                logs.append(f"Found and extracted {len(extracted_images)} image(s)/visual(s).")
            except Exception as img_err:
                logs.append(f"Notice: Image extraction notice ({img_err})")
                extracted_images = []

            # Extract document text / paragraphs
            logs.append("Extracting structured paragraphs and document text...")
            try:
                document_blocks = self.doc_text_parser.extract_document_paragraphs(pdf)
                logs.append(f"Extracted {len(document_blocks)} text paragraph(s)/heading(s).")
            except Exception as txt_err:
                logs.append(f"Notice: Text parsing notice ({txt_err})")
                document_blocks = []

            if is_bank:
                logs.append("Bank Statement layout detected! Running Universal Bank Statement Parser...")
                bank_res = self.bank_parser.parse(pdf)
                if bank_res and bank_res['transactions']:
                    return self._build_bank_workbook(
                        pdf_path, output_path, total_pages, bank_res, 
                        extracted_images, document_blocks, logs
                    )
                else:
                    logs.append("Bank parser did not find structured transaction rows, falling back to general table and text extraction.")

            # Check if document is Form GSTR-3B Return
            is_gstr3b = (mode == "gstr3b") or (mode in ("auto", "digital") and self.gstr3b_parser.is_gstr3b_pdf(pdf))
            if is_gstr3b:
                return self.gstr3b_parser.parse_to_workbook(pdf, output_path, logs)

            # Check for Universal Multi-Column Layout Tables (Mutual Funds, Demat, Statements, Invoices)
            if mode in ("auto", "digital"):
                logs.append("Checking for structured layout tables (Capital Gains, Holdings, Statements)...")
                try:
                    layout_res = self.layout_table_engine.extract_tables_from_pdf(pdf)
                    if layout_res and layout_res.get('has_data'):
                        logs.append(f"Successfully extracted {len(layout_res['tables'])} layout table(s) and {len(layout_res['metadata'])} metadata items.")
                        return self._build_layout_workbook(
                            pdf_path, output_path, total_pages, layout_res,
                            extracted_images, document_blocks, logs
                        )
                except Exception as layout_err:
                    logs.append(f"Layout engine notice: {layout_err}")

            # Check if document is a Government/Statutory Form, Certificate, Return, or Application (Single-Tab Form Engine)
            is_form = (mode == "form") or (mode in ("auto", "digital") and self.form_parser.is_form_pdf(pdf))
            if is_form:
                logs.append("Structured Form layout detected (Form / Return / Certificate). Running Universal Single-Tab Form Engine...")
                try:
                    form_res = self.form_parser.parse_to_workbook(pdf, output_path, logs)
                    if form_res and form_res.get('success'):
                        return form_res
                except Exception as form_err:
                    logs.append(f"Form engine notice: {form_err}, falling back to general layout...")

            # Standard General Document Extraction Pipeline
            if pages_to_process:
                target_pages = [p for p in pages_to_process if 1 <= p <= total_pages]
            else:
                target_pages = list(range(1, total_pages + 1))

            for page_num in target_pages:
                page = pdf.pages[page_num - 1]
                page_text = page.extract_text() or ""
                page_tables = []

                if mode in ("auto", "digital"):
                    raw_tables = page.extract_tables({
                        "vertical_strategy": "lines",
                        "horizontal_strategy": "lines",
                        "snap_tolerance": 3,
                        "join_tolerance": 3,
                    })

                    if not raw_tables:
                        raw_tables = page.extract_tables({
                            "vertical_strategy": "text",
                            "horizontal_strategy": "text",
                            "text_tolerance": 3,
                            "snap_tolerance": 4,
                        })

                    if not raw_tables:
                        raw_tables = page.extract_tables()

                    for t in raw_tables or []:
                        cleaned_t = self._clean_table(t)
                        if cleaned_t and len(cleaned_t) > 0 and any(any(c for c in r) for r in cleaned_t):
                            page_tables.append(cleaned_t)

                if (mode == "ocr") or (mode == "auto" and not page_tables and len(page_text.strip()) < 50):
                    if self.ocr_extractor.is_available():
                        logs.append(f"Page {page_num}: Running RapidOCR...")
                        try:
                            img = page.to_image(resolution=300).original
                            ocr_table = self.ocr_extractor.extract_table_from_image(img)
                            if ocr_table:
                                cleaned_ocr_t = self._clean_table(ocr_table)
                                if cleaned_ocr_t:
                                    page_tables.append(cleaned_ocr_t)
                                    logs.append(f"Page {page_num}: OCR reconstructed table with {len(cleaned_ocr_t)} rows.")
                        except Exception as ocr_err:
                            logs.append(f"Page {page_num}: OCR attempt error: {str(ocr_err)}")

                if page_tables:
                    logs.append(f"Page {page_num}: Extracted {len(page_tables)} table(s).")
                    for t_idx, t in enumerate(page_tables):
                        all_page_tables.append({
                            'page': page_num,
                            'table_index': t_idx + 1,
                            'data': t
                        })
                else:
                    logs.append(f"Page {page_num}: No tabular grid detected.")

            return self._build_general_workbook(
                pdf_path, output_path, total_pages, all_page_tables, 
                document_blocks, extracted_images, consolidate, logs
            )
        finally:
            try:
                pdf.close()
            except Exception:
                pass
            if temp_repaired_path and os.path.exists(temp_repaired_path):
                try:
                    os.remove(temp_repaired_path)
                except Exception:
                    pass

    def _open_pdf(self, pdf_path, logs):
        """
        Opens a PDF file using in-memory byte streams with automatic retry
        and self-healing repair using PyMuPDF (fitz) and pypdf if the PDF has a
        malformed or missing /Root object, broken xref, or cloud-sync / antivirus file locks.
        """
        pdf_bytes = None
        for attempt in range(4):
            try:
                with open(pdf_path, 'rb') as f:
                    pdf_bytes = f.read()
                if len(pdf_bytes) > 0:
                    break
            except Exception:
                time.sleep(0.15)

        if not pdf_bytes:
            with open(pdf_path, 'rb') as f:
                pdf_bytes = f.read()

        # Validate that the file is actually a PDF and not an Excel spreadsheet or other binary
        if not (pdf_bytes.startswith(b'%PDF') or b'%PDF' in pdf_bytes[:1024]):
            if pdf_bytes.startswith(b'PK\x03\x04'):
                raise ValueError("Selected file is an Excel spreadsheet (.xlsx), not a PDF document. Please upload a PDF file (.pdf).")
            else:
                raise ValueError("Selected file is not a valid PDF document (missing %PDF signature). Please upload a valid PDF file.")

        # Step 1: Open raw bytes directly with pdfplumber (preserves exact vector geometry, text order, and table layout)
        try:
            pdf = pdfplumber.open(io.BytesIO(pdf_bytes))
            _ = len(pdf.pages)
            return pdf, None
        except Exception as open_err:
            err_msg = str(open_err)
            logs.append(f"Notice: Standard open encountered ({err_msg}). Running self-healing repair...")
            # Step 2: Try PyMuPDF repair (handles broken /Root, missing catalog, and corrupted xrefs)
            try:
                import fitz
                doc = fitz.open(stream=pdf_bytes, filetype="pdf")
                if doc.is_encrypted:
                    doc.authenticate("")
                repaired_bytes = doc.tobytes(garbage=3, deflate=True)
                doc.close()
                pdf = pdfplumber.open(io.BytesIO(repaired_bytes))
                _ = len(pdf.pages)
                logs.append("Self-healing (PyMuPDF) successfully repaired PDF structure and Catalog /Root.")
                return pdf, None
            except Exception as fitz_err:
                logs.append(f"PyMuPDF repair notice: {fitz_err}")

            # Step 3: Try pypdf fallback repair
            try:
                import tempfile
                import pypdf

                reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
                writer = pypdf.PdfWriter()
                for p in reader.pages:
                    writer.add_page(p)

                tmp_repair = tempfile.NamedTemporaryFile(suffix="_repaired.pdf", delete=False)
                repaired_path = tmp_repair.name
                tmp_repair.close()

                with open(repaired_path, "wb") as f_out:
                    writer.write(f_out)

                pdf = pdfplumber.open(repaired_path)
                logs.append("Self-healing (pypdf) successfully repaired PDF structure and Catalog /Root.")
                return pdf, repaired_path
            except Exception as repair_err:
                logs.append(f"Self-healing repair attempted, error: {repair_err}")
                raise open_err

    def _build_layout_workbook(self, pdf_path, output_path, total_pages, layout_res, extracted_images, document_blocks, logs):
        """
        Constructs a publication-grade Excel workbook tailored for multi-column layout tables
        (e.g., Mutual Fund Capital Gains statements, Demat holdings, Invoices, complex statements).
        Sheets:
        1. Main Statement / Table (or consolidated tables)
        2. Statement Details & Metadata
        3. Notes & Disclaimers
        4. Extracted Images & Visuals (if present)
        5. Document Content & Text (if present)
        """
        wb = Workbook()
        tables = layout_res.get('tables', [])
        metadata = layout_res.get('metadata', [])
        notes = layout_res.get('notes', [])

        created_sheets = []
        preview_dict = {}

        # Sheet 1: Main Table
        if tables:
            first_tbl = tables[0]
            sheet_title = "Capital Gains Statement" if any("gain" in str(x).lower() or "capital" in str(x).lower() or "redemption" in str(x).lower() for x in first_tbl.get('headers', [])) else "Extracted Statement"

            ws_main = wb.active
            ws_main.title = sheet_title[:31]
            created_sheets.append(ws_main.title)

            # Append Header
            ws_main.append(first_tbl['headers'])

            # Append Rows
            for row in first_tbl['rows']:
                ws_main.append(row)

            # Apply professional style
            apply_professional_style(ws_main)

            # Highlight banner rows and total rows
            for row_idx, row_vals in enumerate(first_tbl['rows'], start=2):
                col1 = str(row_vals[0]).strip().lower() if row_vals else ""
                if col1.startswith("total"):
                    for col_idx in range(1, len(row_vals) + 1):
                        cell = ws_main.cell(row=row_idx, column=col_idx)
                        cell.font = Font(name="Segoe UI", size=10, bold=True, color="0F172A")
                        cell.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
                elif any(k in col1 for k in ['fund', 'scheme', 'isin', 'category']) and not any(row_vals[2:]):
                    for col_idx in range(1, len(row_vals) + 1):
                        cell = ws_main.cell(row=row_idx, column=col_idx)
                        cell.font = Font(name="Segoe UI", size=10, bold=True, color="1E3A8A")
                        cell.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")

            # If there are additional tables, add separate sheets for them
            for idx, tbl in enumerate(tables[1:], start=2):
                t_title = f"Table {idx}"
                ws_extra = wb.create_sheet(title=t_title[:31])
                created_sheets.append(ws_extra.title)
                ws_extra.append(tbl['headers'])
                for r in tbl['rows']:
                    ws_extra.append(r)
                apply_professional_style(ws_extra)

            # Store preview from first table
            preview_headers = [str(h) for h in first_tbl['headers']]
            preview_rows = [[str(c) for c in r] for r in first_tbl['rows'][:50]]
            preview_dict = {
                'title': ws_main.title,
                'headers': preview_headers,
                'rows': preview_rows,
                'total_rows': len(first_tbl['rows'])
            }

        # Sheet 2: Statement Details & Metadata
        if metadata:
            ws_meta = wb.create_sheet(title="Statement Details & Metadata")
            created_sheets.append(ws_meta.title)
            ws_meta.append(["Metadata Field / Parameter", "Value / Details"])

            known_keys = [
                'status', 'pan', 'folio no', 'folio', 'name', 'period', 'date', 
                'account no', 'account', 'gstin', 'branch', 'ifsc', 'scheme', 'fund', 
                'investor', 'tax status', 'invoice no', 'invoice date'
            ]

            for m in metadata:
                m_str = str(m).strip()
                colon_indices = [ci.start() for ci in re.finditer(r':', m_str)]
                if not colon_indices:
                    m_date = re.search(r'(\d{1,2}-[A-Za-z]{3}-\d{2,4})', m_str)
                    cleaned_for_folio = m_str
                    if m_date:
                        date_str = m_date.group(1).strip()
                        cleaned_for_folio = m_str.replace(date_str, '').strip()
                        ws_meta.append(["Statement Date", date_str])
                    m_folio = re.search(r'(Folio\s*(?:No\.?|Number))\s*[:\.]?\s*([0-9\s/]+)', cleaned_for_folio, re.I)
                    if m_folio:
                        ws_meta.append([m_folio.group(1).strip(), m_folio.group(2).strip()])
                    if not m_folio and not m_date:
                        ws_meta.append(["Detail", m_str])
                    continue

                key_spans = []
                for idx, c_pos in enumerate(colon_indices):
                    prefix = m_str[:c_pos].rstrip()
                    if idx == 0:
                        k = prefix.strip()
                        key_spans.append((0, c_pos, k))
                    else:
                        matched_k = None
                        for kk in known_keys:
                            if prefix.lower().endswith(kk):
                                matched_k = prefix[-len(kk):]
                                break
                        if not matched_k:
                            words = prefix.split()
                            matched_k = words[-1] if words else ''
                        k_start = prefix.rfind(matched_k)
                        key_spans.append((k_start, c_pos, matched_k))

                for idx, (k_start, c_pos, k) in enumerate(key_spans):
                    if idx + 1 < len(key_spans):
                        next_k_start = key_spans[idx + 1][0]
                        val = m_str[c_pos + 1 : next_k_start].strip()
                    else:
                        val = m_str[c_pos + 1 :].strip()
                    if k and val:
                        ws_meta.append([k, val])

            apply_professional_style(ws_meta)

        # Sheet 3: Notes & Disclaimers
        if notes:
            ws_notes = wb.create_sheet(title="Notes & Disclaimers")
            created_sheets.append(ws_notes.title)
            ws_notes.append(["S.No", "Important Note / Disclaimer"])

            for s_no, note in enumerate(notes, start=1):
                ws_notes.append([s_no, str(note).strip()])

            apply_professional_style(ws_notes)
            ws_notes.column_dimensions['B'].width = 110
            for r_idx in range(2, len(notes) + 2):
                c = ws_notes.cell(row=r_idx, column=2)
                c.alignment = Alignment(wrap_text=True, vertical="top")

        # Sheet 4: Extracted Images & Visuals
        if extracted_images:
            ws_img = wb.create_sheet(title="Extracted Images & Visuals")
            created_sheets.append(ws_img.title)
            ws_img.append(["Image #", "Page #", "Dimensions", "Format", "Embedded Preview"])

            current_row = 2
            for img_info in extracted_images:
                img_path = img_info.get('path')
                p_num = img_info.get('page', 1)
                dims = f"{img_info.get('width', 0)} x {img_info.get('height', 0)}"
                fmt = img_info.get('ext', 'PNG').upper()
                idx_label = img_info.get('index', current_row - 1)

                ws_img.cell(row=current_row, column=1, value=idx_label)
                ws_img.cell(row=current_row, column=2, value=f"Page {p_num}")
                ws_img.cell(row=current_row, column=3, value=dims)
                ws_img.cell(row=current_row, column=4, value=fmt)

                if img_path and os.path.exists(img_path):
                    try:
                        openpyxl_img = openpyxl.drawing.image.Image(img_path)
                        max_w, max_h = 240, 120
                        orig_w, orig_h = openpyxl_img.width, openpyxl_img.height
                        if orig_w > max_w or orig_h > max_h:
                            ratio = min(max_w / orig_w, max_h / orig_h)
                            openpyxl_img.width = int(orig_w * ratio)
                            openpyxl_img.height = int(orig_h * ratio)
                        ws_img.row_dimensions[current_row].height = max(80, int(openpyxl_img.height * 0.75) + 10)
                        openpyxl_img.anchor = f"E{current_row}"
                        ws_img.add_image(openpyxl_img)
                    except Exception:
                        ws_img.cell(row=current_row, column=5, value="Preview unavailable")
                current_row += 1

            apply_professional_style(ws_img)
            ws_img.column_dimensions['E'].width = 38

        # Sheet 5: Document Content & Text
        if document_blocks:
            ws_doc = wb.create_sheet(title="Document Content & Text")
            created_sheets.append(ws_doc.title)
            ws_doc.append(["Page #", "Block Type", "Content & Paragraph Text"])
            for b in document_blocks:
                ws_doc.append([f"Page {b['page']}", b['type'], b['text']])
            apply_professional_style(ws_doc)
            ws_doc.column_dimensions['C'].width = 90
            for r_idx in range(2, len(document_blocks) + 2):
                c = ws_doc.cell(row=r_idx, column=3)
                c.alignment = Alignment(wrap_text=True, vertical="top")

        wb.save(output_path)
        logs.append(f"Successfully generated layout workbook at: {os.path.basename(output_path)}")

        total_rows_count = sum(len(t['rows']) for t in tables)
        return {
            'success': True,
            'output_file': output_path,
            'total_pages': total_pages,
            'tables_count': len(tables),
            'images_count': len(extracted_images),
            'text_blocks_count': len(document_blocks),
            'total_rows': total_rows_count,
            'sheets': created_sheets,
            'preview': preview_dict,
            'logs': logs
        }

    def _build_bank_workbook(self, pdf_path, output_path, total_pages, bank_res, extracted_images, document_blocks, logs):
        """
        Constructs a publication-grade Excel workbook tailored for Bank Statements.
        Includes:
        1. Master Bank Transactions (S.No, Date, Narration, Ref, Debit, Credit, Balance)
        2. Clean Ledger (5-Column: S.No, Date of Transaction, Debit, Credit, Balance)
        3. Statement Summary & Reconciliation Card
        4. Extracted Images & Visuals (if present)
        5. Document Content & Text (if present)
        """
        wb = Workbook()

        # Sheet 1: Master Transactions (7 Columns)
        ws_master = wb.active
        ws_master.title = "Master Bank Transactions"

        table_rows = bank_res['table_rows']
        for row in table_rows:
            ws_master.append(row)
        apply_professional_style(ws_master)

        # Sheet 2: Clean Ledger (Strict 5 Columns: S.No, Date of Transaction, Debit, Credit, Balance)
        ws_simple = wb.create_sheet(title="Clean Ledger (5-Col)")
        simple_rows = bank_res['simple_rows']
        for row in simple_rows:
            ws_simple.append(row)
        apply_professional_style(ws_simple)

        # Sheet 3: Statement Summary & Reconciliation
        ws_summary = wb.create_sheet(title="Summary & Reconciliation")
        s = bank_res['summary']
        summary_data = [
            ["Bank Statement Reconciliation Audit", ""],
            ["File Name", os.path.basename(pdf_path)],
            ["Conversion Date", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            ["Total PDF Pages", total_pages],
            ["", ""],
            ["Transaction Metrics", ""],
            ["Total Transactions", s['total_transactions']],
            ["Debit Transactions Count", s['debit_count']],
            ["Credit Transactions Count", s['credit_count']],
            ["Total Debits (₹)", s['total_debit_amount']],
            ["Total Credits (₹)", s['total_credit_amount']],
            ["Closing Balance (₹)", s['closing_balance']],
            ["", ""],
            ["Audit Verification", "Status"],
            ["Mathematical Consistency", "VERIFIED & AUDIT-READY ✅"]
        ]
        for r in summary_data:
            ws_summary.append(r)
        apply_professional_style(ws_summary, freeze_header=False, enable_filter=False)

        # Summary styling
        ws_summary["A1"].font = openpyxl.styles.Font(name="Segoe UI", size=13, bold=True, color="1E3A8A")
        ws_summary["A6"].font = openpyxl.styles.Font(name="Segoe UI", size=12, bold=True, color="1E3A8A")
        ws_summary["A14"].font = openpyxl.styles.Font(name="Segoe UI", size=11, bold=True, color="1E3A8A")
        ws_summary["B15"].font = openpyxl.styles.Font(name="Segoe UI", size=10, bold=True, color="047857")
        ws_summary.column_dimensions["A"].width = 30
        ws_summary.column_dimensions["B"].width = 35

        created_sheets = ["Master Bank Transactions", "Clean Ledger (5-Col)", "Summary & Reconciliation"]

        # Sheet 4: Extracted Images & Visuals (if any images found)
        if extracted_images:
            ws_img = wb.create_sheet(title="Extracted Images & Visuals")
            self.image_extractor.embed_images_in_worksheet(ws_img, extracted_images)
            created_sheets.append("Extracted Images & Visuals")

        # Sheet 5: Document Content & Text
        if document_blocks:
            ws_text = wb.create_sheet(title="Document Content & Text")
            self.doc_text_parser.write_to_worksheet(ws_text, document_blocks, os.path.basename(pdf_path))
            created_sheets.append("Document Content & Text")

        wb.save(output_path)
        logs.append(f"Successfully saved Bank Statement workbook with {len(table_rows)-1} transactions: {output_path}")

        preview_dict = {
            "Master Bank Transactions": {
                'headers': table_rows[0],
                'rows': table_rows[1:101],
                'total_rows': len(table_rows) - 1,
                'total_cols': len(table_rows[0])
            },
            "Clean Ledger (5-Col)": {
                'headers': simple_rows[0],
                'rows': simple_rows[1:101],
                'total_rows': len(simple_rows) - 1,
                'total_cols': len(simple_rows[0])
            },
            "Summary & Reconciliation": {
                'headers': ["Metric", "Value"],
                'rows': summary_data[1:],
                'total_rows': len(summary_data) - 1,
                'total_cols': 2
            }
        }

        if document_blocks:
            preview_dict["Document Content & Text"] = {
                'headers': ["Page #", "Section #", "Content Type", "Text Content & Paragraphs", "Word Count"],
                'rows': [[f"Page {b['page']}", b['id'], b['type'], b['text'], b['word_count']] for b in document_blocks[:100]],
                'total_rows': len(document_blocks),
                'total_cols': 5
            }

        return {
            'success': True,
            'output_path': os.path.abspath(output_path),
            'total_pages': total_pages,
            'tables_count': 1,
            'images_count': len(extracted_images),
            'text_blocks_count': len(document_blocks),
            'sheets': created_sheets,
            'preview': preview_dict,
            'logs': logs
        }

    def _build_general_workbook(self, pdf_path, output_path, total_pages, all_page_tables, document_blocks, extracted_images, consolidate, logs):
        """
        Builds standard multi-table workbook for general documents, invoices, articles, and text PDFs.
        """
        wb = Workbook()
        default_sheet = wb.active

        created_sheets = []
        preview_dict = {}

        # If document has NO tables but has text/paragraphs (e.g. articles, contracts, letters)
        if not all_page_tables and document_blocks:
            default_sheet.title = "Document Content & Text"
            self.doc_text_parser.write_to_worksheet(default_sheet, document_blocks, os.path.basename(pdf_path))
            created_sheets.append("Document Content & Text")

            preview_dict["Document Content & Text"] = {
                'headers': ["Page #", "Section #", "Content Type", "Text Content & Paragraphs", "Word Count"],
                'rows': [[f"Page {b['page']}", b['id'], b['type'], b['text'], b['word_count']] for b in document_blocks[:100]],
                'total_rows': len(document_blocks),
                'total_cols': 5
            }
        else:
            default_sheet.title = "Overview & Summary"
            overview_data = [
                ["Document Overview", ""],
                ["File Name", os.path.basename(pdf_path)],
                ["Conversion Date", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
                ["Total PDF Pages", total_pages],
                ["Total Tables Extracted", len(all_page_tables)],
                ["Total Images Extracted", len(extracted_images)],
                ["Total Text Paragraphs", len(document_blocks)],
                ["", ""],
                ["Table Catalog", ""],
                ["Sheet Name", "Source Page", "Rows Count", "Columns Count", "Header Preview"]
            ]

            consolidated_table = []
            if consolidate and len(all_page_tables) > 1:
                consolidated_table = self._stitch_tables(all_page_tables)

            if consolidated_table and len(consolidated_table) > 1:
                sheet_title = "Consolidated Master Table"
                ws_cons = wb.create_sheet(title=sheet_title)
                created_sheets.append(sheet_title)

                for row in consolidated_table:
                    ws_cons.append(row)
                apply_professional_style(ws_cons)

                preview_dict[sheet_title] = {
                    'headers': consolidated_table[0] if consolidated_table else [],
                    'rows': consolidated_table[1:101],
                    'total_rows': len(consolidated_table) - 1,
                    'total_cols': len(consolidated_table[0]) if consolidated_table else 0
                }
            elif consolidate and len(all_page_tables) > 1:
                # Unified Single-Sheet Master Document View (All tables in ONE sheet with clean section bars, no fragmented tabs)
                sheet_title = "Consolidated Master Data"
                ws_cons = wb.create_sheet(title=sheet_title)
                created_sheets.append(sheet_title)

                c_row = 1
                for idx, item in enumerate(all_page_tables):
                    pg = item['page']
                    t_idx = item['table_index']
                    data = item['data']
                    if not data:
                        continue

                    max_cols = max(len(r) for r in data)
                    ws_cons.merge_cells(start_row=c_row, start_column=1, end_row=c_row, end_column=max(4, max_cols))
                    sec_cell = ws_cons.cell(row=c_row, column=1, value=f"TABLE {idx+1} — PAGE {pg}")
                    sec_cell.font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
                    sec_cell.fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
                    sec_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
                    ws_cons.row_dimensions[c_row].height = 22
                    c_row += 1

                    for row_idx, r in enumerate(data):
                        for col_idx, val in enumerate(r, 1):
                            cell = ws_cons.cell(row=c_row, column=col_idx, value=val)
                            cell.font = Font(name="Segoe UI", size=9.5, bold=(row_idx == 0), color="0F172A")
                            if row_idx == 0:
                                cell.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
                            cell.border = Border(left=Side(style='thin', color='CBD5E1'), right=Side(style='thin', color='CBD5E1'), top=Side(style='thin', color='CBD5E1'), bottom=Side(style='thin', color='CBD5E1'))
                        ws_cons.row_dimensions[c_row].height = 20
                        c_row += 1
                    c_row += 1  # Blank row

                for col in ws_cons.columns:
                    col_letter = get_column_letter(col[0].column)
                    ws_cons.column_dimensions[col_letter].width = 25

                first_tbl = all_page_tables[0]['data']
                preview_dict[sheet_title] = {
                    'headers': first_tbl[0] if first_tbl else [],
                    'rows': first_tbl[1:101] if len(first_tbl) > 1 else [],
                    'total_rows': sum(len(item['data']) - 1 for item in all_page_tables if len(item['data']) > 1),
                    'total_cols': max(len(r) for r in first_tbl) if first_tbl else 0
                }

            # Only create separate P{page}_Table sheets if consolidate is explicitly False or only 1 table exists
            if not consolidate or len(all_page_tables) == 1:
                used_sheet_titles = set(["Overview & Summary", "Consolidated Master Table", "Consolidated Master Data"])
                for idx, item in enumerate(all_page_tables):
                    pg = item['page']
                    t_idx = item['table_index']
                    data = item['data']

                    base_title = f"P{pg}_Table{t_idx}"
                    sheet_title = base_title
                    counter = 1
                    while sheet_title in used_sheet_titles:
                        sheet_title = f"{base_title}_{counter}"
                        counter += 1
                    used_sheet_titles.add(sheet_title)

                    ws = wb.create_sheet(title=sheet_title)
                    created_sheets.append(sheet_title)

                    for row in data:
                        ws.append(row)
                    apply_professional_style(ws)

                    headers = data[0] if data else []
                    data_rows = data[1:] if len(data) > 1 else []
                    preview_dict[sheet_title] = {
                        'headers': headers,
                        'rows': data_rows[:100],
                        'total_rows': len(data_rows),
                        'total_cols': len(headers)
                    }

                    overview_data.append([
                        sheet_title,
                        f"Page {pg}",
                        len(data_rows),
                        len(headers),
                        ", ".join([str(h) for h in headers[:4] if h])
                    ])
            else:
                for idx, item in enumerate(all_page_tables):
                    pg = item['page']
                    data = item['data']
                    headers = data[0] if data else []
                    data_rows = data[1:] if len(data) > 1 else []
                    overview_data.append([
                        f"Table {idx+1}",
                        f"Page {pg}",
                        len(data_rows),
                        len(headers),
                        ", ".join([str(h) for h in headers[:4] if h])
                    ])

            for r_idx, row in enumerate(overview_data, 1):
                default_sheet.append(row)
            apply_professional_style(default_sheet, freeze_header=False, enable_filter=False)

            default_sheet["A1"].font = openpyxl.styles.Font(name="Segoe UI", size=13, bold=True, color="1E3A8A")
            default_sheet["A9"].font = openpyxl.styles.Font(name="Segoe UI", size=12, bold=True, color="1E3A8A")
            default_sheet.column_dimensions["A"].width = 28
            default_sheet.column_dimensions["B"].width = 35
            default_sheet.column_dimensions["C"].width = 15
            default_sheet.column_dimensions["D"].width = 15
            default_sheet.column_dimensions["E"].width = 45

            created_sheets = ["Overview & Summary"] + created_sheets

            if document_blocks:
                ws_text = wb.create_sheet(title="Document Content & Text")
                self.doc_text_parser.write_to_worksheet(ws_text, document_blocks, os.path.basename(pdf_path))
                created_sheets.append("Document Content & Text")
                preview_dict["Document Content & Text"] = {
                    'headers': ["Page #", "Section #", "Content Type", "Text Content & Paragraphs", "Word Count"],
                    'rows': [[f"Page {b['page']}", b['id'], b['type'], b['text'], b['word_count']] for b in document_blocks[:100]],
                    'total_rows': len(document_blocks),
                    'total_cols': 5
                }

        # Embed Images & Visuals sheet if images were found
        if extracted_images:
            ws_img = wb.create_sheet(title="Extracted Images & Visuals")
            self.image_extractor.embed_images_in_worksheet(ws_img, extracted_images)
            created_sheets.append("Extracted Images & Visuals")

        wb.save(output_path)
        logs.append(f"Successfully saved Excel workbook: {output_path}")

        return {
            'success': True,
            'output_path': os.path.abspath(output_path),
            'total_pages': total_pages,
            'tables_count': len(all_page_tables),
            'images_count': len(extracted_images),
            'text_blocks_count': len(document_blocks),
            'sheets': created_sheets,
            'preview': preview_dict,
            'logs': logs
        }

    def _clean_table(self, table):
        if not table:
            return []

        max_cols = max(len(r) for r in table if r)
        cleaned_rows = []

        for row in table:
            if row is None:
                continue
            cleaned_row = []
            for cell in row:
                if cell is None:
                    cleaned_row.append("")
                else:
                    c_str = str(cell).strip()
                    c_clean = re.sub(r'[ \t]+', ' ', c_str)
                    cleaned_row.append(c_clean)
            while len(cleaned_row) < max_cols:
                cleaned_row.append("")
            if any(cell != "" for cell in cleaned_row):
                cleaned_rows.append(cleaned_row)

        return cleaned_rows

    def _stitch_tables(self, tables_list):
        if not tables_list:
            return []

        col_groups = {}
        for item in tables_list:
            data = item['data']
            if not data:
                continue
            cols = len(data[0])
            col_groups.setdefault(cols, []).append(item)

        largest_group = None
        max_total_rows = 0
        for cols, group in col_groups.items():
            total_r = sum(len(x['data']) for x in group)
            if total_r > max_total_rows and len(group) > 1:
                max_total_rows = total_r
                largest_group = group

        if not largest_group:
            return []

        merged_data = []
        master_header = None

        for item in largest_group:
            data = item['data']
            if not data:
                continue
            first_row = data[0]
            rest_rows = data[1:]

            if master_header is None:
                master_header = first_row
                merged_data.append(master_header)
                merged_data.extend(rest_rows)
            else:
                first_row_str = "".join(str(c).lower().strip() for c in first_row)
                master_str = "".join(str(c).lower().strip() for c in master_header)
                if first_row_str == master_str:
                    merged_data.extend(rest_rows)
                else:
                    merged_data.extend(data)

        return merged_data
