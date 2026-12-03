"""
PDF Image and Visuals Extractor.
Extracts pictures, diagrams, signatures, and logos from PDF documents,
saves them to disk, and embeds them directly into Microsoft Excel worksheets
using openpyxl.
"""

import os
import io
import re
from PIL import Image as PILImage
import openpyxl
from openpyxl.drawing.image import Image as OpenPyXLImage
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import pypdf


class PDFImageExtractor:
    def __init__(self, min_width=25, min_height=25, max_thumb_size=(240, 180)):
        """
        Args:
            min_width (int): Minimum image width in pixels to ignore 1x1 tracking artifacts.
            min_height (int): Minimum image height in pixels.
            max_thumb_size (tuple): Maximum (width, height) for thumbnail embedding in Excel.
        """
        self.min_width = min_width
        self.min_height = min_height
        self.max_thumb_size = max_thumb_size

    def extract_images(self, pdf_path, output_dir=None):
        """
        Extracts all valid images from the PDF.

        Args:
            pdf_path (str): Path to input PDF file.
            output_dir (str, optional): Target folder to save raw image files.

        Returns:
            list: List of image metadata dicts with paths and dimensions.
        """
        if not os.path.exists(pdf_path):
            return []

        if not output_dir:
            base_dir = os.path.dirname(pdf_path)
            base_name, _ = os.path.splitext(os.path.basename(pdf_path))
            output_dir = os.path.join(base_dir, f"{base_name}_extracted_images")

        os.makedirs(output_dir, exist_ok=True)

        extracted_images = []
        try:
            reader = pypdf.PdfReader(pdf_path)
        except Exception:
            return []

        img_counter = 0
        seen_hashes = set()

        for page_idx, page in enumerate(reader.pages):
            page_num = page_idx + 1
            try:
                page_imgs = page.images
            except Exception:
                continue

            for local_idx, img_file in enumerate(page_imgs):
                try:
                    raw_data = img_file.data
                    if not raw_data:
                        continue

                    # Deduplicate identical images across pages (e.g. repeated page watermarks)
                    data_hash = hash(raw_data[:2048])
                    if data_hash in seen_hashes and len(raw_data) > 200000:
                        continue
                    seen_hashes.add(data_hash)

                    pil_img = PILImage.open(io.BytesIO(raw_data))
                    w, h = pil_img.size

                    if w < self.min_width or h < self.min_height:
                        continue

                    img_counter += 1
                    ext = (pil_img.format or "PNG").lower()
                    if ext == "jpeg":
                        ext = "jpg"

                    save_filename = f"img_p{page_num}_{img_counter}.{ext}"
                    save_path = os.path.join(output_dir, save_filename)

                    # Save image to disk
                    pil_img.save(save_path)

                    extracted_images.append({
                        'id': img_counter,
                        'page': page_num,
                        'filename': save_filename,
                        'file_path': os.path.abspath(save_path),
                        'width': w,
                        'height': h,
                        'format': (pil_img.format or "PNG").upper()
                    })
                except Exception:
                    continue

        return extracted_images

    def embed_images_in_worksheet(self, ws, images_list):
        """
        Creates a dedicated formatted Excel sheet with embedded image visuals.

        Args:
            ws: openpyxl Worksheet object.
            images_list (list): Metadata list returned from extract_images.
        """
        ws.title = "Extracted Images & Visuals"
        ws.views.sheetView[0].showGridLines = True

        # Header Title
        ws["A1"] = "EXTRACTED IMAGES, VISUALS & FIGURES"
        ws["A1"].font = Font(name="Segoe UI", size=14, bold=True, color="1E3A8A")
        ws["A2"] = f"Total visuals found and extracted from document: {len(images_list)}"
        ws["A2"].font = Font(name="Segoe UI", size=10, italic=True, color="64748B")

        # Table Headers
        headers = ["Image #", "Page #", "Dimensions (WxH)", "Format", "Embedded Visual Preview", "Raw File Link"]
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

        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=header_row_idx, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        ws.row_dimensions[header_row_idx].height = 26

        # Set Column Dimensions
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 20
        ws.column_dimensions["D"].width = 14
        ws.column_dimensions["E"].width = 42
        ws.column_dimensions["F"].width = 30

        current_row = 5
        for item in images_list:
            img_path = item['file_path']
            if not os.path.exists(img_path):
                continue

            ws.cell(row=current_row, column=1, value=item['id']).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=current_row, column=2, value=f"Page {item['page']}").alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=current_row, column=3, value=f"{item['width']} × {item['height']} px").alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=current_row, column=4, value=item['format']).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=current_row, column=6, value=item['filename']).alignment = Alignment(horizontal="left", vertical="center")

            # Calculate proportional thumbnail size
            orig_w, orig_h = item['width'], item['height']
            max_w, max_h = self.max_thumb_size
            scale = min(max_w / max(orig_w, 1), max_h / max(orig_h, 1), 1.0)
            thumb_w = max(int(orig_w * scale), 40)
            thumb_h = max(int(orig_h * scale), 30)

            # Row height in points: approximately thumb_h * 0.75 + padding
            ws.row_dimensions[current_row].height = max(int(thumb_h * 0.75) + 15, 60)

            try:
                xl_img = OpenPyXLImage(img_path)
                xl_img.width = thumb_w
                xl_img.height = thumb_h
                cell_anchor = f"E{current_row}"
                ws.add_image(xl_img, cell_anchor)
            except Exception:
                ws.cell(row=current_row, column=5, value="[Image Available in Folder]")

            for col_idx in range(1, len(headers) + 1):
                ws.cell(row=current_row, column=col_idx).font = Font(name="Segoe UI", size=9)
                ws.cell(row=current_row, column=col_idx).border = thin_border

            current_row += 1
