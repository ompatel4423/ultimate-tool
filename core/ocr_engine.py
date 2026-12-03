"""
OCR Engine utilizing RapidOCR (ONNX Runtime) for high-speed, local offline OCR.
Converts scanned/image-based PDF pages into structured tabular data grids.
"""

import os
import numpy as np
from PIL import Image

try:
    from rapidocr_onnxruntime import RapidOCR
    RAPID_OCR_AVAILABLE = True
except ImportError:
    RAPID_OCR_AVAILABLE = False


class OCRExtractor:
    def __init__(self):
        self.ocr = RapidOCR() if RAPID_OCR_AVAILABLE else None

    def is_available(self):
        return RAPID_OCR_AVAILABLE and self.ocr is not None

    def extract_table_from_image(self, pil_image, line_tolerance=12):
        """
        Runs OCR on a PIL image and reconstructs 2D table rows based on spatial coordinates.
        """
        if not self.is_available():
            raise RuntimeError("RapidOCR is not installed or available.")

        # Convert PIL image to numpy array
        img_np = np.array(pil_image)
        result, _ = self.ocr(img_np)
        
        if not result:
            return []

        # Parse detected text boxes: [[x1, y1], [x2, y2], [x3, y3], [x4, y4]], text, confidence
        boxes = []
        for item in result:
            poly, text, conf = item
            text = str(text).strip()
            if not text:
                continue
            
            xs = [p[0] for p in poly]
            ys = [p[1] for p in poly]
            x_min, x_max = min(xs), max(xs)
            y_min, y_max = min(ys), max(ys)
            y_center = (y_min + y_max) / 2.0
            
            boxes.append({
                'text': text,
                'x_min': x_min,
                'x_max': x_max,
                'y_min': y_min,
                'y_max': y_max,
                'y_center': y_center,
                'conf': conf
            })

        if not boxes:
            return []

        # Sort boxes primarily by vertical position
        boxes.sort(key=lambda b: b['y_center'])

        # Group into lines/rows based on y_center proximity
        lines = []
        current_line = []
        current_y = None

        for b in boxes:
            if current_y is None:
                current_line = [b]
                current_y = b['y_center']
            else:
                if abs(b['y_center'] - current_y) <= line_tolerance:
                    current_line.append(b)
                    # Update average line y
                    current_y = sum(x['y_center'] for x in current_line) / len(current_line)
                else:
                    lines.append(current_line)
                    current_line = [b]
                    current_y = b['y_center']
        
        if current_line:
            lines.append(current_line)

        # For each line, sort words horizontally by x_min
        for line in lines:
            line.sort(key=lambda b: b['x_min'])

        # Detect column boundaries across all lines
        all_x_coords = []
        for line in lines:
            for b in line:
                all_x_coords.append(b['x_min'])

        if not all_x_coords:
            return []

        # Form a rough tabular grid by projecting words into column buckets
        # Identify typical column intervals
        all_x_coords.sort()
        col_clusters = []
        cluster_tol = 40  # pixels

        for x in all_x_coords:
            matched = False
            for cluster in col_clusters:
                if abs(cluster['mean'] - x) <= cluster_tol:
                    cluster['values'].append(x)
                    cluster['mean'] = sum(cluster['values']) / len(cluster['values'])
                    matched = True
                    break
            if not matched:
                col_clusters.append({'mean': x, 'values': [x]})

        col_clusters.sort(key=lambda c: c['mean'])
        col_centers = [c['mean'] for c in col_clusters if len(c['values']) >= max(1, len(lines) * 0.15)]
        if not col_centers:
            col_centers = [c['mean'] for c in col_clusters]

        # Map each line's words to the closest column
        table_grid = []
        num_cols = len(col_centers)

        for line in lines:
            row = [""] * num_cols
            for b in line:
                # Find closest column
                closest_idx = min(range(num_cols), key=lambda idx: abs(col_centers[idx] - b['x_min']))
                if row[closest_idx]:
                    row[closest_idx] += " " + b['text']
                else:
                    row[closest_idx] = b['text']
            # Only add rows that have at least one non-empty cell
            if any(cell.strip() for cell in row):
                table_grid.append([c.strip() for c in row])

        return table_grid
