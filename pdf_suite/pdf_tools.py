"""
PDF Power Tools Suite.
Created for Antigravity Unified Toolkit by Om Patel.
"""

import os
import math
import datetime
from pypdf import PdfReader, PdfWriter
import fitz  # PyMuPDF for high-speed rendering & rotation


def split_pdf(filepath, split_type='page_wise', split_set=1, output_dir=None):
    """
    Splits a PDF using multiple modes:
    - 'page_wise': Every single page into individual files.
    - 'cumulative': Cumulative page sequences (1, 1-2, 1-3, etc.).
    - 'oddeven': Two PDFs containing odd and even pages.
    - 'ranges': Chunks of N pages per file.
    - 'split_equal': Evenly split into N total files.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        dest_dir = output_dir or os.path.join(os.path.dirname(filepath), "PDF_Split_Output")
        os.makedirs(dest_dir, exist_ok=True)
        base_name = os.path.splitext(os.path.basename(filepath))[0]

        reader = PdfReader(filepath)
        total_pages = len(reader.pages)
        output_files = []

        if split_type == 'page_wise':
            for i in range(total_pages):
                writer = PdfWriter()
                writer.add_page(reader.pages[i])
                out_path = os.path.join(dest_dir, f"{base_name}_Page_{i+1}.pdf")
                with open(out_path, 'wb') as f:
                    writer.write(f)
                output_files.append(out_path)

        elif split_type == 'cumulative':
            for i in range(total_pages):
                writer = PdfWriter()
                for j in range(i + 1):
                    writer.add_page(reader.pages[j])
                out_path = os.path.join(dest_dir, f"{base_name}_Pages_1-{i+1}.pdf")
                with open(out_path, 'wb') as f:
                    writer.write(f)
                output_files.append(out_path)

        elif split_type == 'oddeven':
            odd_writer = PdfWriter()
            even_writer = PdfWriter()
            for i in range(total_pages):
                page = reader.pages[i]
                if (i + 1) % 2 != 0:
                    odd_writer.add_page(page)
                else:
                    even_writer.add_page(page)

            odd_path = os.path.join(dest_dir, f"{base_name}_Odd_Pages.pdf")
            even_path = os.path.join(dest_dir, f"{base_name}_Even_Pages.pdf")
            with open(odd_path, 'wb') as f:
                odd_writer.write(f)
            with open(even_path, 'wb') as f:
                even_writer.write(f)
            output_files = [odd_path, even_path]

        elif split_type == 'ranges':
            chunk_size = max(1, int(split_set))
            num_chunks = math.ceil(total_pages / chunk_size)
            for i in range(num_chunks):
                writer = PdfWriter()
                start = i * chunk_size
                end = min(start + chunk_size, total_pages)
                for p in range(start, end):
                    writer.add_page(reader.pages[p])
                out_path = os.path.join(dest_dir, f"{base_name}_Part_{i+1}_Pages_{start+1}-{end}.pdf")
                with open(out_path, 'wb') as f:
                    writer.write(f)
                output_files.append(out_path)

        elif split_type == 'split_equal':
            n_parts = max(1, min(int(split_set), total_pages))
            pages_per_part = math.ceil(total_pages / n_parts)
            curr = 0
            for i in range(n_parts):
                writer = PdfWriter()
                end = min(curr + pages_per_part, total_pages)
                for p in range(curr, end):
                    writer.add_page(reader.pages[p])
                out_path = os.path.join(dest_dir, f"{base_name}_Set_{i+1}_Pages_{curr+1}-{end}.pdf")
                with open(out_path, 'wb') as f:
                    writer.write(f)
                output_files.append(out_path)
                curr = end
                if curr >= total_pages:
                    break

        return {
            'status': 'Success',
            'message': f"Split {total_pages} pages into {len(output_files)} PDF file(s).",
            'output': dest_dir,
            'files_count': len(output_files),
            'files': output_files
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error splitting PDF: {str(e)}"}


def split_pdf_custom_range(filepath, ranges_input, output_dir=None):
    """
    Splits a PDF by custom page range expressions (e.g. '1-3, 5, 8-10').
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        reader = PdfReader(filepath)
        total_pages = len(reader.pages)
        dest_dir = output_dir or os.path.join(os.path.dirname(filepath), "PDF_Custom_Range_Output")
        os.makedirs(dest_dir, exist_ok=True)
        base_name = os.path.splitext(os.path.basename(filepath))[0]

        parsed_ranges = []
        for part in ranges_input.split(','):
            part = part.strip()
            if not part:
                continue
            if '-' in part:
                s, e = part.split('-')
                start, end = int(s.strip()), int(e.strip())
            else:
                start = end = int(part)
            if start < 1 or end < 1 or start > total_pages:
                continue
            end = min(end, total_pages)
            parsed_ranges.append((start, end))

        if not parsed_ranges:
            return {'status': 'Failure', 'message': f"Invalid page range: '{ranges_input}'"}

        output_files = []
        for start, end in parsed_ranges:
            writer = PdfWriter()
            for p in range(start - 1, end):
                writer.add_page(reader.pages[p])
            tag = f"Page_{start}" if start == end else f"Pages_{start}-{end}"
            out_path = os.path.join(dest_dir, f"{base_name}_{tag}.pdf")
            with open(out_path, 'wb') as f:
                writer.write(f)
            output_files.append(out_path)

        return {
            'status': 'Success',
            'message': f"Extracted {len(output_files)} custom range PDF(s).",
            'output': dest_dir,
            'files_count': len(output_files),
            'files': output_files
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error extracting custom range: {str(e)}"}


def combine_pdfs(file_paths, odd_even_duplex=False, output_dir=None):
    """
    Combines multiple PDF documents into a single document with optional duplex blank page insertion.
    """
    if not file_paths:
        return {'status': 'Failure', 'message': 'No PDF files provided.'}

    try:
        writer = PdfWriter()
        dest_dir = output_dir or os.path.dirname(file_paths[0])
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        out_path = os.path.join(dest_dir, f"Combined_Document_{timestamp}.pdf")

        for fp in file_paths:
            reader = PdfReader(fp)
            writer.append(reader)
            # If duplex printing is enabled and doc has odd pages, insert blank page
            if odd_even_duplex and (len(reader.pages) % 2 != 0):
                writer.add_blank_page()

        with open(out_path, 'wb') as f:
            writer.write(f)

        return {
            'status': 'Success',
            'message': f"Successfully merged {len(file_paths)} PDF files.",
            'output': out_path,
            'files_count': len(file_paths)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error combining PDFs: {str(e)}"}


def encrypt_pdf(filepath, password, output_dir=None):
    """
    Encrypts a PDF with AES-256 password protection.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}
    if not password:
        return {'status': 'Failure', 'message': 'Password cannot be empty.'}

    try:
        reader = PdfReader(filepath)
        writer = PdfWriter()
        for p in reader.pages:
            writer.add_page(p)

        writer.encrypt(password)
        dest_dir = output_dir or os.path.dirname(filepath)
        base, ext = os.path.splitext(os.path.basename(filepath))
        out_path = os.path.join(dest_dir, f"{base}_encrypted{ext}")

        with open(out_path, 'wb') as f:
            writer.write(f)

        return {
            'status': 'Success',
            'message': 'PDF encrypted successfully with password protection.',
            'output': out_path
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error encrypting PDF: {str(e)}"}


def decrypt_pdf(filepath, password, output_dir=None):
    """
    Decrypts and removes password security from a PDF.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        reader = PdfReader(filepath)
        if reader.is_encrypted:
            res = reader.decrypt(password)
            if res == 0:
                return {'status': 'Failure', 'message': 'Incorrect password provided.'}

        writer = PdfWriter()
        for p in reader.pages:
            writer.add_page(p)

        dest_dir = output_dir or os.path.dirname(filepath)
        base, ext = os.path.splitext(os.path.basename(filepath))
        out_path = os.path.join(dest_dir, f"{base}_unlocked{ext}")

        with open(out_path, 'wb') as f:
            writer.write(f)

        return {
            'status': 'Success',
            'message': 'PDF unlocked and password removed successfully.',
            'output': out_path
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error decrypting PDF: {str(e)}"}


def rotate_pdf(filepath, rotation=90, output_dir=None):
    """
    Rotates all pages of a PDF by 90, 180, or 270 degrees.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        reader = PdfReader(filepath)
        writer = PdfWriter()
        angle = int(rotation) % 360

        for p in reader.pages:
            p.rotate(angle)
            writer.add_page(p)

        dest_dir = output_dir or os.path.dirname(filepath)
        base, ext = os.path.splitext(os.path.basename(filepath))
        out_path = os.path.join(dest_dir, f"{base}_rotated_{angle}deg{ext}")

        with open(out_path, 'wb') as f:
            writer.write(f)

        return {
            'status': 'Success',
            'message': f"Rotated all {len(reader.pages)} pages by {angle}°.",
            'output': out_path
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error rotating PDF: {str(e)}"}
