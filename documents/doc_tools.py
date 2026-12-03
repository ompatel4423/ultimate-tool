"""
Word Document Utilities.
Created for Antigravity Unified Toolkit by Om Patel.
"""

import os
import datetime
from docx import Document


def merge_docx_files(file_paths, output_dir=None):
    """
    Merges multiple Word (.docx) documents into a single document with page breaks.
    """
    if not file_paths:
        return {'status': 'Failure', 'message': 'No Word files provided.'}

    valid_files = [f for f in file_paths if f.lower().endswith('.docx') and not os.path.basename(f).startswith('~$')]
    if not valid_files:
        return {'status': 'Failure', 'message': 'No valid .docx files found.'}

    try:
        master_doc = Document(valid_files[0])
        dest_dir = output_dir or os.path.dirname(valid_files[0])
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        out_path = os.path.join(dest_dir, f"Merged_Document_{timestamp}.docx")

        for next_file in valid_files[1:]:
            master_doc.add_page_break()
            sub_doc = Document(next_file)

            for element in sub_doc.element.body:
                master_doc.element.body.append(element)

        master_doc.save(out_path)

        return {
            'status': 'Success',
            'message': f"Merged {len(valid_files)} Word document(s) successfully.",
            'output': out_path,
            'files_count': len(valid_files)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error merging Word documents: {str(e)}"}
