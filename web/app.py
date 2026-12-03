"""
Unified Enterprise Toolkit - Flask Server & REST APIs.
Created for Antigravity Unified Toolkit by Om Patel.
Developer: Om Patel | Email: ompatel4423@gmail.com | Phone: +91 9629813371
"""

import os
import sys
import uuid
import glob
import json
import shutil
import tempfile
import subprocess
from flask import Flask, render_template, request, jsonify, send_file
from werkzeug.utils import secure_filename

# Determine root directories for standard and frozen execution
is_frozen = getattr(sys, 'frozen', False)
if is_frozen:
    bundle_dir = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
    template_folder = os.path.join(bundle_dir, 'web', 'templates')
    static_folder = os.path.join(bundle_dir, 'web', 'static')
    BASE_DIR = os.path.dirname(sys.executable)
else:
    current_dir = os.path.dirname(os.path.abspath(__file__))
    template_folder = os.path.join(current_dir, 'templates')
    static_folder = os.path.join(current_dir, 'static')
    BASE_DIR = os.path.abspath(os.path.join(current_dir, '..'))

if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

# Import module suites
from core.converter import PDFToExcelConverter
from gst.gst_reconciler import reconcile_pr_vs_2a
from gst.gstr_json_excel import gstr1_to_excel, gstr2b_to_excel
from gst.combine_gstr2a import gstr2a_merge
from gst.combine_gstr2b import gstr2b_merge
from spreadsheets.excel_tools import (
    combine_csv_files, combine_excel_workbooks, combine_sheets_in_workbook,
    split_excel_by_column, split_excel_by_rows, csv_to_xlsx, xlsx_to_csv,
    convert_xls_to_xlsx, mail_merge_docx, combine_text_to_excel
)
from pdf_suite.pdf_tools import (
    split_pdf, split_pdf_custom_range, combine_pdfs,
    encrypt_pdf, decrypt_pdf, rotate_pdf
)
from explorer.file_tools import (
    walk_folder, create_folders_bulk, rename_files_bulk,
    auto_sort_files, find_duplicates
)
from documents.doc_tools import merge_docx_files

app = Flask(__name__, template_folder=template_folder, static_folder=static_folder)
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500 MB max file size

# Temporary uploads and outputs
UPLOAD_FOLDER = os.path.join(tempfile.gettempdir(), 'toolkit_uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'outputs')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# In-memory storage for downloads
DOWNLOAD_STORE = {}
pdf_converter = PDFToExcelConverter()


def save_uploaded_files(request_files_list):
    """Saves a list of uploaded files to temp folder and returns their local paths."""
    saved_paths = []
    file_id = str(uuid.uuid4())[:8]
    for f in request_files_list:
        if f and f.filename:
            safe_name = secure_filename(f.filename) or f"file_{file_id}"
            out_p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{safe_name}")
            f.save(out_p)
            saved_paths.append(out_p)
    return saved_paths, file_id


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/status', methods=['GET'])
def get_system_status():
    return jsonify({
        'app_name': 'Ultimate Toolkit',
        'version': '2.0.0 Pro',
        'developer': {
            'name': 'Om Patel',
            'email': 'ompatel4423@gmail.com',
            'phone': '+91 9629813371'
        },
        'status': 'Online (100% Offline & Local Execution)',
        'dpdp_compliance': True,
        'features_count': 31,
        'modules': ['Universal PDF-to-Excel', 'GST Tax Suite', 'Spreadsheet Suite', 'PDF Utilities', 'File Explorer Automation', 'Word Documents']
    })


@app.route('/api/samples', methods=['GET'])
def get_sample_files():
    """Returns sample files for quick testing."""
    samples = []
    dirs_to_check = [
        os.path.join(BASE_DIR, 'sample_data'),
        os.path.join(os.path.dirname(BASE_DIR), 'sample_data')
    ]
    seen = set()
    for s_dir in dirs_to_check:
        if os.path.exists(s_dir):
            for f in glob.glob(os.path.join(s_dir, "*.*")):
                fn = os.path.basename(f)
                if fn not in seen:
                    seen.add(fn)
                    samples.append({
                        'name': fn,
                        'path': f,
                        'size': f"{os.path.getsize(f) / 1024:.1f} KB"
                    })
    return jsonify({'samples': samples})


@app.route('/api/open_outputs_folder', methods=['POST'])
def open_outputs_folder():
    """Opens the output directory in Windows File Explorer."""
    try:
        os.startfile(OUTPUT_FOLDER)
        return jsonify({'success': True, 'path': OUTPUT_FOLDER})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# -------------------------------------------------------------
# 1. UNIVERSAL PDF TO EXCEL CONVERTER
# -------------------------------------------------------------
@app.route('/api/convert_pdf', methods=['POST'])
def handle_pdf_to_excel():
    if 'file' not in request.files and 'sample_path' not in request.form:
        return jsonify({'error': 'No PDF file provided'}), 400

    mode = request.form.get('mode', 'auto')
    consolidate = request.form.get('consolidate', 'true').lower() == 'true'
    file_id = str(uuid.uuid4())[:8]

    if 'file' in request.files:
        file = request.files['file']
        if not file.filename:
            return jsonify({'error': 'No file selected'}), 400
        if not file.filename.lower().endswith('.pdf'):
            return jsonify({'error': f'"{file.filename}" is not a PDF file. Please upload a PDF document (.pdf). To process spreadsheets (.xlsx, .csv), please use the Spreadsheets tools in the sidebar.'}), 400
        safe_name = secure_filename(file.filename) or f"document_{file_id}.pdf"
        base_name, _ = os.path.splitext(safe_name)
        upload_path = os.path.join(UPLOAD_FOLDER, f"{file_id}_{safe_name}")
        file.save(upload_path)
    else:
        sample_path = request.form.get('sample_path')
        if not os.path.exists(sample_path):
            return jsonify({'error': 'Sample file not found'}), 404
        safe_name = os.path.basename(sample_path)
        base_name, _ = os.path.splitext(safe_name)
        upload_path = sample_path

    excel_filename = f"{base_name}_{file_id}.xlsx"
    output_excel_path = os.path.join(OUTPUT_FOLDER, excel_filename)

    try:
        result = pdf_converter.convert(
            pdf_path=upload_path,
            output_path=output_excel_path,
            mode=mode,
            consolidate=consolidate
        )

        DOWNLOAD_STORE[file_id] = {
            'path': output_excel_path,
            'filename': f"{base_name}.xlsx"
        }

        return jsonify({
            'success': True,
            'file_id': file_id,
            'filename': safe_name,
            'total_pages': result['total_pages'],
            'tables_count': result.get('tables_count', 0),
            'images_count': result.get('images_count', 0),
            'text_blocks_count': result.get('text_blocks_count', 0),
            'sheets': result['sheets'],
            'preview': result['preview'],
            'logs': result['logs'],
            'download_url': f"/api/download/{file_id}"
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# -------------------------------------------------------------
# 2. GST TAX SUITE
# -------------------------------------------------------------
@app.route('/api/gst/reconcile', methods=['POST'])
def handle_gst_reconcile():
    if 'pr_file' not in request.files or 'gstr2_file' not in request.files:
        return jsonify({'error': 'Both Purchase Register (PR) and GSTR-2A/2B files are required.'}), 400

    pr_f = request.files['pr_file']
    g2_f = request.files['gstr2_file']
    tol = float(request.form.get('tolerance', 1.0))
    file_id = str(uuid.uuid4())[:8]

    pr_path = os.path.join(UPLOAD_FOLDER, f"pr_{file_id}_{secure_filename(pr_f.filename)}")
    g2_path = os.path.join(UPLOAD_FOLDER, f"g2_{file_id}_{secure_filename(g2_f.filename)}")
    pr_f.save(pr_path)
    g2_f.save(g2_path)

    res = reconcile_pr_vs_2a(pr_path, g2_path, tol_limit=tol, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/gst/json_to_excel', methods=['POST'])
def handle_gst_json():
    if 'file' not in request.files:
        return jsonify({'error': 'GSTR JSON file is required.'}), 400
    f = request.files['file']
    gst_type = request.form.get('type', 'gstr1').lower()
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)

    if gst_type == 'gstr2b':
        res = gstr2b_to_excel(p, output_dir=OUTPUT_FOLDER)
    else:
        res = gstr1_to_excel(p, output_dir=OUTPUT_FOLDER)

    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/gst/consolidate_2a', methods=['POST'])
def handle_consolidate_2a():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'Please upload at least 2 GSTR-2A files.'}), 400
    paths, file_id = save_uploaded_files(files)
    res = gstr2a_merge(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/gst/consolidate_2b', methods=['POST'])
def handle_consolidate_2b():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'Please upload at least 2 GSTR-2B files.'}), 400
    paths, file_id = save_uploaded_files(files)
    res = gstr2b_merge(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


# -------------------------------------------------------------
# 3. SPREADSHEET & CSV TOOLS
# -------------------------------------------------------------
@app.route('/api/spreadsheets/combine_csv', methods=['POST'])
def handle_combine_csv():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No CSV files uploaded'}), 400
    paths, file_id = save_uploaded_files(files)
    res = combine_csv_files(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/combine_excel', methods=['POST'])
def handle_combine_excel():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No Excel files uploaded'}), 400
    sheet = request.form.get('sheet', 0)
    try:
        sheet = int(sheet)
    except Exception:
        pass
    paths, file_id = save_uploaded_files(files)
    res = combine_excel_workbooks(paths, sheet=sheet, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/combine_sheets', methods=['POST'])
def handle_combine_sheets():
    if 'file' not in request.files:
        return jsonify({'error': 'No Excel file provided'}), 400
    f = request.files['file']
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = combine_sheets_in_workbook(p, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/split_column', methods=['POST'])
def handle_split_column():
    if 'file' not in request.files or not request.form.get('column'):
        return jsonify({'error': 'Excel file and column name are required.'}), 400
    f = request.files['file']
    col = request.form.get('column')
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = split_excel_by_column(p, column_name=col, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/split_rows', methods=['POST'])
def handle_split_rows():
    if 'file' not in request.files:
        return jsonify({'error': 'Excel file is required.'}), 400
    f = request.files['file']
    chunk = int(request.form.get('chunk_size', 1000))
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = split_excel_by_rows(p, chunk_size=chunk, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/csv_to_xlsx', methods=['POST'])
def handle_csv_to_xlsx():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No CSV files uploaded'}), 400
    paths, file_id = save_uploaded_files(files)
    res = csv_to_xlsx(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        if len(res['files']) == 1:
            DOWNLOAD_STORE[file_id] = {'path': res['files'][0], 'filename': os.path.basename(res['files'][0])}
            res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/xlsx_to_csv', methods=['POST'])
def handle_xlsx_to_csv():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No XLSX files uploaded'}), 400
    paths, file_id = save_uploaded_files(files)
    res = xlsx_to_csv(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        if len(res['files']) == 1:
            DOWNLOAD_STORE[file_id] = {'path': res['files'][0], 'filename': os.path.basename(res['files'][0])}
            res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/convert_xls', methods=['POST'])
def handle_convert_xls():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No XLS files uploaded'}), 400
    paths, file_id = save_uploaded_files(files)
    res = convert_xls_to_xlsx(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        if len(res['files']) == 1:
            DOWNLOAD_STORE[file_id] = {'path': res['files'][0], 'filename': os.path.basename(res['files'][0])}
            res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/mail_merge', methods=['POST'])
def handle_mail_merge():
    if 'excel_file' not in request.files or 'docx_file' not in request.files:
        return jsonify({'error': 'Both Excel file and Word template are required.'}), 400
    ef = request.files['excel_file']
    df = request.files['docx_file']
    file_id = str(uuid.uuid4())[:8]
    ep = os.path.join(UPLOAD_FOLDER, f"xl_{file_id}_{secure_filename(ef.filename)}")
    dp = os.path.join(UPLOAD_FOLDER, f"doc_{file_id}_{secure_filename(df.filename)}")
    ef.save(ep)
    df.save(dp)
    res = mail_merge_docx(ep, dp, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/spreadsheets/combine_text', methods=['POST'])
def handle_combine_text():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No text files uploaded'}), 400
    paths, file_id = save_uploaded_files(files)
    res = combine_text_to_excel(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


# -------------------------------------------------------------
# 4. PDF POWER TOOLS
# -------------------------------------------------------------
@app.route('/api/pdf/split', methods=['POST'])
def handle_pdf_split():
    if 'file' not in request.files:
        return jsonify({'error': 'PDF file is required.'}), 400
    f = request.files['file']
    split_type = request.form.get('split_type', 'page_wise')
    split_set = int(request.form.get('split_set', 1))
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = split_pdf(p, split_type=split_type, split_set=split_set, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/pdf/split_range', methods=['POST'])
def handle_pdf_split_range():
    if 'file' not in request.files or not request.form.get('ranges'):
        return jsonify({'error': 'PDF file and ranges (e.g. 1-3, 5, 8-10) are required.'}), 400
    f = request.files['file']
    ranges = request.form.get('ranges')
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = split_pdf_custom_range(p, ranges_input=ranges, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/pdf/combine', methods=['POST'])
def handle_pdf_combine():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No PDF files uploaded'}), 400
    duplex = request.form.get('duplex', 'false').lower() == 'true'
    paths, file_id = save_uploaded_files(files)
    res = combine_pdfs(paths, odd_even_duplex=duplex, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/pdf/encrypt', methods=['POST'])
def handle_pdf_encrypt():
    if 'file' not in request.files or not request.form.get('password'):
        return jsonify({'error': 'PDF file and password are required.'}), 400
    f = request.files['file']
    pw = request.form.get('password')
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = encrypt_pdf(p, password=pw, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/pdf/decrypt', methods=['POST'])
def handle_pdf_decrypt():
    if 'file' not in request.files or not request.form.get('password'):
        return jsonify({'error': 'PDF file and password are required.'}), 400
    f = request.files['file']
    pw = request.form.get('password')
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = decrypt_pdf(p, password=pw, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/pdf/rotate', methods=['POST'])
def handle_pdf_rotate():
    if 'file' not in request.files:
        return jsonify({'error': 'PDF file is required.'}), 400
    f = request.files['file']
    rot = int(request.form.get('rotation', 90))
    file_id = str(uuid.uuid4())[:8]
    p = os.path.join(UPLOAD_FOLDER, f"{file_id}_{secure_filename(f.filename)}")
    f.save(p)
    res = rotate_pdf(p, rotation=rot, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


# -------------------------------------------------------------
# 5. FILE EXPLORER & DISK AUTOMATION
# -------------------------------------------------------------
@app.route('/api/explorer/walk', methods=['POST'])
def handle_explorer_walk():
    folder = request.form.get('folder')
    if not folder or not os.path.exists(folder):
        return jsonify({'error': 'Valid folder path is required.'}), 400
    res = walk_folder(folder, out_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        file_id = str(uuid.uuid4())[:8]
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


@app.route('/api/explorer/bulk_folders', methods=['POST'])
def handle_bulk_folders():
    root = request.form.get('root_folder')
    names = request.form.get('names')
    if not root or not names:
        return jsonify({'error': 'Root folder and folder names list are required.'}), 400
    res = create_folders_bulk(root, names)
    return jsonify(res)


@app.route('/api/explorer/bulk_rename', methods=['POST'])
def handle_bulk_rename():
    folder = request.form.get('folder')
    prefix = request.form.get('prefix', '')
    suffix = request.form.get('suffix', '')
    find_t = request.form.get('find_text', '')
    replace_t = request.form.get('replace_text', '')
    start_num = int(request.form.get('start_number', 0))
    res = rename_files_bulk(folder, prefix=prefix, suffix=suffix, find_text=find_t, replace_text=replace_t, start_number=start_num)
    return jsonify(res)


@app.route('/api/explorer/auto_sort', methods=['POST'])
def handle_auto_sort():
    source = request.form.get('source_folder')
    action = request.form.get('action', 'move')
    if not source:
        return jsonify({'error': 'Source folder is required.'}), 400
    res = auto_sort_files(source, action=action)
    return jsonify(res)


@app.route('/api/explorer/find_duplicates', methods=['POST'])
def handle_find_duplicates():
    folder = request.form.get('folder')
    if not folder or not os.path.exists(folder):
        return jsonify({'error': 'Valid folder path is required.'}), 400
    res = find_duplicates(folder, out_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        file_id = str(uuid.uuid4())[:8]
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


# -------------------------------------------------------------
# 6. WORD DOCUMENTS
# -------------------------------------------------------------
@app.route('/api/documents/merge_docx', methods=['POST'])
def handle_merge_docx():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No DOCX files uploaded'}), 400
    paths, file_id = save_uploaded_files(files)
    res = merge_docx_files(paths, output_dir=OUTPUT_FOLDER)
    if res['status'] == 'Success':
        DOWNLOAD_STORE[file_id] = {'path': res['output'], 'filename': os.path.basename(res['output'])}
        res['download_url'] = f"/api/download/{file_id}"
        return jsonify(res)
    return jsonify({'error': res['message']}), 400


# -------------------------------------------------------------
# DOWNLOAD & EXPORT ENDPOINTS
# -------------------------------------------------------------
@app.route('/api/download/<file_id>', methods=['GET'])
def download_artifact(file_id):
    info = DOWNLOAD_STORE.get(file_id)
    if info and os.path.exists(info['path']):
        return send_file(info['path'], as_attachment=True, download_name=info['filename'])
    # Search outputs directory
    for f in os.listdir(OUTPUT_FOLDER):
        if file_id in f:
            return send_file(os.path.join(OUTPUT_FOLDER, f), as_attachment=True, download_name=f)
    return jsonify({'error': 'Requested file not found or expired'}), 404


@app.route('/api/save_file/<file_id>', methods=['POST', 'GET'])
def save_file_to_downloads(file_id):
    """
    Saves the generated file directly to the user's system Downloads folder,
    and reveals it in Windows Explorer.
    """
    info = DOWNLOAD_STORE.get(file_id)
    if not info or not os.path.exists(info['path']):
        for f in os.listdir(OUTPUT_FOLDER):
            if file_id in f:
                info = {'path': os.path.join(OUTPUT_FOLDER, f), 'filename': f}
                break

    if not info or not os.path.exists(info['path']):
        return jsonify({'error': 'Requested file not found'}), 404

    src_path = info['path']
    filename = info['filename']

    # Locate user's Downloads directory safely on Windows
    downloads_dir = os.path.join(os.path.expanduser('~'), 'Downloads')
    os.makedirs(downloads_dir, exist_ok=True)
    dest_path = os.path.join(downloads_dir, filename)

    base, ext = os.path.splitext(filename)
    counter = 1
    while os.path.exists(dest_path):
        dest_path = os.path.join(downloads_dir, f"{base} ({counter}){ext}")
        counter += 1

    shutil.copy2(src_path, dest_path)

    # Reveal in Explorer if requested
    reveal = True
    if request.is_json and request.json and 'reveal' in request.json:
        reveal = request.json['reveal']

    if reveal:
        try:
            subprocess.Popen(f'explorer.exe /select,"{os.path.abspath(dest_path)}"')
        except Exception:
            pass

    return jsonify({
        'success': True,
        'message': f"Saved to Downloads: {os.path.basename(dest_path)}",
        'filename': os.path.basename(dest_path),
        'saved_path': dest_path
    })


@app.route('/api/open_file/<file_id>', methods=['POST', 'GET'])
def open_file_locally(file_id):
    """Opens the generated file directly in Microsoft Excel / OS handler."""
    info = DOWNLOAD_STORE.get(file_id)
    if not info or not os.path.exists(info['path']):
        for f in os.listdir(OUTPUT_FOLDER):
            if file_id in f:
                info = {'path': os.path.join(OUTPUT_FOLDER, f), 'filename': f}
                break

    if not info or not os.path.exists(info['path']):
        return jsonify({'error': 'Requested file not found'}), 404

    try:
        os.startfile(os.path.abspath(info['path']))
        return jsonify({'success': True, 'message': 'File opened in application.'})
    except Exception as e:
        return jsonify({'error': f"Failed to open file: {e}"}), 500


if __name__ == '__main__':
    app.run(host='127.0.0.1', port=5000, debug=True)
