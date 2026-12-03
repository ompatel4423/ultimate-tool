"""
Spreadsheet & Excel/CSV Power Suite.
Created for Antigravity Unified Toolkit by Om Patel.
"""

import os
import csv
import datetime
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def detect_csv_encoding(file_path):
    encodings = ['utf-8', 'utf-8-sig', 'cp1252', 'latin1', 'iso-8859-1']
    for enc in encodings:
        try:
            with open(file_path, 'r', encoding=enc) as f:
                f.read(4096)
            return enc
        except Exception:
            continue
    return 'utf-8'


def detect_csv_delimiter(file_path, encoding='utf-8'):
    try:
        with open(file_path, 'r', encoding=encoding) as f:
            sample = f.read(4096)
            sniffer = csv.Sniffer()
            dialect = sniffer.sniff(sample)
            return dialect.delimiter
    except Exception:
        return ','


def combine_csv_files(file_paths, output_dir=None):
    """
    Combines multiple CSV files into a single consolidated CSV file.
    Encoding-safe with delimiter detection.
    """
    if not file_paths:
        return {'status': 'Failure', 'message': 'No CSV files provided.'}

    try:
        dest_dir = output_dir or os.path.dirname(file_paths[0])
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        output_file = os.path.join(dest_dir, f"Consolidated_CSV_{timestamp}.csv")

        dfs = []
        for fp in file_paths:
            enc = detect_csv_encoding(fp)
            sep = detect_csv_delimiter(fp, enc)
            df = pd.read_csv(fp, encoding=enc, sep=sep, low_memory=False)
            df['Source_File'] = os.path.basename(fp)
            dfs.append(df)

        combined_df = pd.concat(dfs, ignore_index=True, sort=False)
        combined_df.to_csv(output_file, index=False, encoding='utf-8-sig')

        return {
            'status': 'Success',
            'message': f"Combined {len(file_paths)} CSV files ({len(combined_df)} total rows).",
            'output': output_file,
            'total_rows': len(combined_df),
            'files_count': len(file_paths)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error combining CSV files: {str(e)}"}


def combine_excel_workbooks(file_list, sheet=0, output_dir=None):
    """
    Combines the specified sheet from multiple Excel workbooks into a single master sheet.
    """
    if not file_list:
        return {'status': 'Failure', 'message': 'No Excel files provided.'}

    try:
        dest_dir = output_dir or os.path.dirname(file_list[0])
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        output_file = os.path.join(dest_dir, f"Consolidated_Workbooks_{timestamp}.xlsx")

        dfs = []
        for f in file_list:
            try:
                df = pd.read_excel(f, sheet_name=sheet)
                df['Source_Workbook'] = os.path.basename(f)
                dfs.append(df)
            except Exception as read_err:
                continue

        if not dfs:
            return {'status': 'Failure', 'message': 'Could not read any valid data from the provided workbooks.'}

        master_df = pd.concat(dfs, ignore_index=True, sort=False)

        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            master_df.to_excel(writer, sheet_name='Consolidated_Master', index=False)

        return {
            'status': 'Success',
            'message': f"Combined {len(dfs)} workbooks ({len(master_df)} rows).",
            'output': output_file,
            'total_rows': len(master_df),
            'files_count': len(dfs)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error combining workbooks: {str(e)}"}


def combine_sheets_in_workbook(filepath, output_dir=None):
    """
    Combines all sheets within a single Excel workbook into one master sheet.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        xl = pd.ExcelFile(filepath)
        sheet_names = xl.sheet_names
        if len(sheet_names) < 2:
            return {'status': 'Failure', 'message': 'Workbook must contain at least 2 sheets to combine.'}

        dfs = []
        for s in sheet_names:
            df = pd.read_excel(filepath, sheet_name=s)
            df['Source_Sheet'] = s
            dfs.append(df)

        combined_df = pd.concat(dfs, ignore_index=True, sort=False)

        dest_dir = output_dir or os.path.dirname(filepath)
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        base = os.path.splitext(os.path.basename(filepath))[0]
        output_file = os.path.join(dest_dir, f"{base}_AllSheets_Combined_{timestamp}.xlsx")

        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            combined_df.to_excel(writer, sheet_name='All_Sheets_Combined', index=False)

        return {
            'status': 'Success',
            'message': f"Combined {len(sheet_names)} sheets ({len(combined_df)} rows).",
            'output': output_file,
            'total_rows': len(combined_df),
            'sheets_count': len(sheet_names)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error combining sheets: {str(e)}"}


def split_excel_by_column(filepath, column_name, sheet=0, output_dir=None):
    """
    Splits an Excel dataset into multiple files based on unique values of a specified column.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        df = pd.read_excel(filepath, sheet_name=sheet)
        col_clean = column_name.strip()
        matched_col = next((c for c in df.columns if str(c).strip().lower() == col_clean.lower()), None)
        if not matched_col:
            return {'status': 'Failure', 'message': f"Column '{column_name}' not found. Available columns: {list(df.columns)}"}

        dest_dir = output_dir or os.path.join(os.path.dirname(filepath), f"Split_By_{col_clean}")
        os.makedirs(dest_dir, exist_ok=True)

        unique_vals = df[matched_col].dropna().unique()
        generated_files = []

        for val in unique_vals:
            safe_val = str(val).strip().replace('/', '_').replace('\\', '_').replace(':', '_')
            sub_df = df[df[matched_col] == val]
            out_path = os.path.join(dest_dir, f"{safe_val}.xlsx")
            with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
                sub_df.to_excel(writer, sheet_name=str(safe_val)[:31], index=False)
            generated_files.append(out_path)

        return {
            'status': 'Success',
            'message': f"Split into {len(generated_files)} workbooks by '{column_name}'.",
            'output': dest_dir,
            'files_count': len(generated_files),
            'generated_files': generated_files
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error splitting excel by column: {str(e)}"}


def split_excel_by_rows(filepath, chunk_size=1000, sheet=0, output_dir=None):
    """
    Splits an Excel dataset into chunks of N rows.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        df = pd.read_excel(filepath, sheet_name=sheet)
        total_rows = len(df)
        chunk_size = max(1, int(chunk_size))
        total_chunks = (total_rows + chunk_size - 1) // chunk_size

        dest_dir = output_dir or os.path.join(os.path.dirname(filepath), "Split_By_Rows")
        os.makedirs(dest_dir, exist_ok=True)
        base = os.path.splitext(os.path.basename(filepath))[0]

        generated_files = []
        for i in range(total_chunks):
            start_idx = i * chunk_size
            end_idx = min(start_idx + chunk_size, total_rows)
            sub_df = df.iloc[start_idx:end_idx]
            out_path = os.path.join(dest_dir, f"{base}_Part_{i+1}_Rows_{start_idx+1}-{end_idx}.xlsx")
            with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
                sub_df.to_excel(writer, sheet_name='Data_Chunk', index=False)
            generated_files.append(out_path)

        return {
            'status': 'Success',
            'message': f"Split {total_rows} rows into {len(generated_files)} workbooks (chunks of {chunk_size}).",
            'output': dest_dir,
            'files_count': len(generated_files),
            'generated_files': generated_files
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error splitting excel by rows: {str(e)}"}


def csv_to_xlsx(file_paths, output_dir=None):
    """
    Converts one or more CSV files to XLSX format.
    """
    if not file_paths:
        return {'status': 'Failure', 'message': 'No CSV files provided.'}

    generated = []
    for fp in file_paths:
        try:
            enc = detect_csv_encoding(fp)
            sep = detect_csv_delimiter(fp, enc)
            df = pd.read_csv(fp, encoding=enc, sep=sep, low_memory=False)
            dest = output_dir or os.path.dirname(fp)
            base = os.path.splitext(os.path.basename(fp))[0]
            out_file = os.path.join(dest, f"{base}.xlsx")
            with pd.ExcelWriter(out_file, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Data', index=False)
            generated.append(out_file)
        except Exception:
            continue

    return {
        'status': 'Success' if generated else 'Failure',
        'message': f"Converted {len(generated)}/{len(file_paths)} CSV files to XLSX.",
        'output': generated[0] if len(generated) == 1 else (output_dir or os.path.dirname(file_paths[0])),
        'files': generated
    }


def xlsx_to_csv(file_paths, output_dir=None):
    """
    Converts XLSX files into CSV format.
    """
    if not file_paths:
        return {'status': 'Failure', 'message': 'No XLSX files provided.'}

    generated = []
    for fp in file_paths:
        try:
            xl = pd.ExcelFile(fp)
            dest = output_dir or os.path.dirname(fp)
            base = os.path.splitext(os.path.basename(fp))[0]
            for s in xl.sheet_names:
                df = pd.read_excel(fp, sheet_name=s)
                sheet_tag = f"_{s}" if len(xl.sheet_names) > 1 else ""
                out_file = os.path.join(dest, f"{base}{sheet_tag}.csv")
                df.to_csv(out_file, index=False, encoding='utf-8-sig')
                generated.append(out_file)
        except Exception:
            continue

    return {
        'status': 'Success' if generated else 'Failure',
        'message': f"Converted {len(file_paths)} Excel workbooks to {len(generated)} CSV file(s).",
        'output': generated[0] if len(generated) == 1 else (output_dir or os.path.dirname(file_paths[0])),
        'files': generated
    }


def convert_xls_to_xlsx(file_paths, output_dir=None):
    """
    Converts legacy Excel 97-2003 (.xls) files to modern .xlsx format.
    """
    if not file_paths:
        return {'status': 'Failure', 'message': 'No XLS files provided.'}

    generated = []
    for fp in file_paths:
        try:
            xl = pd.ExcelFile(fp)
            dest = output_dir or os.path.dirname(fp)
            base = os.path.splitext(os.path.basename(fp))[0]
            out_file = os.path.join(dest, f"{base}_converted.xlsx")
            with pd.ExcelWriter(out_file, engine='openpyxl') as writer:
                for s in xl.sheet_names:
                    df = pd.read_excel(fp, sheet_name=s)
                    df.to_excel(writer, sheet_name=s[:31], index=False)
            generated.append(out_file)
        except Exception:
            continue

    return {
        'status': 'Success' if generated else 'Failure',
        'message': f"Converted {len(generated)}/{len(file_paths)} legacy XLS files to XLSX.",
        'output': generated[0] if len(generated) == 1 else (output_dir or os.path.dirname(file_paths[0])),
        'files': generated
    }


def mail_merge_docx(excel_path, docx_template_path, output_dir=None):
    """
    Performs Mail Merge: replaces {{tag}} in a Word document template with values from Excel rows.
    """
    if not os.path.exists(excel_path):
        return {'status': 'Failure', 'message': f"Excel file not found: {excel_path}"}
    if not os.path.exists(docx_template_path):
        return {'status': 'Failure', 'message': f"Word template not found: {docx_template_path}"}

    try:
        import docx

        df = pd.read_excel(excel_path)
        dest_dir = output_dir or os.path.join(os.path.dirname(docx_template_path), "Mail_Merge_Output")
        os.makedirs(dest_dir, exist_ok=True)

        generated = []
        for idx, row in df.iterrows():
            doc = docx.Document(docx_template_path)
            row_dict = {str(k).strip(): str(v) if pd.notna(v) else "" for k, v in row.items()}

            # Replace in paragraphs
            for p in doc.paragraphs:
                for k, v in row_dict.items():
                    tag = f"{{{{{k}}}}}"
                    if tag in p.text:
                        p.text = p.text.replace(tag, v)

            # Replace in tables
            for table in doc.tables:
                for r in table.rows:
                    for cell in r.cells:
                        for p in cell.paragraphs:
                            for k, v in row_dict.items():
                                tag = f"{{{{{k}}}}}"
                                if tag in p.text:
                                    p.text = p.text.replace(tag, v)

            out_doc_path = os.path.join(dest_dir, f"Document_{idx+1}.docx")
            doc.save(out_doc_path)
            generated.append(out_doc_path)

        return {
            'status': 'Success',
            'message': f"Generated {len(generated)} personalized Word documents.",
            'output': dest_dir,
            'files_count': len(generated)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Mail merge error: {str(e)}"}


def combine_text_to_excel(file_paths, output_dir=None):
    """
    Combines text or log files into an Excel workbook.
    """
    if not file_paths:
        return {'status': 'Failure', 'message': 'No text files provided.'}

    try:
        rows = []
        for fp in file_paths:
            with open(fp, 'r', encoding='utf-8', errors='replace') as f:
                for line_no, line in enumerate(f, 1):
                    rows.append({
                        'File_Name': os.path.basename(fp),
                        'Line_Number': line_no,
                        'Content': line.rstrip('\r\n')
                    })

        df = pd.DataFrame(rows)
        dest_dir = output_dir or os.path.dirname(file_paths[0])
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        out_file = os.path.join(dest_dir, f"Consolidated_Text_{timestamp}.xlsx")

        with pd.ExcelWriter(out_file, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Text_Lines', index=False)

        return {
            'status': 'Success',
            'message': f"Combined {len(file_paths)} text files ({len(rows)} lines).",
            'output': out_file,
            'total_lines': len(rows)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error combining text files: {str(e)}"}
