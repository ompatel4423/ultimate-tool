"""
GSTR-1 and GSTR-2B JSON to Multi-Sheet Excel Converter.
Created for Antigravity Unified Toolkit by Om Patel.
"""

import os
import json
import datetime
import pandas as pd
from .constants import R1_JSON_COL_MAPPING, R2B_JSON_COL_MAPPING


def flatten_record(item, parent_key='', sep='_'):
    """Recursively flattens nested dicts and lists."""
    items = []
    if isinstance(item, dict):
        for k, v in item.items():
            new_key = f"{parent_key}{sep}{k}" if parent_key else k
            if isinstance(v, dict):
                items.extend(flatten_record(v, new_key, sep=sep).items())
            elif isinstance(v, list):
                if len(v) == 1 and isinstance(v[0], dict):
                    items.extend(flatten_record(v[0], new_key, sep=sep).items())
                else:
                    items.append((new_key, json.dumps(v) if v else ''))
            else:
                items.append((new_key, v))
    return dict(items)


def process_gstr_section(section_data, section_name):
    """Processes a list of records in a GSTR section into a DataFrame."""
    rows = []
    if not isinstance(section_data, list):
        return pd.DataFrame()

    for entry in section_data:
        if isinstance(entry, dict):
            # Many GST portal JSONs have supplier/recipient at top level, with 'inv' or 'cfs' or 'items' inside
            base_info = {k: v for k, v in entry.items() if not isinstance(v, list)}
            # Check for nested invoice list
            nested_list_key = None
            for k, v in entry.items():
                if isinstance(v, list) and v and isinstance(v[0], dict):
                    nested_list_key = k
                    break

            if nested_list_key:
                for sub in entry[nested_list_key]:
                    row = {**base_info}
                    # Check for sub-items like tax rates
                    sub_items_key = None
                    for sk, sv in sub.items():
                        if isinstance(sv, list) and sv and isinstance(sv[0], dict):
                            sub_items_key = sk
                            break
                    if sub_items_key:
                        sub_base = {k: v for k, v in sub.items() if k != sub_items_key}
                        for item in sub[sub_items_key]:
                            combined = {**row, **sub_base, **flatten_record(item)}
                            rows.append(combined)
                    else:
                        rows.append({**row, **flatten_record(sub)})
            else:
                rows.append(flatten_record(entry))

    df = pd.DataFrame(rows)
    return df


def gstr1_to_excel(filepath, output_dir=None):
    """
    Converts a GSTR-1 JSON file into a multi-sheet Excel workbook.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            data = json.load(f)

        dest_dir = output_dir or os.path.dirname(filepath)
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        base_name = os.path.splitext(os.path.basename(filepath))[0]
        output_file = os.path.join(dest_dir, f"{base_name}_GSTR1_{timestamp}.xlsx")

        sheets = {}
        section_names = [
            'b2b', 'b2ba', 'b2cl', 'b2cla', 'b2cs', 'b2csa',
            'cdnr', 'cdnra', 'cdnur', 'cdnura', 'exp', 'expa',
            'at', 'ata', 'atadj', 'atadja', 'exemp', 'hsn', 'doc_issue'
        ]

        total_records = 0
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            for sec in section_names:
                if sec in data and data[sec]:
                    df = process_gstr_section(data[sec], sec)
                    if not df.empty:
                        df.rename(columns=R1_JSON_COL_MAPPING, inplace=True)
                        sheet_name = sec.upper()[:31]
                        df.to_excel(writer, sheet_name=sheet_name, index=False)
                        sheets[sheet_name] = len(df)
                        total_records += len(df)

            if not sheets:
                # Flat fallback
                df_flat = pd.json_normalize(data)
                df_flat.to_excel(writer, sheet_name='GSTR1_Data', index=False)
                sheets['GSTR1_Data'] = len(df_flat)
                total_records = len(df_flat)

        return {
            'status': 'Success',
            'message': f"GSTR-1 JSON converted successfully ({total_records} records across {len(sheets)} sheets).",
            'output': output_file,
            'sheets': sheets,
            'total_records': total_records
        }

    except Exception as e:
        return {'status': 'Failure', 'message': f"Error converting GSTR-1 JSON: {str(e)}"}


def gstr2b_to_excel(filepath, output_dir=None):
    """
    Converts a GSTR-2B JSON file into a multi-sheet Excel workbook.
    """
    if not os.path.exists(filepath):
        return {'status': 'Failure', 'message': f"File not found: {filepath}"}

    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            raw = json.load(f)

        data = raw.get('data', raw)
        dest_dir = output_dir or os.path.dirname(filepath)
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        base_name = os.path.splitext(os.path.basename(filepath))[0]
        output_file = os.path.join(dest_dir, f"{base_name}_GSTR2B_{timestamp}.xlsx")

        sheets = {}
        section_names = ['b2b', 'b2ba', 'cdnr', 'cdnra', 'isd', 'impg', 'impgsez']

        # Extract docdata if present (standard GSTR-2B format)
        doc_data = data.get('docdata', data)

        total_records = 0
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            for sec in section_names:
                sec_content = doc_data.get(sec, [])
                if sec_content:
                    df = process_gstr_section(sec_content, sec)
                    if not df.empty:
                        df.rename(columns=R2B_JSON_COL_MAPPING, inplace=True)
                        sheet_name = sec.upper()[:31]
                        df.to_excel(writer, sheet_name=sheet_name, index=False)
                        sheets[sheet_name] = len(df)
                        total_records += len(df)

            if not sheets:
                df_flat = pd.json_normalize(data)
                df_flat.to_excel(writer, sheet_name='GSTR2B_Data', index=False)
                sheets['GSTR2B_Data'] = len(df_flat)
                total_records = len(df_flat)

        return {
            'status': 'Success',
            'message': f"GSTR-2B JSON converted successfully ({total_records} records across {len(sheets)} sheets).",
            'output': output_file,
            'sheets': sheets,
            'total_records': total_records
        }

    except Exception as e:
        return {'status': 'Failure', 'message': f"Error converting GSTR-2B JSON: {str(e)}"}
