"""
Consolidator for Monthly GSTR-2B Excel Workbooks.
Created for Antigravity Unified Toolkit by Om Patel.
"""

import os
import glob
import pandas as pd
import numpy as np
import datetime
from .constants import (
    R2B_B2B_COL_MAPPING, R2B_B2BA_COL_MAPPING,
    R2B_CDNR_COL_MAPPING, R2B_CDNRA_COL_MAPPING,
    R2B_ISD_COL_MAPPING, R2B_IMPG_COL_MAPPING
)


def read_excel_sheet(excel_file, sheet_index, skip_rows):
    try:
        df = pd.read_excel(excel_file, sheet_name=sheet_index, skiprows=skip_rows)
        df.dropna(how='all', inplace=True)
        df['File_name'] = os.path.basename(excel_file)
        return df
    except Exception:
        return pd.DataFrame()


def get_pan_number(x):
    if isinstance(x, str) and len(x) >= 12:
        return x[2:12]
    return ''


def clean_add_cols_df(df2, tran_type='B2B'):
    if df2.empty:
        return df2
    df3 = df2.copy()
    if 'Final_Invoice_CNDN_No' in df3.columns:
        filt = df3['Final_Invoice_CNDN_No'].astype(str).str.contains('Total', na=False)
        df3 = df3.loc[~filt]
    
    if 'Final_Invoice_CNDN_Date' in df3.columns:
        df3['Inv_CN_DN_Date_Text'] = df3['Final_Invoice_CNDN_Date'].astype(str).str.replace('-', '.')
    else:
        df3['Inv_CN_DN_Date_Text'] = ''

    for col in ['IGST_Amount', 'CGST_Amount', 'SGST_Amount']:
        if col not in df3.columns:
            df3[col] = 0.0
        else:
            df3[col] = pd.to_numeric(df3[col], errors='coerce').fillna(0.0)

    df3['Total_Tax'] = df3['IGST_Amount'] + df3['CGST_Amount'] + df3['SGST_Amount']

    gstin = df3.get('GSTIN_of_Supplier', '').astype(str)
    inv_no = df3.get('Final_Invoice_CNDN_No', '').astype(str)
    inv_dt = df3.get('Inv_CN_DN_Date_Text', '').astype(str)
    df3['Unique_ID'] = gstin + '/' + inv_no + '/' + inv_dt
    df3['PAN_Number'] = gstin.apply(get_pan_number)
    df3['GSTR2B_Table'] = tran_type
    df3.replace(np.nan, '', inplace=True)
    return df3


def gstr2b_merge(file_list, output_dir=None):
    """
    Combines multiple monthly GSTR-2B Excel files into a single master workbook.
    """
    if not file_list:
        return {'status': 'Failure', 'message': 'No files selected for processing.'}

    for filepath in file_list:
        if not filepath.lower().endswith(('.xlsx', '.xls')):
            return {'status': 'Failure', 'message': f"Non-excel file encountered: {os.path.basename(filepath)}"}

    try:
        b2b_list = [read_excel_sheet(f, 1, [0, 1, 2, 3, 4]) for f in file_list]
        b2ba_list = [read_excel_sheet(f, 2, [0, 1, 2, 3, 4, 5]) for f in file_list]
        cdnr_list = [read_excel_sheet(f, 3, [0, 1, 2, 3, 4]) for f in file_list]
        cdnra_list = [read_excel_sheet(f, 4, [0, 1, 2, 3, 4, 5]) for f in file_list]

        df_b2b = pd.concat([df for df in b2b_list if not df.empty], ignore_index=True) if b2b_list else pd.DataFrame()
        df_b2ba = pd.concat([df for df in b2ba_list if not df.empty], ignore_index=True) if b2ba_list else pd.DataFrame()
        df_cdnr = pd.concat([df for df in cdnr_list if not df.empty], ignore_index=True) if cdnr_list else pd.DataFrame()
        df_cdnra = pd.concat([df for df in cdnra_list if not df.empty], ignore_index=True) if cdnra_list else pd.DataFrame()

        if not df_b2b.empty:
            df_b2b.rename(columns=R2B_B2B_COL_MAPPING, inplace=True)
            df_b2b = clean_add_cols_df(df_b2b, tran_type='B2B')
        if not df_b2ba.empty:
            df_b2ba.rename(columns=R2B_B2BA_COL_MAPPING, inplace=True)
            df_b2ba = clean_add_cols_df(df_b2ba, tran_type='B2BA')
        if not df_cdnr.empty:
            df_cdnr.rename(columns=R2B_CDNR_COL_MAPPING, inplace=True)
            df_cdnr = clean_add_cols_df(df_cdnr, tran_type='CDNR')
        if not df_cdnra.empty:
            df_cdnra.rename(columns=R2B_CDNRA_COL_MAPPING, inplace=True)
            df_cdnra = clean_add_cols_df(df_cdnra, tran_type='CDNRA')

        master_df = pd.concat([df for df in [df_b2b, df_b2ba, df_cdnr, df_cdnra] if not df.empty], ignore_index=True)

        dest_folder = output_dir or os.path.dirname(file_list[0])
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        out_filename = os.path.join(dest_folder, f"GSTR2B_Consolidated_{timestamp}.xlsx")

        with pd.ExcelWriter(out_filename, engine='openpyxl') as writer:
            if not master_df.empty:
                master_df.to_excel(writer, sheet_name='Consolidated_Master', index=False)
            if not df_b2b.empty:
                df_b2b.to_excel(writer, sheet_name='B2B', index=False)
            if not df_b2ba.empty:
                df_b2ba.to_excel(writer, sheet_name='B2BA', index=False)
            if not df_cdnr.empty:
                df_cdnr.to_excel(writer, sheet_name='CDNR', index=False)
            if not df_cdnra.empty:
                df_cdnra.to_excel(writer, sheet_name='CDNRA', index=False)

        return {
            'status': 'Success',
            'message': f"Consolidated {len(file_list)} GSTR-2B files ({len(master_df)} total records).",
            'output': out_filename,
            'total_records': len(master_df),
            'b2b_records': len(df_b2b),
            'cdnr_records': len(df_cdnr)
        }

    except Exception as e:
        return {'status': 'Failure', 'message': f"Error combining GSTR-2B files: {str(e)}"}
