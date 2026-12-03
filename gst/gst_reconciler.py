"""
Automated 5-Stage GST Purchase Register vs GSTR-2A/2B Reconciliation Engine.
Created for Antigravity Unified Toolkit by Om Patel.
"""

import os
import re
import datetime
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from .constants import (
    PR_VENDOR_GSTREG_NO, PR_VENDOR_NAME, PR_INVOICE_NUMBER,
    PR_INVOICE_DATE_TEXT, PR_TOTAL_TAX, PR_IGST, PR_SGST, PR_CGST,
    R2_VENDOR_GSTREG_NO, R2_VENDOR_NAME, R2_INVOICE_NUMBER,
    R2_INVOICE_DATE_TEXT, R2_TOTAL_TAX, R2_IGST, R2_SGST, R2_CGST
)


def normalize_inv_number(val):
    """Strips special chars, spaces, and leading zeros for fuzzy matching."""
    if not val or pd.isna(val):
        return ""
    s = str(val).strip().lower()
    s = re.sub(r'[^a-z0-9]', '', s)
    return s.lstrip('0') or '0'


def clean_gstin(val):
    if not val or pd.isna(val):
        return ""
    return str(val).strip().upper()


def extract_pan(gstin):
    s = clean_gstin(gstin)
    if len(s) >= 12:
        return s[2:12]
    return ""


def reconcile_pr_vs_2a(pr_file, gstr2_file, tol_limit=1.0, pr_sheet=0, gstr2_sheet=0, output_dir=None):
    """
    Executes 5-stage automated GST Purchase Register vs GSTR-2A/2B reconciliation.
    """
    if not os.path.exists(pr_file):
        return {'status': 'Failure', 'message': f"Purchase Register file not found: {pr_file}"}
    if not os.path.exists(gstr2_file):
        return {'status': 'Failure', 'message': f"GSTR-2A/2B file not found: {gstr2_file}"}

    try:
        # 1. Load PR (Purchase Register)
        pr_df = pd.read_excel(pr_file, sheet_name=pr_sheet)
        pr_df.columns = [str(c).strip() for c in pr_df.columns]

        # 2. Load GSTR-2A / 2B
        gstr2_df = pd.read_excel(gstr2_file, sheet_name=gstr2_sheet)
        gstr2_df.columns = [str(c).strip() for c in gstr2_df.columns]

        # Standardize column mappings if needed
        # Identify GSTIN, Invoice No, Date, Tax in PR
        pr_gstin_col = next((c for c in pr_df.columns if any(k in c.lower() for k in ['gstin', 'gst_reg', 'supplier_gst'])), pr_df.columns[0])
        pr_inv_col = next((c for c in pr_df.columns if any(k in c.lower() for k in ['inv', 'bill', 'doc_num'])), pr_df.columns[1] if len(pr_df.columns) > 1 else pr_df.columns[0])
        pr_date_col = next((c for c in pr_df.columns if 'date' in c.lower()), pr_df.columns[2] if len(pr_df.columns) > 2 else pr_df.columns[0])
        pr_tax_col = next((c for c in pr_df.columns if any(k in c.lower() for k in ['total_tax', 'tax_amount', 'tax', 'igst+cgst'])), None)

        # Identify GSTIN, Invoice No, Date, Tax in 2A
        g2_gstin_col = next((c for c in gstr2_df.columns if any(k in c.lower() for k in ['gstin', 'supplier_gst'])), gstr2_df.columns[0])
        g2_inv_col = next((c for c in gstr2_df.columns if any(k in c.lower() for k in ['inv', 'bill', 'doc_num', 'number'])), gstr2_df.columns[1] if len(gstr2_df.columns) > 1 else gstr2_df.columns[0])
        g2_date_col = next((c for c in gstr2_df.columns if 'date' in c.lower()), gstr2_df.columns[2] if len(gstr2_df.columns) > 2 else gstr2_df.columns[0])
        g2_tax_col = next((c for c in gstr2_df.columns if any(k in c.lower() for k in ['total_tax', 'tax_amount', 'tax'])), None)

        # Prepare normalized working copies
        p_df = pr_df.copy()
        g_df = gstr2_df.copy()

        p_df['norm_gstin'] = p_df[pr_gstin_col].apply(clean_gstin)
        p_df['norm_pan'] = p_df['norm_gstin'].apply(extract_pan)
        p_df['norm_inv'] = p_df[pr_inv_col].apply(normalize_inv_number)
        p_df['clean_inv_raw'] = p_df[pr_inv_col].astype(str).str.strip()
        p_df['date_str'] = p_df[pr_date_col].astype(str).str.strip().str[:10]

        if pr_tax_col:
            p_df['tax_val'] = pd.to_numeric(p_df[pr_tax_col], errors='coerce').fillna(0.0)
        else:
            tax_sub_cols = [c for c in p_df.columns if any(t in c.lower() for t in ['igst', 'cgst', 'sgst'])]
            if tax_sub_cols:
                p_df['tax_val'] = p_df[tax_sub_cols].apply(pd.to_numeric, errors='coerce').fillna(0.0).sum(axis=1)
            else:
                p_df['tax_val'] = 0.0

        g_df['norm_gstin'] = g_df[g2_gstin_col].apply(clean_gstin)
        g_df['norm_pan'] = g_df['norm_gstin'].apply(extract_pan)
        g_df['norm_inv'] = g_df[g2_inv_col].apply(normalize_inv_number)
        g_df['clean_inv_raw'] = g_df[g2_inv_col].astype(str).str.strip()
        g_df['date_str'] = g_df[g2_date_col].astype(str).str.strip().str[:10]

        if g2_tax_col:
            g_df['tax_val'] = pd.to_numeric(g_df[g2_tax_col], errors='coerce').fillna(0.0)
        else:
            tax_sub_cols = [c for c in g_df.columns if any(t in c.lower() for t in ['igst', 'cgst', 'sgst'])]
            if tax_sub_cols:
                g_df['tax_val'] = g_df[tax_sub_cols].apply(pd.to_numeric, errors='coerce').fillna(0.0).sum(axis=1)
            else:
                g_df['tax_val'] = 0.0

        p_df['reco_status'] = 'Unmatched'
        p_df['match_stage'] = ''
        p_df['matched_2a_index'] = -1
        p_df['tax_diff'] = 0.0

        g_df['reco_status'] = 'Unmatched'
        g_df['match_stage'] = ''
        g_df['matched_pr_index'] = -1
        g_df['tax_diff'] = 0.0

        matched_g_indices = set()

        # STAGE 1: Exact Match (GSTIN + Exact Invoice No + Date + Tax within tolerance)
        for p_idx, p_row in p_df.iterrows():
            if p_row['reco_status'] != 'Unmatched':
                continue
            candidates = g_df[
                (~g_df.index.isin(matched_g_indices)) &
                (g_df['norm_gstin'] == p_row['norm_gstin']) &
                (g_df['clean_inv_raw'].str.lower() == p_row['clean_inv_raw'].lower()) &
                (g_df['date_str'] == p_row['date_str'])
            ]
            for g_idx, g_row in candidates.iterrows():
                diff = abs(p_row['tax_val'] - g_row['tax_val'])
                if diff <= tol_limit:
                    p_df.at[p_idx, 'reco_status'] = 'Matched (Exact 3-Way)'
                    p_df.at[p_idx, 'match_stage'] = 'Stage 1'
                    p_df.at[p_idx, 'matched_2a_index'] = g_idx
                    p_df.at[p_idx, 'tax_diff'] = p_row['tax_val'] - g_row['tax_val']

                    g_df.at[g_idx, 'reco_status'] = 'Matched (Exact 3-Way)'
                    g_df.at[g_idx, 'match_stage'] = 'Stage 1'
                    g_df.at[g_idx, 'matched_pr_index'] = p_idx
                    g_df.at[g_idx, 'tax_diff'] = g_row['tax_val'] - p_row['tax_val']
                    matched_g_indices.add(g_idx)
                    break

        # STAGE 2: Exact Invoice No Match (GSTIN + Exact Invoice No + Tax within tolerance)
        for p_idx, p_row in p_df.iterrows():
            if p_df.at[p_idx, 'reco_status'] != 'Unmatched':
                continue
            candidates = g_df[
                (~g_df.index.isin(matched_g_indices)) &
                (g_df['norm_gstin'] == p_row['norm_gstin']) &
                (g_df['clean_inv_raw'].str.lower() == p_row['clean_inv_raw'].lower())
            ]
            for g_idx, g_row in candidates.iterrows():
                diff = abs(p_row['tax_val'] - g_row['tax_val'])
                if diff <= tol_limit:
                    p_df.at[p_idx, 'reco_status'] = 'Matched (Invoice No & Tax)'
                    p_df.at[p_idx, 'match_stage'] = 'Stage 2'
                    p_df.at[p_idx, 'matched_2a_index'] = g_idx
                    p_df.at[p_idx, 'tax_diff'] = p_row['tax_val'] - g_row['tax_val']

                    g_df.at[g_idx, 'reco_status'] = 'Matched (Invoice No & Tax)'
                    g_df.at[g_idx, 'match_stage'] = 'Stage 2'
                    g_df.at[g_idx, 'matched_pr_index'] = p_idx
                    g_df.at[g_idx, 'tax_diff'] = g_row['tax_val'] - p_row['tax_val']
                    matched_g_indices.add(g_idx)
                    break

        # STAGE 3: Normalized / Fuzzy Invoice Number Match (Stripping / - leading zeros)
        for p_idx, p_row in p_df.iterrows():
            if p_df.at[p_idx, 'reco_status'] != 'Unmatched':
                continue
            if not p_row['norm_inv']:
                continue
            candidates = g_df[
                (~g_df.index.isin(matched_g_indices)) &
                (g_df['norm_gstin'] == p_row['norm_gstin']) &
                (g_df['norm_inv'] == p_row['norm_inv'])
            ]
            for g_idx, g_row in candidates.iterrows():
                diff = abs(p_row['tax_val'] - g_row['tax_val'])
                if diff <= tol_limit:
                    p_df.at[p_idx, 'reco_status'] = 'Matched (Fuzzy Inv & Tax)'
                    p_df.at[p_idx, 'match_stage'] = 'Stage 3'
                    p_df.at[p_idx, 'matched_2a_index'] = g_idx
                    p_df.at[p_idx, 'tax_diff'] = p_row['tax_val'] - g_row['tax_val']

                    g_df.at[g_idx, 'reco_status'] = 'Matched (Fuzzy Inv & Tax)'
                    g_df.at[g_idx, 'match_stage'] = 'Stage 3'
                    g_df.at[g_idx, 'matched_pr_index'] = p_idx
                    g_df.at[g_idx, 'tax_diff'] = g_row['tax_val'] - p_row['tax_val']
                    matched_g_indices.add(g_idx)
                    break

        # STAGE 4: Probable Match (GSTIN + Tax Amount Match)
        for p_idx, p_row in p_df.iterrows():
            if p_df.at[p_idx, 'reco_status'] != 'Unmatched':
                continue
            candidates = g_df[
                (~g_df.index.isin(matched_g_indices)) &
                (g_df['norm_gstin'] == p_row['norm_gstin'])
            ]
            for g_idx, g_row in candidates.iterrows():
                diff = abs(p_row['tax_val'] - g_row['tax_val'])
                if diff <= tol_limit:
                    p_df.at[p_idx, 'reco_status'] = 'Probable Match (Tax Only)'
                    p_df.at[p_idx, 'match_stage'] = 'Stage 4'
                    p_df.at[p_idx, 'matched_2a_index'] = g_idx
                    p_df.at[p_idx, 'tax_diff'] = p_row['tax_val'] - g_row['tax_val']

                    g_df.at[g_idx, 'reco_status'] = 'Probable Match (Tax Only)'
                    g_df.at[g_idx, 'match_stage'] = 'Stage 4'
                    g_df.at[g_idx, 'matched_pr_index'] = p_idx
                    g_df.at[g_idx, 'tax_diff'] = g_row['tax_val'] - p_row['tax_val']
                    matched_g_indices.add(g_idx)
                    break

        # Build Output Workbook
        dest_folder = output_dir or os.path.dirname(pr_file)
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        out_excel = os.path.join(dest_folder, f"GST_PR_vs_2A_Reconciliation_{timestamp}.xlsx")

        total_pr_count = len(p_df)
        total_2a_count = len(g_df)
        matched_pr_count = len(p_df[p_df['reco_status'] != 'Unmatched'])
        unmatched_pr_count = len(p_df[p_df['reco_status'] == 'Unmatched'])
        unmatched_2a_count = len(g_df[g_df['reco_status'] == 'Unmatched'])

        total_pr_tax = p_df['tax_val'].sum()
        total_2a_tax = g_df['tax_val'].sum()
        matched_tax = p_df[p_df['reco_status'] != 'Unmatched']['tax_val'].sum()
        unmatched_pr_tax = p_df[p_df['reco_status'] == 'Unmatched']['tax_val'].sum()
        unmatched_2a_tax = g_df[g_df['reco_status'] == 'Unmatched']['tax_val'].sum()

        with pd.ExcelWriter(out_excel, engine='openpyxl') as writer:
            # Sheet 1: Executive Summary
            summary_data = [
                {'Metric': 'Purchase Register (PR) Total Invoices', 'Count': total_pr_count, 'Total Tax (₹)': round(total_pr_tax, 2)},
                {'Metric': 'GSTR-2A/2B Total Invoices Available', 'Count': total_2a_count, 'Total Tax (₹)': round(total_2a_tax, 2)},
                {'Metric': 'Successfully Reconciled (Matched)', 'Count': matched_pr_count, 'Total Tax (₹)': round(matched_tax, 2)},
                {'Metric': 'Unmatched in PR (Missing on Portal - ITC at Risk)', 'Count': unmatched_pr_count, 'Total Tax (₹)': round(unmatched_pr_tax, 2)},
                {'Metric': 'Unmatched in 2A (On Portal but missing in Books)', 'Count': unmatched_2a_count, 'Total Tax (₹)': round(unmatched_2a_tax, 2)},
                {'Metric': 'Reconciliation Tolerance Limit', 'Count': f"₹{tol_limit}", 'Total Tax (₹)': ''}
            ]
            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name='Summary', index=False)

            # Sheet 2: PR Status Master
            p_export = p_df.drop(columns=['norm_gstin', 'norm_pan', 'norm_inv', 'clean_inv_raw', 'date_str', 'matched_2a_index'], errors='ignore')
            p_export.to_excel(writer, sheet_name='Purchase_Register_Audit', index=False)

            # Sheet 3: GSTR 2A/2B Status Master
            g_export = g_df.drop(columns=['norm_gstin', 'norm_pan', 'norm_inv', 'clean_inv_raw', 'date_str', 'matched_pr_index'], errors='ignore')
            g_export.to_excel(writer, sheet_name='GSTR_2A_2B_Audit', index=False)

            # Sheet 4: Unmatched PR (Action list for vendor follow-up)
            unmatched_pr_df = p_export[p_export['reco_status'] == 'Unmatched']
            if not unmatched_pr_df.empty:
                unmatched_pr_df.to_excel(writer, sheet_name='Action_Vendor_FollowUp', index=False)

        # Apply corporate OpenPyXL formatting
        wb = openpyxl.load_workbook(out_excel)
        navy_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
        white_bold = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        regular_font = Font(name="Segoe UI", size=9)
        thin_border = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )

        for ws in wb.worksheets:
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=1, column=col)
                cell.fill = navy_header
                cell.font = white_bold
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

            for row in range(2, ws.max_row + 1):
                for col in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row, column=col)
                    cell.font = regular_font
                    cell.border = thin_border
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = '#,##0.00'

            for col in ws.columns:
                max_len = max(len(str(c.value or '')) for c in col)
                col_letter = get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 40)

        wb.save(out_excel)
        wb.close()

        return {
            'status': 'Success',
            'message': f"Reconciliation completed! Matched {matched_pr_count}/{total_pr_count} invoices ({round((matched_pr_count/max(1, total_pr_count))*100, 1)}% match rate).",
            'output': out_excel,
            'total_pr': total_pr_count,
            'total_2a': total_2a_count,
            'matched': matched_pr_count,
            'unmatched_pr': unmatched_pr_count,
            'unmatched_2a': unmatched_2a_count,
            'total_pr_tax': float(total_pr_tax),
            'matched_tax': float(matched_tax),
            'unmatched_pr_tax': float(unmatched_pr_tax)
        }

    except Exception as e:
        return {'status': 'Failure', 'message': f"Reconciliation error: {str(e)}"}
