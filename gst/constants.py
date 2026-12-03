"""
GST Tax Constants, Column Mappings, and Portal Schema Definitions.
Created for Antigravity Unified Toolkit by Om Patel.
"""

PR_VENDOR_GSTREG_NO = 'Vendor_GST_REG'
PR_VENDOR_NAME = 'Vendor_Name'
PR_INVOICE_NUMBER = 'Invoice_Number'
PR_INVOICE_DATE_TEXT = 'Invoice_Date_Text'
PR_TOTAL_TAX = 'Total_Tax'
PR_IGST = 'IGST'
PR_SGST = 'SGST'
PR_CGST = 'CGST'
PR_UTGST = 'UTGST'

R2_VENDOR_GSTREG_NO = 'GSTIN_of_Supplier'
R2_VENDOR_NAME = 'Legal_Name_Of Supplier'
R2_INVOICE_NUMBER = 'Inv_CN_DN_Number_Final'
R2_INVOICE_DATE_TEXT = 'Inv_CN_DN_Date_Text'
R2_TOTAL_TAX = 'Total_Tax'
R2_R1_FILING_STATUS = 'GSTR_1_5_Filing_Status'
R2_ATTRACT_RCM = 'Supply_Attract_Reverse_Charge'
R2_IGST = 'IGST'
R2_SGST = 'SGST'
R2_CGST = 'CGST'
R2_UTGST = 'UTGST'

EXPORT_SUMMARY_NAME = 'GSTR2 Vs PR Reconciliation_Summary.xlsx'
EXPORT_SUMMARY_SHEET = 'Summary'
EXPORT_WORKING_NAME = 'GSTR2 Vs PR Reconciliation_Working.xlsx'
GSTR2A_SHEET_NAME = 'Main_2A_Format'
ITR_SHEET_NAME = 'Main_ITR_Format'
CHECKLIST_SHEET_NAME = 'Important_Checklist'

R2A_B2B_COL_MAPPING = {
    'Supplier_Filing_Period': 'Supplier_Filing_Period',
    'Unnamed: 17': 'GSTR_3B_Filing_Status',
    'Unnamed: 18': 'Amendment_made_if_any',
    'Unnamed: 19': 'Tax_Period_in_which_Amended',
    'Unnamed: 20': 'Effective_date_of_cancellation',
    'Unnamed: 21': 'Source_Type',
    'Unnamed: 22': 'IRN',
    'Unnamed: 23': 'IRN_Generate_Date'
}

R2A_B2BA_COL_MAPPING = {
    'GSTR_1_5_Filing_Status': 'GSTR_1_5_Filing_Status',
    'Unnamed: 17': 'Supplier_Filing_Date',
    'Unnamed: 18': 'Supplier_Filing_Period',
    'Unnamed: 19': 'GSTR_3B_Filing_Status',
    'Unnamed: 20': 'Effective_date_of_cancellation',
    'Unnamed: 21': 'Amendment_made_if_any',
    'Unnamed: 22': 'Original_tax_period_in_which_reported'
}

R2A_CDNR_COL_MAPPING = {
    'Supplier_Filing_Date': 'Supplier_Filing_Date',
    'Unnamed: 17': 'Supplier_Filing_Period',
    'Unnamed: 18': 'GSTR_3B_Filing_Status',
    'Unnamed: 19': 'Amendment_made_if_any',
    'Unnamed: 20': 'Tax_Period_in_which_Amended',
    'Unnamed: 21': 'Effective_date_of_cancellation',
    'Unnamed: 22': 'Source_Type',
    'Unnamed: 23': 'IRN',
    'Unnamed: 24': 'IRN_Generate_Date'
}

R2A_CDNRA_COL_MAPPING = {
    'SGST_Amount': 'SGST_Amount',
    'Cess Amount (₹)': 'Cess_Amount',
    'Unnamed: 18': 'GSTR_1_5_Filing_Status',
    'Unnamed: 19': 'Supplier_Filing_Date',
    'Unnamed: 20': 'Supplier_Filing_Period',
    'Unnamed: 21': 'GSTR_3B_Filing_Status',
    'Unnamed: 22': 'Amendment_made_if_any',
    'Unnamed: 23': 'Original_tax_period_in_which_reported',
    'Unnamed: 24': 'Effective_date_of_cancellation'
}

R1_JSON_COL_MAPPING = {
    'exp_typ': 'Final_Inv_CNDN_Type',
    'File_Name': 'Source_Excel_File'
}

R2B_B2B_COL_MAPPING = {
    'ITC_Available': 'ITC_Available',
    'Unnamed: 17': 'Reason',
    'Unnamed: 18': 'Applicable_Percent_TaxRate',
    'Unnamed: 19': 'Source_Type',
    'Unnamed: 20': 'IRN',
    'Unnamed: 21': 'IRN_Generate_Date'
}

R2B_B2BA_COL_MAPPING = {
    'Supplier_Filing_Period': 'Supplier_Filing_Period',
    'Unnamed: 17': 'Supplier_Filing_Date',
    'Unnamed: 18': 'ITC_Available',
    'Unnamed: 19': 'Reason',
    'Unnamed: 20': 'Applicable_Percent_TaxRate'
}

R2B_CDNR_COL_MAPPING = {
    'Supplier_Filing_Date': 'Supplier_Filing_Date',
    'Unnamed: 17': 'ITC_Available',
    'Unnamed: 18': 'Reason',
    'Unnamed: 19': 'Applicable_Percent_TaxRate',
    'Unnamed: 20': 'Source_Type',
    'Unnamed: 21': 'IRN',
    'Unnamed: 22': 'IRN_Generate_Date'
}

R2B_CDNRA_COL_MAPPING = {
    'SGST_Amount': 'SGST_Amount',
    'Unnamed: 17': 'Cess_Amount',
    'Unnamed: 18': 'Supplier_Filing_Period',
    'Unnamed: 19': 'Supplier_Filing_Date',
    'Unnamed: 20': 'ITC_Available',
    'Unnamed: 21': 'Reason',
    'Unnamed: 22': 'Applicable_Percent_TaxRate'
}

R2B_ISD_COL_MAPPING = {
    'Goods and Services Tax  - GSTR-2B': 'GSTIN_of_Supplier',
    'Unnamed: 1': 'Trade_Name_of_Supplier',
    'Unnamed: 2': 'Final_Inv_CNDN_Type',
    'Unnamed: 3': 'Final_Invoice_CNDN_No',
    'Unnamed: 4': 'Final_Invoice_CNDN_Date',
    'Unnamed: 5': 'Initial_Inv_CNDN_No',
    'Unnamed: 6': 'Initial_Inv_CNDN_Date',
    'Unnamed: 7': 'IGST_Amount',
    'Unnamed: 8': 'CGST_Amount',
    'Unnamed: 9': 'SGST_Amount',
    'Unnamed: 10': 'Cess_Amount',
    'Unnamed: 11': 'Supplier_Filing_Period',
    'Unnamed: 12': 'Supplier_Filing_Date',
    'Unnamed: 13': 'ITC_Available'
}

R2B_IMPG_COL_MAPPING = {
    'Goods and Services Tax  - GSTR-2B': 'IceGate_Ref_Date',
    'Unnamed: 1': 'Port_Code',
    'Unnamed: 2': 'Bill_Of_Entry_No',
    'Unnamed: 3': 'Record_Date',
    'Unnamed: 4': 'Taxable_Value',
    'Unnamed: 5': 'IGST_Amount',
    'Unnamed: 6': 'Cess_Amount',
    'Unnamed: 7': 'Amended_Y_N'
}

R2B_JSON_COL_MAPPING = {
    'onttyp': 'Initial_Inv_CNDN_Type',
    'ontnum': 'Initial_Inv_CNDN_No',
    'docnum': 'Final_Invoice_CNDN_No',
    'itcelg': 'ITC_Available',
    'doctyp': 'Final_Inv_CNDN_Type',
    'docdt': 'Final_Invoice_CNDN_Date',
    'oinvnum': 'Initial_Inv_CNDN_No',
    'oinvdt': 'Initial_Inv_CNDN_Date',
    'boedt': 'Bill_Of_Entry_Date',
    'isamd': 'Amended_Y_N',
    'recdt': 'Record_Date',
    'refdt': 'IceGate_Ref_Date',
    'boenum': 'Bill_Of_Entry_No',
    'portcode': 'Port_Code'
}
