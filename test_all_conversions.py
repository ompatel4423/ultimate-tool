import sys
import os
import openpyxl

sys.path.insert(0, r"C:\Anti Gravity\unified_toolkit")
from core.converter import PDFToExcelConverter

converter = PDFToExcelConverter()

files = {
    'Indian_Bank': r'C:\Users\ompat\Downloads\Indian Bank Statement.pdf',
    'Form_146': r'C:\Users\ompat\Downloads\Form 146_Filed Form_Workday.pdf',
    'Axis_Bank': r'C:\Users\ompat\.gemini\antigravity\brain\3f49aa63-9785-4f02-8068-60d0361c8019\.user_uploaded\media_1795771701554_dada225b.pdf',
    'GSTR_3B': r'C:\Users\ompat\.gemini\antigravity\brain\3f49aa63-9785-4f02-8068-60d0361c8019\.user_uploaded\media_1795762882717_a183fbf7.pdf',
    'ICICI_MF': r'C:\Users\ompat\.gemini\antigravity\brain\3f49aa63-9785-4f02-8068-60d0361c8019\.user_uploaded\media_1795598141799_b0e38056.pdf'
}

out_dir = r"C:\Anti Gravity\unified_toolkit\test_outputs"
os.makedirs(out_dir, exist_ok=True)

for name, pdf_path in files.items():
    out_xlsx = os.path.join(out_dir, f"{name}_out.xlsx")
    print(f"\n==========================================")
    print(f"Testing: {name}")
    print(f"==========================================")
    try:
        res = converter.convert(pdf_path, out_xlsx, mode="auto", consolidate=True)
        print(f"Success: {res.get('success')}")
        print(f"Sheets: {res.get('sheets')}")
        wb = openpyxl.load_workbook(out_xlsx)
        for sname in wb.sheetnames:
            ws = wb[sname]
            rows = list(ws.iter_rows(values_only=True))
            print(f"  Sheet: '{sname}' -> {len(rows)} rows, max col {ws.max_column}")
            if rows:
                print(f"    Header: {rows[0][:8]}")
                if len(rows) > 1:
                    print(f"    Sample Row 1: {rows[1][:8]}")
                if len(rows) > 2:
                    print(f"    Sample Row 2: {rows[2][:8]}")
            
            # Check Debit/Credit zero check for bank sheets
            if 'Bank' in name or 'Ledger' in sname or 'Transactions' in sname:
                zero_found = False
                for r in rows[1:]:
                    for cell in r:
                        if cell == 0 or cell == 0.0 or cell == '0.0' or cell == '0':
                            # check if it's debit or credit column
                            zero_found = True
                            break
                    if zero_found:
                        break
                print(f"    Has 0.0 values in row cells: {zero_found}")

    except Exception as e:
        import traceback
        print(f"Error processing {name}: {e}")
        traceback.print_exc()
