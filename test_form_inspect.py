import pdfplumber
import re

pdf_path = r'C:\Users\ompat\Downloads\Form 146_Filed Form_Workday.pdf'
with pdfplumber.open(pdf_path) as pdf:
    for i, p in enumerate(pdf.pages):
        words = p.extract_words()
        print(f"=== Page {i+1} Words: {len(words)} ===")
        for w in words[:15]:
            print(f"{w['text']:<25} x0={w['x0']:.1f} x1={w['x1']:.1f} top={w['top']:.1f} size={w.get('size',0):.1f}")
