import pdfplumber

pdf_path = r'C:\Users\ompat\Downloads\Form 146_Filed Form_Workday.pdf'
with pdfplumber.open(pdf_path) as pdf:
    for i, p in enumerate(pdf.pages):
        words = p.extract_words()
        print(f"--- Page {i+1} ---")
        for w in words:
            # Check for watermark letters or words
            if (w['x1'] - w['x0']) > 150 or w['text'].lower() in ['preview', 'e-filing', 'income tax department']:
                print("Watermark/header:", w['text'], "w=", w['x1']-w['x0'], "x0=", w['x0'], "top=", w['top'])
