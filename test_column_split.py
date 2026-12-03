import pdfplumber
import re

pdf_path = r'C:\Users\ompat\Downloads\Form 146_Filed Form_Workday.pdf'

def clean_watermark(words):
    filtered = []
    for w in words:
        width = w['x1'] - w['x0']
        text = w['text']
        if width > 150 and len(text) <= 2:
            continue
        if width > 180 and text.lower() in ['w', 'e', 'i', 'v', 'r', 'p', 'preview']:
            continue
        if width > 180:
            m = re.match(r'^[PreviwPREVIW]+(\d+\..*)$', text)
            if m:
                w['text'] = m.group(1)
            else:
                text_clean = re.sub(r'^[PreviwPREVIW]\b', '', text).strip()
                if not text_clean:
                    continue
                w['text'] = text_clean
        if w['text'] == 'iTAMIL':
            w['text'] = 'TAMIL'
        elif w['text'] == 'Particrulars':
            w['text'] = 'Particulars'
        elif w['text'] == 'Taxabrility':
            w['text'] = 'Taxability'
        elif w['text'] == 'interestis':
            w['text'] = 'interest is'
        filtered.append(w)
    return filtered

with pdfplumber.open(pdf_path) as pdf:
    for i, p in enumerate(pdf.pages):
        words = clean_watermark(p.extract_words())
        words.sort(key=lambda w: (w['top'], w['x0']))
        lines = []
        current_line = []
        current_top = None
        for w in words:
            if current_top is None or abs(w['top'] - current_top) < 4:
                current_line.append(w)
                current_top = w['top'] if current_top is None else (current_top + w['top']) / 2
            else:
                lines.append(current_line)
                current_line = [w]
                current_top = w['top']
        if current_line:
            lines.append(current_line)

        print(f"=== Page {i+1} Two-Column Split ===")
        for l in lines[:10]:
            left_words = [w['text'] for w in l if w['x0'] < 370]
            right_words = [w['text'] for w in l if w['x0'] >= 370]
            left_text = " ".join(left_words)
            right_text = " ".join(right_words)
            print(f"  [{left_text:<50}] | [{right_text}]")
