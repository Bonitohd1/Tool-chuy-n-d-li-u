import pdfplumber
import os

pdf_path = r"c:\Users\KCCShopVn\Desktop\Bách\Desktop\Tháng 1\1913.PDF"

with pdfplumber.open(pdf_path) as pdf:
    page = pdf.pages[0]
    words = page.extract_words()
    print(f"Page width: {page.width:.0f}")
    # Group by line
    line_map = {}
    for w in words:
        if w['top'] < 100:
            top = int(w['top'] // 2) * 2
            if top not in line_map: line_map[top] = []
            line_map[top].append(w)
    
    for top in sorted(line_map.keys()):
        line_words = sorted(line_map[top], key=lambda x: x['x0'])
        print(f"Top {top}: ", end="")
        for w in line_words:
            print(f"[{w['x0']:.0f}]{w['text']} ", end="")
        print()
