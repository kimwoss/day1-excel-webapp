# -*- coding: utf-8 -*-
import fitz
import os

OUT = r'C:\Temp\Temp\claude\C--Users-kimwoss-Desktop-day1\a8c058f1-6391-45c4-9805-a637e81e561c\scratchpad'
PDF = r'C:\Users\kimwoss\Desktop\day1\test1\주간운영보고서_2026.pdf'

doc = fitz.open(PDF)
print(f'Pages: {len(doc)}')
for i in range(len(doc)):
    page = doc[i]
    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
    out_path = os.path.join(OUT, f'pdf_page_{i+1}.png')
    pix.save(out_path)
    print(f'Page {i+1}: saved to {out_path}, size={page.rect.width}x{page.rect.height}')

    # Also extract text
    text = page.get_text()
    print(f'--- Page {i+1} text ---')
    print(text[:2000])
    print('---')
doc.close()
