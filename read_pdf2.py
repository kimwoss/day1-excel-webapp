# -*- coding: utf-8 -*-
import fitz
import os

OUT = r'C:\Temp\Temp\claude\C--Users-kimwoss-Desktop-day1\a8c058f1-6391-45c4-9805-a637e81e561c\scratchpad'
PDF = r'C:\Users\kimwoss\Desktop\day1\test1\주간운영보고서_2026.pdf'

doc = fitz.open(PDF)
for i in range(len(doc)):
    page = doc[i]
    pix = page.get_pixmap(matrix=fitz.Matrix(3, 3))
    out_path = os.path.join(OUT, f'pdf_hires_{i+1}.png')
    pix.save(out_path)
    print(f'Page {i+1}: {pix.width}x{pix.height}')
doc.close()
