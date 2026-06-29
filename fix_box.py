# -*- coding: utf-8 -*-
SLIDE = r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml'
with open(SLIDE, 'r', encoding='utf-8') as f:
    xml = f.read()

n = xml.count('cy="337465"')
assert n == 1, f"expected 1 occurrence, found {n}"
xml = xml.replace('<a:ext cx="6604185" cy="337465"/>',
                  '<a:ext cx="6604185" cy="1120000"/>')

with open(SLIDE, 'w', encoding='utf-8') as f:
    f.write(xml)
print("Summary box height expanded to 1120000 EMU")
