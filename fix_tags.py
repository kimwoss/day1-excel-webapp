with open(r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml', 'r', encoding='utf-8') as f:
    xml = f.read()

# Fix orphan <a:p> in left cell of table
# The broken structure: unclosed <a:p> with pPr, then another <a:p>
old_broken = (
    '                    <a:p>\n'
    '                      <a:pPr algn="ctr" latinLnBrk="1">\n'
    '                        <a:lnSpc>\n'
    '                          <a:spcPct val="125000"/>\n'
    '                        </a:lnSpc>\n'
    '                      </a:pPr>\n'
    '\n'
    '                    <a:p>'
)
new_fixed = '                    <a:p>'

if old_broken in xml:
    xml = xml.replace(old_broken, new_fixed)
    print("Fixed left cell orphan paragraph")
else:
    print("Left cell pattern not found - checking current state")
    # Find the left cell area
    idx = xml.find('spcPct val="125000"')
    print(repr(xml[idx-100:idx+300]))

with open(r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml', 'w', encoding='utf-8') as f:
    f.write(xml)
print("Saved.")
