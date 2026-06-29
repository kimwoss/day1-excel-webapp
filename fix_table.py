with open(r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml', 'r', encoding='utf-8') as f:
    xml = f.read()

start_marker = '                      <a:endParaRPr kumimoji="0"'
end_marker = '          </a:txBody>\n                  <a:tcPr>\n                    <a:lnL'

start_idx = xml.find(start_marker)
end_idx = xml.find(end_marker)

assert start_idx != -1, "start marker not found"
assert end_idx != -1, "end marker not found"
print(f"Found markers: start={start_idx}, end={end_idx}")

def rpr(bold=False):
    b = ' b="1"' if bold else ''
    return (f'<a:rPr lang="ko-KR" altLang="en-US" sz="900"{b} dirty="0">'
            '<a:solidFill><a:prstClr val="black"/></a:solidFill>'
            '<a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
            '<a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
            '</a:rPr>')

def day_header(date, teams):
    return (
        '            <a:p>\n'
        '              <a:pPr algn="l"><a:lnSpc><a:spcPts val="1800"/></a:lnSpc>'
        '<a:spcBef><a:spcPts val="300"/></a:spcBef><a:buNone/></a:pPr>\n'
        f'              <a:r>{rpr(bold=True)}<a:t>▶ {date} — {teams}</a:t></a:r>\n'
        '              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>\n'
        '            </a:p>'
    )

def data_row(category, stats, note=''):
    note_part = f'  ★ {note}' if note else ''
    return (
        '            <a:p>\n'
        '              <a:pPr marL="114300" algn="l"><a:lnSpc><a:spcPts val="1600"/></a:lnSpc><a:buNone/></a:pPr>\n'
        f'              <a:r>{rpr(bold=True)}<a:t>{category}:</a:t></a:r>\n'
        f'              <a:r>{rpr(bold=False)}<a:t xml:space="preserve"> {stats}{note_part}</a:t></a:r>\n'
        '              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>\n'
        '            </a:p>'
    )

rows = [
    day_header('04/20 (월)', '물류운영팀'),
    data_row('수출서류', '총 42건 / 완료 39 / 지연 3 / 오류 1', '선적서류 보완 요청 증가'),
    data_row('통관대응', '총 31건 / 완료 29 / 지연 2', '오전 통관 문의 집중 → 응답 지연 발생'),
    day_header('04/21 (화)', '물류운영팀, 영업지원팀'),
    data_row('수출서류', '총 45건 / 완료 41 / 지연 4 / 오류 2', '거래처 코드 불일치 2건 → 다음주 사전 확인 절차 필요'),
    data_row('견적대응', '총 28건 / 완료 27 / 지연 1', '단가 확인 요청 증가'),
    day_header('04/22 (수)', '영업지원팀, 재고관리팀'),
    data_row('계약검토', '총 19건 / 완료 17 / 지연 2 / 오류 1', '법무 확인 대기 (금요일까지 미회신)'),
    data_row('재고확인', '총 36건 / 완료 35 / 지연 1', '특이사항 없음'),
    day_header('04/23 (목)', '재고관리팀, 물류운영팀'),
    data_row('입출고확인', '총 40건 / 완료 36 / 지연 4 / 오류 1', '입고 예정일 변경 문의 증가'),
    data_row('통관대응', '총 33건 / 완료 30 / 지연 3 / 오류 1', 'HS 코드 재확인 필요 (반복 발생 가능성)'),
    day_header('04/24 (금)', '영업지원팀, 재고관리팀'),
    data_row('견적대응', '총 30건 / 완료 28 / 지연 2', '긴급 견적 3건 (중 1건 월요일 오전까지 회신 필요)'),
    data_row('재고확인', '총 38건 / 완료 34 / 지연 4 / 오류 2', '재고 수량 불일치 2건 (입고 처리 시점 차이 추정)'),
]

epr_close = '              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>\n            </a:p>\n'
new_cell_content = epr_close + '\n'.join(rows) + '\n'

new_xml = xml[:start_idx] + new_cell_content + xml[end_idx:]

with open(r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml', 'w', encoding='utf-8') as f:
    f.write(new_xml)

print("Done!")
checks = ['04/20', '04/21', '04/22', '04/23', '04/24',
          '거래처 코드', 'HS 코드', '긴급 견적']
for c in checks:
    print(f'  {"OK" if c in new_xml else "MISSING"}: {c}')

