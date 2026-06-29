# -*- coding: utf-8 -*-
SLIDE = r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml'
with open(SLIDE, 'r', encoding='utf-8') as f:
    xml = f.read()

MGD = '맑은 고딕'
FONT = (f'<a:latin typeface="{MGD}" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
        f'<a:ea typeface="{MGD}" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>')


def replace_enclosing(xml, marker, tag_open, tag_close, new_block):
    pos = xml.find(marker)
    assert pos != -1, f"marker not found: {marker}"
    start = xml.rfind(tag_open, 0, pos)
    end = xml.find(tag_close, pos) + len(tag_close)
    return xml[:start] + new_block + xml[end:]


def remove_sp(xml, y_marker):
    pos = xml.find(y_marker)
    assert pos != -1, f"sp marker not found: {y_marker}"
    start = xml.rfind('<p:sp>', 0, pos)
    end = xml.find('</p:sp>', pos) + len('</p:sp>')
    return xml[:start] + xml[end:]


def set_text_after(xml, marker, old_t, new_t):
    pos = xml.find(marker)
    assert pos != -1, f"text marker not found: {marker}"
    rel = xml.find(old_t, pos)
    assert rel != -1, f"old text not found after marker: {old_t}"
    return xml[:rel] + xml[rel:].replace(old_t, new_t, 1)


# ============ 1) 제목 (직사각형 5) ============
xml = xml.replace('sz="2200" b="1" spc="-150" dirty="0" err="1">',
                  'sz="2200" b="1" spc="-150" dirty="0">')
xml = set_text_after(xml, 'sz="2200" b="1" spc="-150"',
                     '<a:t>ㅎ</a:t>', '<a:t>2026년 4월 4주차 운영 현황 보고</a:t>')

# ============ 2) 소제목 라벨 (제목 1) : "주간 보고" ============
old_label = '''            <a:endParaRPr lang="ko-KR" altLang="en-US" sz="1400" b="1" kern="0" cap="small" dirty="0">
              <a:solidFill>
                <a:srgbClr val="1F497D">
                  <a:lumMod val="75000"/>
                </a:srgbClr>
              </a:solidFill>
              <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
            </a:endParaRPr>'''
new_label = f'''            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1400" b="1" kern="0" cap="small" dirty="0">
                <a:solidFill><a:srgbClr val="1F497D"><a:lumMod val="75000"/></a:srgbClr></a:solidFill>
                {FONT}
              </a:rPr>
              <a:t>주간 운영 리포트</a:t>
            </a:r>
            <a:endParaRPr lang="ko-KR" altLang="en-US" sz="1400" b="1" kern="0" cap="small" dirty="0">
              <a:solidFill><a:srgbClr val="1F497D"><a:lumMod val="75000"/></a:srgbClr></a:solidFill>
              {FONT}
            </a:endParaRPr>'''
xml = xml.replace(old_label, new_label)

# ============ 3) 섹션/필드 라벨 텍스트 보정 ============
xml = xml.replace('<a:t>일시</a:t>', '<a:t>기간</a:t>')
xml = xml.replace('<a:t>면담자 </a:t>', '<a:t>담당팀 </a:t>')
xml = xml.replace('<a:t>면담 주요 내용 </a:t>', '<a:t>주요 이슈 및 조치사항 </a:t>')

# ============ 4) [기간/장소] 값 추가 (직사각형 22) ============
old_ilsi = '''              <a:t>] :</a:t>
            </a:r>
            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="1200" dirty="0">'''
new_ilsi = f'''              <a:t>] :</a:t>
            </a:r>
            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1200" dirty="0">
                <a:solidFill><a:prstClr val="black"/></a:solidFill>
                {FONT}
              </a:rPr>
              <a:t xml:space="preserve"> 2026.04.20(월) ~ 04.24(금) / 본사</a:t>
            </a:r>
            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="1200" dirty="0">'''
xml = xml.replace(old_ilsi, new_ilsi)

# ============ 5) [담당팀] 값 추가 (직사각형 23) ============
old_md = '''              <a:t>] :</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:pic>'''
new_md = f'''              <a:t>] :</a:t>
            </a:r>
            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1200" dirty="0">
                <a:solidFill><a:prstClr val="black"/></a:solidFill>
                {FONT}
              </a:rPr>
              <a:t xml:space="preserve"> 물류운영팀 · 영업지원팀 · 재고관리팀</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:pic>'''
xml = xml.replace(old_md, new_md)

# ============ 6) 요약 박스 (직사각형 33) : 간결한 조치사항 ============
def rpr(sz, bold=False, color='black'):
    b = ' b="1"' if bold else ''
    return (f'<a:rPr lang="ko-KR" altLang="en-US" sz="{sz}"{b} dirty="0">'
            f'<a:solidFill><a:prstClr val="{color}"/></a:solidFill>{FONT}</a:rPr>')

summary_items = [
    '거래처 코드 불일치 2건 → 수출서류 처리 전 코드 확인 절차 우선 적용',
    '통관 HS 코드 재확인 반복 가능 → 통관대응 체크리스트 보완',
    '긴급 견적 1건 04.27(월) 오전까지 회신 필요 (영업지원팀)',
    '재고 수량 불일치 2건 → 입고 처리 시점 기준 점검 필요',
]
sum_paras = []
for i, t in enumerate(summary_items):
    ppr = ('<a:pPr marL="171450" indent="-171450" latinLnBrk="0">'
           '<a:lnSpc><a:spcPts val="1700"/></a:lnSpc>'
           '<a:buFont typeface="Wingdings" panose="05000000000000000000" pitchFamily="2" charset="2"/>'
           '<a:buChar char="&#xA7;"/></a:pPr>')
    sum_paras.append(
        f'          <a:p>\n            {ppr}\n'
        f'            <a:r>{rpr(1050)}<a:t>{t}</a:t></a:r>\n'
        f'            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="1050" dirty="0"/>\n'
        f'          </a:p>'
    )
new_box33 = '\n'.join(sum_paras)
xml = replace_enclosing(xml, 'sz="1200" dirty="0" err="1"/>', '<a:p>', '</a:p>', new_box33)

# ============ 7) 표 왼쪽 셀 (세로 라벨) ============
left_words = ['2026', '4월', '4주차', '운영', '현황']
left_paras = []
for w in left_words:
    left_paras.append(
        '                    <a:p>\n'
        '                      <a:pPr algn="ctr" latinLnBrk="1"><a:lnSpc><a:spcPct val="130000"/></a:lnSpc></a:pPr>\n'
        f'                      <a:r>{rpr(900, bold=True)}<a:t>{w}</a:t></a:r>\n'
        '                      <a:endParaRPr lang="en-US" altLang="ko-KR" sz="900" b="1" dirty="0">'
        f'{FONT}</a:endParaRPr>\n'
        '                    </a:p>'
    )
new_left = '\n'.join(left_paras)
xml = replace_enclosing(xml, 'spcPct val="125000"', '<a:p>', '</a:p>', new_left)

# ============ 8) 표 오른쪽 셀 (일자별 상세) ============
def day_header(date, teams):
    return (
        '            <a:p>\n'
        '              <a:pPr algn="l"><a:lnSpc><a:spcPts val="1800"/></a:lnSpc>'
        '<a:spcBef><a:spcPts val="500"/></a:spcBef><a:buNone/></a:pPr>\n'
        f'              <a:r>{rpr(950, bold=True, color="black")}<a:t>{date}</a:t></a:r>\n'
        f'              <a:r>{rpr(900, color="black")}<a:t xml:space="preserve">   {teams}</a:t></a:r>\n'
        '              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>\n'
        '            </a:p>'
    )

def data_row(category, stats, note=''):
    note_part = f'   &#x2014; {note}' if note else ''
    return (
        '            <a:p>\n'
        '              <a:pPr marL="142875" indent="-142875" algn="l"><a:lnSpc><a:spcPts val="1550"/></a:lnSpc>'
        '<a:buFont typeface="Arial" pitchFamily="34" charset="0"/><a:buChar char="&#x2013;"/></a:pPr>\n'
        f'              <a:r>{rpr(900, bold=True)}<a:t>{category}</a:t></a:r>\n'
        f'              <a:r>{rpr(900)}<a:t xml:space="preserve"> {stats}{note_part}</a:t></a:r>\n'
        '              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>\n'
        '            </a:p>'
    )

def note_para(text):
    return (
        '            <a:p>\n'
        '              <a:pPr marL="142875" indent="-142875" algn="l"><a:lnSpc><a:spcPts val="1550"/></a:lnSpc>'
        '<a:buFont typeface="Arial" pitchFamily="34" charset="0"/><a:buChar char="&#x2013;"/></a:pPr>\n'
        f'              <a:r>{rpr(900)}<a:t>{text}</a:t></a:r>\n'
        '              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>\n'
        '            </a:p>'
    )

rows = [
    day_header('04.20 (월)', '물류운영팀'),
    data_row('수출서류', '총 42 / 완료 39 / 지연 3 / 오류 1', '선적서류 보완 요청 증가'),
    data_row('통관대응', '총 31 / 완료 29 / 지연 2', '오전 통관 문의 집중으로 응답 지연'),
    day_header('04.21 (화)', '물류운영팀 · 영업지원팀'),
    data_row('수출서류', '총 45 / 완료 41 / 지연 4 / 오류 2', '거래처 코드 불일치 2건 발생'),
    data_row('견적대응', '총 28 / 완료 27 / 지연 1', '단가 확인 요청 증가'),
    day_header('04.22 (수)', '영업지원팀 · 재고관리팀'),
    data_row('계약검토', '총 19 / 완료 17 / 지연 2 / 오류 1', '법무 확인 대기 (금요일까지 미회신)'),
    data_row('재고확인', '총 36 / 완료 35 / 지연 1', '특이사항 없음'),
    day_header('04.23 (목)', '재고관리팀 · 물류운영팀'),
    data_row('입출고확인', '총 40 / 완료 36 / 지연 4 / 오류 1', '입고 예정일 변경 문의 증가'),
    data_row('통관대응', '총 33 / 완료 30 / 지연 3 / 오류 1', 'HS 코드 재확인 필요 (반복 가능성)'),
    day_header('04.24 (금)', '영업지원팀 · 재고관리팀'),
    data_row('견적대응', '총 30 / 완료 28 / 지연 2', '긴급 견적 3건 (1건 익주 월요일 회신)'),
    data_row('재고확인', '총 38 / 완료 34 / 지연 4 / 오류 2', '재고 수량 불일치 2건 (입고 시점 차이)'),
    day_header('참고사항', ''),
    note_para('다음 주 화요일 팀 회의실 예약 완료'),
    note_para('사내 교육 신청 마감 공지 전달 완료'),
]

right_inner = (
    '            <a:p>\n'
    '              <a:pPr algn="l"><a:buNone/></a:pPr>\n'
    '              <a:endParaRPr lang="en-US" sz="400" dirty="0"/>\n'
    '            </a:p>\n' + '\n'.join(rows)
)
xml = replace_enclosing(xml, 'kumimoji="0"', '<a:p>', '</a:p>', right_inner)

# ============ 9) 회색 플레이스홀더 박스 4개 제거 ============
for y in ['y="3345364"', 'y="5696820"', 'y="6728324"', 'y="8054204"']:
    xml = remove_sp(xml, y)

# ============ 10) 표 위치/높이 조정 (콘텐츠에 맞게) ============
xml = xml.replace('<a:off x="79209" y="3083305"/>', '<a:off x="79209" y="3300000"/>')
xml = xml.replace('<a:ext cx="6636566" cy="6586727"/>', '<a:ext cx="6636566" cy="5400000"/>')
xml = xml.replace('<a:tr h="6586727">', '<a:tr h="5400000">')

with open(SLIDE, 'w', encoding='utf-8') as f:
    f.write(xml)

print("Build complete.")
for c in ['2026년 4월 4주차', '주간 운영 리포트', '기간', '담당팀', '주요 이슈',
          '04.20 (월)', 'HS 코드', '참고사항', '회의실 예약']:
    print(f'  {"OK" if c in xml else "MISSING"}: {c}')
print('gray box 3345364 removed:', 'y="3345364"' not in xml)
print('gray box 5696820 removed:', 'y="5696820"' not in xml)
print('gray box 6728324 removed:', 'y="6728324"' not in xml)
print('gray box 8054204 removed:', 'y="8054204"' not in xml)
