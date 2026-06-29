import re

with open(r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml', 'r', encoding='utf-8') as f:
    xml = f.read()

# 1. Title: replace placeholder 'ㅎ' in 직사각형 5 (sz=2200, err=1)
xml = xml.replace(
    '<a:rPr lang="ko-KR" altLang="en-US" sz="2200" b="1" spc="-150" dirty="0" err="1">',
    '<a:rPr lang="ko-KR" altLang="en-US" sz="2200" b="1" spc="-150" dirty="0">'
)
# The title 'ㅎ' is the one inside solidFill accent1 lumMod 50000 context
xml = xml.replace(
    '              </a:rPr>\n              <a:t>ㅎ</a:t>\n            </a:r>\n            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="2200"',
    '              </a:rPr>\n              <a:t>이번 주 운영 현황 보고</a:t>\n            </a:r>\n            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="2200"'
)

# 2. 제목 1 small label: add '주간 보고'
old_label = '''            <a:endParaRPr lang="ko-KR" altLang="en-US" sz="1400" b="1" kern="0" cap="small" dirty="0">
              <a:solidFill>
                <a:srgbClr val="1F497D">
                  <a:lumMod val="75000"/>
                </a:srgbClr>
              </a:solidFill>
              <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
            </a:endParaRPr>'''
new_label = '''            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1400" b="1" kern="0" cap="small" dirty="0">
                <a:solidFill>
                  <a:srgbClr val="1F497D">
                    <a:lumMod val="75000"/>
                  </a:srgbClr>
                </a:solidFill>
                <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              </a:rPr>
              <a:t>주간 보고</a:t>
            </a:r>
            <a:endParaRPr lang="ko-KR" altLang="en-US" sz="1400" b="1" kern="0" cap="small" dirty="0">
              <a:solidFill>
                <a:srgbClr val="1F497D">
                  <a:lumMod val="75000"/>
                </a:srgbClr>
              </a:solidFill>
              <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
            </a:endParaRPr>'''
xml = xml.replace(old_label, new_label)

# 3. [일시/장소]: add value after '] :'
# 직사각형 22 ends with '] :' then endParaRPr
old_ilsi = '''              <a:t>] :</a:t>
            </a:r>
            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="1200" dirty="0">'''
new_ilsi = '''              <a:t>] :</a:t>
            </a:r>
            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1200" dirty="0">
                <a:solidFill><a:prstClr val="black"/></a:solidFill>
                <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              </a:rPr>
              <a:t xml:space="preserve"> 2026.04.20(월) ~ 2026.04.24(금) / 본사</a:t>
            </a:r>
            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="1200" dirty="0">'''
xml = xml.replace(old_ilsi, new_ilsi)

# 4. [면담자]: add value — 직사각형 23 ends with '] :' then </a:p></p:txBody></p:sp><p:pic>
old_md = '''              <a:t>] :</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:pic>'''
new_md = '''              <a:t>] :</a:t>
            </a:r>
            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1200" dirty="0">
                <a:solidFill><a:prstClr val="black"/></a:solidFill>
                <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              </a:rPr>
              <a:t xml:space="preserve"> 물류운영팀, 영업지원팀, 재고관리팀</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:pic>'''
xml = xml.replace(old_md, new_md)

# 5. 직사각형 33 content bullets: replace placeholder run + endParaRPr
# Unique: sz=1200 err=1 followed by ㅎ, followed by endParaRPr, then </p:sp><p:graphicFrame>
old_content = '''              <a:rPr lang="ko-KR" altLang="en-US" sz="1200" dirty="0" err="1"/>
              <a:t>ㅎ</a:t>
            </a:r>
            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="1200" dirty="0"/>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>'''

bullet_ppr = '''            <a:pPr marL="171450" indent="-171450" latinLnBrk="0">
              <a:lnSpc><a:spcPts val="1600"/></a:lnSpc>
              <a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/>
              <a:buChar char="&#x2022;"/>
              <a:defRPr/>
            </a:pPr>'''

def bullet_run(bold_text, normal_text=''):
    bold_part = f'''            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1000" b="1" dirty="0">
                <a:solidFill><a:prstClr val="black"/></a:solidFill>
                <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              </a:rPr>
              <a:t>{bold_text}</a:t>
            </a:r>'''
    if normal_text:
        normal_part = f'''
            <a:r>
              <a:rPr lang="ko-KR" altLang="en-US" sz="1000" dirty="0">
                <a:solidFill><a:prstClr val="black"/></a:solidFill>
                <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
              </a:rPr>
              <a:t xml:space="preserve">{normal_text}</a:t>
            </a:r>'''
        return bold_part + normal_part
    return bold_part

epr = '            <a:endParaRPr lang="en-US" altLang="ko-KR" sz="1000" dirty="0"/>'

bullets = [
    ('월 (04/20):', ' 오전 통관 문의 집중 → 물류운영팀 응답 지연 발생'),
    ('화 (04/21):', ' 거래처 코드 불일치 2건 발생 → 다음주 사전 확인 절차 필요'),
    ('수 (04/22):', ' 계약검토 2건 법무 확인 대기 → 금요일까지 미회신'),
    ('목 (04/23):', ' 입고 예정일 변경 문의 증가 / HS 코드 재확인 필요'),
    ('금 (04/24):', ' 긴급 견적 3건 (1건 월요일 오전까지 회신 필요) / 재고 불일치 2건'),
]

bullet_paragraphs = ''
for i, (bold, normal) in enumerate(bullets):
    if i == 0:
        # first paragraph already has pPr with original buChar; just replace the runs
        para = f'''{bullet_run(bold, normal)}
{epr}
          </a:p>'''
    else:
        para = f'''          <a:p>
{bullet_ppr}
{bullet_run(bold, normal)}
{epr}
          </a:p>'''
    bullet_paragraphs += '\n' + para

new_content = bullet_paragraphs + '''
        </p:txBody>
      </p:sp>
      <p:graphicFrame>'''

xml = xml.replace(old_content, new_content)

# 6. Left cell in table: add content
old_left = '''                      <a:endParaRPr lang="en-US" altLang="ko-KR" sz="900" b="1" kern="1200" spc="0" dirty="0">
                        <a:solidFill>
                          <a:schemeClr val="tx1"/>
                        </a:solidFill>
                        <a:latin typeface="+mn-ea"/>
                        <a:ea typeface="+mn-ea"/>
                        <a:cs typeface="+mn-cs"/>
                      </a:endParaRPr>
                    </a:p>
                  </a:txBody>'''

def left_para(text):
    return f'''                    <a:p>
                      <a:pPr algn="ctr" latinLnBrk="1"><a:lnSpc><a:spcPct val="125000"/></a:lnSpc></a:pPr>
                      <a:r>
                        <a:rPr lang="ko-KR" altLang="en-US" sz="900" b="1" kern="1200" spc="0" dirty="0">
                          <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
                          <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                          <a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                        </a:rPr>
                        <a:t>{text}</a:t>
                      </a:r>
                      <a:endParaRPr lang="en-US" altLang="ko-KR" sz="900" b="1" kern="1200" spc="0" dirty="0">
                        <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
                        <a:latin typeface="+mn-ea"/>
                        <a:ea typeface="+mn-ea"/>
                        <a:cs typeface="+mn-cs"/>
                      </a:endParaRPr>
                    </a:p>'''

left_words = ['2026.04', '', '주간', '업무', '현황']
left_content = ''
for w in left_words:
    left_content += '\n' + left_para(w)

new_left = left_content + '''
                  </a:txBody>'''
xml = xml.replace(old_left, new_left)

# 7. Right cell in table: replace empty endParaRPr with full weekly content
old_right_end = '''                <a:buNone/>
                <a:tabLst/>
                <a:defRPr/>
              </a:pPr>
              <a:endParaRPr kumimoji="0" lang="en-US" altLang="ko-KR" sz="900" b="0" i="0" u="none" strike="noStrike" kern="1200" cap="none" spc="0" normalizeH="0" baseline="0" noProof="0" dirty="0">
                <a:ln>
                  <a:noFill/>
                </a:ln>
                <a:solidFill>
                  <a:prstClr val="black"/>
                </a:solidFill>
                <a:effectLst/>
                <a:uLnTx/>
                <a:uFillTx/>
                <a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>
                <a:ea typeface="+mn-ea"/>
                <a:cs typeface="+mn-cs"/>
                <a:sym typeface="Wingdings" panose="05000000000000000000" pitchFamily="2" charset="2"/>
              </a:endParaRPr>
            </a:p>
          </a:txBody>'''

def rpr(bold=False):
    b = ' b="1"' if bold else ''
    return f'''<a:rPr lang="ko-KR" altLang="en-US" sz="900"{b} dirty="0"><a:solidFill><a:prstClr val="black"/></a:solidFill><a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/><a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/></a:rPr>'''

def day_header(date, teams):
    return f'''            <a:p>
              <a:pPr algn="l"><a:lnSpc><a:spcPts val="1800"/></a:lnSpc><a:spcBef><a:spcPts val="300"/></a:spcBef><a:buNone/></a:pPr>
              <a:r>{rpr(bold=True)}<a:t>&#x25B6; {date} &#x2014; {teams}</a:t></a:r>
              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>
            </a:p>'''

def data_row(category, stats, note=''):
    text = f'{category}: {stats}'
    if note:
        text += f'  &#x2605; {note}'
    return f'''            <a:p>
              <a:pPr marL="114300" algn="l"><a:lnSpc><a:spcPts val="1600"/></a:lnSpc><a:buNone/></a:pPr>
              <a:r>{rpr(bold=True)}<a:t>{category}:</a:t></a:r>
              <a:r>{rpr(bold=False)}<a:t xml:space="preserve"> {stats}{'  &#x2605; ' + note if note else ''}</a:t></a:r>
              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>
            </a:p>'''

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
    data_row('통관대응', '총 33건 / 완료 30 / 지연 3 / 오류 1', 'HS 코드 재확인 필요 (반복 발생 가능)'),
    day_header('04/24 (금)', '영업지원팀, 재고관리팀'),
    data_row('견적대응', '총 30건 / 완료 28 / 지연 2', '긴급 견적 3건 (1건 월요일 오전까지 회신 필요)'),
    data_row('재고확인', '총 38건 / 완료 34 / 지연 4 / 오류 2', '재고 수량 불일치 2건 (입고 처리 시점 차이 추정)'),
]

new_right_end = '''                <a:buNone/>
                <a:tabLst/>
                <a:defRPr/>
              </a:pPr>
              <a:endParaRPr lang="en-US" sz="900" dirty="0"/>
            </a:p>\n''' + '\n'.join(rows) + '''
          </a:txBody>'''

xml = xml.replace(old_right_end, new_right_end)

with open(r'C:\Users\kimwoss\Desktop\day1\unpacked\ppt\slides\slide1.xml', 'w', encoding='utf-8') as f:
    f.write(xml)

print("Done. Checking replacements...")
# Verify key strings are present
checks = ['이번 주 운영 현황 보고', '주간 보고', '2026.04.20(월)', '물류운영팀, 영업지원팀, 재고관리팀',
          '월 (04/20):', '04/20 (월)', '거래처 코드 불일치', 'HS 코드 재확인']
for c in checks:
    found = c in xml
    print(f'  {"OK" if found else "MISSING"}: {c}')
