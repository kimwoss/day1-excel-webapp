#!/usr/bin/env python3
"""
build2.py - 보고서양식.pptx에 김우현 과장 하반기 업무 계획 삽입
Approach A: XML 직접 편집 (poscoint-pptx skill)
항상 원본 PPTX에서 시작해 새 파일로 저장.
"""
import zipfile, os, re, shutil

SRC      = r"C:\Users\kimwoss\Desktop\day1\보고서양식.pptx"
DEST     = r"C:\Users\kimwoss\Desktop\day1\김우현과장_하반기업무계획.pptx"
UNPACKED = r"C:\Users\kimwoss\Desktop\day1\unpacked2"

# 언팩 (항상 원본에서 재추출)
shutil.rmtree(UNPACKED, ignore_errors=True)
os.makedirs(UNPACKED, exist_ok=True)
with zipfile.ZipFile(SRC, 'r') as z:
    z.extractall(UNPACKED)
print("원본 PPTX 언팩 완료")

# ── 공통 run 생성 헬퍼 ──────────────────────────────────────
def run(text, bold=False, sz=900, lang="ko-KR"):
    b = "1" if bold else "0"
    rpr = (
        f'<a:rPr lang="{lang}" altLang="en-US" sz="{sz}" b="{b}" dirty="0">'
        '<a:solidFill><a:prstClr val="black"/></a:solidFill>'
        '<a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
        '<a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
        '</a:rPr>'
    )
    return f'<a:r>{rpr}<a:t>{text}</a:t></a:r>'

def end_para(sz=900):
    return (
        f'<a:endParaRPr lang="ko-KR" altLang="en-US" sz="{sz}" dirty="0">'
        '<a:solidFill><a:prstClr val="black"/></a:solidFill>'
        '<a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
        '<a:ea typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
        '</a:endParaRPr>'
    )

def para(runs_xml, lnSpc=1800):
    pPr = (
        f'<a:pPr marL="0" indent="0" algn="l">'
        f'<a:lnSpc><a:spcPts val="{lnSpc}"/></a:lnSpc>'
        f'<a:spcBef><a:spcPts val="0"/></a:spcBef>'
        f'</a:pPr>'
    )
    return f'<a:p>{pPr}{runs_xml}{end_para(900)}</a:p>'

def empty_para():
    pPr = (
        '<a:pPr marL="0" indent="0" algn="l">'
        '<a:lnSpc><a:spcPts val="800"/></a:lnSpc>'
        '<a:spcBef><a:spcPts val="0"/></a:spcBef>'
        '</a:pPr>'
    )
    return f'<a:p>{pPr}{end_para(900)}</a:p>'


# ── 콘텐츠 정의 ─────────────────────────────────────────────
TITLE      = "2026년 하반기 업무 추진 계획"
DATE_VAL   = "  2026.07.01 ~ 12.31  /  물류운영팀 본사"
PERSON_VAL = "  김우현 과장  (물류운영팀)"
BULLET     = ("하반기 3대 핵심과제:  "
              "① 물류 시스템 안정화  "
              "② 공급망 리스크 관리 강화  "
              "③ 팀 역량 강화 및 후진 육성")

MONTHLY = [
    ("7월", [
        "• 하반기 업무 계획 수립 및 팀 킥오프 (7/4)",
        "• 물류 시스템 현황 점검 및 개선 과제 도출",
        "• 3분기 KPI 목표치 확정 및 팀 공유",
    ]),
    ("8월", [
        "• 공급업체 정기 품질 평가 (A·B·C 그룹 전수)",
        "• ERP 수발주 모듈 개선 요구사항 IT팀 협의",
        "• 하계 비상 운영 계획 수립 및 공유",
    ]),
    ("9월", [
        "• 3분기 성과 점검 및 경영진 보고",
        "• 재고 최적화 프로젝트 착수 (입고 기준 표준화)",
        "• 공급업체 납기 이행률 분석 보고서 제출",
    ]),
    ("10월", [
        "• 연간 내부감사 대응 (물류 운영 실적 자료 제출)",
        "• 주요 공급업체 계약 갱신 협상 (4건)",
        "• 4분기 성수기 대응 계획 수립 및 비상 재고 확보",
    ]),
    ("11월", [
        "• 4분기 물동량 성수기 집중 대응 운영",
        "• 비상 물류 대응 매뉴얼 업데이트",
        "• 신입·경력 직원 역량 강화 교육 실시",
    ]),
    ("12월", [
        "• 연말 재고 실사 및 이월 재고 정리",
        "• 차년도 업무 계획 초안 작성 및 팀 공유",
        "• 2026년 물류 운영 성과 보고서 작성",
    ]),
]

def build_table_content():
    parts = []
    for i, (month, tasks) in enumerate(MONTHLY):
        if i > 0:
            parts.append(empty_para())
        parts.append(para(run(f"[ {month} ]", bold=True, sz=1000), lnSpc=2000))
        for task in tasks:
            parts.append(para(run(f"    {task}", bold=False, sz=900), lnSpc=1800))
    return "".join(parts)


# ── XML 읽기 ────────────────────────────────────────────────
slide_path = os.path.join(UNPACKED, "ppt", "slides", "slide1.xml")
with open(slide_path, encoding="utf-8") as f:
    xml = f.read()

# 태그 초기 카운트 저장
def counts(x):
    return {
        'r_o': x.count('<a:r>'), 'r_c': x.count('</a:r>'),
        'p_o': x.count('<a:p>'), 'p_c': x.count('</a:p>'),
        'ptxb_o': len(re.findall(r'<p:txBody\b', x)),
        'ptxb_c': x.count('</p:txBody>'),
        'atxb_o': len(re.findall(r'<a:txBody\b', x)),
        'atxb_c': x.count('</a:txBody>'),
    }

orig_c = counts(xml)
print(f"원본 태그: <a:r>={orig_c['r_o']}/{orig_c['r_c']}  "
      f"<a:p>={orig_c['p_o']}/{orig_c['p_c']}  "
      f"p:txBody={orig_c['ptxb_o']}/{orig_c['ptxb_c']}  "
      f"a:txBody={orig_c['atxb_o']}/{orig_c['atxb_c']}")

# ── 1. 제목 교체 (직사각형 5, sz=2200) ──────────────────────
xml, n = re.subn(
    r'(sz="2200" b="1" spc="-150" dirty="0") err="1">'
    r'(.*?)</a:rPr><a:t>ㅎ</a:t>',
    lambda m: m.group(1) + '>' + m.group(2) + f'</a:rPr><a:t>{TITLE}</a:t>',
    xml, count=1, flags=re.DOTALL
)
assert n == 1, f"제목 패턴 {n}회"
print("OK 1. 제목 교체")

# ── 2. 핵심과제 bullet 교체 (직사각형 33) ────────────────────
xml, n = re.subn(
    r'sz="1200" dirty="0" err="1"/><a:t>ㅎ</a:t>',
    f'sz="1200" dirty="0"/><a:t>{BULLET}</a:t>',
    xml, count=1
)
assert n == 1, f"bullet 패턴 {n}회"
print("OK 2. bullet 교체")

# ── 3. 일시/장소 값 삽입 ────────────────────────────────────
# 고유 앵커: 'a:t>장소 </a:t>' 이후 다음 endParaRPr 직전에 삽입
# 단 a:txBody 오픈/클로즈 경계를 절대 넘지 않도록 non-greedy + 고유앵커 조합
def insert_date(m):
    return m.group(1) + run(DATE_VAL, bold=False, sz=1100) + m.group(2)

# 'a:t>장소 </a:t>...</a:r>' 패턴 - ] : 런까지만 포함 (100자 이내 컨텍스트)
xml, n = re.subn(
    r'(<a:t>장소 </a:t></a:r>.*?<a:t>] :</a:t></a:r>)'
    r'(<a:endParaRPr\b)',
    insert_date, xml, count=1, flags=re.DOTALL
)
assert n == 1, f"일시/장소 패턴 {n}회"
print("OK 3. 일시/장소 삽입")

# ── 4. 면담자 값 삽입 ─────────────────────────────────────
def insert_person(m):
    return m.group(1) + run(PERSON_VAL, bold=False, sz=1100) + m.group(2)

xml, n = re.subn(
    r'(<a:t>면담자 </a:t></a:r>.*?<a:t>] :</a:t></a:r>)'
    r'(</a:p></p:txBody></p:sp><p:pic>)',
    insert_person, xml, count=1, flags=re.DOTALL
)
assert n == 1, f"면담자 패턴 {n}회"
print("OK 4. 면담자 삽입")

# ── 5. 테이블 오른쪽 셀 내용 삽입 (EXACT STRING MATCH) ─────
# 원본 파일에서 직접 추출한 정확한 문자열
ORIG_TABLE_PARA = (
    '<a:p><a:pPr marL="0" marR="0" lvl="0" indent="0" algn="l" defTabSz="914400" '
    'rtl="0" eaLnBrk="1" fontAlgn="auto" latinLnBrk="1" hangingPunct="1">'
    '<a:lnSpc><a:spcPts val="1800"/></a:lnSpc>'
    '<a:spcBef><a:spcPts val="0"/></a:spcBef>'
    '<a:spcAft><a:spcPts val="0"/></a:spcAft>'
    '<a:buClrTx/><a:buSzTx/>'
    '<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/>'
    '<a:buNone/><a:tabLst/><a:defRPr/></a:pPr>'
    '<a:endParaRPr kumimoji="0" lang="en-US" altLang="ko-KR" sz="900" b="0" i="0" '
    'u="none" strike="noStrike" kern="1200" cap="none" spc="0" normalizeH="0" '
    'baseline="0" noProof="0" dirty="0">'
    '<a:ln><a:noFill/></a:ln>'
    '<a:solidFill><a:prstClr val="black"/></a:solidFill>'
    '<a:effectLst/><a:uLnTx/><a:uFillTx/>'
    '<a:latin typeface="맑은 고딕" panose="020B0503020000020004" pitchFamily="50" charset="-127"/>'
    '<a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>'
    '<a:sym typeface="Wingdings" panose="05000000000000000000" pitchFamily="2" charset="2"/>'
    '</a:endParaRPr></a:p>'
)

assert xml.count(ORIG_TABLE_PARA) == 1, \
    f"테이블 셀 exact match {xml.count(ORIG_TABLE_PARA)}회 (1이어야 함)"

xml = xml.replace(ORIG_TABLE_PARA, build_table_content(), 1)
print("OK 5. 테이블 월별 일정 삽입")

# ── XML 태그 균형 검증 ──────────────────────────────────────
mod_c = counts(xml)
print()
print(f"수정 후 태그: <a:r>={mod_c['r_o']}/{mod_c['r_c']}  "
      f"<a:p>={mod_c['p_o']}/{mod_c['p_c']}  "
      f"p:txBody={mod_c['ptxb_o']}/{mod_c['ptxb_c']}  "
      f"a:txBody={mod_c['atxb_o']}/{mod_c['atxb_c']}")

for key, label in [('r', 'a:r'), ('p', 'a:p'), ('ptxb', 'p:txBody'), ('atxb', 'a:txBody')]:
    assert mod_c[f'{key}_o'] == mod_c[f'{key}_c'], \
        f"{label} 불균형: 열기={mod_c[f'{key}_o']} 닫기={mod_c[f'{key}_c']}"

# XML 전체 파스 검증
import xml.etree.ElementTree as ET
try:
    ET.fromstring(xml)
    print("OK XML 파스 검증 통과")
except ET.ParseError as e:
    l, c = e.position
    lines = xml.split('\n')
    ctx = lines[l-1][max(0,c-100):c+100] if l <= len(lines) else ''
    raise AssertionError(f"XML 파스 오류 line={l} col={c}: {ctx}")

# ── 수정된 XML 저장 ─────────────────────────────────────────
with open(slide_path, "w", encoding="utf-8") as f:
    f.write(xml)
print("OK slide1.xml 저장")

# ── PPTX 재압축 ─────────────────────────────────────────────
if os.path.exists(DEST):
    os.remove(DEST)
with zipfile.ZipFile(DEST, 'w', zipfile.ZIP_DEFLATED) as zout:
    for root, dirs, files in os.walk(UNPACKED):
        for file in files:
            filepath = os.path.join(root, file)
            arcname = os.path.relpath(filepath, UNPACKED)
            zout.write(filepath, arcname)
print(f"OK PPTX 생성 완료: {DEST}")
