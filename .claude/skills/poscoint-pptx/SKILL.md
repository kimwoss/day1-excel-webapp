---
name: poscoint-pptx
description: >
  PPT 템플릿의 디자인·레이아웃을 그대로 유지하면서 메모 파일과 CSV/엑셀 데이터로 내용을 채워 넣는 스킬.
  다음 조건이 모두 또는 일부 충족되면 반드시 이 스킬을 사용할 것:
  (1) .pptx 또는 .potx 템플릿 파일이 있고,
  (2) 메모(.txt) 또는 운영 노트 파일이 있으며,
  (3) CSV 또는 엑셀(.xlsx) 데이터 파일이 있고,
  (4) "디자인은 유지하고 내용만 바꿔줘", "템플릿에 데이터 넣어줘", "양식 채워줘",
      "PPT 내용을 채워주세요", "템플릿 기반으로 보고서 만들어줘" 같은 요청이 있을 때.
  참조 디자인 PDF나 이미지가 함께 제공되는 경우에도 레이아웃·색상·폰트 스타일만 참고하고
  데이터 값은 절대 가져오지 않는다.
---

# poscoint-pptx — 템플릿 디자인 유지 + 데이터 채우기

## 이 스킬이 하는 일

`.pptx` 템플릿의 색상·폰트·레이아웃·도형 배치를 **그대로 보존**하면서
메모와 CSV/엑셀 데이터를 읽어 슬라이드 내용을 채웁니다.

| 입력 | 역할 |
|------|------|
| `템플릿.pptx` | 디자인 기준 — 절대 훼손하지 않음, 원본 별도 보존 |
| `memo.txt` (또는 유사 텍스트) | 일별 메모, 이슈, 조치사항 |
| `data.csv` / `data.xlsx` | 수치 데이터 |
| 참조 PDF/이미지 (선택) | 디자인 힌트만 — 데이터 값 복사 금지 |

---

## ⚠️ 핵심 원칙

1. **원본 보존**: 템플릿 원본 `.pptx`는 절대 덮어쓰지 않는다. 항상 새 파일명으로 저장.
2. **데이터 출처 준수**: 슬라이드의 모든 수치·날짜·이름은 반드시 CSV 또는 메모에서만 가져온다.
   - 소스 파일에 없는 전주 비교 수치 등은 절대 만들어 넣지 않는다.
   - 참조 PDF가 있으면 레이아웃·색상 힌트로만 활용한다.
3. **접근법 선택**: 아래 두 방법 중 상황에 맞는 것을 선택한다.

---

## 접근법 선택

### A. XML 직접 편집 ← 대부분의 경우 권장
템플릿 `.pptx`를 언팩해서 텍스트·표 내용만 교체하고 재압축한다.
도형 위치·색상·폰트 등 XML 속성은 건드리지 않아서 디자인이 완벽하게 보존된다.

**언제 사용**: 템플릿 구조가 복잡하거나, 기존 도형/표 레이아웃을 그대로 유지해야 할 때

### B. pptxgenjs 재생성
템플릿의 디자인 토큰(색상·폰트)을 추출해서 동일한 스타일의 슬라이드를 새로 생성한다.

**언제 사용**: 템플릿이 단순하거나, 섹션 구조를 새로 잡아야 할 때

---

## 워크플로우 A: XML 편집

### Step 1: 소스 파일 전체 읽기

코드를 한 줄도 쓰기 전에 세 파일을 모두 읽는다.

```python
import zipfile, shutil, os

# 원본 보호 — 항상 먼저 실행
shutil.copy("템플릿.pptx", "템플릿_원본백업.pptx")

# 언팩
os.makedirs("unpacked", exist_ok=True)
with zipfile.ZipFile("템플릿.pptx", 'r') as z:
    z.extractall("unpacked/")
```

### Step 2: 슬라이드 XML 분석 — 채울 위치 파악

```python
with open("unpacked/ppt/slides/slide1.xml", encoding="utf-8") as f:
    xml = f.read()
# <a:t> 태그 안의 기존 텍스트를 확인해 어디에 무엇을 넣을지 매핑
```

python-pptx의 `thumbnail.py`로 미리보기 이미지를 생성해 슬라이드 구조를 시각적으로 파악해도 좋다.

### Step 3: 데이터 계산

```python
import csv

with open("data.csv", encoding="utf-8") as f:
    rows = list(csv.DictReader(f))

# 채워 넣을 모든 값을 미리 계산
total_tasks = sum(int(r.get("total_tasks", 0)) for r in rows)
# ... 필요한 집계값 전부 계산
```

**컬럼명 다양성 처리:**
```
total_tasks / total / 총건수         → total
completed_tasks / completed / done   → done
delayed_tasks / overdue / 지연       → delay
error_count / errors / 오류          → err
customer_issues / 이슈               → issue
```

### Step 4: XML 교체 — 텍스트만, 구조는 유지

```python
# 안전한 방식: <a:t> 내부 텍스트만 교체
xml = xml.replace('>기존텍스트<', '>새텍스트<')
```

**⚠️ XML 태그 균형 반드시 확인:**
- `<a:r>`, `<a:p>` 태그를 열었으면 반드시 닫아야 함
- 여는 태그 수 ≠ 닫는 태그 수면 PowerPoint가 파일을 열지 못함
- 교체 후 간단히 검증:
  ```python
  assert xml.count('<a:r>') == xml.count('</a:r>'), "a:r 태그 불균형"
  assert xml.count('<a:p>') == xml.count('</a:p>'), "a:p 태그 불균형"
  ```

### Step 5: 재압축

```python
with zipfile.ZipFile("결과물.pptx", 'w', zipfile.ZIP_DEFLATED) as zout:
    for root, dirs, files in os.walk("unpacked/"):
        for file in files:
            filepath = os.path.join(root, file)
            arcname = os.path.relpath(filepath, "unpacked/")
            zout.write(filepath, arcname)
```

### Step 6: QA — PowerPoint COM 렌더링 (Windows)

```powershell
$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$p = $ppt.Presentations.Open((Resolve-Path "결과물.pptx").Path, $false, $false, $true)
$p.Slides(1).Export("C:\Temp\slide_qa.png", "PNG", 900, 1386)
$p.Close(); $ppt.Quit()
```

렌더링 PNG 체크리스트:
- [ ] 회색 장식용 도형이 표 위로 비쳐 보이는지
- [ ] 텍스트가 상자 밖으로 넘치는지
- [ ] 표가 슬라이드 아래로 잘리는지
- [ ] 폰트·색상이 템플릿과 다른지

---

## 워크플로우 B: pptxgenjs 재생성

### Step 1: 템플릿 디자인 토큰 추출

```python
from pptx import Presentation

prs = Presentation("템플릿.pptx")
slide = prs.slides[0]
for shape in slide.shapes:
    if shape.has_text_frame:
        tf = shape.text_frame
        for para in tf.paragraphs:
            for run in para.runs:
                print(f"font: {run.font.name}, size: {run.font.size}, bold: {run.font.bold}")
    if shape.fill.type is not None:
        print(f"fill: {shape.fill.fore_color.rgb}")
```

### Step 2: gen_report.js 작성

추출한 디자인 토큰 기반으로 작성. A4 포트레이트 기본 설정:

```javascript
const pres = new pptxgen();
pres.defineLayout({ name: "A4_PORT", width: 7.5, height: 11.6 });
pres.layout = "A4_PORT";
const LM = 0.4;
const CW = 6.7;  // 7.5 - 0.8
let Y = 0;
```

- 데이터는 CSV 파일을 `fs.readFileSync`로 직접 파싱해서 사용. 수치 하드코딩 금지.
- 레이아웃이 단일 슬라이드로 끝날 때: 모든 섹션을 쌓으면서 `Y` 커서를 추적하고, 마지막 섹션 하단이 슬라이드 높이(11.6") 이내인지 확인.

### Step 3: 실행 및 QA

```bash
node gen_report.js
```

위 Step 6(PowerPoint COM QA)과 동일하게 렌더링 확인.

---

## 데이터 무결성 체크리스트

저장 전 반드시 확인:

- [ ] 모든 수치가 CSV 집계값과 일치하는가?
- [ ] 메모에 없는 내용이 슬라이드에 들어가지 않았는가?
- [ ] 참조 PDF·이미지의 데이터 값이 복사되지 않았는가?
- [ ] 전주 비교 수치를 임의로 만들어 넣지 않았는가?

---

## 자주 발생하는 문제와 해결법

| 문제 | 원인 | 해결 |
|------|------|------|
| PowerPoint가 파일을 열지 못함 | XML 태그 불균형 | `<a:r>` / `<a:p>` 열고닫기 확인 |
| 회색 박스가 표 위에 겹침 | 템플릿 장식용 도형이 앞에 위치 | XML에서 해당 `<p:sp>` 블록 제거 |
| 텍스트가 상자 밖으로 넘침 | 폰트 크기 또는 행 높이 부족 | fontSize 축소 또는 도형 높이 확장 |
| 한글 깨짐 | 파일 인코딩 불일치 | `encoding='utf-8'` 명시 |
| cp949 오류 (pack/unpack) | Windows 기본 인코딩 | utf-8 강제 지정 또는 `--validate false` |
| pptxgenjs MODULE_NOT_FOUND | 로컬 설치 필요 | `npm init -y && npm install pptxgenjs` |
| 표가 슬라이드 아래로 잘림 | 행 높이 합산 초과 | 행 높이 축소 또는 슬라이드 높이 조정 |
