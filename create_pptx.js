const PptxGenJS = require('C:\\Users\\kimwoss\\Desktop\\day1\\node_modules\\pptxgenjs');

const pptx = new PptxGenJS();

// 슬라이드 기본 설정
pptx.layout = 'LAYOUT_WIDE';
pptx.title = '주간 운영 현황 보고';

// ===== 색상 및 스타일 정의 =====
const COLORS = {
  primary: '1F4E79',
  secondary: '2E75B6',
  accent: 'ED7D31',
  light: 'D6E4F0',
  white: 'FFFFFF',
  dark: '1A1A2E',
  gray: '595959',
  lightGray: 'F2F2F2',
  red: 'C00000',
  green: '375623',
  yellow: 'FFC000',
};

// ===== 데이터 =====
// CSV 데이터 파싱 결과
const rawData = [
  { date: '2026-04-20', team: '물류운영', category: '수출서류', total: 42, completed: 39, delayed: 3, errors: 1, custIssues: 2, notes: '선적서류 보완 요청 증가' },
  { date: '2026-04-20', team: '물류운영', category: '통관대응', total: 31, completed: 29, delayed: 2, errors: 0, custIssues: 1, notes: '오전 통관 문의 집중' },
  { date: '2026-04-21', team: '물류운영', category: '수출서류', total: 45, completed: 41, delayed: 4, errors: 2, custIssues: 3, notes: '거래처 코드 불일치 2건 발생' },
  { date: '2026-04-21', team: '영업지원', category: '견적대응', total: 28, completed: 27, delayed: 1, errors: 0, custIssues: 2, notes: '단가 확인 요청 증가' },
  { date: '2026-04-22', team: '영업지원', category: '계약검토', total: 19, completed: 17, delayed: 2, errors: 1, custIssues: 1, notes: '계약 조건 확인 지연' },
  { date: '2026-04-22', team: '재고관리', category: '재고확인', total: 36, completed: 35, delayed: 1, errors: 0, custIssues: 0, notes: '특이사항 없음' },
  { date: '2026-04-23', team: '재고관리', category: '입출고확인', total: 40, completed: 36, delayed: 4, errors: 1, custIssues: 2, notes: '입고 예정일 변경 문의' },
  { date: '2026-04-23', team: '물류운영', category: '통관대응', total: 33, completed: 30, delayed: 3, errors: 1, custIssues: 2, notes: 'HS 코드 재확인 필요' },
  { date: '2026-04-24', team: '영업지원', category: '견적대응', total: 30, completed: 28, delayed: 2, errors: 0, custIssues: 3, notes: '긴급 견적 요청 3건' },
  { date: '2026-04-24', team: '재고관리', category: '재고확인', total: 38, completed: 34, delayed: 4, errors: 2, custIssues: 1, notes: '재고 수량 불일치 확인 필요' },
];

// 집계 계산
const totalTasks = rawData.reduce((s, r) => s + r.total, 0);
const totalCompleted = rawData.reduce((s, r) => s + r.completed, 0);
const totalDelayed = rawData.reduce((s, r) => s + r.delayed, 0);
const totalErrors = rawData.reduce((s, r) => s + r.errors, 0);
const totalCustIssues = rawData.reduce((s, r) => s + r.custIssues, 0);
const completionRate = ((totalCompleted / totalTasks) * 100).toFixed(1);

// 팀별 집계
const teamMap = {};
rawData.forEach(r => {
  if (!teamMap[r.team]) teamMap[r.team] = { total: 0, completed: 0, delayed: 0, errors: 0, custIssues: 0 };
  teamMap[r.team].total += r.total;
  teamMap[r.team].completed += r.completed;
  teamMap[r.team].delayed += r.delayed;
  teamMap[r.team].errors += r.errors;
  teamMap[r.team].custIssues += r.custIssues;
});

// ===== 슬라이드 1: 표지 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.primary };

  // 상단 장식 바
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: 0.08, fill: { color: COLORS.accent } });

  // 회사/보고 구분
  slide.addText('주간 운영 현황 보고', {
    x: 0.8, y: 1.5, w: 10.8, h: 1.2,
    fontSize: 40, bold: true, color: COLORS.white,
    align: 'center', fontFace: 'Malgun Gothic',
  });

  slide.addText('Weekly Operations Status Report', {
    x: 0.8, y: 2.8, w: 10.8, h: 0.5,
    fontSize: 18, color: 'AECDE0',
    align: 'center', fontFace: 'Malgun Gothic',
  });

  // 구분선
  slide.addShape(pptx.ShapeType.rect, { x: 3.5, y: 3.5, w: 5.4, h: 0.04, fill: { color: COLORS.accent } });

  slide.addText('보고 기간: 2026년 4월 20일 (월) ~ 4월 24일 (금)', {
    x: 0.8, y: 3.8, w: 10.8, h: 0.45,
    fontSize: 14, color: 'AECDE0',
    align: 'center', fontFace: 'Malgun Gothic',
  });

  slide.addText('보고 부서: 물류운영팀 / 영업지원팀 / 재고관리팀', {
    x: 0.8, y: 4.3, w: 10.8, h: 0.45,
    fontSize: 14, color: 'AECDE0',
    align: 'center', fontFace: 'Malgun Gothic',
  });

  // 하단 날짜
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 6.9, w: '100%', h: 0.5, fill: { color: '163557' } });
  slide.addText('보고일: 2026년 4월 28일', {
    x: 0.5, y: 6.95, w: 11.8, h: 0.4,
    fontSize: 11, color: 'AECDE0', align: 'right', fontFace: 'Malgun Gothic',
  });
}

// ===== 슬라이드 2: 주간 핵심 요약 (KPI 카드) =====
{
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.lightGray };

  // 헤더
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: 1.0, fill: { color: COLORS.primary } });
  slide.addText('주간 핵심 지표 요약', {
    x: 0.5, y: 0.1, w: 10, h: 0.8,
    fontSize: 24, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });
  slide.addText('2026.04.20 ~ 04.24', {
    x: 9.5, y: 0.2, w: 2.8, h: 0.6,
    fontSize: 12, color: 'AECDE0', align: 'right', fontFace: 'Malgun Gothic',
  });

  // KPI 카드 5개
  const kpis = [
    { label: '총 업무 건수', value: `${totalTasks}건`, sub: '주간 전체', color: COLORS.secondary },
    { label: '완료율', value: `${completionRate}%`, sub: `${totalCompleted}/${totalTasks}건`, color: '375623' },
    { label: '지연 건수', value: `${totalDelayed}건`, sub: '처리 지연', color: 'C00000' },
    { label: '오류 건수', value: `${totalErrors}건`, sub: '처리 오류', color: 'ED7D31' },
    { label: '고객 이슈', value: `${totalCustIssues}건`, sub: '고객 문의/불만', color: '7030A0' },
  ];

  kpis.forEach((k, i) => {
    const x = 0.3 + i * 2.42;
    slide.addShape(pptx.ShapeType.rect, { x, y: 1.2, w: 2.2, h: 2.2, fill: { color: COLORS.white }, line: { color: k.color, width: 2 } });
    slide.addShape(pptx.ShapeType.rect, { x, y: 1.2, w: 2.2, h: 0.35, fill: { color: k.color } });
    slide.addText(k.label, {
      x, y: 1.2, w: 2.2, h: 0.35,
      fontSize: 10, bold: true, color: COLORS.white, align: 'center', fontFace: 'Malgun Gothic',
    });
    slide.addText(k.value, {
      x, y: 1.65, w: 2.2, h: 0.9,
      fontSize: 30, bold: true, color: k.color, align: 'center', fontFace: 'Malgun Gothic',
    });
    slide.addText(k.sub, {
      x, y: 2.6, w: 2.2, h: 0.4,
      fontSize: 10, color: COLORS.gray, align: 'center', fontFace: 'Malgun Gothic',
    });
  });

  // 팀별 완료율 요약 테이블
  slide.addText('팀별 완료율', {
    x: 0.3, y: 3.7, w: 3, h: 0.4,
    fontSize: 14, bold: true, color: COLORS.primary, fontFace: 'Malgun Gothic',
  });

  const teamRows = [['팀명', '총 건수', '완료', '완료율', '지연', '오류']];
  Object.entries(teamMap).forEach(([team, d]) => {
    const rate = ((d.completed / d.total) * 100).toFixed(1) + '%';
    teamRows.push([team, String(d.total), String(d.completed), rate, String(d.delayed), String(d.errors)]);
  });

  slide.addTable(teamRows, {
    x: 0.3, y: 4.15, w: 11.8,
    colW: [2.5, 1.8, 1.8, 1.8, 1.8, 1.8],
    fontSize: 11, fontFace: 'Malgun Gothic',
    border: { type: 'solid', color: 'CCCCCC', pt: 0.5 },
    fill: COLORS.white,
    align: 'center',
    autoPage: false,
  });
}

// ===== 슬라이드 3: 팀별 상세 현황 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.white };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: 1.0, fill: { color: COLORS.primary } });
  slide.addText('팀별 업무 상세 현황', {
    x: 0.5, y: 0.1, w: 10, h: 0.8,
    fontSize: 24, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });
  slide.addText('2026.04.20 ~ 04.24', {
    x: 9.5, y: 0.2, w: 2.8, h: 0.6,
    fontSize: 12, color: 'AECDE0', align: 'right', fontFace: 'Malgun Gothic',
  });

  // 전체 상세 테이블
  const headerRow = [
    { text: '날짜', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '팀', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '업무분류', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '총건수', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '완료', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '지연', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '오류', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '고객이슈', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
    { text: '비고', options: { bold: true, color: COLORS.white, fill: COLORS.primary, align: 'center' } },
  ];

  const dataRows = rawData.map((r, idx) => {
    const bg = idx % 2 === 0 ? COLORS.white : 'EBF3FB';
    const dateStr = r.date.replace('2026-', '').replace('-', '/');
    return [
      { text: dateStr, options: { fill: bg, align: 'center' } },
      { text: r.team, options: { fill: bg, align: 'center' } },
      { text: r.category, options: { fill: bg, align: 'center' } },
      { text: String(r.total), options: { fill: bg, align: 'center' } },
      { text: String(r.completed), options: { fill: bg, align: 'center', color: '375623' } },
      { text: String(r.delayed), options: { fill: bg, align: 'center', color: r.delayed >= 3 ? 'C00000' : COLORS.dark } },
      { text: String(r.errors), options: { fill: bg, align: 'center', color: r.errors >= 1 ? 'C00000' : COLORS.dark } },
      { text: String(r.custIssues), options: { fill: bg, align: 'center' } },
      { text: r.notes, options: { fill: bg } },
    ];
  });

  slide.addTable([headerRow, ...dataRows], {
    x: 0.3, y: 1.15, w: 11.8,
    colW: [1.0, 1.3, 1.4, 1.0, 0.9, 0.9, 0.9, 1.0, 3.4],
    fontSize: 10, fontFace: 'Malgun Gothic',
    border: { type: 'solid', color: 'CCCCCC', pt: 0.5 },
    autoPage: false,
    rowH: 0.42,
  });
}

// ===== 슬라이드 4: 주요 이슈 및 특이사항 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.white };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: 1.0, fill: { color: COLORS.primary } });
  slide.addText('주요 이슈 및 특이사항', {
    x: 0.5, y: 0.1, w: 10, h: 0.8,
    fontSize: 24, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });
  slide.addText('운영 메모 기반', {
    x: 9.5, y: 0.2, w: 2.8, h: 0.6,
    fontSize: 12, color: 'AECDE0', align: 'right', fontFace: 'Malgun Gothic',
  });

  const issues = [
    {
      day: '월 (04/20)',
      icon: '⚠',
      color: COLORS.accent,
      title: '통관 문의 집중으로 응답 지연',
      detail: '월요일 오전 통관 문의가 몰리면서 물류운영팀 응답이 지연됨.',
    },
    {
      day: '화 (04/21)',
      icon: '⚠',
      color: 'C00000',
      title: '거래처 코드 불일치 2건 발생',
      detail: '수출서류 처리 중 거래처 코드 불일치 2건 확인. 검증 절차 강화 필요.',
    },
    {
      day: '수 (04/22)',
      icon: '⚠',
      color: COLORS.secondary,
      title: '계약검토 2건 법무 대기',
      detail: '계약검토 2건이 법무 확인 대기 상태로 넘어감. 금요일 오전까지 회신 미수신.',
    },
    {
      day: '목 (04/23)',
      icon: '⚠',
      color: COLORS.accent,
      title: 'HS 코드 재확인 필요 / 입고 예정일 변경 문의 증가',
      detail: '통관대응 중 HS 코드 재확인 필요 건 발생 (반복 가능성 있음). 입고 예정일 변경 문의로 재고관리팀 확인 시간 증가.',
    },
    {
      day: '금 (04/24)',
      icon: '⚠',
      color: 'C00000',
      title: '긴급 견적 3건 / 재고 수량 불일치 2건',
      detail: '긴급 견적 요청 3건 (1건: 다음 주 월요일 오전 회신 필요). 재고 수량 불일치 2건 (입고 처리 시점 차이 추정).',
    },
  ];

  issues.forEach((issue, i) => {
    const y = 1.15 + i * 1.1;
    slide.addShape(pptx.ShapeType.rect, { x: 0.3, y, w: 0.9, h: 0.85, fill: { color: issue.color } });
    slide.addText(issue.day, {
      x: 0.3, y, w: 0.9, h: 0.85,
      fontSize: 9, bold: true, color: COLORS.white, align: 'center', fontFace: 'Malgun Gothic',
    });

    slide.addShape(pptx.ShapeType.rect, { x: 1.3, y, w: 10.9, h: 0.85, fill: { color: 'F8F9FA' }, line: { color: 'DDDDDD', width: 0.5 } });
    slide.addShape(pptx.ShapeType.rect, { x: 1.3, y, w: 0.06, h: 0.85, fill: { color: issue.color } });

    slide.addText(issue.title, {
      x: 1.5, y: y + 0.05, w: 10.5, h: 0.35,
      fontSize: 12, bold: true, color: COLORS.dark, fontFace: 'Malgun Gothic',
    });
    slide.addText(issue.detail, {
      x: 1.5, y: y + 0.42, w: 10.5, h: 0.38,
      fontSize: 10, color: COLORS.gray, fontFace: 'Malgun Gothic',
    });
  });
}

// ===== 슬라이드 5: 다음 주 조치사항 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.white };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: 1.0, fill: { color: COLORS.primary } });
  slide.addText('다음 주 조치사항', {
    x: 0.5, y: 0.1, w: 9, h: 0.8,
    fontSize: 24, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });
  slide.addText('2026.04.27 ~ 05.01 대응 계획', {
    x: 8.0, y: 0.2, w: 4.2, h: 0.6,
    fontSize: 12, color: 'AECDE0', align: 'right', fontFace: 'Malgun Gothic',
  });

  // 긴급 조치 섹션 헤더
  slide.addShape(pptx.ShapeType.rect, { x: 0.3, y: 1.1, w: 11.8, h: 0.38, fill: { color: 'C00000' } });
  slide.addText('긴급 조치사항 (월요일 오전 처리)', {
    x: 0.5, y: 1.1, w: 11.5, h: 0.38,
    fontSize: 13, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });

  const urgentActions = [
    { owner: '영업지원팀', action: '금요일 접수 긴급 견적 1건 월요일 오전까지 회신 처리', due: '04/27 오전' },
  ];

  urgentActions.forEach((a, i) => {
    const y = 1.55 + i * 0.52;
    slide.addShape(pptx.ShapeType.rect, { x: 0.3, y, w: 11.8, h: 0.45, fill: { color: 'FFF2F2' }, line: { color: 'FFAAAA', width: 0.5 } });
    slide.addText(`[${a.owner}]  ${a.action}`, {
      x: 0.6, y: y + 0.05, w: 9.5, h: 0.35,
      fontSize: 11, color: COLORS.dark, fontFace: 'Malgun Gothic',
    });
    slide.addText(`기한: ${a.due}`, {
      x: 9.8, y: y + 0.05, w: 2.1, h: 0.35,
      fontSize: 10, bold: true, color: 'C00000', align: 'right', fontFace: 'Malgun Gothic',
    });
  });

  // 일반 조치 섹션 헤더
  slide.addShape(pptx.ShapeType.rect, { x: 0.3, y: 2.2, w: 11.8, h: 0.38, fill: { color: COLORS.secondary } });
  slide.addText('일반 조치사항 (주중 처리)', {
    x: 0.5, y: 2.2, w: 11.5, h: 0.38,
    fontSize: 13, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });

  const generalActions = [
    { owner: '물류운영팀', action: '수출서류 처리 시 거래처 코드 사전 확인 절차 수립 및 적용', priority: '높음', color: 'C00000' },
    { owner: '물류운영팀', action: 'HS 코드 재확인 기준 정리 및 반복 오류 방지 체크리스트 배포', priority: '높음', color: 'C00000' },
    { owner: '물류운영팀', action: '오전 통관 문의 집중 시간대 대응 인력 분산 방안 검토', priority: '중간', color: 'ED7D31' },
    { owner: '영업지원팀', action: '법무 확인 대기 중인 계약검토 2건 처리 결과 확인 및 마무리', priority: '높음', color: 'C00000' },
    { owner: '재고관리팀', action: '재고 수량 불일치 2건 원인 재확인 (입고 처리 시점 차이 검토)', priority: '중간', color: 'ED7D31' },
    { owner: '재고관리팀', action: '입고 예정일 변경 문의 대응 프로세스 재정비 검토', priority: '낮음', color: '375623' },
  ];

  generalActions.forEach((a, i) => {
    const y = 2.65 + i * 0.58;
    const bg = i % 2 === 0 ? COLORS.white : 'F5F9FF';
    slide.addShape(pptx.ShapeType.rect, { x: 0.3, y, w: 11.8, h: 0.5, fill: { color: bg }, line: { color: 'DDDDDD', width: 0.5 } });
    slide.addShape(pptx.ShapeType.rect, { x: 0.3, y: y + 0.04, w: 0.05, h: 0.42, fill: { color: a.color } });
    slide.addText(`[${a.owner}]`, {
      x: 0.5, y: y + 0.08, w: 1.5, h: 0.35,
      fontSize: 10, bold: true, color: a.color, fontFace: 'Malgun Gothic',
    });
    slide.addText(a.action, {
      x: 2.0, y: y + 0.08, w: 8.3, h: 0.35,
      fontSize: 10, color: COLORS.dark, fontFace: 'Malgun Gothic',
    });
    slide.addShape(pptx.ShapeType.rect, { x: 10.35, y: y + 0.08, w: 1.6, h: 0.3,
      fill: { color: a.priority === '높음' ? 'FFE8E8' : a.priority === '중간' ? 'FFF3E0' : 'E8F5E9' } });
    slide.addText(`우선순위: ${a.priority}`, {
      x: 10.35, y: y + 0.08, w: 1.6, h: 0.3,
      fontSize: 9, bold: true, color: a.color, align: 'center', fontFace: 'Malgun Gothic',
    });
  });
}

// ===== 슬라이드 6: 참고 사항 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.white };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: 1.0, fill: { color: COLORS.primary } });
  slide.addText('참고 사항', {
    x: 0.5, y: 0.1, w: 10, h: 0.8,
    fontSize: 24, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });

  slide.addShape(pptx.ShapeType.rect, { x: 0.3, y: 1.15, w: 11.8, h: 0.38, fill: { color: COLORS.gray } });
  slide.addText('일반 공지 사항', {
    x: 0.5, y: 1.15, w: 11.5, h: 0.38,
    fontSize: 13, bold: true, color: COLORS.white, fontFace: 'Malgun Gothic',
  });

  const notices = [
    '다음 주 화요일 팀 회의실 예약 완료',
    '사내 교육 신청 마감 공지 전달 완료 (각 팀원 확인 바람)',
  ];

  notices.forEach((n, i) => {
    const y = 1.65 + i * 0.55;
    slide.addShape(pptx.ShapeType.rect, { x: 0.3, y, w: 11.8, h: 0.45, fill: { color: 'F8F8F8' }, line: { color: 'DDDDDD', width: 0.5 } });
    slide.addShape(pptx.ShapeType.rect, { x: 0.5, y: y + 0.16, w: 0.16, h: 0.16, fill: { color: COLORS.secondary } });
    slide.addText(n, {
      x: 0.85, y: y + 0.08, w: 11.1, h: 0.35,
      fontSize: 12, color: COLORS.dark, fontFace: 'Malgun Gothic',
    });
  });

  // 마무리 박스
  slide.addShape(pptx.ShapeType.rect, { x: 0.3, y: 3.5, w: 11.8, h: 2.8, fill: { color: 'EBF3FB' }, line: { color: COLORS.secondary, width: 1 } });
  slide.addText('주간 운영 현황 요약', {
    x: 0.5, y: 3.65, w: 11.4, h: 0.45,
    fontSize: 14, bold: true, color: COLORS.primary, align: 'center', fontFace: 'Malgun Gothic',
  });
  slide.addText(
    `이번 주(2026.04.20~04.24) 총 ${totalTasks}건의 업무가 처리되었으며, 완료율은 ${completionRate}%입니다.\n` +
    `지연 건수 ${totalDelayed}건, 오류 건수 ${totalErrors}건, 고객 이슈 ${totalCustIssues}건이 발생하였습니다.\n` +
    `물류운영팀 거래처 코드 불일치, HS코드 재확인 이슈 및 영업지원팀 계약검토 지연, 재고관리팀 수량 불일치가 주요 과제로 확인되었습니다.\n` +
    `다음 주에는 위 조치사항을 중심으로 개선 작업을 진행할 예정입니다.`,
    {
      x: 0.6, y: 4.2, w: 11.0, h: 1.9,
      fontSize: 11, color: COLORS.dark, fontFace: 'Malgun Gothic',
      paraSpaceAfter: 4,
    }
  );
}

// ===== 파일 저장 =====
const outputPath = 'C:\\Users\\kimwoss\\Desktop\\day1\\eval_no_wow_base.pptx';
pptx.writeFile({ fileName: outputPath })
  .then(() => {
    console.log('SUCCESS:' + outputPath);
  })
  .catch(err => {
    console.error('ERROR:' + err.message);
    process.exit(1);
  });
