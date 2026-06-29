const PptxGenJS = require('C:\\Users\\kimwoss\\Desktop\\day1\\node_modules\\pptxgenjs');

const prs = new PptxGenJS();

// Theme colors
const DARK_BLUE = '1F3864';
const ACCENT_BLUE = '2E75B6';
const LIGHT_BLUE = 'BDD7EE';
const WHITE = 'FFFFFF';
const DARK_GRAY = '404040';
const LIGHT_GRAY = 'F2F2F2';
const RED = 'C00000';
const GREEN = '375623';
const ORANGE = 'ED7D31';

// Slide dimensions
prs.layout = 'LAYOUT_WIDE'; // 13.33 x 7.5

// ─────────────────────────────────────────────
// Slide 1: Title Slide
// ─────────────────────────────────────────────
let slide1 = prs.addSlide();

slide1.addShape(prs.ShapeType.rect, {
  x: 0, y: 0, w: '100%', h: '100%',
  fill: { color: DARK_BLUE }
});

slide1.addShape(prs.ShapeType.rect, {
  x: 0, y: 5.5, w: '100%', h: 2,
  fill: { color: ACCENT_BLUE }
});

slide1.addText('주간 운영 보고', {
  x: 0.5, y: 1.2, w: 12.3, h: 1.2,
  fontSize: 44, bold: true, color: WHITE,
  align: 'center'
});

slide1.addText('2026년 5월 2주차 (05/11 ~ 05/15)', {
  x: 0.5, y: 2.7, w: 12.3, h: 0.7,
  fontSize: 24, color: LIGHT_BLUE,
  align: 'center'
});

slide1.addText('영업팀 · 운영팀', {
  x: 0.5, y: 3.5, w: 12.3, h: 0.6,
  fontSize: 18, color: LIGHT_BLUE,
  align: 'center'
});

slide1.addText('보고일: 2026-05-15', {
  x: 0.5, y: 6.5, w: 12.3, h: 0.4,
  fontSize: 14, color: WHITE,
  align: 'center'
});

// ─────────────────────────────────────────────
// Slide 2: 주요 현황 요약 (KPI Summary)
// ─────────────────────────────────────────────
let slide2 = prs.addSlide();

// Header bar
slide2.addShape(prs.ShapeType.rect, {
  x: 0, y: 0, w: '100%', h: 0.9,
  fill: { color: DARK_BLUE }
});
slide2.addText('주요 현황 요약', {
  x: 0.3, y: 0.1, w: 12.7, h: 0.7,
  fontSize: 24, bold: true, color: WHITE
});

// Sub-title
slide2.addText('2026년 5월 2주차 · 영업팀 + 운영팀 합산', {
  x: 0.3, y: 1.0, w: 12.7, h: 0.4,
  fontSize: 14, color: DARK_GRAY, italic: true
});

// KPI boxes — total 6
const kpis = [
  { label: '총 업무 건수', value: '215', unit: '건', color: ACCENT_BLUE },
  { label: '완료 건수', value: '198', unit: '건', color: '375623' },
  { label: '지연 건수', value: '14', unit: '건', color: ORANGE },
  { label: '오류 건수', value: '5', unit: '건', color: RED },
  { label: '고객 민원', value: '8', unit: '건', color: RED },
  { label: '완료율', value: '92.1', unit: '%', color: '375623' },
];

const kpiW = 2.0;
const kpiH = 1.5;
const kpiStartX = 0.3;
const kpiY = 1.6;
const kpiGap = 0.22;

kpis.forEach((kpi, i) => {
  const x = kpiStartX + i * (kpiW + kpiGap);
  slide2.addShape(prs.ShapeType.rect, {
    x, y: kpiY, w: kpiW, h: kpiH,
    fill: { color: LIGHT_GRAY },
    line: { color: kpi.color, width: 2 }
  });
  slide2.addText(kpi.label, {
    x, y: kpiY + 0.05, w: kpiW, h: 0.45,
    fontSize: 12, color: DARK_GRAY, align: 'center', bold: true
  });
  slide2.addText(kpi.value, {
    x, y: kpiY + 0.5, w: kpiW, h: 0.7,
    fontSize: 34, bold: true, color: kpi.color, align: 'center'
  });
  slide2.addText(kpi.unit, {
    x, y: kpiY + 1.2, w: kpiW, h: 0.3,
    fontSize: 13, color: DARK_GRAY, align: 'center'
  });
});

// Note
slide2.addText('※ 완료율 = 완료건수 / 총업무건수 × 100', {
  x: 0.3, y: 3.3, w: 12.7, h: 0.35,
  fontSize: 11, color: DARK_GRAY, italic: true
});

// ─────────────────────────────────────────────
// Slide 3: 일별 업무 현황 (Data Table)
// ─────────────────────────────────────────────
let slide3 = prs.addSlide();

slide3.addShape(prs.ShapeType.rect, {
  x: 0, y: 0, w: '100%', h: 0.9,
  fill: { color: DARK_BLUE }
});
slide3.addText('일별 업무 현황 상세', {
  x: 0.3, y: 0.1, w: 12.7, h: 0.7,
  fontSize: 24, bold: true, color: WHITE
});

// Table data
const tableData = [
  // header
  [
    { text: '날짜', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
    { text: '팀', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
    { text: '업무 유형', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
    { text: '총건수', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
    { text: '완료', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
    { text: '지연', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
    { text: '오류', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
    { text: '민원', options: { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' } },
  ],
  [
    { text: '05/11 (월)', options: { align: 'center' } },
    { text: '영업팀', options: { align: 'center' } },
    { text: '견적처리', options: { align: 'center' } },
    { text: '25', options: { align: 'center' } },
    { text: '23', options: { align: 'center', color: '375623' } },
    { text: '2', options: { align: 'center', color: ORANGE } },
    { text: '1', options: { align: 'center', color: RED } },
    { text: '1', options: { align: 'center', color: RED } },
  ],
  [
    { text: '05/11 (월)', options: { align: 'center' } },
    { text: '운영팀', options: { align: 'center' } },
    { text: '발주처리', options: { align: 'center' } },
    { text: '18', options: { align: 'center' } },
    { text: '17', options: { align: 'center', color: '375623' } },
    { text: '1', options: { align: 'center', color: ORANGE } },
    { text: '0', options: { align: 'center' } },
    { text: '0', options: { align: 'center' } },
  ],
  [
    { text: '05/12 (화)', options: { align: 'center' } },
    { text: '영업팀', options: { align: 'center' } },
    { text: '계약검토', options: { align: 'center' } },
    { text: '12', options: { align: 'center' } },
    { text: '10', options: { align: 'center', color: '375623' } },
    { text: '2', options: { align: 'center', color: ORANGE } },
    { text: '1', options: { align: 'center', color: RED } },
    { text: '2', options: { align: 'center', color: RED } },
  ],
  [
    { text: '05/12 (화)', options: { align: 'center' } },
    { text: '운영팀', options: { align: 'center' } },
    { text: '재고확인', options: { align: 'center' } },
    { text: '30', options: { align: 'center' } },
    { text: '29', options: { align: 'center', color: '375623' } },
    { text: '1', options: { align: 'center', color: ORANGE } },
    { text: '0', options: { align: 'center' } },
    { text: '0', options: { align: 'center' } },
  ],
  [
    { text: '05/13 (수)', options: { align: 'center' } },
    { text: '운영팀', options: { align: 'center' } },
    { text: '발주처리', options: { align: 'center' } },
    { text: '22', options: { align: 'center' } },
    { text: '20', options: { align: 'center', color: '375623' } },
    { text: '2', options: { align: 'center', color: ORANGE } },
    { text: '1', options: { align: 'center', color: RED } },
    { text: '1', options: { align: 'center', color: RED } },
  ],
  [
    { text: '05/13 (수)', options: { align: 'center' } },
    { text: '영업팀', options: { align: 'center' } },
    { text: '견적처리', options: { align: 'center' } },
    { text: '28', options: { align: 'center' } },
    { text: '26', options: { align: 'center', color: '375623' } },
    { text: '2', options: { align: 'center', color: ORANGE } },
    { text: '0', options: { align: 'center' } },
    { text: '2', options: { align: 'center', color: RED } },
  ],
  [
    { text: '05/14 (목)', options: { align: 'center' } },
    { text: '운영팀', options: { align: 'center' } },
    { text: '재고확인', options: { align: 'center' } },
    { text: '35', options: { align: 'center' } },
    { text: '32', options: { align: 'center', color: '375623' } },
    { text: '3', options: { align: 'center', color: ORANGE } },
    { text: '2', options: { align: 'center', color: RED } },
    { text: '1', options: { align: 'center', color: RED } },
  ],
  [
    { text: '05/14 (목)', options: { align: 'center' } },
    { text: '영업팀', options: { align: 'center' } },
    { text: '계약검토', options: { align: 'center' } },
    { text: '10', options: { align: 'center' } },
    { text: '9', options: { align: 'center', color: '375623' } },
    { text: '1', options: { align: 'center', color: ORANGE } },
    { text: '0', options: { align: 'center' } },
    { text: '1', options: { align: 'center', color: RED } },
  ],
  [
    { text: '05/15 (금)', options: { align: 'center' } },
    { text: '영업팀', options: { align: 'center' } },
    { text: '견적처리', options: { align: 'center' } },
    { text: '20', options: { align: 'center' } },
    { text: '19', options: { align: 'center', color: '375623' } },
    { text: '1', options: { align: 'center', color: ORANGE } },
    { text: '0', options: { align: 'center' } },
    { text: '1', options: { align: 'center', color: RED } },
  ],
  [
    { text: '05/15 (금)', options: { align: 'center' } },
    { text: '운영팀', options: { align: 'center' } },
    { text: '발주처리', options: { align: 'center' } },
    { text: '15', options: { align: 'center' } },
    { text: '13', options: { align: 'center', color: '375623' } },
    { text: '2', options: { align: 'center', color: ORANGE } },
    { text: '1', options: { align: 'center', color: RED } },
    { text: '0', options: { align: 'center' } },
  ],
];

slide3.addTable(tableData, {
  x: 0.3, y: 1.0, w: 12.7, h: 5.8,
  fontSize: 11,
  border: { type: 'solid', color: 'CCCCCC', pt: 0.5 },
  rowH: 0.48,
  autoPage: false,
  align: 'center',
  valign: 'middle',
});

// ─────────────────────────────────────────────
// Slide 4: 팀별 성과 비교
// ─────────────────────────────────────────────
let slide4 = prs.addSlide();

slide4.addShape(prs.ShapeType.rect, {
  x: 0, y: 0, w: '100%', h: 0.9,
  fill: { color: DARK_BLUE }
});
slide4.addText('팀별 성과 비교', {
  x: 0.3, y: 0.1, w: 12.7, h: 0.7,
  fontSize: 24, bold: true, color: WHITE
});

// ── 영업팀 ──
slide4.addShape(prs.ShapeType.rect, {
  x: 0.3, y: 1.0, w: 6.0, h: 5.8,
  fill: { color: 'EBF3FB' },
  line: { color: ACCENT_BLUE, width: 1.5 }
});
slide4.addText('영업팀', {
  x: 0.3, y: 1.0, w: 6.0, h: 0.55,
  fontSize: 18, bold: true, color: WHITE,
  fill: { color: ACCENT_BLUE },
  align: 'center', valign: 'middle'
});

const salesRows = [
  ['업무 유형', '총건수', '완료', '지연', '오류', '민원'],
  ['견적처리', '73', '68', '5', '1', '4'],
  ['계약검토', '22', '19', '3', '1', '3'],
  ['소계', '95', '87', '8', '2', '7'],
];

const salesTableOpts = {
  x: 0.5, y: 1.65, w: 5.6, h: 2.0,
  fontSize: 11,
  border: { type: 'solid', color: 'CCCCCC', pt: 0.5 },
  rowH: 0.42,
  autoPage: false,
  align: 'center',
  valign: 'middle',
};

const formatTeamTable = (rows) => rows.map((row, ri) =>
  row.map((cell, ci) => {
    let opts = { align: 'center' };
    if (ri === 0) opts = { bold: true, color: WHITE, fill: ACCENT_BLUE, align: 'center' };
    if (ri === rows.length - 1) opts = { bold: true, color: DARK_BLUE, fill: LIGHT_BLUE, align: 'center' };
    if (ci === 3 && ri > 0 && ri < rows.length - 1 && Number(cell) > 1) opts = { ...opts, color: ORANGE };
    if ((ci === 4 || ci === 5) && ri > 0 && ri < rows.length - 1 && Number(cell) > 0) opts = { ...opts, color: RED };
    return { text: cell, options: opts };
  })
);

slide4.addTable(formatTeamTable(salesRows), salesTableOpts);

slide4.addText('완료율: 91.6%', {
  x: 0.5, y: 3.75, w: 5.6, h: 0.45,
  fontSize: 14, bold: true, color: '375623', align: 'center'
});

slide4.addText([
  { text: '주요 이슈\n', options: { bold: true, fontSize: 12, color: DARK_BLUE } },
  { text: '• 법무팀 확인 지연으로 계약검토 2건 미결\n', options: { fontSize: 11, color: DARK_GRAY } },
  { text: '• 긴급 견적 2건 수요일 접수 → 처리 완료\n', options: { fontSize: 11, color: DARK_GRAY } },
  { text: '• 금요일 긴급 견적 1건 → 월요일 10시 회신 必', options: { fontSize: 11, color: RED } },
], {
  x: 0.5, y: 4.3, w: 5.6, h: 2.3,
  valign: 'top'
});

// ── 운영팀 ──
slide4.addShape(prs.ShapeType.rect, {
  x: 7.0, y: 1.0, w: 6.0, h: 5.8,
  fill: { color: 'FAFAFA' },
  line: { color: DARK_BLUE, width: 1.5 }
});
slide4.addText('운영팀', {
  x: 7.0, y: 1.0, w: 6.0, h: 0.55,
  fontSize: 18, bold: true, color: WHITE,
  fill: { color: DARK_BLUE },
  align: 'center', valign: 'middle'
});

const opsRows = [
  ['업무 유형', '총건수', '완료', '지연', '오류', '민원'],
  ['발주처리', '55', '50', '5', '2', '1'],
  ['재고확인', '65', '61', '4', '2', '1'],
  ['소계', '120', '111', '9', '4', '2'],  // adjusted: 55+65=120, 50+61=111, 5+4=9 (was was incorrect — let me recalc)
];

// recalc: 발주: 18+22+15=55, completed 17+20+13=50, overdue 1+2+2=5, errors 0+1+1=2, complaints 0+1+0=1
// 재고: 30+35=65, completed 29+32=61, overdue 1+3=4, errors 0+2=2, complaints 0+1=1
// total ops: total 55+65=120, completed 50+61=111, overdue 5+4=9, errors 2+2=4, complaints 1+1=2

const salesTableOpts2 = {
  x: 7.2, y: 1.65, w: 5.6, h: 2.0,
  fontSize: 11,
  border: { type: 'solid', color: 'CCCCCC', pt: 0.5 },
  rowH: 0.42,
  autoPage: false,
  align: 'center',
  valign: 'middle',
};

const formatTeamTable2 = (rows) => rows.map((row, ri) =>
  row.map((cell, ci) => {
    let opts = { align: 'center' };
    if (ri === 0) opts = { bold: true, color: WHITE, fill: DARK_BLUE, align: 'center' };
    if (ri === rows.length - 1) opts = { bold: true, color: DARK_BLUE, fill: LIGHT_BLUE, align: 'center' };
    if (ci === 3 && ri > 0 && ri < rows.length - 1 && Number(cell) > 1) opts = { ...opts, color: ORANGE };
    if ((ci === 4 || ci === 5) && ri > 0 && ri < rows.length - 1 && Number(cell) > 0) opts = { ...opts, color: RED };
    return { text: cell, options: opts };
  })
);

slide4.addTable(formatTeamTable2(opsRows), salesTableOpts2);

slide4.addText('완료율: 92.5%', {
  x: 7.2, y: 3.75, w: 5.6, h: 0.45,
  fontSize: 14, bold: true, color: '375623', align: 'center'
});

slide4.addText([
  { text: '주요 이슈\n', options: { bold: true, fontSize: 12, color: DARK_BLUE } },
  { text: '• 공급업체 A 납기 변경 (05/20→05/27) — 관련팀 공유\n', options: { fontSize: 11, color: DARK_GRAY } },
  { text: '• 재고 수량 불일치 2건 — 원인 조사 진행 중\n', options: { fontSize: 11, color: ORANGE } },
  { text: '• 공급업체 B·C 미회신 2건 → 다음 주 팔로업 필요', options: { fontSize: 11, color: RED } },
], {
  x: 7.2, y: 4.3, w: 5.6, h: 2.3,
  valign: 'top'
});

// ─────────────────────────────────────────────
// Slide 5: 주요 이슈 및 리스크
// ─────────────────────────────────────────────
let slide5 = prs.addSlide();

slide5.addShape(prs.ShapeType.rect, {
  x: 0, y: 0, w: '100%', h: 0.9,
  fill: { color: DARK_BLUE }
});
slide5.addText('주요 이슈 및 리스크', {
  x: 0.3, y: 0.1, w: 12.7, h: 0.7,
  fontSize: 24, bold: true, color: WHITE
});

const issues = [
  {
    no: '01',
    title: '법무팀 계약검토 지연 미결',
    team: '영업팀',
    severity: '중',
    severityColor: ORANGE,
    desc: '05/12 접수된 계약검토 2건이 법무팀 확인 대기 상태로 주말을 넘겼습니다.',
    action: '다음주 월요일 법무팀 우선 처리 요청 예정',
  },
  {
    no: '02',
    title: '재고 수량 불일치 2건',
    team: '운영팀',
    severity: '고',
    severityColor: RED,
    desc: '05/14 발견된 재고 수량 불일치 — 입고 처리 시점 기준 불명확으로 원인 조사 중.',
    action: '입고 처리 담당자 확인 중 / 운영프로세스 점검 필요',
  },
  {
    no: '03',
    title: '공급업체 미회신 (B·C)',
    team: '운영팀',
    severity: '중',
    severityColor: ORANGE,
    desc: '발주처리 관련 공급업체 B, C로부터 2건 회신 미수신.',
    action: '다음 주 초 직접 연락 팔로업 진행',
  },
  {
    no: '04',
    title: '긴급 견적 회신 기한',
    team: '영업팀',
    severity: '고',
    severityColor: RED,
    desc: '05/15 접수된 긴급 견적 1건 — 월요일 오전 10시까지 회신 필수.',
    action: '담당자 사전 준비 완료 확인 요청',
  },
];

issues.forEach((issue, i) => {
  const yBase = 1.05 + i * 1.5;
  // severity badge
  slide5.addShape(prs.ShapeType.rect, {
    x: 0.3, y: yBase, w: 0.55, h: 1.3,
    fill: { color: issue.severityColor },
    line: { color: issue.severityColor }
  });
  slide5.addText(issue.no, {
    x: 0.3, y: yBase + 0.1, w: 0.55, h: 0.5,
    fontSize: 16, bold: true, color: WHITE, align: 'center'
  });
  slide5.addText(issue.severity, {
    x: 0.3, y: yBase + 0.65, w: 0.55, h: 0.5,
    fontSize: 13, bold: true, color: WHITE, align: 'center'
  });

  // Content box
  slide5.addShape(prs.ShapeType.rect, {
    x: 0.95, y: yBase, w: 12.05, h: 1.3,
    fill: { color: LIGHT_GRAY },
    line: { color: issue.severityColor, width: 1 }
  });
  slide5.addText(`[${issue.team}] ${issue.title}`, {
    x: 1.05, y: yBase + 0.05, w: 11.8, h: 0.4,
    fontSize: 13, bold: true, color: DARK_BLUE
  });
  slide5.addText(issue.desc, {
    x: 1.05, y: yBase + 0.45, w: 11.8, h: 0.4,
    fontSize: 11, color: DARK_GRAY
  });
  slide5.addText(`→ 조치: ${issue.action}`, {
    x: 1.05, y: yBase + 0.85, w: 11.8, h: 0.35,
    fontSize: 11, color: issue.severityColor, bold: true
  });
});

// ─────────────────────────────────────────────
// Slide 6: 다음 주 액션 아이템
// ─────────────────────────────────────────────
let slide6 = prs.addSlide();

slide6.addShape(prs.ShapeType.rect, {
  x: 0, y: 0, w: '100%', h: 0.9,
  fill: { color: DARK_BLUE }
});
slide6.addText('다음 주 액션 아이템', {
  x: 0.3, y: 0.1, w: 12.7, h: 0.7,
  fontSize: 24, bold: true, color: WHITE
});

const actions = [
  { priority: '긴급', color: RED, team: '영업팀', item: '긴급 견적 1건 월요일 오전 10시까지 고객 회신', deadline: '05/18 (월) 10:00' },
  { priority: '긴급', color: RED, team: '영업팀', item: '법무팀 계약검토 2건 처리 요청 및 결과 확인', deadline: '05/18 (월)' },
  { priority: '높음', color: ORANGE, team: '운영팀', item: '재고 수량 불일치 2건 원인 파악 및 시스템 수정', deadline: '05/19 (화)' },
  { priority: '높음', color: ORANGE, team: '운영팀', item: '공급업체 B·C 미회신 건 직접 연락 및 확인', deadline: '05/18 (월)' },
  { priority: '보통', color: ACCENT_BLUE, team: '운영팀', item: '공급업체 A 납기 변경(05/27) 반영된 재고계획 수정', deadline: '05/20 (수)' },
  { priority: '보통', color: ACCENT_BLUE, team: '영업팀', item: '해외 고객 문의 응대 프로세스 점검 및 대응 매뉴얼 업데이트', deadline: '05/21 (목)' },
];

// table headers
const actionTableData = [
  [
    { text: '우선순위', options: { bold: true, color: WHITE, fill: DARK_BLUE, align: 'center' } },
    { text: '담당팀', options: { bold: true, color: WHITE, fill: DARK_BLUE, align: 'center' } },
    { text: '액션 아이템', options: { bold: true, color: WHITE, fill: DARK_BLUE, align: 'center' } },
    { text: '기한', options: { bold: true, color: WHITE, fill: DARK_BLUE, align: 'center' } },
  ],
  ...actions.map(a => [
    { text: a.priority, options: { bold: true, color: a.color, align: 'center', fill: 'FAFAFA' } },
    { text: a.team, options: { align: 'center', fill: 'FAFAFA' } },
    { text: a.item, options: { align: 'left', fill: 'FAFAFA' } },
    { text: a.deadline, options: { align: 'center', color: a.priority === '긴급' ? RED : DARK_GRAY, bold: a.priority === '긴급', fill: 'FAFAFA' } },
  ])
];

slide6.addTable(actionTableData, {
  x: 0.3, y: 1.05, w: 12.7, h: 5.5,
  fontSize: 12,
  border: { type: 'solid', color: 'CCCCCC', pt: 0.5 },
  rowH: 0.76,
  autoPage: false,
  align: 'center',
  valign: 'middle',
  colW: [1.3, 1.4, 7.5, 2.5],
});

// ─────────────────────────────────────────────
// Slide 7: 마무리 슬라이드
// ─────────────────────────────────────────────
let slide7 = prs.addSlide();

slide7.addShape(prs.ShapeType.rect, {
  x: 0, y: 0, w: '100%', h: '100%',
  fill: { color: DARK_BLUE }
});
slide7.addShape(prs.ShapeType.rect, {
  x: 0, y: 3.0, w: '100%', h: 0.08,
  fill: { color: ACCENT_BLUE }
});

slide7.addText('주간 운영 보고', {
  x: 0.5, y: 1.2, w: 12.3, h: 1.0,
  fontSize: 36, bold: true, color: WHITE, align: 'center'
});
slide7.addText('2026년 5월 2주차 보고 완료', {
  x: 0.5, y: 2.3, w: 12.3, h: 0.6,
  fontSize: 20, color: LIGHT_BLUE, align: 'center'
});
slide7.addText('문의사항은 담당 팀장에게 연락 바랍니다.', {
  x: 0.5, y: 3.5, w: 12.3, h: 0.5,
  fontSize: 16, color: LIGHT_BLUE, align: 'center'
});
slide7.addText('감사합니다', {
  x: 0.5, y: 4.5, w: 12.3, h: 0.8,
  fontSize: 28, bold: true, color: WHITE, align: 'center'
});

// ─────────────────────────────────────────────
// Save
// ─────────────────────────────────────────────
prs.writeFile({ fileName: 'C:\\Users\\kimwoss\\Desktop\\day1\\eval_simple_base.pptx' })
  .then(() => console.log('PPTX saved: eval_simple_base.pptx'))
  .catch(err => console.error('Error:', err));
