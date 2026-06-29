// -*- coding: utf-8 -*-
const pptxgen = require("pptxgenjs");
const fs = require("fs");

// ── Palette ────────────────────────────────────────────────────
const C = {
  navy:     "1B3A5C",
  dkBlue:   "2C5F8A",
  midBlue:  "4A90C4",
  ltBlue:   "D6E6F5",
  paleBlue: "EBF2FA",
  accent:   "3B7DD8",
  white:    "FFFFFF",
  offWhite: "F7F9FC",
  black:    "1A1A1A",
  gray:     "6B7B8D",
  ltGray:   "E8ECF0",
  green:    "2E7D32",
  red:      "C62828",
  orange:   "E65100",
};
const FONT = "맑은 고딕";

// ── Data from weekly_ops.csv ───────────────────────────────────
const csv = [
  { date:"04/20", dow:"월", team:"물류운영", cat:"수출서류",  total:42, done:39, delay:3, err:1, issue:2, note:"선적서류 보완 요청 증가" },
  { date:"04/20", dow:"월", team:"물류운영", cat:"통관대응",  total:31, done:29, delay:2, err:0, issue:1, note:"오전 통관 문의 집중" },
  { date:"04/21", dow:"화", team:"물류운영", cat:"수출서류",  total:45, done:41, delay:4, err:2, issue:3, note:"거래처 코드 불일치 2건 발생" },
  { date:"04/21", dow:"화", team:"영업지원", cat:"견적대응",  total:28, done:27, delay:1, err:0, issue:2, note:"단가 확인 요청 증가" },
  { date:"04/22", dow:"수", team:"영업지원", cat:"계약검토",  total:19, done:17, delay:2, err:1, issue:1, note:"계약 조건 확인 지연" },
  { date:"04/22", dow:"수", team:"재고관리", cat:"재고확인",  total:36, done:35, delay:1, err:0, issue:0, note:"특이사항 없음" },
  { date:"04/23", dow:"목", team:"재고관리", cat:"입출고확인",total:40, done:36, delay:4, err:1, issue:2, note:"입고 예정일 변경 문의" },
  { date:"04/23", dow:"목", team:"물류운영", cat:"통관대응",  total:33, done:30, delay:3, err:1, issue:2, note:"HS 코드 재확인 필요" },
  { date:"04/24", dow:"금", team:"영업지원", cat:"견적대응",  total:30, done:28, delay:2, err:0, issue:3, note:"긴급 견적 요청 3건" },
  { date:"04/24", dow:"금", team:"재고관리", cat:"재고확인",  total:38, done:34, delay:4, err:2, issue:1, note:"재고 수량 불일치 확인 필요" },
];

// ── Aggregations ───────────────────────────────────────────────
const totalTasks = csv.reduce((s,r)=>s+r.total, 0);
const totalDone  = csv.reduce((s,r)=>s+r.done, 0);
const totalDelay = csv.reduce((s,r)=>s+r.delay, 0);
const totalErr   = csv.reduce((s,r)=>s+r.err, 0);
const completionRate = ((totalDone / totalTasks) * 100).toFixed(1);

const dailyTotals = {};
const dailyDone = {};
csv.forEach(r => {
  const k = r.date + " " + r.dow;
  dailyTotals[k] = (dailyTotals[k]||0) + r.total;
  dailyDone[k]   = (dailyDone[k]||0)   + r.done;
});

const maxDay = Object.entries(dailyTotals).sort((a,b)=>b[1]-a[1])[0];
const catTotals = {};
csv.forEach(r => { catTotals[r.cat] = (catTotals[r.cat]||0) + r.total; });
const maxCat = Object.entries(catTotals).sort((a,b)=>b[1]-a[1])[0];

// ── Presentation setup ─────────────────────────────────────────
const pres = new pptxgen();
pres.defineLayout({ name:"A4_PORT", width: 7.5, height: 11.6 });
pres.layout = "A4_PORT";
pres.author = "운영팀";
pres.title = "주간 운영 보고서 2026 W17";

const slide = pres.addSlide();
slide.background = { color: C.white };

const LM = 0.4;
const RM = 0.4;
const CW = 7.5 - LM - RM;
let Y = 0;

// ── Helpers ────────────────────────────────────────────────────
function secNum(num, x, y) {
  slide.addShape(pres.shapes.OVAL, {
    x, y: y + 0.02, w: 0.32, h: 0.32,
    fill: { color: C.navy }
  });
  slide.addText(num, {
    x, y: y + 0.02, w: 0.32, h: 0.32,
    fontSize: 11, fontFace: FONT, color: C.white,
    bold: true, align: "center", valign: "middle", margin: 0
  });
}

function sectionTitle(num, titleKR, subtitleEN, y) {
  secNum(num, LM, y);
  slide.addText(titleKR, {
    x: LM + 0.38, y, w: 4, h: 0.36,
    fontSize: 13, fontFace: FONT, color: C.navy,
    bold: true, valign: "middle", margin: 0
  });
  slide.addText(subtitleEN, {
    x: LM + 0.38, y: y + 0.28, w: 4, h: 0.22,
    fontSize: 7.5, fontFace: FONT, color: C.gray,
    margin: 0
  });
}

// ═══════════════════════════════════════════════════════════════
// HEADER BANNER
// ═══════════════════════════════════════════════════════════════
slide.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 7.5, h: 0.75,
  fill: { color: C.navy }
});
slide.addText("주간 운영 보고서", {
  x: LM, y: 0.06, w: CW, h: 0.42,
  fontSize: 22, fontFace: FONT, color: C.white,
  bold: true, align: "center", valign: "middle", margin: 0
});
slide.addText("Weekly Operations Report  ·  2026년 4월 20일 – 24일 (W17)", {
  x: LM, y: 0.48, w: CW, h: 0.22,
  fontSize: 8.5, fontFace: FONT, color: C.ltBlue,
  align: "center", margin: 0
});
Y = 0.85;

// ═══════════════════════════════════════════════════════════════
// KPI CARDS (4 across)
// ═══════════════════════════════════════════════════════════════
const kpiW = (CW - 0.24) / 4;
const kpis = [
  { label: "총 처리건수",   value: `${totalTasks} 건`,               sub: `완료율 ${completionRate}%` },
  { label: "총 완료건수",   value: `${totalDone} 건`,                sub: `지연 ${totalDelay}건 포함` },
  { label: "총 지연/오류",  value: `${totalDelay} / ${totalErr} 건`, sub: "지연 / 오류" },
  { label: "최다 카테고리", value: maxCat[0],                        sub: `총 ${maxCat[1]}건` },
];
kpis.forEach((k, i) => {
  const kx = LM + i * (kpiW + 0.08);
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: kx, y: Y, w: kpiW, h: 0.7,
    fill: { color: C.paleBlue }, rectRadius: 0.06,
  });
  slide.addText(k.label, {
    x: kx, y: Y + 0.06, w: kpiW, h: 0.18,
    fontSize: 7, fontFace: FONT, color: C.gray,
    align: "center", margin: 0
  });
  slide.addText(k.value, {
    x: kx, y: Y + 0.22, w: kpiW, h: 0.26,
    fontSize: 13, fontFace: FONT, color: C.navy,
    bold: true, align: "center", margin: 0
  });
  slide.addText(k.sub, {
    x: kx, y: Y + 0.48, w: kpiW, h: 0.16,
    fontSize: 6.5, fontFace: FONT, color: C.gray,
    align: "center", margin: 0
  });
});
Y += 0.82;

// ═══════════════════════════════════════════════════════════════
// SECTION 01 — 일자별 운영 현황
// ═══════════════════════════════════════════════════════════════
sectionTitle("01", "일자별 운영 현황", "Daily Activity Log · 5일 / 10개 카테고리", Y);
Y += 0.5;

const tblHeader = [
  { text:"일자",     options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"팀",       options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"카테고리",  options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"총/완료",   options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"지연",     options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"오류",     options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"이슈",     options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"주요 사항", options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"left",   valign:"middle" }},
];

const tblRows = [];
let prevDate = "";
csv.forEach((r, i) => {
  const bg = i % 2 === 0 ? C.offWhite : C.white;
  const dateCell = r.date !== prevDate ? `${r.date} (${r.dow})` : "";
  prevDate = r.date;
  const cOpt = (align="center") => ({ fontSize: 7, fontFace: FONT, color: C.black, fill: { color: bg }, align, valign: "middle" });
  const delayColor = r.delay >= 3 ? C.orange : C.black;
  const errColor   = r.err >= 2 ? C.red : C.black;
  tblRows.push([
    { text: dateCell,                 options: { ...cOpt("center"), bold: dateCell !== "" }},
    { text: r.team,                   options: cOpt("center") },
    { text: r.cat,                    options: cOpt("center") },
    { text: `${r.total} / ${r.done}`, options: cOpt("center") },
    { text: String(r.delay),          options: { ...cOpt("center"), color: delayColor, bold: r.delay >= 3 }},
    { text: String(r.err),            options: { ...cOpt("center"), color: errColor,   bold: r.err >= 2 }},
    { text: String(r.issue),          options: cOpt("center") },
    { text: r.note,                   options: { ...cOpt("left"), fontSize: 6.5 }},
  ]);
});

slide.addTable([tblHeader, ...tblRows], {
  x: LM, y: Y, w: CW,
  colW: [0.7, 0.6, 0.65, 0.6, 0.4, 0.4, 0.4, 2.95],
  rowH: [0.24, ...Array(10).fill(0.24)],
  border: { type:"solid", pt: 0.5, color: C.ltGray },
  margin: [2, 4, 2, 4],
});
Y += 0.24 + 10 * 0.24 + 0.12;

// ═══════════════════════════════════════════════════════════════
// SECTION 02 — 일별 처리 부하
// ═══════════════════════════════════════════════════════════════
sectionTitle("02", "일별 처리 부하", "Daily Load Pattern · 처리량 / 완료량 추이", Y);
Y += 0.52;

const dayLabels = Object.keys(dailyTotals);
const dayVals   = Object.values(dailyTotals);
const doneVals  = Object.values(dailyDone);

slide.addChart(pres.charts.BAR, [
  { name: "처리", labels: dayLabels, values: dayVals },
  { name: "완료", labels: dayLabels, values: doneVals },
], {
  x: LM, y: Y, w: CW, h: 1.55,
  barDir: "col",
  barGrouping: "clustered",
  chartColors: [C.midBlue, C.ltBlue],
  chartArea: { fill: { color: C.white }, roundedCorners: true },
  catAxisLabelColor: C.gray, catAxisLabelFontSize: 7, catAxisLabelFontFace: FONT,
  valAxisLabelColor: C.gray, valAxisLabelFontSize: 7,
  valGridLine: { color: C.ltGray, size: 0.5 },
  catGridLine: { style: "none" },
  showValue: true, dataLabelPosition: "outEnd", dataLabelColor: C.navy,
  dataLabelFontSize: 7, dataLabelFontFace: FONT,
  showLegend: true, legendPos: "b", legendFontSize: 7, legendColor: C.gray,
});
Y += 1.65;

// ═══════════════════════════════════════════════════════════════
// SECTION 03 — 이번 주 운영 메모 요약 (memo.txt 기반)
// ═══════════════════════════════════════════════════════════════
sectionTitle("03", "운영 메모 요약", "Operational Memo · 주요 이슈 및 특이사항", Y);
Y += 0.5;

const memoItems = [
  { icon: "▲", text: "월요일: 오전 통관 문의 집중 → 물류운영팀 응답 지연 발생", color: C.orange },
  { icon: "▲", text: "화요일: 수출서류 처리 중 거래처 코드 불일치 2건 → 사전 코드 확인 절차 필요", color: C.orange },
  { icon: "▲", text: "수요일: 계약검토 2건 법무 확인 대기 → 금요일 오전까지 회신 미수신", color: C.orange },
  { icon: "▲", text: "목요일: 입고 예정일 변경 문의 증가 + HS 코드 재확인 필요건 발생 (반복 위험)", color: C.orange },
  { icon: "▲", text: "금요일: 긴급 견적 3건 접수 (1건 월요일 오전 필수 회신) + 재고 수량 불일치 2건", color: C.red },
];

slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x: LM, y: Y, w: CW, h: memoItems.length * 0.30 + 0.12,
  fill: { color: C.paleBlue }, rectRadius: 0.06,
});
memoItems.forEach((ins, i) => {
  const iy = Y + 0.08 + i * 0.30;
  slide.addText(ins.icon, {
    x: LM + 0.1, y: iy, w: 0.22, h: 0.24,
    fontSize: 9, fontFace: FONT, color: ins.color,
    bold: true, align: "center", valign: "middle", margin: 0
  });
  slide.addText(ins.text, {
    x: LM + 0.34, y: iy, w: CW - 0.46, h: 0.24,
    fontSize: 7.5, fontFace: FONT, color: C.black,
    valign: "middle", margin: 0
  });
});
Y += memoItems.length * 0.30 + 0.24;

// ═══════════════════════════════════════════════════════════════
// SECTION 04 — 다음 주 중점 조치사항
// ═══════════════════════════════════════════════════════════════
sectionTitle("04", "다음 주 중점 조치사항", "Next Week Priorities · 후속 조치 및 점검 항목", Y);
Y += 0.5;

const actions = [
  {
    priority: "긴급",
    priColor: C.red,
    item: "긴급 견적 회신 (월요일 오전)",
    owner: "영업지원팀",
    detail: "04.24 접수 긴급 견적 1건 — 월요일 오전 필수 회신. 나머지 2건 화요일까지 처리.",
  },
  {
    priority: "높음",
    priColor: C.orange,
    item: "거래처 코드 검증 절차 수립",
    owner: "물류운영팀",
    detail: "수출서류 처리 전 거래처 코드 사전 검증 단계 도입 — 불일치 2건 반복 방지.",
  },
  {
    priority: "높음",
    priColor: C.orange,
    item: "HS 코드 체크리스트 보완",
    owner: "물류운영팀",
    detail: "통관 전 HS 코드 재확인 체크리스트 항목 추가 — 반복 발생 방지.",
  },
  {
    priority: "보통",
    priColor: C.accent,
    item: "재고 수량 불일치 원인 점검",
    owner: "재고관리팀",
    detail: "입고 처리 시점 기준 재검토 및 시스템 입력 절차 개선.",
  },
  {
    priority: "보통",
    priColor: C.accent,
    item: "법무팀 계약검토 회신 팔로업",
    owner: "영업지원팀",
    detail: "04.22 요청 계약검토 2건 주초 팔로업 및 진행 현황 공유.",
  },
];

const actHeader = [
  { text:"우선순위", options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"조치 항목", options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"left",   valign:"middle" }},
  { text:"담당",     options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"center", valign:"middle" }},
  { text:"세부 내용", options:{ fontSize:7, fontFace:FONT, color:C.white, bold:true, fill:{color:C.navy}, align:"left",   valign:"middle" }},
];

const actRows = actions.map((a, i) => {
  const bg = i % 2 === 0 ? C.offWhite : C.white;
  return [
    { text: a.priority, options:{ fontSize:7, fontFace:FONT, color:a.priColor, bold:true, fill:{color:bg}, align:"center", valign:"middle" }},
    { text: a.item,     options:{ fontSize:7, fontFace:FONT, color:C.black,    bold:true, fill:{color:bg}, align:"left",   valign:"middle" }},
    { text: a.owner,    options:{ fontSize:7, fontFace:FONT, color:C.gray,              fill:{color:bg}, align:"center", valign:"middle" }},
    { text: a.detail,   options:{ fontSize:6.5, fontFace:FONT, color:C.black,           fill:{color:bg}, align:"left",   valign:"middle" }},
  ];
});

slide.addTable([actHeader, ...actRows], {
  x: LM, y: Y, w: CW,
  colW: [0.55, 1.6, 0.75, 3.8],
  rowH: [0.25, ...Array(actions.length).fill(0.27)],
  border: { type:"solid", pt: 0.5, color: C.ltGray },
  margin: [2, 4, 2, 4],
});
Y += 0.25 + actions.length * 0.27 + 0.2;

// ═══════════════════════════════════════════════════════════════
// FOOTER
// ═══════════════════════════════════════════════════════════════
slide.addShape(pres.shapes.LINE, {
  x: LM, y: 11.32, w: CW, h: 0,
  line: { color: C.ltGray, width: 0.5 }
});
slide.addText("주간 운영 보고서 · 2026년 W17 · 2026-04-20 ~ 04-24", {
  x: LM, y: 11.33, w: CW * 0.7, h: 0.2,
  fontSize: 6, fontFace: FONT, color: C.gray, margin: 0
});
slide.addText("1 / 1", {
  x: LM + CW * 0.7, y: 11.33, w: CW * 0.3, h: 0.2,
  fontSize: 6, fontFace: FONT, color: C.gray,
  align: "right", margin: 0
});

// ═══════════════════════════════════════════════════════════════
// SAVE
// ═══════════════════════════════════════════════════════════════
const outPath = "C:\\Users\\kimwoss\\Desktop\\day1\\주간운영보고_eval_base.pptx";
pres.writeFile({ fileName: outPath }).then(() => {
  console.log("Generated: " + outPath);
}).catch(err => {
  console.error("Error:", err);
  process.exit(1);
});
