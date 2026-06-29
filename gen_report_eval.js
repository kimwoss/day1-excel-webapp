const pptxgen = require("C:\\Users\\kimwoss\\Desktop\\day1\\node_modules\\pptxgenjs");

// ── Raw CSV data (mapped: total=total, done=completed, delay=overdue, err=errors, issue=customer_complaints) ──
const csv = [
  { date:"05/11", dow:"월", team:"영업팀", cat:"견적처리", total:25, done:23, delay:2, err:1, issue:1, remarks:"해외 고객 문의 집중" },
  { date:"05/11", dow:"월", team:"운영팀", cat:"발주처리", total:18, done:17, delay:1, err:0, issue:0, remarks:"정상 처리" },
  { date:"05/12", dow:"화", team:"영업팀", cat:"계약검토", total:12, done:10, delay:2, err:1, issue:2, remarks:"법무 확인 지연" },
  { date:"05/12", dow:"화", team:"운영팀", cat:"재고확인", total:30, done:29, delay:1, err:0, issue:0, remarks:"특이사항 없음" },
  { date:"05/13", dow:"수", team:"운영팀", cat:"발주처리", total:22, done:20, delay:2, err:1, issue:1, remarks:"공급업체 납기 변경" },
  { date:"05/13", dow:"수", team:"영업팀", cat:"견적처리", total:28, done:26, delay:2, err:0, issue:2, remarks:"긴급 견적 2건 접수" },
  { date:"05/14", dow:"목", team:"운영팀", cat:"재고확인", total:35, done:32, delay:3, err:2, issue:1, remarks:"수량 불일치 2건 발견" },
  { date:"05/14", dow:"목", team:"영업팀", cat:"계약검토", total:10, done:9,  delay:1, err:0, issue:1, remarks:"표준 계약서 검토" },
  { date:"05/15", dow:"금", team:"영업팀", cat:"견적처리", total:20, done:19, delay:1, err:0, issue:1, remarks:"주말 긴급 견적 1건 (월요일 회신)" },
  { date:"05/15", dow:"금", team:"운영팀", cat:"발주처리", total:15, done:13, delay:2, err:1, issue:0, remarks:"공급업체 미회신 2건" },
];

// ── Compute KPIs ──
const totalTasks     = csv.reduce((s,r) => s + r.total, 0);
const totalDone      = csv.reduce((s,r) => s + r.done, 0);
const totalDelay     = csv.reduce((s,r) => s + r.delay, 0);
const totalErrors    = csv.reduce((s,r) => s + r.err, 0);
const totalIssues    = csv.reduce((s,r) => s + r.issue, 0);
const completionRate = ((totalDone / totalTasks) * 100).toFixed(1);

// Daily aggregates
const dayOrder = ["05/11 월","05/12 화","05/13 수","05/14 목","05/15 금"];
const dailyTotals = {};
const dailyDone   = {};
csv.forEach(r => {
  const k = r.date + " " + r.dow;
  dailyTotals[k] = (dailyTotals[k] || 0) + r.total;
  dailyDone[k]   = (dailyDone[k]   || 0) + r.done;
});
const dayLabels = dayOrder;
const dayVals   = dayOrder.map(k => dailyTotals[k]);
const doneVals  = dayOrder.map(k => dailyDone[k]);
const dailyAvg  = (totalTasks / 5).toFixed(1);

const maxDayEntry = dayOrder.reduce((a, b) => dailyTotals[a] >= dailyTotals[b] ? a : b);
const minDayEntry = dayOrder.reduce((a, b) => dailyTotals[a] <= dailyTotals[b] ? a : b);

// Category breakdown
const catTotals = {};
const catErrors = {};
csv.forEach(r => {
  catTotals[r.cat] = (catTotals[r.cat] || 0) + r.total;
  catErrors[r.cat] = (catErrors[r.cat] || 0) + r.err;
});
const maxCat = Object.entries(catTotals).sort((a,b) => b[1]-a[1])[0];

// KPIs
const kpis = [
  { label:"총 처리 건수",   value: totalTasks + "건",   sub: "완료율 " + completionRate + "%" },
  { label:"일 평균 처리",   value: dailyAvg + "건",     sub: "5일 평균" },
  { label:"최다 처리일",    value: maxDayEntry,          sub: dailyTotals[maxDayEntry] + "건 처리" },
  { label:"최다 카테고리",  value: maxCat[0],            sub: maxCat[1] + "건" },
];

// ── Design System ──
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

// ── Build Presentation ──
const pres = new pptxgen();
pres.defineLayout({ name: "A4_PORT", width: 7.5, height: 11.6 });
pres.layout = "A4_PORT";

const slide = pres.addSlide();
const LM = 0.4;
const CW = 7.5 - 0.8;
let Y = 0;

// ── HEADER BANNER ──
slide.addShape(pres.ShapeType.rect, {
  x: 0, y: 0, w: 7.5, h: 0.75,
  fill: { color: C.navy }
});
slide.addText("주간 운영 보고서", {
  x: LM, y: 0, w: 5, h: 0.75,
  fontSize: 20, fontFace: FONT, color: C.white, bold: true,
  valign: "middle", margin: 0
});
slide.addText("2026년 5월 2주차 (05/11 ~ 05/15)", {
  x: LM + 3.5, y: 0, w: 3.2, h: 0.75,
  fontSize: 9, fontFace: FONT, color: "A8C4E0",
  align: "right", valign: "middle", margin: 0
});
Y = 0.85;

// ── KPI CARDS ──
const kpiW = (CW - 0.24) / 4;
kpis.forEach((k, i) => {
  const kx = LM + i * (kpiW + 0.08);
  slide.addShape(pres.ShapeType.roundRect, {
    x: kx, y: Y, w: kpiW, h: 0.70,
    fill: { color: C.paleBlue }, rectRadius: 0.06
  });
  slide.addText(k.label, {
    x: kx, y: Y + 0.06, w: kpiW, h: 0.18,
    fontSize: 7, fontFace: FONT, color: C.gray, align: "center", margin: 0
  });
  slide.addText(k.value, {
    x: kx, y: Y + 0.22, w: kpiW, h: 0.26,
    fontSize: 13, fontFace: FONT, color: C.navy, bold: true, align: "center", margin: 0
  });
  slide.addText(k.sub, {
    x: kx, y: Y + 0.50, w: kpiW, h: 0.16,
    fontSize: 6.5, fontFace: FONT, color: C.gray, align: "center", margin: 0
  });
});
Y += 0.82;

// ── Helpers ──
function secNum(num, x, y) {
  slide.addShape(pres.ShapeType.ellipse, {
    x, y: y + 0.02, w: 0.32, h: 0.32,
    fill: { color: C.navy }
  });
  slide.addText(num, {
    x, y: y + 0.02, w: 0.32, h: 0.32,
    fontSize: 11, fontFace: FONT, color: C.white, bold: true,
    align: "center", valign: "middle", margin: 0
  });
}

function sectionTitle(num, titleKR, subtitleEN, y) {
  secNum(num, LM, y);
  slide.addText(titleKR, {
    x: LM + 0.38, y, w: 4, h: 0.36,
    fontSize: 13, fontFace: FONT, color: C.navy, bold: true,
    valign: "middle", margin: 0
  });
  slide.addText(subtitleEN, {
    x: LM + 0.38, y: y + 0.28, w: 4, h: 0.22,
    fontSize: 7.5, fontFace: FONT, color: C.gray, margin: 0
  });
}

// ── SECTION 01: Data Table ──
sectionTitle("01", "일자별 운영 현황", "Daily Operations Summary", Y);
Y += 0.50;

const hdr01 = ["일자", "팀", "카테고리", "총/완료", "지연", "오류", "이슈", "주요사항"];
const colW01 = [0.55, 0.60, 0.75, 0.60, 0.40, 0.40, 0.40, 3.00];

let hx = LM;
hdr01.forEach((h, i) => {
  slide.addShape(pres.ShapeType.rect, {
    x: hx, y: Y, w: colW01[i], h: 0.24,
    fill: { color: C.navy }
  });
  slide.addText(h, {
    x: hx, y: Y, w: colW01[i], h: 0.24,
    fontSize: 7, fontFace: FONT, color: C.white, bold: true,
    align: "center", valign: "middle", margin: 0
  });
  hx += colW01[i];
});
Y += 0.24;

csv.forEach((r, idx) => {
  const bg = idx % 2 === 0 ? C.white : C.offWhite;
  const delayColor = r.delay >= 3 ? C.orange : C.black;
  const errColor   = r.err   >= 2 ? C.red    : C.black;
  const cells = [
    { text: r.date + " " + r.dow, color: C.black },
    { text: r.team, color: C.black },
    { text: r.cat, color: C.black },
    { text: r.total + "/" + r.done, color: C.black },
    { text: String(r.delay), color: delayColor },
    { text: String(r.err), color: errColor },
    { text: String(r.issue), color: C.black },
    { text: r.remarks, color: C.black },
  ];
  let cx = LM;
  cells.forEach((c, i) => {
    slide.addShape(pres.ShapeType.rect, {
      x: cx, y: Y, w: colW01[i], h: 0.24,
      fill: { color: bg },
      line: { color: C.ltGray, width: 0.5 }
    });
    slide.addText(c.text, {
      x: cx, y: Y, w: colW01[i], h: 0.24,
      fontSize: 6.5, fontFace: FONT, color: c.color,
      align: (i >= 4 && i <= 6) ? "center" : "left",
      valign: "middle", margin: [0, 2, 0, 2]
    });
    cx += colW01[i];
  });
  Y += 0.24;
});
Y += 0.14;

// ── SECTION 02: Bar Chart ──
sectionTitle("02", "일별 처리 부하", "Daily Workload Distribution", Y);
Y += 0.52;

slide.addChart(pres.ChartType.bar, [
  { name:"처리", labels: dayLabels, values: dayVals },
  { name:"완료", labels: dayLabels, values: doneVals },
], {
  x: LM, y: Y, w: CW, h: 1.50,
  barDir: "col", barGrouping: "clustered",
  chartColors: [C.midBlue, C.ltBlue],
  chartArea: { fill: { color: C.white }, roundedCorners: true },
  catAxisLabelFontSize: 7, catAxisLabelFontFace: FONT, catAxisLabelColor: C.gray,
  valAxisLabelFontSize: 7,
  valGridLine: { color: C.ltGray, size: 0.5 },
  showValue: true, dataLabelFontSize: 7, dataLabelFontFace: FONT, dataLabelColor: C.navy,
  showLegend: true, legendPos: "b", legendFontSize: 7, legendColor: C.gray,
});
Y += 1.62;

// ── SECTION 03: Insight Box ──
sectionTitle("03", "운영 인사이트", "Key Operational Insights", Y);
Y += 0.50;

const worstDay = dayOrder.reduce((a, b) => {
  const ra = dailyDone[a] / dailyTotals[a];
  const rb = dailyDone[b] / dailyTotals[b];
  return ra <= rb ? a : b;
});
const worstRate = ((dailyDone[worstDay] / dailyTotals[worstDay]) * 100).toFixed(1);

const catErrorRates = Object.entries(catErrors).map(([cat, errs]) => ({
  cat, rate: errs / catTotals[cat]
}));
const worstCat = catErrorRates.sort((a,b) => b.rate - a.rate)[0];
const overallErrRate = ((totalErrors / totalTasks) * 100).toFixed(1);
const catErrRatePct = (worstCat.rate * 100).toFixed(1);

const insights = [
  { icon:"✓", text:"완료율 " + completionRate + "% 달성 — 전체 " + totalTasks + "건 중 " + totalDone + "건 완료, 운영 안정성 유지", color: C.green },
  { icon:"✓", text:maxDayEntry + " 최다 처리 (" + dailyTotals[maxDayEntry] + "건) — 긴급 견적 포함 고부하 속 완료율 " + ((dailyDone[maxDayEntry]/dailyTotals[maxDayEntry])*100).toFixed(1) + "% 유지", color: C.green },
  { icon:"▲", text:worstDay + " 완료율 " + worstRate + "% — 가장 낮은 완료율, 재고 불일치·법무 대기 복합 원인", color: C.orange },
  { icon:"▲", text:worstCat.cat + " 오류율 " + catErrRatePct + "% (전체 평균 " + overallErrRate + "%) — 입고 처리 기준 불명확, 점검 필요", color: C.orange },
];

slide.addShape(pres.ShapeType.roundRect, {
  x: LM, y: Y, w: CW, h: insights.length * 0.32 + 0.12,
  fill: { color: C.paleBlue }, rectRadius: 0.06
});
insights.forEach((ins, i) => {
  const iy = Y + 0.08 + i * 0.32;
  slide.addText(ins.icon, {
    x: LM + 0.12, y: iy, w: 0.22, h: 0.26,
    fontSize: 10, fontFace: FONT, color: ins.color, bold: true,
    align: "center", valign: "middle", margin: 0
  });
  slide.addText(ins.text, {
    x: LM + 0.36, y: iy, w: CW - 0.48, h: 0.26,
    fontSize: 8, fontFace: FONT, color: C.black,
    valign: "middle", margin: 0
  });
});
Y += insights.length * 0.32 + 0.24;

// ── SECTION 04: Action Items ──
sectionTitle("04", "다음 주 조치사항", "Next Week Action Items", Y);
Y += 0.50;

const actions = [
  { priority:"긴급", item:"주말 긴급 견적 회신", team:"영업팀", detail:"월요일 오전 10시까지 해외 고객 회신 필수" },
  { priority:"높음", item:"공급업체 B·C 팔로업", team:"운영팀", detail:"미회신 2건 — 주 초 즉시 연락 및 납기 확인" },
  { priority:"높음", item:"재고 불일치 원인 조사", team:"운영팀", detail:"입고 처리 시점 기준 불명확 → 담당자 확인 후 프로세스 정비" },
  { priority:"보통", item:"계약검토 법무 회신 확인", team:"영업팀", detail:"05/12 접수 2건 금요일 회신 미수신 → 법무팀 재요청" },
  { priority:"보통", item:"공급업체 A 납기 변경 반영", team:"운영팀", detail:"05/20→05/27 변경 건 전사 일정 업데이트 완료 여부 확인" },
];

const hdr04 = ["우선순위", "조치 항목", "담당팀", "세부 내용"];
const colW04 = [0.60, 1.60, 0.75, 3.75];
const priorityColor = { "긴급": C.red, "높음": C.orange, "보통": C.accent };

let hx4 = LM;
hdr04.forEach((h, i) => {
  slide.addShape(pres.ShapeType.rect, {
    x: hx4, y: Y, w: colW04[i], h: 0.25,
    fill: { color: C.navy }
  });
  slide.addText(h, {
    x: hx4, y: Y, w: colW04[i], h: 0.25,
    fontSize: 7, fontFace: FONT, color: C.white, bold: true,
    align: "center", valign: "middle", margin: 0
  });
  hx4 += colW04[i];
});
Y += 0.25;

actions.forEach((a, idx) => {
  const bg = idx % 2 === 0 ? C.white : C.offWhite;
  const cells = [
    { text: a.priority, color: priorityColor[a.priority] || C.black, bold: true },
    { text: a.item,     color: C.black, bold: false },
    { text: a.team,     color: C.black, bold: false },
    { text: a.detail,   color: C.black, bold: false },
  ];
  let cx4 = LM;
  cells.forEach((c, i) => {
    slide.addShape(pres.ShapeType.rect, {
      x: cx4, y: Y, w: colW04[i], h: 0.24,
      fill: { color: bg },
      line: { color: C.ltGray, width: 0.5 }
    });
    slide.addText(c.text, {
      x: cx4, y: Y, w: colW04[i], h: 0.24,
      fontSize: 6.5, fontFace: FONT, color: c.color, bold: c.bold,
      align: i === 0 ? "center" : "left",
      valign: "middle", margin: [0, 2, 0, 2]
    });
    cx4 += colW04[i];
  });
  Y += 0.24;
});
Y += 0.10;

// ── FOOTER ──
if (Y > 11.32) {
  console.warn("WARNING: Y=" + Y.toFixed(2) + " may cause footer overlap.");
}
const footerY = Math.min(Y, 11.28);
slide.addShape(pres.ShapeType.rect, {
  x: LM, y: footerY, w: CW, h: 0.01,
  fill: { color: "E8ECF0" }
});
slide.addText("주간 운영 보고서 | 2026년 5월 2주차 | 자동 생성", {
  x: LM, y: footerY + 0.02, w: CW, h: 0.18,
  fontSize: 6.5, fontFace: FONT, color: "6B7B8D",
  align: "center", margin: 0
});

// ── Save ──
const outPath = "C:\\Users\\kimwoss\\Desktop\\day1\\eval_simple_report.pptx";
pres.writeFile({ fileName: outPath })
  .then(() => {
    console.log("SUCCESS: Saved to " + outPath);
    console.log("Y_final=" + Y.toFixed(3));
    console.log("KPIs: totalTasks=" + totalTasks + " completionRate=" + completionRate + "% totalErrors=" + totalErrors + " totalDelay=" + totalDelay);
  })
  .catch(e => {
    console.error("ERROR:", e);
    process.exit(1);
  });

