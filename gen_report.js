"use strict";
const pptxgen = require("pptxgenjs");
const path    = require("path");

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

const csvRows = [
  { date:"04/20", dow:"월", team:"물류운영", cat:"수출서류",  total:42, done:39, delay:3, err:1, issue:2, notes:"선적서류 보완 요청 증가" },
  { date:"04/20", dow:"월", team:"물류운영", cat:"통관대응",  total:31, done:29, delay:2, err:0, issue:1, notes:"오전 통관 문의 집중" },
  { date:"04/21", dow:"화", team:"물류운영", cat:"수출서류",  total:45, done:41, delay:4, err:2, issue:3, notes:"거래처 코드 불일치 2건 발생" },
  { date:"04/21", dow:"화", team:"영업지원", cat:"견적대응",  total:28, done:27, delay:1, err:0, issue:2, notes:"단가 확인 요청 증가" },
  { date:"04/22", dow:"수", team:"영업지원", cat:"계약검토",  total:19, done:17, delay:2, err:1, issue:1, notes:"계약 조건 확인 지연" },
  { date:"04/22", dow:"수", team:"재고관리", cat:"재고확인",  total:36, done:35, delay:1, err:0, issue:0, notes:"특이사항 없음" },
  { date:"04/23", dow:"목", team:"재고관리", cat:"입출고확인",total:40, done:36, delay:4, err:1, issue:2, notes:"입고 예정일 변경 문의" },
  { date:"04/23", dow:"목", team:"물류운영", cat:"통관대응",  total:33, done:30, delay:3, err:1, issue:2, notes:"HS 코드 재확인 필요" },
  { date:"04/24", dow:"금", team:"영업지원", cat:"견적대응",  total:30, done:28, delay:2, err:0, issue:3, notes:"긴급 견적 요청 3건" },
  { date:"04/24", dow:"금", team:"재고관리", cat:"재고확인",  total:38, done:34, delay:4, err:2, issue:1, notes:"재고 수량 불일치 확인 필요" },
];

const totalTasks     = csvRows.reduce((s,r)=>s+r.total, 0);
const totalDone      = csvRows.reduce((s,r)=>s+r.done,  0);
const totalDelay     = csvRows.reduce((s,r)=>s+r.delay, 0);
const totalErrors    = csvRows.reduce((s,r)=>s+r.err,   0);
const completionRate = ((totalDone / totalTasks) * 100).toFixed(1);
const dailyAvg       = (totalTasks / 5).toFixed(1);

const dailyMap = {};
csvRows.forEach(r => {
  const k = r.date + " " + r.dow;
  if (!dailyMap[k]) dailyMap[k] = { total:0, done:0 };
  dailyMap[k].total += r.total;
  dailyMap[k].done  += r.done;
});
const dayEntries = Object.entries(dailyMap);
const dayLabels  = dayEntries.map(([k])=>k);
const dayVals    = dayEntries.map(([,v])=>v.total);
const doneVals   = dayEntries.map(([,v])=>v.done);

const catTotals = {}, catErrors = {};
csvRows.forEach(r => {
  catTotals[r.cat] = (catTotals[r.cat]||0) + r.total;
  catErrors[r.cat] = (catErrors[r.cat]||0) + r.err;
});
const maxCat = Object.entries(catTotals).sort((a,b)=>b[1]-a[1])[0];
const overallErrRate = totalErrors / totalTasks;

const worstComp = dayEntries.reduce((worst, entry) => {
  const rate = entry[1].done / entry[1].total;
  return rate < worst[1].done / worst[1].total ? entry : worst;
});
const worstCompRate = ((worstComp[1].done / worstComp[1].total)*100).toFixed(1);

const actionItems = [
  { priority:"긴급", item:"긴급 견적 1건 회신",     team:"영업지원", detail:"금요일 접수 견적 — 월요일 오전까지 반드시 회신 필요" },
  { priority:"높음", item:"거래처 코드 확인 절차 정비", team:"물류운영", detail:"수출서류 코드 불일치 2건 재발 방지 — 사전 확인 프로세스 수립" },
  { priority:"높음", item:"HS 코드 재확인 처리",      team:"물류운영", detail:"목요일 통관대응 동일 유형 반복 가능성 — 코드 목록 검토" },
  { priority:"보통", item:"계약검토 법무 회신 확인",   team:"영업지원", detail:"수요일 대기 2건 — 법무팀 답변 수령 후 계약 진행" },
  { priority:"보통", item:"재고 수량 불일치 원인 규명", team:"재고관리", detail:"입고 처리 시점 차이 추정 — 입고 처리 프로세스 점검" },
];

function priColor(p) {
  if (p==="긴급") return C.red;
  if (p==="높음") return C.orange;
  return C.accent;
}

const pres = new pptxgen();
pres.defineLayout({ name:"A4_PORT", width:7.5, height:11.6 });
pres.layout = "A4_PORT";

const slide = pres.addSlide();
const LM = 0.4;
const CW = 7.5 - 0.8;
let Y = 0;

function secNum(num, x, y) {
  slide.addShape(pres.shapes.OVAL, { x, y:y+0.02, w:0.32, h:0.32, fill:{color:C.navy} });
  slide.addText(num, { x, y:y+0.02, w:0.32, h:0.32, fontSize:11, fontFace:FONT,
    color:C.white, bold:true, align:"center", valign:"middle", margin:0 });
}

function sectionTitle(num, titleKR, subtitleEN, y) {
  secNum(num, LM, y);
  slide.addText(titleKR, { x:LM+0.38, y, w:4, h:0.36, fontSize:13, fontFace:FONT,
    color:C.navy, bold:true, valign:"middle", margin:0 });
  slide.addText(subtitleEN, { x:LM+0.38, y:y+0.28, w:4, h:0.22, fontSize:7.5,
    fontFace:FONT, color:C.gray, margin:0 });
}

// HEADER
slide.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:7.5, h:0.75, fill:{color:C.navy} });
slide.addText("주간 운영 보고서", {
  x:LM, y:0, w:4, h:0.75, fontSize:18, fontFace:FONT,
  color:C.white, bold:true, valign:"middle", margin:0 });
slide.addText("Weekly Operations Report  |  2026년 4월 20일 ~ 24일", {
  x:LM, y:0.42, w:5, h:0.28, fontSize:8, fontFace:FONT, color:"A8C4E0", margin:0 });
slide.addText("물류운영 · 영업지원 · 재고관리", {
  x:4.5, y:0.14, w:2.6, h:0.22, fontSize:8, fontFace:FONT,
  color:"A8C4E0", align:"right", margin:0 });
slide.addText("보고일: 2026-04-24", {
  x:4.5, y:0.38, w:2.6, h:0.22, fontSize:7.5, fontFace:FONT,
  color:"A8C4E0", align:"right", margin:0 });
Y = 0.85;

// KPI CARDS
const kpis = [
  { label:"총 처리 건수", value:totalTasks+"건", sub:"완료율 "+completionRate+"%" },
  { label:"일평균 처리",  value:dailyAvg+"건",   sub:"주 5일 기준" },
  { label:"최다 처리일",  value:"04/20·21·23",   sub:"각 73건 (월·화·목)" },
  { label:"최다 카테고리",value:"수출서류",        sub:maxCat[1]+"건 처리" },
];
const kpiW = (CW - 0.24) / 4;
kpis.forEach((k, i) => {
  const kx = LM + i * (kpiW + 0.08);
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x:kx, y:Y, w:kpiW, h:0.70, fill:{color:C.paleBlue}, rectRadius:0.06 });
  slide.addText(k.label, { x:kx, y:Y+0.06, w:kpiW, h:0.18,
    fontSize:7, fontFace:FONT, color:C.gray, align:"center", margin:0 });
  slide.addText(k.value, { x:kx, y:Y+0.22, w:kpiW, h:0.26,
    fontSize:12, fontFace:FONT, color:C.navy, bold:true, align:"center", margin:0 });
  slide.addText(k.sub, { x:kx, y:Y+0.48, w:kpiW, h:0.16,
    fontSize:6.5, fontFace:FONT, color:C.gray, align:"center", margin:0 });
});
Y += 0.82;

// SECTION 01 TABLE
sectionTitle("01", "일자별 운영 현황", "Daily Operations Summary", Y);
Y += 0.50;

const colW1 = [0.65, 0.55, 0.75, 0.62, 0.42, 0.40, 0.38, 2.93];
const tableRows = [];
tableRows.push([
  { text:"일자",    options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"팀",      options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"카테고리",options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"총/완료", options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"지연",    options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"오류",    options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"이슈",    options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"주요사항",options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
]);
csvRows.forEach((r, idx) => {
  const rowFill = idx % 2 === 0 ? C.white : C.offWhite;
  const delColor = r.delay >= 3 ? C.orange : C.black;
  const errColor = r.err   >= 2 ? C.red    : C.black;
  tableRows.push([
    { text:r.date+"("+r.dow+")", options:{ fontFace:FONT, fontSize:7, color:C.black, fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:r.team,               options:{ fontFace:FONT, fontSize:7, color:C.black, fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:r.cat,                options:{ fontFace:FONT, fontSize:7, color:C.black, fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:r.total+"/"+r.done,   options:{ fontFace:FONT, fontSize:7, color:C.black, fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:String(r.delay),      options:{ fontFace:FONT, fontSize:7, color:delColor, bold:r.delay>=3, fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:String(r.err),        options:{ fontFace:FONT, fontSize:7, color:errColor, bold:r.err>=2,   fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:String(r.issue),      options:{ fontFace:FONT, fontSize:7, color:C.black, fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:r.notes,              options:{ fontFace:FONT, fontSize:6.5, color:C.black, fill:{color:rowFill}, align:"left", valign:"middle" } },
  ]);
});
const tblRowH = 0.22;
const tblH    = 0.24 + csvRows.length * tblRowH;
slide.addTable(tableRows, {
  x:LM, y:Y, w:CW,
  rowH:[0.24, ...Array(csvRows.length).fill(tblRowH)],
  colW:colW1,
  border:{ pt:0.5, color:C.ltGray },
});
Y += tblH + 0.12;

// SECTION 02 BAR CHART
sectionTitle("02", "일별 처리 부하", "Daily Processing Load", Y);
Y += 0.52;
slide.addChart(pres.charts.BAR, [
  { name:"총 처리", labels:dayLabels, values:dayVals },
  { name:"완료",    labels:dayLabels, values:doneVals },
], {
  x:LM, y:Y, w:CW, h:1.55,
  barDir:"col", barGrouping:"clustered",
  chartColors:[C.midBlue, C.ltBlue],
  chartArea:{ fill:{color:C.white}, roundedCorners:true },
  catAxisLabelFontSize:7, catAxisLabelFontFace:FONT, catAxisLabelColor:C.gray,
  valAxisLabelFontSize:7,
  valGridLine:{color:C.ltGray, size:0.5},
  showValue:true, dataLabelFontSize:7, dataLabelFontFace:FONT, dataLabelColor:C.navy,
  showLegend:true, legendPos:"b", legendFontSize:7, legendColor:C.gray,
});
Y += 1.65;

// SECTION 03 INSIGHTS
sectionTitle("03", "운영 인사이트", "Operational Insights", Y);
Y += 0.50;
const insights = [
  { icon:"✓", text:"주간 전체 완료율 "+completionRate+"% 달성 — 총 342건 중 316건 완료, 안정적 처리 수준 유지", color:C.green },
  { icon:"✓", text:"수요일 재고확인 35/36건 완료(완료율 97.2%) — 오류 0건으로 주간 가장 안정적 수행", color:C.green },
  { icon:"▲", text:"수출서류 오류율 3.4%(87건 중 3건) — 거래처 코드 불일치 반복 발생, 사전 코드 확인 절차 강화 필요", color:C.orange },
  { icon:"▲", text:"수요일 처리량 55건 최저, 목요일 완료율 "+worstCompRate+"% 최저 — 법무 대기·HS 코드 재확인 등 내부 지연 복합 작용", color:C.orange },
];
const insightBoxH = insights.length * 0.32 + 0.12;
slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x:LM, y:Y, w:CW, h:insightBoxH, fill:{color:C.paleBlue}, rectRadius:0.06 });
insights.forEach((ins, i) => {
  const iy = Y + 0.08 + i * 0.32;
  slide.addText(ins.icon, { x:LM+0.12, y:iy, w:0.22, h:0.26, fontSize:10,
    fontFace:FONT, color:ins.color, bold:true, align:"center", valign:"middle", margin:0 });
  slide.addText(ins.text, { x:LM+0.36, y:iy, w:CW-0.48, h:0.26, fontSize:8,
    fontFace:FONT, color:C.black, valign:"middle", margin:0 });
});
Y += insightBoxH + 0.24;

// SECTION 04 ACTION ITEMS
sectionTitle("04", "다음 주 조치사항", "Next Week Action Items", Y);
Y += 0.50;
const colW4 = [0.55, 1.6, 0.75, 3.8];
const actionRows = [];
actionRows.push([
  { text:"우선순위", options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"조치 항목", options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"담당팀",   options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
  { text:"세부 내용", options:{ fontFace:FONT, fontSize:7.5, bold:true, color:C.white, fill:{color:C.navy}, align:"center", valign:"middle" } },
]);
actionItems.forEach((a, idx) => {
  const rowFill = idx % 2 === 0 ? C.white : C.offWhite;
  actionRows.push([
    { text:a.priority, options:{ fontFace:FONT, fontSize:7, bold:true,  color:priColor(a.priority), fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:a.item,     options:{ fontFace:FONT, fontSize:7, bold:false, color:C.black, fill:{color:rowFill}, align:"left",   valign:"middle" } },
    { text:a.team,     options:{ fontFace:FONT, fontSize:7, bold:false, color:C.black, fill:{color:rowFill}, align:"center", valign:"middle" } },
    { text:a.detail,   options:{ fontFace:FONT, fontSize:6.5, bold:false, color:C.gray, fill:{color:rowFill}, align:"left", valign:"middle" } },
  ]);
});
const actRowH = 0.26;
const actTblH = 0.25 + actionItems.length * actRowH;
slide.addTable(actionRows, {
  x:LM, y:Y, w:CW,
  rowH:[0.25, ...Array(actionItems.length).fill(actRowH)],
  colW:colW4,
  border:{ pt:0.5, color:C.ltGray },
});
Y += actTblH + 0.20;

console.log("Y after Section 04:", Y.toFixed(3), "limit: 11.32");

// FOOTER
slide.addShape(pres.shapes.LINE, {
  x:LM, y:11.32, w:CW, h:0, line:{ color:C.ltGray, width:0.75 } });
slide.addText("© 2026 운영관리팀  |  본 보고서의 데이터는 weekly_ops.csv 및 운영 메모에서 산출되었습니다.", {
  x:LM, y:11.33, w:CW, h:0.22,
  fontSize:6, fontFace:FONT, color:C.gray, align:"center", margin:0 });

const outPath = path.resolve(__dirname, "주간운영보고_eval.pptx");
pres.writeFile({ fileName: outPath })
  .then(() => console.log("Saved:", outPath))
  .catch(err => { console.error("Error:", err); process.exit(1); });
