import path from "node:path";

export const ROOT = "C:\\Users\\poliyun\\Documents\\codex-ppt-demo";
export const assets = {
  cover: path.join(ROOT, "assets", "cover-commerce-workspace.png"),
  pain: path.join(ROOT, "assets", "painpoint-fashion-ops.png"),
  flow: path.join(ROOT, "assets", "automation-flow-commerce.png"),
};

export const C = {
  dark: "#1E3932",
  main: "#006241",
  accent: "#00754A",
  mint: "#D4E9E2",
  cream: "#F2F0EB",
  ceramic: "#EDEBE9",
  white: "#FFFFFF",
  ink: "#1B1B1B",
  soft: "#66645E",
  gold: "#CBA258",
  line: "#CBD7D0",
};

export function bg(slide, ctx, fill = C.cream) {
  ctx.addShape(slide, { left: 0, top: 0, width: ctx.W, height: ctx.H, fill, line: ctx.line() });
}

export function addText(slide, ctx, text, left, top, width, height, opts = {}) {
  return ctx.addText(slide, {
    text,
    left,
    top,
    width,
    height,
    fontSize: opts.size ?? 24,
    color: opts.color ?? C.ink,
    bold: opts.bold ?? false,
    typeface: opts.face ?? "Malgun Gothic",
    align: opts.align ?? "left",
    valign: opts.valign ?? "top",
    fill: opts.fill ?? "#00000000",
    line: opts.line ?? ctx.line(),
    insets: opts.insets ?? { left: 0, right: 0, top: 0, bottom: 0 },
    name: opts.name,
  });
}

export function box(slide, ctx, left, top, width, height, fill = C.white, opts = {}) {
  return ctx.addShape(slide, {
    left,
    top,
    width,
    height,
    geometry: opts.geometry ?? "roundRect",
    fill,
    line: opts.line ?? ctx.line(opts.stroke ?? "#00000000", opts.strokeWidth ?? 0),
    name: opts.name,
  });
}

export function rule(slide, ctx, left, top, width, fill = C.accent, height = 3) {
  ctx.addShape(slide, { left, top, width, height, fill, line: ctx.line() });
}

export function kicker(slide, ctx, label, num) {
  box(slide, ctx, 56, 34, 42, 26, C.dark, { geometry: "rect", name: `kicker-${num}-marker` });
  addText(slide, ctx, String(num).padStart(2, "0"), 56, 38, 42, 18, {
    size: 11,
    bold: true,
    color: C.white,
    align: "center",
    valign: "middle",
  });
  addText(slide, ctx, label, 112, 36, 420, 20, {
    size: 12,
    bold: true,
    color: C.main,
    name: `kicker-${num}-label`,
  });
}

export function title(slide, ctx, claim, support = "") {
  addText(slide, ctx, claim, 56, 74, 850, 72, { size: 30, bold: true, color: C.ink });
  if (support) addText(slide, ctx, support, 58, 148, 700, 42, { size: 14, color: C.soft });
}

export function footer(slide, ctx, source, num) {
  addText(slide, ctx, source, 56, 684, 900, 16, { size: 9, color: C.soft });
  addText(slide, ctx, String(num).padStart(2, "0"), 1190, 684, 34, 16, {
    size: 10,
    color: C.soft,
    align: "right",
  });
}

export function pill(slide, ctx, text, left, top, width, fill = C.accent, color = C.white) {
  box(slide, ctx, left, top, width, 34, fill);
  addText(slide, ctx, text, left + 18, top + 8, width - 36, 18, {
    size: 12,
    bold: true,
    color,
    align: "center",
    valign: "middle",
  });
}

export function card(slide, ctx, left, top, width, height, head, body, opts = {}) {
  box(slide, ctx, left, top, width, height, opts.fill ?? C.white, {
    stroke: opts.stroke ?? "#00000000",
    strokeWidth: opts.strokeWidth ?? 0,
  });
  addText(slide, ctx, head, left + 18, top + 16, width - 36, 28, {
    size: opts.headSize ?? 17,
    bold: true,
    color: opts.headColor ?? C.main,
  });
  addText(slide, ctx, body, left + 18, top + 52, width - 36, height - 64, {
    size: opts.bodySize ?? 13,
    color: opts.bodyColor ?? C.ink,
  });
}

export function metric(slide, ctx, left, top, value, label, source, opts = {}) {
  const width = opts.width ?? 236;
  const height = opts.height ?? 126;
  box(slide, ctx, left, top, width, height, opts.fill ?? C.white);
  addText(slide, ctx, value, left + 18, top + 12, width - 36, 44, {
    size: opts.size ?? 30,
    bold: true,
    color: opts.color ?? C.main,
  });
  addText(slide, ctx, label, left + 18, top + 62, width - 36, 32, {
    size: 12,
    color: C.ink,
    bold: true,
  });
  addText(slide, ctx, source, left + 18, top + height - 30, width - 36, 16, { size: 8, color: C.soft });
}

export function arrow(slide, ctx, x1, y1, x2, y2, color = C.accent) {
  const w = Math.max(2, x2 - x1);
  ctx.addShape(slide, { left: x1, top: y1, width: w, height: 3, fill: color, line: ctx.line() });
  ctx.addShape(slide, { left: x2 - 10, top: y2 - 7, width: 14, height: 14, geometry: "triangle", fill: color, line: ctx.line() });
}

export function bar(slide, ctx, left, top, width, label, value, max = 40) {
  addText(slide, ctx, label, left, top, 250, 18, { size: 13, color: C.ink });
  ctx.addShape(slide, { left: left + 270, top: top + 4, width: 320, height: 10, fill: C.ceramic, line: ctx.line() });
  ctx.addShape(slide, { left: left + 270, top: top + 4, width: (320 * value) / max, height: 10, fill: C.accent, line: ctx.line() });
  addText(slide, ctx, `${value}%`, left + 610, top - 1, 54, 18, { size: 13, bold: true, color: C.main, align: "right" });
}

export async function slide01(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx);
  await ctx.addImage(slide, { path: assets.cover, left: 600, top: 0, width: 680, height: ctx.H, fit: "cover" });
  ctx.addShape(slide, { left: 540, top: 0, width: 120, height: ctx.H, fill: "#F2F0EBCC", line: ctx.line() });
  rule(slide, ctx, 60, 74, 96, C.accent, 5);
  addText(slide, ctx, "AI 자동화 컨설팅 제안서", 60, 108, 450, 98, { size: 40, bold: true, color: C.dark });
  addText(slide, ctx, "여성용 가방 온라인 쇼핑몰을 위한\n4주 업무 자동화 진단 및 구축", 64, 222, 430, 76, {
    size: 21,
    color: C.ink,
  });
  addText(slide, ctx, "상품 운영 · 문의 대응 · 콘텐츠 제작 · 반품 관리", 64, 326, 420, 28, { size: 14, color: C.soft });
  pill(slide, ctx, "반복 업무가 굴러가는 구조", 64, 384, 250, C.dark);
  addText(slide, ctx, "Generated visual: imagegen, no logo/text embedded", 56, 684, 430, 16, { size: 9, color: C.soft });
  addText(slide, ctx, "01", 520, 684, 34, 16, { size: 10, color: C.soft, align: "right" });
  return slide;
}

export async function slide02(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx);
  kicker(slide, ctx, "MARKET PRESSURE", 2);
  title(slide, ctx, "고객은 더 쉽게 찾고, 더 빠르게 비교하고, 더 정확한 답을 기대합니다.", "상품 발견부터 문의, 배송, 반품까지 모든 접점이 전환에 영향을 줍니다.");
  const steps = [
    ["상품 발견", "AI 쇼핑 기능 기대 증가"],
    ["비교", "색상·소재·수납력 정보 확인"],
    ["문의", "배송·반품·코디 질문"],
    ["구매", "신뢰와 편의성이 결정"],
  ];
  let x = 88;
  for (let i = 0; i < steps.length; i++) {
    box(slide, ctx, x, 270, 218, 138, i === 0 ? C.dark : C.white);
    addText(slide, ctx, steps[i][0], x + 20, 292, 178, 26, {
      size: 20,
      bold: true,
      color: i === 0 ? C.white : C.main,
      align: "center",
    });
    addText(slide, ctx, steps[i][1], x + 22, 336, 174, 42, {
      size: 13,
      color: i === 0 ? "#FFFFFFCC" : C.ink,
      align: "center",
    });
    if (i < steps.length - 1) arrow(slide, ctx, x + 224, 338, x + 278, 338);
    x += 278;
  }
  metric(slide, ctx, 136, 486, "7/10", "AI 쇼핑 기능을 원함", "DHL 2025", { width: 278 });
  metric(slide, ctx, 500, 486, "$150B~$275B", "패션 GenAI 잠재 가치", "McKinsey", { width: 300, size: 27 });
  metric(slide, ctx, 886, 486, "40%", "개인화 우수 기업 매출 격차", "McKinsey", { width: 278 });
  footer(slide, ctx, "Sources: DHL E-Commerce Trends Report 2025; McKinsey, Generative AI in fashion", 2);
  return slide;
}

export async function slide03(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx, C.white);
  kicker(slide, ctx, "CONVERSION LEAK", 3);
  title(slide, ctx, "고객은 상품을 마음에 들어도 비용, 배송, 신뢰, 결제 과정에서 이탈합니다.", "장바구니 이탈은 자연스러운 탐색도 포함하지만, 상당수는 운영 정보와 UX 개선으로 줄일 수 있습니다.");
  metric(slide, ctx, 62, 230, "70.22%", "평균 온라인 장바구니 이탈률", "Baymard", { width: 300, height: 132, size: 38, fill: C.cream });
  const reasons = [
    ["추가 비용", 39],
    ["느린 배송", 21],
    ["결제 신뢰 부족", 19],
    ["계정 생성 요구", 19],
    ["복잡한 결제", 18],
  ];
  addText(slide, ctx, "구매 직전 이탈 이유", 438, 220, 420, 28, { size: 18, bold: true, color: C.dark });
  reasons.forEach((r, i) => bar(slide, ctx, 438, 270 + i * 52, 620, r[0], r[1], 40));
  card(slide, ctx, 72, 428, 306, 118, "여성용 가방 쇼핑몰 해석", "배송비, 반품 조건, 소재·크기 정보, 결제 신뢰 안내가 흐리면 구매 직전 고객이 빠질 수 있습니다.", {
    fill: C.dark,
    headColor: C.white,
    bodyColor: "#FFFFFFD9",
  });
  footer(slide, ctx, "Source: Baymard Institute, 50 Cart Abandonment Rate Statistics 2026", 3);
  return slide;
}

export async function slide04(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx);
  kicker(slide, ctx, "RETURNS & DELIVERY", 4);
  title(slide, ctx, "반품 정책과 배송 신뢰는 구매 후 문제가 아니라 구매 전 결정 요인입니다.", "가방은 색상, 크기, 소재감, 수납력 기대 차이가 반품과 문의로 이어질 수 있습니다.");
  metric(slide, ctx, 66, 226, "$890B", "2024년 리테일 반품 추정", "NRF/Happy Returns", { width: 265 });
  metric(slide, ctx, 368, 226, "16.9%", "연간 매출 대비 반품 추정", "NRF/Happy Returns", { width: 265 });
  metric(slide, ctx, 670, 226, "81%", "선호 배송 옵션 없으면 구매 포기", "DHL 2025", { width: 265 });
  metric(slide, ctx, 972, 226, "79%", "반품 과정 기대 불일치 시 이탈", "DHL 2025", { width: 245 });
  const nodes = [
    ["정확한 상품 정보", "색상·소재·사이즈·수납력"],
    ["배송/반품 안내", "비용·기간·조건을 미리 설명"],
    ["문의/반품 사유 분석", "반복되는 불안을 FAQ로 전환"],
  ];
  let x = 116;
  for (let i = 0; i < nodes.length; i++) {
    card(slide, ctx, x, 432, 292, 104, nodes[i][0], nodes[i][1], { fill: C.white });
    if (i < nodes.length - 1) arrow(slide, ctx, x + 302, 484, x + 360, 484, C.main);
    x += 390;
  }
  footer(slide, ctx, "Sources: NRF/Happy Returns 2024; DHL E-Commerce Trends Report 2025", 4);
  return slide;
}

export async function slide05(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx, C.white);
  await ctx.addImage(slide, { path: assets.pain, left: 760, top: 0, width: 520, height: 720, fit: "cover" });
  ctx.addShape(slide, { left: 720, top: 0, width: 100, height: 720, fill: "#FFFFFFDD", line: ctx.line() });
  kicker(slide, ctx, "INTERNAL BOTTLENECK", 5);
  addText(slide, ctx, "예쁜 상품보다 정확한 상품 정보와\n빠른 응대가 운영 병목입니다.", 56, 74, 620, 78, { size: 30, bold: true, color: C.ink });
  addText(slide, ctx, "작은 쇼핑몰에서는 상품 등록, 문의, 리뷰/반품 정리가 대표와 소수 운영자에게 몰립니다.", 58, 158, 580, 34, { size: 14, color: C.soft });
  const items = [
    ["상품 등록", "소재·색상·사이즈·수납력 정리"],
    ["고객 문의", "배송·반품·코디 질문 반복"],
    ["상세페이지", "상품별 강점과 사용 장면 작성"],
    ["리뷰/반품", "사유가 흩어져 개선에 못 쓰임"],
  ];
  items.forEach((item, i) => card(slide, ctx, 66 + (i % 2) * 260, 242 + Math.floor(i / 2) * 166, 226, 140, item[0], item[1], { fill: C.cream }));
  addText(slide, ctx, "Source: Lily AI, Product Attributes 101; generated visual uses no embedded text", 56, 684, 620, 16, { size: 9, color: C.soft });
  addText(slide, ctx, "05", 696, 684, 34, 16, { size: 10, color: C.soft, align: "right" });
  return slide;
}

export async function slide06(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx);
  kicker(slide, ctx, "CODEX AUTOMATION 1", 6);
  title(slide, ctx, "상품 원본 정보를 고객이 이해하는 상세페이지와 광고 문구로 바꿉니다.", "Codex는 상품 속성을 정리하고, 반복 콘텐츠 초안을 빠르게 만드는 작업 도구로 활용합니다.");
  const nodes = [
    ["원본 정보", "사진\n소재\n사이즈\n가격"],
    ["Codex 정리", "속성 추출\n고객 언어 변환\n초안 생성"],
    ["운영 산출물", "상세페이지\n광고 문구\nFAQ\nSEO 문구"],
  ];
  let x = 82;
  nodes.forEach((n, i) => {
    box(slide, ctx, x, 262, 300, 190, i === 1 ? C.dark : C.white);
    addText(slide, ctx, n[0], x + 24, 292, 252, 28, { size: 22, bold: true, color: i === 1 ? C.white : C.main, align: "center" });
    addText(slide, ctx, n[1], x + 42, 342, 216, 78, { size: 16, color: i === 1 ? "#FFFFFFDD" : C.ink, align: "center" });
    if (i < nodes.length - 1) arrow(slide, ctx, x + 310, 356, x + 392, 356, C.accent);
    x += 408;
  });
  card(slide, ctx, 96, 512, 1080, 86, "가방 카테고리에서 특히 중요한 속성", "소재감, 무게감, 수납력, 스트랩 길이, 출근용/여행용/하객룩 같은 사용 상황을 고객 언어로 정리합니다.", {
    fill: C.mint,
    headColor: C.dark,
  });
  footer(slide, ctx, "Sources: Lily AI, Product Attributes 101; McKinsey, Generative AI in fashion", 6);
  return slide;
}

export async function slide07(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx, C.white);
  kicker(slide, ctx, "CODEX AUTOMATION 2", 7);
  title(slide, ctx, "문의와 리뷰를 모으면 다음 상세페이지, FAQ, 상품 개선의 재료가 됩니다.", "AI가 초안을 만들고 사람이 최종 확인하는 구조로 신뢰와 속도를 함께 잡습니다.");
  const rows = [
    ["문의 인입", "배송·반품·소재·수납력 질문"],
    ["Codex 분류", "유형별 분류와 답변 초안"],
    ["사람 확인", "정확성·톤·정책 확인"],
    ["업무 자산화", "FAQ·리뷰 요약·반품 리포트"],
  ];
  rows.forEach((r, i) => {
    const y = 238 + i * 86;
    box(slide, ctx, 88, y, 260, 58, i === 1 ? C.dark : C.cream);
    addText(slide, ctx, r[0], 108, y + 17, 220, 20, { size: 16, bold: true, color: i === 1 ? C.white : C.main, align: "center" });
    addText(slide, ctx, r[1], 420, y + 12, 560, 36, { size: 18, color: C.ink });
    if (i < rows.length - 1) ctx.addShape(slide, { left: 217, top: y + 58, width: 3, height: 28, fill: C.accent, line: ctx.line() });
  });
  metric(slide, ctx, 1004, 250, "72%", "AI 대화 여부를 아는 것이 중요", "Salesforce", { width: 210, size: 28, fill: C.cream });
  metric(slide, ctx, 1004, 402, "46%", "빠른 서비스를 위해 AI agent 고려", "Salesforce", { width: 210, size: 28, fill: C.cream });
  footer(slide, ctx, "Source: Salesforce, State of the AI Connected Customer", 7);
  return slide;
}

export async function slide08(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx);
  await ctx.addImage(slide, { path: assets.flow, left: 672, top: 220, width: 548, height: 330, fit: "cover" });
  box(slide, ctx, 672, 220, 548, 330, "#FFFFFF00", { stroke: C.white, strokeWidth: 2 });
  kicker(slide, ctx, "N8N WORKFLOW", 8);
  title(slide, ctx, "n8n은 이벤트가 생길 때\n다음 일을 자동으로 이어줍니다.", "Codex가 초안을 만들고, n8n은 알림·저장·요청·후속 관리를 실행합니다.");
  const steps = [
    ["이벤트 감지", "문의/주문/반품"],
    ["분류·저장", "시트와 업무 목록"],
    ["초안 요청", "Codex 답변/요약"],
    ["후속 알림", "담당자 확인"],
  ];
  steps.forEach((s, i) => {
    const y = 246 + i * 76;
    box(slide, ctx, 76, y, 430, 52, i === 0 ? C.dark : C.white);
    addText(slide, ctx, s[0], 96, y + 13, 132, 22, { size: 15, bold: true, color: i === 0 ? C.white : C.main });
    addText(slide, ctx, s[1], 250, y + 13, 230, 22, { size: 14, color: i === 0 ? "#FFFFFFDD" : C.ink });
    if (i < steps.length - 1) ctx.addShape(slide, { left: 286, top: y + 52, width: 3, height: 24, fill: C.accent, line: ctx.line() });
  });
  footer(slide, ctx, "Workflow visual generated with imagegen; all critical labels are editable PPT text", 8);
  return slide;
}

export async function slide09(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx, C.white);
  kicker(slide, ctx, "4-WEEK ROADMAP", 9);
  title(slide, ctx, "4주 안에 진단, 설계, 구축, 정착까지 작게 완성합니다.", "첫 자동화는 효과가 큰 반복 업무 하나를 골라 검증하고 확장합니다.");
  const weeks = [
    ["1주차", "업무 진단", "상품·문의·반품 흐름과 반복 작업 목록화"],
    ["2주차", "후보 선정", "효과와 난이도 기준으로 파일럿 확정"],
    ["3주차", "구축", "Codex 템플릿과 n8n 워크플로우 제작"],
    ["4주차", "정착", "테스트, 매뉴얼, 확장 과제 제안"],
  ];
  weeks.forEach((w, i) => {
    const x = 72 + i * 292;
    box(slide, ctx, x, 256, 238, 210, i === 2 ? C.dark : C.cream);
    addText(slide, ctx, w[0], x + 20, 282, 90, 22, { size: 15, bold: true, color: i === 2 ? C.white : C.main });
    addText(slide, ctx, w[1], x + 20, 322, 190, 34, { size: 24, bold: true, color: i === 2 ? C.white : C.ink });
    addText(slide, ctx, w[2], x + 20, 374, 190, 58, { size: 14, color: i === 2 ? "#FFFFFFD9" : C.ink });
  });
  ctx.addShape(slide, { left: 190, top: 508, width: 892, height: 3, fill: C.accent, line: ctx.line() });
  pill(slide, ctx, "작게 시작 → 효과 확인 → 확장", 460, 546, 360, C.accent);
  footer(slide, ctx, "Consulting roadmap based on project brief", 9);
  return slide;
}

export async function slide10(presentation, ctx) {
  const slide = presentation.slides.add();
  bg(slide, ctx, C.dark);
  kicker(slide, ctx, "NEXT STEP", 10);
  addText(slide, ctx, "첫 단계는 도구 구매가 아니라\n반복 업무 진단과 파일럿 선정입니다.", 70, 92, 720, 94, {
    size: 34,
    bold: true,
    color: C.white,
  });
  addText(slide, ctx, "가장 자주 반복되고, 효과가 빨리 보이는 업무부터 4주 안에 작게 완성합니다.", 74, 202, 650, 34, {
    size: 16,
    color: "#FFFFFFCC",
  });
  const pilots = [
    ["상품 상세 초안", "상품 속성을 고객 언어로 정리"],
    ["문의 답변 초안", "배송·반품·소재 질문 빠른 대응"],
    ["반품 사유 리포트", "반복 사유를 상세페이지 개선에 반영"],
  ];
  pilots.forEach((p, i) => card(slide, ctx, 74 + i * 378, 306, 322, 122, p[0], p[1], { fill: C.white, bodySize: 14 }));
  const flow = ["진단 미팅", "파일럿 확정", "4주 실행"];
  flow.forEach((f, i) => {
    pill(slide, ctx, f, 232 + i * 282, 504, 170, i === 2 ? C.gold : C.accent, i === 2 ? C.dark : C.white);
    if (i < flow.length - 1) arrow(slide, ctx, 412 + i * 282, 520, 498 + i * 282, 520, C.mint);
  });
  footer(slide, ctx, "Decision point: approve pilot scope, source usage, and generated visual direction", 10);
  return slide;
}
