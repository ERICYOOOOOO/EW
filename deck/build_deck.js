const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");
const { PEOPLE, ORGS } = require("./people.js");

/* 头像：报告中为占位图的 6 位保留我方样式的缩写圆，其余 19 位使用真实照片 */
const PHOTO_DIR = path.join(__dirname, "photo");
const hasPhoto = (k) => fs.existsSync(path.join(PHOTO_DIR, `${k}.png`));
const photoPath = (k) => path.join(PHOTO_DIR, `${k}.png`);

/** 头像：有照片则圆形裁切并加一圈彩环，无照片则用缩写圆 */
function avatar(s, key, init, cx, cy, d, accent, textColor) {
  s.addShape(pres.ShapeType.ellipse, {
    x: cx - d / 2 - 0.03, y: cy - d / 2 - 0.03, w: d + 0.06, h: d + 0.06,
    fill: { color: accent }, line: { color: accent },
  });
  if (hasPhoto(key)) {
    s.addImage({ path: photoPath(key), x: cx - d / 2, y: cy - d / 2, w: d, h: d, rounding: true });
  } else {
    s.addShape(pres.ShapeType.ellipse, {
      x: cx - d / 2, y: cy - d / 2, w: d, h: d, fill: { color: accent }, line: { color: accent },
    });
    s.addText(init, {
      x: cx - d / 2, y: cy - d / 2, w: d, h: d, fontFace: F, fontSize: d > 0.9 ? 26 : d > 0.7 ? 16 : 11,
      bold: true, color: textColor, align: "center", valign: "middle", margin: 0,
    });
  }
}

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.author = "Gotion Canada";
pres.title = "EverWind 现场考察准备";

/* ---------------- palette ---------------- */
const NAVY = "0A2540";
const NAVY2 = "12395C";
const TEAL = "12809C";
const TEALLT = "3FB0C4";
const AMBER = "E8A33D";
const AMBERD = "B77A1E";
const RED = "C0392B";
const GREEN = "2E7D5B";
const WHITE = "FFFFFF";
const TINT = "F1F5F8";
const TINT2 = "E4ECF2";
const GREY = "5A6B7A";
const GREYD = "34424E";

const F = "Microsoft YaHei";
const W = 13.333;
const M = 0.62;
const CW = W - M * 2;

const sh = () => ({ type: "outer", color: "0A2540", blur: 10, offset: 2, angle: 90, opacity: 0.13 });
const stars = (n) => "★".repeat(n) + "☆".repeat(5 - n);

/* ---------------- helpers ---------------- */
function titleBar(s, text, kicker) {
  if (kicker) {
    s.addText(kicker, {
      x: M, y: 0.32, w: CW, h: 0.26, fontFace: F, fontSize: 10.5, bold: true,
      color: TEAL, charSpacing: 1.4, margin: 0, valign: "middle",
    });
  }
  s.addText(text, {
    x: M, y: kicker ? 0.58 : 0.44, w: CW, h: 0.6, fontFace: F, fontSize: 26, bold: true,
    color: NAVY, margin: 0, valign: "middle",
  });
}
function foot(s, text) {
  s.addText(text, {
    x: M, y: 6.92, w: CW, h: 0.34, fontFace: F, fontSize: 8, color: "8A98A5", margin: 0, valign: "middle",
  });
}
function card(s, x, y, w, h, fill) {
  s.addShape(pres.ShapeType.roundRect, {
    x, y, w, h, rectRadius: 0.07, fill: { color: fill || TINT }, line: { color: fill || TINT }, shadow: sh(),
  });
}
function numCircle(s, x, y, d, n, bg, fg) {
  s.addShape(pres.ShapeType.ellipse, { x, y, w: d, h: d, fill: { color: bg }, line: { color: bg } });
  s.addText(String(n), {
    x, y, w: d, h: d, fontFace: F, fontSize: d > 0.45 ? 15 : 11, bold: true,
    color: fg || WHITE, align: "center", valign: "middle", margin: 0,
  });
}
function bullets(arr) {
  return arr.map((t, i) => ({
    text: t, options: { bullet: { code: "25AA" }, breakLine: i !== arr.length - 1 },
  }));
}
function divider(num, title, sub, list) {
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.ShapeType.ellipse, { x: 10.5, y: -1.5, w: 5.2, h: 5.2, fill: { color: NAVY2 }, line: { color: NAVY2 } });
  s.addShape(pres.ShapeType.ellipse, { x: 11.9, y: 4.4, w: 3.0, h: 3.0, fill: { color: "0E3050" }, line: { color: "0E3050" } });
  s.addText(String(num).padStart(2, "0"), {
    x: M, y: 1.95, w: 2.2, h: 1.5, fontFace: F, fontSize: 66, bold: true, color: AMBER, margin: 0, valign: "middle",
  });
  s.addText(title, {
    x: M, y: 3.3, w: 9.0, h: 0.8, fontFace: F, fontSize: 32, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  s.addText(sub, { x: M, y: 4.12, w: 9.0, h: 0.5, fontFace: F, fontSize: 12.5, color: TEALLT, margin: 0 });
  if (list) {
    s.addText(bullets(list), {
      x: M, y: 4.78, w: 9.2, h: 1.5, fontFace: F, fontSize: 11, color: "B9CBD8",
      paraSpaceAfter: 6, margin: 0, valign: "top",
    });
  }
  return s;
}

/* =========================================================
   COVER
   ========================================================= */
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.ShapeType.ellipse, { x: 9.7, y: -2.2, w: 6.6, h: 6.6, fill: { color: NAVY2 }, line: { color: NAVY2 } });
  s.addShape(pres.ShapeType.ellipse, { x: 11.4, y: 3.9, w: 4.2, h: 4.2, fill: { color: "0E3050" }, line: { color: "0E3050" } });
  s.addShape(pres.ShapeType.ellipse, { x: 10.9, y: 1.55, w: 1.5, h: 1.5, fill: { color: AMBER }, line: { color: AMBER } });

  s.addText("内部资料 · 仅供考察团使用", {
    x: M, y: 1.1, w: 8, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: AMBER, charSpacing: 1.6, margin: 0,
  });
  s.addText("EverWind 现场考察准备", {
    x: M, y: 1.55, w: 9.6, h: 1.0, fontFace: F, fontSize: 41, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  s.addText("对方以 backup 名义询价 1 GWh 储能 —— 我们去核实什么、问谁、带回什么", {
    x: M, y: 2.6, w: 9.6, h: 0.5, fontFace: F, fontSize: 14, color: TEALLT, margin: 0,
  });

  const meta = [
    ["地点", "加拿大 · 哈利法克斯 (Halifax, NS)"],
    ["时间", "2026 年 8 月 3 – 6 日"],
    ["项目号", "GoCA-25-002-AIDC-EW-01"],
    ["对手方", "EverWind Fuels"],
  ];
  meta.forEach((m, i) => {
    const x = M + (i % 2) * 4.75;
    const y = 3.7 + Math.floor(i / 2) * 0.82;
    s.addText(m[0], { x, y, w: 1.5, h: 0.28, fontFace: F, fontSize: 10, color: "7E93A4", margin: 0 });
    s.addText(m[1], { x, y: y + 0.27, w: 4.5, h: 0.34, fontFace: F, fontSize: 13.5, bold: true, color: WHITE, margin: 0 });
  });
  s.addText("基于《EverWind 人员与出资方背景调查报告》(2026-07-29) 编制  |  Gotion Canada  |  v2.0  |  2026-07-30", {
    x: M, y: 6.5, w: 9.5, h: 0.3, fontFace: F, fontSize: 9.5, color: "6E8496", margin: 0,
  });
  s.addNotes("本次是带着疑问去核实，不是普通商务拜访。核心任务：搞清 1 GWh backup 的真实用途、决策链，以及这是否是一个战略级机会。");
}

/* =========================================================
   EXEC SUMMARY
   ========================================================= */
{
  const s = pres.addSlide();
  titleBar(s, "一页结论：出发前必须记住的五件事", "EXECUTIVE SUMMARY");

  const items = [
    ["这可能不是一次普通的设备询价", "三条独立线索指向同一方向：CEO 做过数据中心、邮件里出现两位 LNG+电力+储能背景的开发型高管、绿氨出口推迟留出电力窗口期。", RED],
    ["最该问的问题：backup 为什么要 1 GWh", "1 GWh 不是 UPS 级备电的量级。按 10 小时算对应约 100 MW 负荷 —— 这是自持供电/孤岛运行的规格，不是常规后备电源。", AMBER],
    ["CEO 亲自做过数据中心生意", "Trent Vichie 曾任北美数据中心平台 Cologix 董事兼联合创始人。他不需要被科普这门生意 —— 这是全报告最重要的单条发现。", RED],
    ["决策链已摸清：四条线、八个关键人", "技术三角（Douglass + Kulka + Chard）、商务三角（Lee + Borys + Tinari）、新业务线（Salmon + Shah）、以及最终决策人 Vichie。", TEAL],
    ["两个外部方握有实质否决权", "Membertou 原住民财团持一期风电 51% 多数股权；Nuveen 的 1.75 亿美元融资条款约束着可支配资本，其技术尽调方为 DNV。", AMBER],
  ];

  let y = 1.42;
  items.forEach((it, i) => {
    card(s, M, y, CW, 1.0, i % 2 === 0 ? TINT : WHITE);
    numCircle(s, M + 0.26, y + 0.28, 0.44, i + 1, it[2]);
    s.addText(it[0], {
      x: M + 0.86, y: y + 0.13, w: 4.7, h: 0.72, fontFace: F, fontSize: 13, bold: true,
      color: NAVY, margin: 0, valign: "middle",
    });
    s.addText(it[1], {
      x: M + 5.7, y: y + 0.1, w: CW - 6.0, h: 0.8, fontFace: F, fontSize: 10, color: GREYD, margin: 0, valign: "middle",
    });
    y += 1.07;
  });
  foot(s, "全部结论来源：《EverWind 人员与出资方背景调查报告》(2026-07-29)；我方内部周会纪要与往来邮件 (2026-07)。");
  s.addNotes("如果只讲一页，就讲这页。第2条是现场最该问的问题；第1、3条决定了我们该用什么等级的资源对待这次接触。");
}

/* =========================================================
   AGENDA
   ========================================================= */
{
  const s = pres.addSlide();
  titleBar(s, "本册结构", "目录");
  const secs = [
    ["行程与目标", "这趟必须拿到什么", ["三个考察目标", "接触时间线与分工"]],
    ["决策地图与关键人物", "25 人逐页档案 —— 谁说了算、谁能签字", ["决策地图", "人物一览表", "25 页人物档案"]],
    ["资金与出资方", "钱从哪来、谁有否决权", ["四家机构出资方", "项目进度与硬事实"]],
    ["核心疑点：backup 为什么要 1 GWh", "把技术问题问成商业真相", ["三条线索", "1 GWh 拆解", "现场必问清单"]],
    ["打法与执行", "分层攻关、口径与清单", ["四层打法", "三个必答问题", "行前与会后"]],
  ];
  let y = 1.4;
  secs.forEach((sec, i) => {
    card(s, M, y, CW, 1.0, WHITE);
    numCircle(s, M + 0.28, y + 0.28, 0.44, i + 1, i === 3 ? AMBER : TEAL);
    s.addText(sec[0], { x: M + 0.88, y: y + 0.13, w: 5.2, h: 0.36, fontFace: F, fontSize: 14.5, bold: true, color: NAVY, margin: 0 });
    s.addText(sec[1], { x: M + 0.88, y: y + 0.51, w: 5.6, h: 0.34, fontFace: F, fontSize: 9.5, color: GREY, margin: 0 });
    s.addText(sec[2].join("　·　"), {
      x: M + 6.7, y: y + 0.2, w: CW - 7.0, h: 0.6, fontFace: F, fontSize: 10, color: TEAL, margin: 0, valign: "middle",
    });
    y += 1.07;
  });
  foot(s, "第二部分为本册主体：对报告收录的 25 位人物逐页建档，含背景、与本项目的关联、沟通建议与研判。");
}

/* =========================================================
   SECTION 1
   ========================================================= */
divider(1, "行程与目标", "Why we are going — and what must come back",
  ["对方以 backup 名义询价约 1 GWh 储能", "技术交流已确认：10 小时时长方案可行，年循环约 24 次",
   "目标窗口：今年 10 月下 PO → 明年 2–3 月出货"]);

{
  const s = pres.addSlide();
  titleBar(s, "这趟必须拿回来的三样东西", "考察目标");
  const goals = [
    ["搞清 1 GWh backup 的真实用途", TEAL, [
      "这 1 GWh 到底给什么负荷做备电？",
      "为什么是 10 小时、而不是分钟级 + 发电机？",
      "24 次/年这个数字怎么来的？",
      "与已公开的 50 MW/100 MWh 是同一笔吗？",
    ]],
    ["确认这是不是战略级机会", NAVY2, [
      "数据中心方向是否真实存在？规模与时间表？",
      "最终用电客户是谁？自建还是招租？",
      "Alap Shah 在 EverWind 的真实角色是什么？",
      "对方想要的是供货，还是长期伙伴？",
    ]],
    ["摸清决策链与钱", AMBER, [
      "签约主体是哪一层？是否为 SPV？",
      "资金来自哪一笔？是否在 Nuveen 既定用途内？",
      "Membertou 财团是否需要同意？",
      "采购流程走到哪一步、还有谁在比价？",
    ]],
  ];
  const gw = (CW - 0.7) / 3;
  goals.forEach((g, i) => {
    const x = M + i * (gw + 0.35);
    card(s, x, 1.42, gw, 4.15, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.42, w: gw, h: 1.0, rectRadius: 0.07, fill: { color: g[1] }, line: { color: g[1] } });
    s.addText(g[0], {
      x: x + 0.22, y: 1.42, w: gw - 0.44, h: 1.0, fontFace: F, fontSize: 15, bold: true,
      color: g[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle",
    });
    s.addText(bullets(g[2]), {
      x: x + 0.26, y: 2.55, w: gw - 0.52, h: 2.85, fontFace: F, fontSize: 11,
      color: GREYD, paraSpaceAfter: 14, margin: 0, valign: "top",
    });
  });
  card(s, M, 5.8, CW, 0.85, TINT2);
  s.addText("判断标准：任何一条拿不到明确答案，都不构成「可排产」的依据 —— 宁可回来补问，不要在现场给出可被引用的承诺。", {
    x: M + 0.25, y: 5.8, w: CW - 0.5, h: 0.85, fontFace: F, fontSize: 11.5, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
}

{
  const s = pres.addSlide();
  titleBar(s, "接触时间线与现场分工", "背景");
  s.addText("接触脉络", { x: M, y: 1.38, w: 6, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: TEAL, margin: 0 });
  const tl = [
    ["前期", "对方就 backup 用途的储能发起询价，我方立项 GoCA-25-002-AIDC-EW-01"],
    ["技术交流", "确认 10 小时时长方案；PCS 侧无障碍，电池侧按约 24 次/年循环评估可行"],
    ["报价阶段", "需按 2580 机型重新报价；原材料上涨导致价格区间上浮 10–30%"],
    ["本次", "赴哈利法克斯当面会谈（8/3–8/6），了解细节并推进排产节奏"],
    ["目标", "10 月下 PO → FOB 约 10 周 + 海运约 4 周 → 明年 2–3 月出货"],
  ];
  let y = 1.74;
  tl.forEach((t, i) => {
    s.addShape(pres.ShapeType.ellipse, {
      x: M + 0.06, y: y + 0.13, w: 0.22, h: 0.22,
      fill: { color: i === 3 ? AMBER : TEAL }, line: { color: i === 3 ? AMBER : TEAL },
    });
    if (i < tl.length - 1) {
      s.addShape(pres.ShapeType.rect, { x: M + 0.163, y: y + 0.35, w: 0.014, h: 0.62, fill: { color: TINT2 }, line: { color: TINT2 } });
    }
    s.addText(t[0], {
      x: M + 0.45, y: y + 0.02, w: 1.15, h: 0.32, fontFace: F, fontSize: 11, bold: true,
      color: i === 3 ? AMBERD : NAVY, margin: 0,
    });
    s.addText(t[1], { x: M + 1.62, y: y, w: 4.9, h: 0.72, fontFace: F, fontSize: 10, color: GREYD, margin: 0, valign: "top" });
    y += 0.97;
  });

  s.addText("现场分工建议", { x: 7.6, y: 1.38, w: 5.2, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: TEAL, margin: 0 });
  const roles = [
    ["主谈 / 商务", "把控节奏与议题顺序；不当场承诺价格与交期"],
    ["技术", "追 1 GWh 与 10 小时的来源；并网点与消防口径"],
    ["合规 / 认证", "CSA、UL9540A、NFPA 855 材料与许可先例"],
    ["记录", "逐条记录对方原话与口径差异，会后 24h 内回传"],
  ];
  let ry = 1.74;
  roles.forEach((r) => {
    card(s, 7.6, ry, 5.11, 0.92, TINT);
    s.addText(r[0], { x: 7.82, y: ry + 0.12, w: 4.6, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: NAVY, margin: 0 });
    s.addText(r[1], { x: 7.82, y: ry + 0.42, w: 4.66, h: 0.42, fontFace: F, fontSize: 9.5, color: GREY, margin: 0 });
    ry += 1.03;
  });
  foot(s, "时间线要点取自我方内部周会纪要 (2026-07-30)；交期与价格区间为内部口径，现场不作承诺。");
}

/* =========================================================
   SECTION 2 — PEOPLE
   ========================================================= */
divider(2, "决策地图与关键人物", "25 people, one page each",
  ["决策链：技术三角 · 商务三角 · 新业务线 · 最终决策人",
   "邮件人员 7 位、管理层 16 位、外部出资方代表 2 位",
   "每页含背景、与本项目的关联、沟通建议与研判"]);

/* 决策地图 */
{
  const s = pres.addSlide();
  titleBar(s, "决策地图：四条线与八个关键人", "决策链");

  const lanes = [
    ["最终决策层", NAVY, ["Trent Vichie —— CEO，懂数据中心", "Matthew Tinari —— CFO/CSO，管钱与法定责任"]],
    ["技术与电力评估三角", TEAL, ["Chris Douglass —— 唯一交付过储能的人", "John Kulka —— 邮件主送人，技术召集", "Brendan Chard —— 新斯科舍电网权威"]],
    ["商务与交易架构", TEALLT, ["Daniel Lee —— 幕僚长，最短路径", "Matt Borys —— 交易架构，熟悉 ECA", "Matthew Tinari —— 资本预算把关"]],
    ["新业务方向（疑似）", AMBER, ["Ian Salmon —— 唯一职责含「储能」的高管", "Alap Shah —— 数据中心关联最直接，身份待确认"]],
  ];
  const lw = (CW - 0.75) / 4;
  lanes.forEach((l, i) => {
    const x = M + i * (lw + 0.25);
    card(s, x, 1.4, lw, 3.0, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.4, w: lw, h: 0.78, rectRadius: 0.07, fill: { color: l[1] }, line: { color: l[1] } });
    s.addText(l[0], {
      x: x + 0.16, y: 1.4, w: lw - 0.32, h: 0.78, fontFace: F, fontSize: 12, bold: true,
      color: l[1] === AMBER || l[1] === TEALLT ? NAVY : WHITE, margin: 0, valign: "middle",
    });
    s.addText(bullets(l[2]), {
      x: x + 0.2, y: 2.3, w: lw - 0.4, h: 2.0, fontFace: F, fontSize: 9.5, color: GREYD,
      paraSpaceAfter: 10, margin: 0, valign: "top",
    });
  });

  const gates = [
    ["流程与准入关口", "Brad Williams（采购准入）· Andrew Robson（场址与物流）· Jeff Bonazza（环境与消防许可）"],
    ["外部否决权", "Membertou 原住民财团 —— 一期风电 51% 多数股权，其同意是前提"],
    ["标准设定者", "Nuveen / Don Dimitrievich —— 1.75 亿美元出资，技术尽调方 DNV，其认可度是实际门槛"],
    ["最可能的内部支持者", "Rebecca Crump —— 核心 KPI 就是降低度电成本，与储能价值主张天然一致"],
  ];
  let gy = 4.58;
  gates.forEach((g, i) => {
    card(s, M, gy, CW, 0.53, i % 2 === 0 ? TINT : WHITE);
    s.addText(g[0], { x: M + 0.22, y: gy, w: 2.6, h: 0.53, fontFace: F, fontSize: 10.5, bold: true, color: i === 1 ? RED : NAVY, margin: 0, valign: "middle" });
    s.addText(g[1], { x: M + 2.95, y: gy, w: CW - 3.2, h: 0.53, fontFace: F, fontSize: 9.5, color: GREYD, margin: 0, valign: "middle" });
    gy += 0.6;
  });
  foot(s, "来源：《EverWind 人员与出资方背景调查报告》—— 汇总与研判 · 决策地图。");
  s.addNotes("按四层打法推进：技术过关 → 商务立项 → 合规准入 → 战略对话。见第五部分。");
}

/* 一览表 —— 两页 */
function rosterSlide(part, rows) {
  const s = pres.addSlide();
  titleBar(s, `人物一览表（${part}）`, "按重要程度排序 · 浅蓝底 = 本封邮件收件人");
  const head = ["姓名", "职位", "重要程度", "在本项目中的作用"].map((h, i) => ({
    text: h, options: {
      fontFace: F, fontSize: 9.5, bold: true, color: WHITE, fill: { color: NAVY },
      valign: "middle", align: i === 2 ? "center" : "left",
    },
  }));
  const body = rows.map((r) => ([
    { text: r[0], options: { fontFace: F, fontSize: 10, bold: true, color: NAVY, valign: "middle", fill: { color: r[4] ? "E8F1F7" : WHITE } } },
    { text: r[1], options: { fontFace: F, fontSize: 9, color: GREYD, valign: "middle", fill: { color: r[4] ? "E8F1F7" : WHITE } } },
    { text: stars(r[2]), options: { fontFace: F, fontSize: 10, color: r[2] >= 4 ? RED : r[2] === 3 ? AMBERD : GREY, valign: "middle", align: "center", fill: { color: r[4] ? "E8F1F7" : WHITE } } },
    { text: r[3], options: { fontFace: F, fontSize: 9, color: GREYD, valign: "middle", fill: { color: r[4] ? "E8F1F7" : WHITE } } },
  ]));
  s.addTable([head, ...body], {
    x: M, y: 1.4, w: CW, colW: [2.45, 3.25, 1.15, CW - 6.85],
    border: { type: "solid", color: "DCE5EC", pt: 1 }, rowH: 0.4, margin: 0.08, valign: "middle",
  });
  return s;
}
/* 头像一览图 —— 现场认人用 */
{
  const s = pres.addSlide();
  titleBar(s, "头像一览：25 人，按重要程度排序", "现场认人　·　浅蓝底 = 本封邮件收件人");
  const byKey = Object.fromEntries(PEOPLE.map((p) => [p.key, p]));
  const order = [
    "vichie", "tinari", "lee", "douglass", "salmon",
    "shah", "terrypaul", "dimitrievich", "kulka", "chard",
    "crump", "borys", "robson", "williams", "bonazza",
    "cd", "macdonnell", "marchand", "hart", "degier",
    "desouza", "woodworth", "pierce", "stewart", "parsons",
  ];
  const COLS = 5, cellW = CW / COLS, cellH = 1.06, top = 1.42;
  order.forEach((k, i) => {
    const p = byKey[k];
    const cx = M + (i % COLS) * cellW + cellW / 2;
    const cy = top + Math.floor(i / COLS) * cellH;
    if (p.group === "邮件人员") {
      s.addShape(pres.ShapeType.roundRect, {
        x: M + (i % COLS) * cellW + 0.04, y: cy, w: cellW - 0.08, h: cellH - 0.04,
        rectRadius: 0.05, fill: { color: "E8F1F7" }, line: { color: "E8F1F7" },
      });
    }
    const accent = p.stars >= 4 ? RED : p.stars === 3 ? AMBER : TEAL;
    avatar(s, p.key, p.init, cx, cy + 0.36, 0.6, accent, accent === AMBER ? NAVY : WHITE);
    s.addText(p.name, {
      x: M + (i % COLS) * cellW + 0.06, y: cy + 0.68, w: cellW - 0.12, h: 0.2,
      fontFace: F, fontSize: 8, bold: true, color: NAVY, align: "center", margin: 0, valign: "middle",
    });
    s.addText(stars(p.stars), {
      x: M + (i % COLS) * cellW + 0.06, y: cy + 0.86, w: cellW - 0.12, h: 0.16,
      fontFace: F, fontSize: 7, color: accent, align: "center", margin: 0, valign: "middle",
    });
  });
  foot(s, "头像取自 EverWind 官网团队页与相关机构官网（经《人员与出资方背景调查报告》收录）；无公开照片者以姓名缩写占位。★★★★★ 最终决策人 · ★★★★ 关键决策节点 · ★★★ 重要影响者 · ★★ 相关方 · ★ 边缘角色。");
}

rosterSlide("一 · 高影响力", [
  ["Trent Vichie", "CEO & Founder", 5, "最终决策人；前 Cologix 数据中心董事", false],
  ["Matthew Tinari", "CFO & CSO", 4, "资金闸门；法定责任人", false],
  ["Daniel Lee, CFA", "Chief of Staff / Corp Dev", 4, "商务与架构的关键节点", true],
  ["Chris Douglass", "VP, Renewables Construction", 4, "唯一有储能交付实绩者", true],
  ["Ian Salmon", "Chief Commercial Officer", 4, "唯一职责明确含「储能」的高管", false],
  ["Alap Shah", "未公开（疑 ST LNG 总裁）", 4, "数据中心关联最直接；身份待确认", true],
  ["Chief Terry Paul", "Membertou 酋长兼 CEO", 4, "一期风电 51% 多数股权代表", false],
  ["Don Dimitrievich", "Nuveen 组合经理", 4, "1.75 亿美元出资的拍板人", false],
  ["John Kulka", "Project Director, Green Fuels", 3, "邮件主送人；技术评估召集", true],
  ["Brendan Chard", "VP, Power", 3, "新斯科舍电网规则权威", false],
  ["Rebecca Crump", "Head of Renewables", 3, "KPI 即降本 —— 最易成为支持者", false],
  ["Matt Borys", "VP, Corporate Development", 3, "交易架构；熟悉 ECA 出口信贷", false],
]);
rosterSlide("二 · 关口与执行层", [
  ["Andrew Robson", "SVP, Terminals", 3, "场址、物流与 HSE 准入", false],
  ["Brad Williams", "Manager, Procurement", 3, "采购流程的准入关口", true],
  ["Jeff Bonazza", "Director, Environment & Permitting", 3, "消防与许可的一票否决", false],
  ["CD@everwindfuels.com", "疑企业发展部职能邮箱", 2, "决策层同步跟进的信号", true],
  ["Blaise MacDonnell", "Senior Project Manager", 2, "Point Tupper 场址知识权威", false],
  ["Glenn Marchand", "GM, Terminal Operations", 2, "现场执行；施工协调与动火许可", false],
  ["David Hart", "Marine Manager", 2, "船舶审核；海运危险品合规", false],
  ["Tyler de Gier", "Senior Manager, Development", 2, "选址、排布与土地", false],
  ["Jan-Peter DeSouza", "eunoia consulting 董事（外部顾问）", 1, "PMO／流程侧，非决策者", true],
  ["Emma Woodworth", "Controller", 1, "付款条款、开票与税务", false],
  ["Melvin Pierce", "Manager, Strait Marine Services", 1, "大件靠泊与非常规运输", false],
  ["Mark Stewart", "Director, Engagement", 1, "社区与政府关系；社会许可", false],
  ["Claire Parsons", "Director, Communications", 1, "对外宣传口径把关", false],
]);

/* ---------- 25 person slides ---------- */
function personSlide(p) {
  const s = pres.addSlide();
  const accent = p.stars >= 4 ? RED : p.stars === 3 ? AMBER : TEAL;
  const isEmail = p.group === "邮件人员";
  titleBar(s, `${p.name}　—　${p.cn}`, `${p.group}　·　${stars(p.stars)}　·　${p.tag}`);

  /* left dark card */
  const LX = M, LW = 3.5, LY = 1.4, LH = 5.15;
  card(s, LX, LY, LW, LH, isEmail ? NAVY2 : NAVY);
  avatar(s, p.key, p.init, LX + LW / 2, LY + 0.79, 1.1, accent, accent === AMBER ? NAVY : WHITE);
  s.addText(p.name, {
    x: LX + 0.16, y: LY + 1.44, w: LW - 0.32, h: 0.34, fontFace: F, fontSize: 15, bold: true,
    color: WHITE, align: "center", margin: 0, valign: "middle",
  });
  s.addText(p.en, {
    x: LX + 0.16, y: LY + 1.78, w: LW - 0.32, h: 0.44, fontFace: F, fontSize: 8.5,
    color: TEALLT, align: "center", margin: 0, valign: "top",
  });
  s.addText(stars(p.stars), {
    x: LX + 0.16, y: LY + 2.24, w: LW - 0.32, h: 0.26, fontFace: F, fontSize: 11,
    color: AMBER, align: "center", margin: 0, valign: "middle",
  });
  s.addShape(pres.ShapeType.rect, {
    x: LX + 0.24, y: LY + 2.58, w: LW - 0.48, h: 0.01, fill: { color: "2C4E6E" }, line: { color: "2C4E6E" },
  });
  let fy = LY + 2.68;
  p.facts.forEach((f) => {
    s.addText(f[0], { x: LX + 0.2, y: fy, w: 0.92, h: 0.3, fontFace: F, fontSize: 7.5, color: "7E98AD", margin: 0, valign: "top" });
    s.addText(f[1], { x: LX + 1.14, y: fy, w: LW - 1.36, h: 0.34, fontFace: F, fontSize: 8, bold: true, color: WHITE, margin: 0, valign: "top" });
    fy += 0.36;
  });
  s.addText("研判", { x: LX + 0.24, y: fy + 0.06, w: 1.2, h: 0.24, fontFace: F, fontSize: 9, bold: true, color: AMBER, margin: 0 });
  s.addText(p.verdict, {
    x: LX + 0.24, y: fy + 0.32, w: LW - 0.48, h: LY + LH - (fy + 0.36), fontFace: F, fontSize: 8,
    color: "C6DAE6", margin: 0, valign: "top",
  });

  /* right blocks */
  const RX = M + 3.75, RW = CW - 3.75;
  const blocks = [
    ["职责与履历", TEAL, p.duty, 1.4, 1.95],
    ["与本项目（储能）的关联", accent, p.link, 3.45, 1.85],
    ["沟通建议", AMBER, p.comm, 5.4, 1.15],
  ];
  blocks.forEach((b) => {
    card(s, RX, b[3], RW, b[4], WHITE);
    s.addShape(pres.ShapeType.ellipse, { x: RX + 0.22, y: b[3] + 0.22, w: 0.16, h: 0.16, fill: { color: b[1] }, line: { color: b[1] } });
    s.addText(b[0], {
      x: RX + 0.48, y: b[3] + 0.1, w: RW - 0.7, h: 0.38, fontFace: F, fontSize: 11.5, bold: true,
      color: NAVY, margin: 0, valign: "middle",
    });
    s.addText(bullets(b[2]), {
      x: RX + 0.24, y: b[3] + 0.5, w: RW - 0.48, h: b[4] - 0.62, fontFace: F, fontSize: 8.5,
      color: GREYD, paraSpaceAfter: 3, margin: 0, valign: "top",
    });
  });
  foot(s, `资料来源：《EverWind 人员与出资方背景调查报告》(2026-07-29) · 可信度：${p.cred}。凡「推测」「疑为」字样均未经证实，现场不得作为既定事实引用。`);
  return s;
}
PEOPLE.forEach(personSlide);

/* =========================================================
   SECTION 3 — FUNDERS
   ========================================================= */
divider(3, "资金与出资方", "Who funds it, who can veto it",
  ["Nuveen 1.75 亿美元（2026-03）· EDC 债务额度 · 联邦与省级公共资金",
   "Membertou 原住民财团持一期风电 51% 多数股权",
   "Stonepeak / Cologix 网络 —— CEO 的数据中心原生人脉"]);

{
  const s = pres.addSlide();
  titleBar(s, "出资方与股权方总览", "资金结构");
  const rows = [
    ["Nuveen Energy Infra. Credit", "US$175M（约 CAD$240M）", "已到位", "2026-03；EPIC II 基金，基石为多家加拿大养老金与保险公司；技术尽调方 DNV", GREEN],
    ["Membertou 领导的原住民财团", "一期风电 51% 股权", "多数股东", "Membertou、Paqtnkek、Potlotek 三个米克马克社区；牵头人 Chief Terry Paul", RED],
    ["Export Development Canada", "CAD$125M 宣布 / 约 166M", "已落定", "联邦出口信贷机构 (ECA)；2023-11 原则性协议", GREEN],
    ["Transport Canada 绿色航运走廊", "CAD$22.5M", "已获批", "2024-10；用于 Point Tupper 码头海事与岸基基础设施", GREEN],
    ["Uniper + E.ON（承购方）", "合计 100 万吨/年绿氨", "仍为 MOU", "2022-08 签署；商业运营时间表已从 2025 推迟至 2028", AMBER],
    ["Stonepeak / Cologix 网络", "非现有出资方", "战略线索", "CEO 的原生资本与数据中心人脉 —— 本报告最重要的战略发现", AMBER],
  ];
  const head = ["出资方 / 股权方", "规模", "状态", "说明"].map((h) => ({
    text: h, options: { fontFace: F, fontSize: 9.5, bold: true, color: WHITE, fill: { color: NAVY }, valign: "middle" },
  }));
  const body = rows.map((r, i) => ([
    { text: r[0], options: { fontFace: F, fontSize: 10, bold: true, color: NAVY, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[1], options: { fontFace: F, fontSize: 9, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[2], options: { fontFace: F, fontSize: 9, bold: true, color: r[4], valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[3], options: { fontFace: F, fontSize: 9, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
  ]));
  s.addTable([head, ...body], {
    x: M, y: 1.4, w: CW, colW: [2.9, 2.1, 1.1, CW - 6.1],
    border: { type: "solid", color: "DCE5EC", pt: 1 }, rowH: 0.48, margin: 0.08, valign: "middle",
  });
  card(s, M, 5.05, CW, 1.6, NAVY);
  s.addText("对我方的三条直接含义", { x: M + 0.3, y: 5.2, w: 6, h: 0.32, fontFace: F, fontSize: 12.5, bold: true, color: AMBER, margin: 0 });
  s.addText(bullets([
    "「可融资性」是核心卖点：认证齐全、技术风险可控、质保有保障 —— 直接对应 Nuveen 的关切；若已通过 DNV 相关认证，务必标出",
    "EverWind 已在使用 ECA 融资工具（EDC），其财务团队熟悉这套逻辑 —— 中信保／进出口银行的买方信贷配套可能比降价更有说服力",
    "原住民财团持多数股权：环境全生命周期、退役回收、供应链溯源与本地就业，都应主动写进方案，而非被动应答",
  ]), {
    x: M + 0.3, y: 5.56, w: CW - 0.6, h: 1.0, fontFace: F, fontSize: 9.5, color: "C6DAE6",
    paraSpaceAfter: 4, margin: 0, valign: "top",
  });
  foot(s, "来源：《EverWind 人员与出资方背景调查报告》第三部分 · 可能的外部投资人与出资方。");
}

/* 4 org slides */
function orgSlide(o) {
  const s = pres.addSlide();
  titleBar(s, o.name, `${o.tag}`);
  card(s, M, 1.4, 3.5, 5.15, NAVY);
  s.addShape(pres.ShapeType.ellipse, { x: M + 1.2, y: 1.64, w: 1.1, h: 1.1, fill: { color: TEAL }, line: { color: TEAL } });
  s.addText(o.init, {
    x: M + 1.2, y: 1.64, w: 1.1, h: 1.1, fontFace: F, fontSize: o.init.length > 3 ? 15 : 19, bold: true,
    color: WHITE, align: "center", valign: "middle", margin: 0,
  });
  s.addText(o.cn, { x: M + 0.16, y: 2.9, w: 3.18, h: 0.5, fontFace: F, fontSize: 12, bold: true, color: WHITE, align: "center", margin: 0, valign: "top" });
  let fy = 3.5;
  o.facts.forEach((f) => {
    s.addText(f[0], { x: M + 0.24, y: fy, w: 1.15, h: 0.3, fontFace: F, fontSize: 8, color: "7E98AD", margin: 0, valign: "top" });
    s.addText(f[1], { x: M + 1.42, y: fy, w: 1.84, h: 0.44, fontFace: F, fontSize: 8.5, bold: true, color: WHITE, margin: 0, valign: "top" });
    fy += 0.48;
  });
  s.addText("研判", { x: M + 0.24, y: fy + 0.06, w: 1.2, h: 0.24, fontFace: F, fontSize: 9, bold: true, color: AMBER, margin: 0 });
  s.addText(o.verdict, {
    x: M + 0.24, y: fy + 0.32, w: 3.02, h: 6.55 - (fy + 0.36), fontFace: F, fontSize: 8,
    color: "C6DAE6", margin: 0, valign: "top",
  });

  const RX = M + 3.75, RW = CW - 3.75;
  card(s, RX, 1.4, RW, 2.65, WHITE);
  s.addShape(pres.ShapeType.ellipse, { x: RX + 0.22, y: 1.62, w: 0.16, h: 0.16, fill: { color: TEAL }, line: { color: TEAL } });
  s.addText("背景与交易概况", { x: RX + 0.48, y: 1.5, w: RW - 0.7, h: 0.38, fontFace: F, fontSize: 11.5, bold: true, color: NAVY, margin: 0, valign: "middle" });
  s.addText(bullets(o.body), {
    x: RX + 0.24, y: 1.9, w: RW - 0.48, h: 2.0, fontFace: F, fontSize: 8.5, color: GREYD, paraSpaceAfter: 4, margin: 0, valign: "top",
  });

  card(s, RX, 4.15, RW, 2.4, WHITE);
  s.addShape(pres.ShapeType.ellipse, { x: RX + 0.22, y: 4.37, w: 0.16, h: 0.16, fill: { color: AMBER }, line: { color: AMBER } });
  s.addText("与本项目（储能）的关联", { x: RX + 0.48, y: 4.25, w: RW - 0.7, h: 0.38, fontFace: F, fontSize: 11.5, bold: true, color: NAVY, margin: 0, valign: "middle" });
  s.addText(bullets(o.link), {
    x: RX + 0.24, y: 4.65, w: RW - 0.48, h: 1.78, fontFace: F, fontSize: 8.5, color: GREYD, paraSpaceAfter: 4, margin: 0, valign: "top",
  });
  foot(s, "资料来源：《EverWind 人员与出资方背景调查报告》第三部分。");
  return s;
}
ORGS.forEach(orgSlide);

/* 项目进度与硬事实 */
{
  const s = pres.addSlide();
  titleBar(s, "项目进度与三个硬事实", "背景核对");
  const facts = [
    ["尚未做出最终投资决定（FID）", RED, [
      "风电与氢氨项目均未 FID",
      "对方逻辑：先锁定 offtake 并据此完成融资，项目才会开建",
      "含义：所有排产计划建立在一个尚未闭合的前提上",
    ]],
    ["承购仍停留在 MOU", RED, [
      "Uniper 与 E.ON 合计 100 万吨/年，仍为承购谅解备忘录",
      "商业运营时间表已从 2025 年推迟至 2028 年",
      "含义：项目现金流来源尚未最终确定",
    ]],
    ["但资金侧刚刚补强", GREEN, [
      "2026-03 获 Nuveen 1.75 亿美元结构化投资",
      "一期 650+ MW 风电计划 2026 开工、2028 投运",
      "含义：未来两年的可支配资本是明确的",
    ]],
  ];
  const fw = (CW - 0.7) / 3;
  facts.forEach((f, i) => {
    const x = M + i * (fw + 0.35);
    card(s, x, 1.4, fw, 3.3, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.4, w: fw, h: 0.95, rectRadius: 0.07, fill: { color: f[1] }, line: { color: f[1] } });
    s.addText(f[0], {
      x: x + 0.22, y: 1.4, w: fw - 0.44, h: 0.95, fontFace: F, fontSize: 14, bold: true, color: WHITE, margin: 0, valign: "middle",
    });
    s.addText(bullets(f[2]), {
      x: x + 0.26, y: 2.5, w: fw - 0.52, h: 2.05, fontFace: F, fontSize: 10, color: GREYD, paraSpaceAfter: 11, margin: 0, valign: "top",
    });
  });
  card(s, M, 4.95, CW, 1.7, NAVY);
  s.addText("对我方的直接含义", { x: M + 0.3, y: 5.1, w: 5, h: 0.34, fontFace: F, fontSize: 12.5, bold: true, color: AMBER, margin: 0 });
  s.addText(bullets([
    "报价可以给，但排产必须绑定「有效预付款到账」而非「口头 PO 意向」",
    "若对方要求长有效期报价，需附带原材料价格调整条款（当前区间已上浮 10–30%）",
    "警惕「先给个方案和价格用于内部立项／融资」—— 我方文件可能被用作对外融资材料",
    "★ 但也要看到另一面：Nuveen 的钱刚到位、风电 2026 开工，这是一个真实存在的采购窗口",
  ]), {
    x: M + 0.3, y: 5.46, w: CW - 0.6, h: 1.05, fontFace: F, fontSize: 9.5, color: "C6DAE6", paraSpaceAfter: 4, margin: 0, valign: "top",
  });
  foot(s, "来源：调查报告；EverWind / Nuveen 2026-03 联合公告；CBC News、Global News、The Energy Mix 等公开报道。");
}

/* =========================================================
   SECTION 4 — THE 1 GWh QUESTION
   ========================================================= */
divider(4, "核心疑点：backup 为什么要 1 GWh", "The one question that unlocks everything",
  ["1 GWh 不是常规后备电源的量级 —— 它是自持供电的量级",
   "三条独立线索指向：这可能是一次战略布局，而非偶然询价",
   "现场用技术问题去问商业真相，比直接质疑有效得多"]);

{
  const s = pres.addSlide();
  titleBar(s, "重新判断：这可能不是一次普通的设备询价", "疑点 · 线索");
  card(s, M, 1.4, CW, 0.82, NAVY);
  s.addText("三条互相独立的线索，指向同一个方向 —— 数据中心不是借口，可能是真实的战略方向。", {
    x: M + 0.3, y: 1.4, w: CW - 0.6, h: 0.82, fontFace: F, fontSize: 12.5, bold: true, color: WHITE, margin: 0, valign: "middle",
  });

  const clues = [
    ["线索一", "CEO 本人做过数据中心", "Trent Vichie 在创办 EverWind 之前是北美数据中心与互联平台 Cologix 的董事兼联合创始人（2017 年 Stonepeak 收购其多数股权后进入董事会）。当一家绿氢公司出现「数据中心储能」议题时，通常解释是机会主义延伸；但如果 CEO 本人做过这门生意，更可能是有意识的战略布局。", RED],
    ["线索二", "两位「头衔不匹配」的开发型高管", "邮件中出现的 Alap Shah（LNG + 电力 + 数据中心背景，EverWind 职位未公开）与官网收录的 Ian Salmon（LNG + CNG + 储能背景，唯一职责明确含 energy storage 的高管），都与绿氨主业并不直接相关。两人很可能属于同一条新业务线。", AMBER],
    ["线索三", "电力窗口期：风电先到，绿氨后到", "绿氨出口时间表已从 2025 年推迟至 2028 年，且承购仍为 MOU；而一期 650+ MW 风电计划 2026 开工、2028 前后投运。中间存在一段电力无处消纳的窗口期 —— 而数据中心正是填补该窗口的理想负荷：建设快、用电稳定、付费能力强、不依赖跨大西洋航运。", AMBER],
  ];
  let y = 2.36;
  clues.forEach((c) => {
    card(s, M, y, CW, 1.28, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x: M, y, w: 1.5, h: 1.28, rectRadius: 0.07, fill: { color: c[3] }, line: { color: c[3] } });
    s.addText(c[0], { x: M + 0.12, y, w: 1.26, h: 1.28, fontFace: F, fontSize: 12.5, bold: true, color: c[3] === AMBER ? NAVY : WHITE, align: "center", margin: 0, valign: "middle" });
    s.addText(c[1], { x: M + 1.72, y: y + 0.14, w: CW - 2.0, h: 0.32, fontFace: F, fontSize: 12, bold: true, color: NAVY, margin: 0, valign: "middle" });
    s.addText(c[2], { x: M + 1.72, y: y + 0.46, w: CW - 2.0, h: 0.72, fontFace: F, fontSize: 9, color: GREYD, margin: 0, valign: "top" });
    y += 1.36;
  });
  card(s, M, 6.5, CW, 0.5, "FBEEE6");
  s.addText("战略含义：电（650MW+ 风电）、地（Point Tupper 场址与港口）、人脉（CEO 的数据中心经验）—— 三项要素已齐，缺的正是储能。", {
    x: M + 0.25, y: 6.5, w: CW - 0.5, h: 0.5, fontFace: F, fontSize: 10.5, bold: true, color: AMBERD, margin: 0, valign: "middle",
  });
  s.addNotes("这页把整个项目的性质重新定义了。若成立，我们面对的不是一次采购询价，而是一个战略级机会——同时意味着全球主要储能厂商都会被接触。");
}

{
  const s = pres.addSlide();
  titleBar(s, "Backup 为什么会需要 1 GWh？", "疑点 · 核心问题");

  /* top: the arithmetic */
  card(s, M, 1.4, 6.05, 1.95, "FBEEE6");
  s.addText("对方给出的需求", { x: M + 0.28, y: 1.52, w: 5.4, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: AMBERD, margin: 0 });
  s.addText("约 1 GWh · 10 小时时长 · 约 24 次/年", {
    x: M + 0.28, y: 1.84, w: 5.5, h: 0.5, fontFace: F, fontSize: 17, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
  s.addText("用途口径：backup（后备电源）。我方技术交流已确认 PCS 侧无障碍，电池侧按约 24 次/年循环评估寿命无问题。", {
    x: M + 0.28, y: 2.4, w: 5.5, h: 0.8, fontFace: F, fontSize: 9.5, color: GREYD, margin: 0, valign: "top",
  });

  card(s, M + 6.3, 1.4, CW - 6.3, 1.95, TINT);
  s.addText("这个数字反推出来的东西", { x: M + 6.58, y: 1.52, w: 5.2, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: TEAL, margin: 0 });
  s.addText("1 GWh ÷ 10 h ≈ 100 MW 级负荷", {
    x: M + 6.58, y: 1.84, w: 5.2, h: 0.5, fontFace: F, fontSize: 17, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
  s.addText("100 MW 是一个大型园区级负荷。要为这样的负荷提供 10 小时后备，等于要求该负荷在完全脱离外部电源的情况下自持接近半天。", {
    x: M + 6.58, y: 2.4, w: CW - 6.6, h: 0.8, fontFace: F, fontSize: 9.5, color: GREYD, margin: 0, valign: "top",
  });

  /* middle: why unusual */
  card(s, M, 3.5, CW, 1.68, WHITE);
  s.addText("为什么这不是常规的 backup 配置", { x: M + 0.28, y: 3.62, w: 6, h: 0.32, fontFace: F, fontSize: 12, bold: true, color: NAVY, margin: 0 });
  s.addText(bullets([
    "常规后备电源的做法是「分钟级电池 + 柴油／燃气发电机」—— 电池负责毫秒到分钟的切换，长时段由发电机顶。用纯电池做 10 小时后备，单位成本高出一个数量级",
    "既然对方仍选择纯电池路线，说明有一个约束条件让发电机不可用或不可接受 —— 这个约束是什么，就是本次考察最该问出来的东西",
    "24 次/年 ≈ 每月约两次动用。这不像故障率驱动的应急备电，更像是按可预期的规律性事件设计的（例如深度风电小发、检修窗口、或电网受限时段）",
  ]), {
    x: M + 0.28, y: 3.98, w: CW - 0.56, h: 1.1, fontFace: F, fontSize: 9.5, color: GREYD, paraSpaceAfter: 5, margin: 0, valign: "top",
  });

  /* bottom: hypotheses */
  const hyp = [
    ["假设 A", "绿色承诺不允许用柴发", "EverWind 是绿色燃料公司，且受公共资金与德国买方的可持续性审视。在其场址上架柴油发电机，叙事与合规成本都极高。", TEAL],
    ["假设 B", "并网受限，需要自持运行", "新斯科舍电网容量有限、并网排队漫长。若负荷需要在弱网或孤岛条件下运行，10 小时储能正是必需的能量缓冲。", AMBER],
    ["假设 C", "名为 backup，实为风电消纳与 firming", "风电出力波动与恒定负荷之间的差额必须靠储能弥合。10 小时正好覆盖一次深度风电小发过程。", RED],
  ];
  const hw = (CW - 0.5) / 3;
  hyp.forEach((h, i) => {
    const x = M + i * (hw + 0.25);
    card(s, x, 5.32, hw, 1.3, TINT);
    s.addText(`${h[0]}　${h[1]}`, { x: x + 0.18, y: 5.42, w: hw - 0.36, h: 0.36, fontFace: F, fontSize: 10.5, bold: true, color: h[3] === AMBER ? AMBERD : h[3], margin: 0, valign: "middle" });
    s.addText(h[2], { x: x + 0.18, y: 5.78, w: hw - 0.36, h: 0.78, fontFace: F, fontSize: 8.5, color: GREYD, margin: 0, valign: "top" });
  });
  foot(s, "现场用法：不要直接质疑用途。改为技术提问 ——「10 小时和 1 GWh 是怎么定出来的？对应什么负荷、允许断电多久、为什么不用发电机？」让对方自己描述负荷，答案自然浮现。");
  s.addNotes("全场最重要的一页。三个假设对应三种完全不同的项目性质，也对应三种不同的报价与合作策略。");
}

/* 问题清单 1 */
{
  const s = pres.addSlide();
  titleBar(s, "现场必问清单（一）：需求与技术", "提问 · 1/2　建议由技术同事主问");
  const groups = [
    ["A. 1 GWh 的来源", TEAL, [
      "这 1 GWh 服务的是哪一个负荷？在厂区平面上位于哪里？",
      "10 小时时长与 24 次/年是怎么推算出来的 —— 按什么事件、什么概率？",
      "为什么不采用「短时电池 + 发电机」的常规后备方案？约束条件是什么？",
      "是一次性建成 1 GWh，还是分期？分期节奏与触发条件是什么？",
    ]],
    ["B. 并网与运行方式", NAVY2, [
      "并网点在哪、电压等级多少？是否已向 Nova Scotia Power 提交接入申请？",
      "并网排队序位与预计取得并网协议 (IA) 的时间？",
      "是并网运行、离网运行，还是可切换的孤岛模式？黑启动有无要求？",
      "与一期 650 MW 风电的关系：共址、专线，还是经公网？",
    ]],
    ["C. 边界与配套", AMBER, [
      "变压器、开关柜由谁供货？认证责任如何划分？",
      "EMS / SCADA 由谁集成？是否已选定第三方？",
      "消防方案与 UL 9540A 大规模燃烧测试报告的具体要求？NFPA 855 如何适用？",
      "土建、基础与安装由谁承担？安装承包商是否须为本地资质？",
    ]],
  ];
  const gh = 1.65;
  let y = 1.4;
  groups.forEach((g) => {
    card(s, M, y, CW, gh, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x: M, y, w: 2.35, h: gh, rectRadius: 0.07, fill: { color: g[1] }, line: { color: g[1] } });
    s.addText(g[0], { x: M + 0.2, y, w: 1.95, h: gh, fontFace: F, fontSize: 13.5, bold: true, color: g[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle" });
    s.addText(bullets(g[2]), {
      x: M + 2.6, y: y + 0.14, w: CW - 2.9, h: gh - 0.28, fontFace: F, fontSize: 10, color: GREYD, paraSpaceAfter: 5, margin: 0, valign: "top",
    });
    y += gh + 0.16;
  });
  foot(s, "A 组是本次的核心。对口人：Chris Douglass（储能交付）· John Kulka（技术召集）· Brendan Chard（并网与电网价值）。");
}

/* 问题清单 2 */
{
  const s = pres.addSlide();
  titleBar(s, "现场必问清单（二）：商务、资金与决策", "提问 · 2/2　建议由商务同事主问");
  const groups = [
    ["D. 项目与资金", TEAL, [
      "本笔采购属于哪个项目？是否已列入 Nuveen 融资的既定用途？",
      "签约主体是哪一层实体？是否为 SPV？能否提供母公司担保？",
      "是否需要 Membertou 原住民财团同意？其审议流程与时间？",
      "可接受的预付款比例与付款节点？能否开立信用证或保函？",
    ]],
    ["E. 采购流程与竞争", NAVY2, [
      "本次是询价、初步方案还是正式招标？后续流程与时间表？",
      "供应商准入与资格审查流程是什么？由谁最终批准？",
      "同时在接触哪些供应商？评标口径是总价还是全生命周期成本？",
      "技术尽调是否由 DNV 执行？是否要求 DNV 认可的产品？",
    ]],
    ["F. 战略与合作深度", AMBER, [
      "数据中心方向的最终用电客户类型、规模预期与时间表？",
      "对方希望的是单次供货，还是长期储能合作伙伴？",
      "是否有兴趣讨论供应商融资／出口信贷 (ECA) 配套安排？",
      "Alap Shah 在本项目中的角色 —— 由谁牵头技术评估与新业务方向？",
    ]],
  ];
  const gh = 1.65;
  let y = 1.4;
  groups.forEach((g) => {
    card(s, M, y, CW, gh, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x: M, y, w: 2.35, h: gh, rectRadius: 0.07, fill: { color: g[1] }, line: { color: g[1] } });
    s.addText(g[0], { x: M + 0.2, y, w: 1.95, h: gh, fontFace: F, fontSize: 13.5, bold: true, color: g[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle" });
    s.addText(bullets(g[2]), {
      x: M + 2.6, y: y + 0.14, w: CW - 2.9, h: gh - 0.28, fontFace: F, fontSize: 10, color: GREYD, paraSpaceAfter: 5, margin: 0, valign: "top",
    });
    y += gh + 0.16;
  });
  foot(s, "F 组问题决定本项目的性质与我方投入等级，务必当面问到明确答复，并在会议纪要中原话记录。");
}

/* =========================================================
   SECTION 5 — PLAYBOOK
   ========================================================= */
divider(5, "打法与执行", "Four layers, three must-answer questions",
  ["按战略机会对待，而非普通订单", "四层打法：技术过关 → 商务立项 → 合规准入 → 战略对话",
   "差异化必须来自技术之外：融资配套、交付确定性、本地化承诺、长期服务"]);

{
  const s = pres.addSlide();
  titleBar(s, "分层打法：四层推进路径", "打法");
  const layers = [
    ["第一层", "技术过关", TEAL, "Chris Douglass + John Kulka + Brendan Chard", [
      "出最强技术材料：可核查业绩、并网方案、EMS/BMS 架构",
      "消防与热失控测试报告（UL9540A）前置提供",
      "性能保证条款：容量衰减曲线、可用率、往返效率",
    ]],
    ["第二层", "商务立项", NAVY2, "Daniel Lee + Matt Borys + Matthew Tinari", [
      "讲商业模式、回报结构与风险分配，而非产品参数",
      "★ 主动提出出口信贷（中信保／进出口银行）配套 —— Borys 最熟悉的工具",
      "准备全生命周期成本 (LCOS) 与敏感性分析",
    ]],
    ["第三层", "合规准入", AMBER, "Brad Williams + Jeff Bonazza + Andrew Robson", [
      "提前备齐 CSA / UL9540A / NFPA 855 符合性材料",
      "保险与保函、海运危险品申报与 HSE 方案",
      "安装承包商资质与安全记录 —— 超出要求地准备",
    ]],
    ["第四层", "战略对话", RED, "Ian Salmon + Alap Shah + Trent Vichie", [
      "谈长期伙伴关系与共同做大，而非单次供货",
      "以「帮助 EverWind 提前实现风电资产收益」为核心叙事",
      "Vichie 用投资人语言思考：讲平台价值与规模，不讲参数",
    ]],
  ];
  let y = 1.4;
  layers.forEach((l) => {
    card(s, M, y, CW, 1.22, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x: M, y, w: 1.35, h: 1.22, rectRadius: 0.07, fill: { color: l[2] }, line: { color: l[2] } });
    s.addText(l[0], { x: M + 0.1, y, w: 1.15, h: 1.22, fontFace: F, fontSize: 12, bold: true, color: l[2] === AMBER ? NAVY : WHITE, align: "center", margin: 0, valign: "middle" });
    s.addText(l[1], { x: M + 1.55, y: y + 0.14, w: 1.9, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: NAVY, margin: 0, valign: "middle" });
    s.addText(l[3], { x: M + 1.55, y: y + 0.5, w: 3.6, h: 0.6, fontFace: F, fontSize: 8.5, color: TEAL, margin: 0, valign: "top" });
    s.addText(bullets(l[4]), {
      x: M + 5.35, y: y + 0.12, w: CW - 5.6, h: 1.0, fontFace: F, fontSize: 9, color: GREYD, paraSpaceAfter: 3, margin: 0, valign: "top",
    });
    y += 1.3;
  });
  card(s, M, 6.62, CW, 0.5, TINT2);
  s.addText("横向：Rebecca Crump 是最可能的内部支持者（其 KPI 就是降本）；Membertou 财团须以实质商业伙伴对待，并准备供应链溯源与本地就业说明。", {
    x: M + 0.25, y: 6.62, w: CW - 0.5, h: 0.5, fontFace: F, fontSize: 10, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
}

{
  const s = pres.addSlide();
  titleBar(s, "三个必须尽快弄清的问题", "优先级");
  const qs = [
    ["Alap Shah 在 EverWind 的真实角色是什么？", "若确为 ST LNG 总裁并牵头数据中心方向，项目的规模逻辑将完全不同 —— 这会改变我们的报价策略与投入等级。建议以自然方式确认（例如询问由谁牵头本项目的技术评估），不要预设。", RED],
    ["这个数据中心项目的最终用电客户、规模预期与时间表？", "答案直接决定储能配置与报价策略。1 GWh 是起点还是全部？若是分期第一步，后续规模决定了我们该以什么条件拿下第一单。", AMBER],
    ["CD@everwindfuels.com 背后是谁？", "若为企业发展部职能邮箱，说明决策层已在同步阅读 —— 材料标准需相应提高，应补充公司实力、供应履历与长期合作能力的说明。", TEAL],
  ];
  let y = 1.45;
  qs.forEach((q, i) => {
    card(s, M, y, CW, 1.42, WHITE);
    numCircle(s, M + 0.3, y + 0.48, 0.5, i + 1, q[2]);
    s.addText(q[0], { x: M + 1.0, y: y + 0.16, w: CW - 1.3, h: 0.4, fontFace: F, fontSize: 14, bold: true, color: NAVY, margin: 0, valign: "middle" });
    s.addText(q[1], { x: M + 1.0, y: y + 0.6, w: CW - 1.3, h: 0.7, fontFace: F, fontSize: 10, color: GREYD, margin: 0, valign: "top" });
    y += 1.5;
  });
  card(s, M, 5.98, CW, 0.85, NAVY);
  s.addText("总体建议：提高投入等级，按战略机会而非普通订单对待。同时清醒认识到 —— 若这确是一个战略方向，全球主要储能厂商都会被接触，差异化必须来自技术之外：融资配套、交付确定性、本地化承诺与长期服务能力。", {
    x: M + 0.3, y: 5.98, w: CW - 0.6, h: 0.85, fontFace: F, fontSize: 11, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  foot(s, "来源：《EverWind 人员与出资方背景调查报告》—— 汇总与研判 · 核心判断与打法。");
}

{
  const s = pres.addSlide();
  titleBar(s, "现场口径：能说 / 谨慎说 / 不说", "话术");
  const cols = [
    ["可以主动说", GREEN, [
      "技术可行性：10 小时方案在 PCS 与电池侧均无障碍",
      "认证与合规进展：CSA、UL9540A、NFPA 855 的推进情况",
      "可核查的既往储能项目业绩与运行数据",
      "本地服务能力：预防性维护、现场检修、定期巡检与备件",
      "长期合作与融资配套的可能性（作为开放议题提出）",
    ]],
    ["谨慎表述", AMBER, [
      "价格：只给区间，并注明受原材料波动影响、有效期有限",
      "交期：以「收到有效预付款后 X 周」表述，不给绝对日期",
      "产能排期：不透露其他客户占用情况的细节",
      "对方尚未确认的项目规模：以问代答，不主动替对方设定",
    ]],
    ["不要说", RED, [
      "任何对成本结构、毛利与内部底价的暗示",
      "对「这到底是不是数据中心」的直接质疑",
      "对方尚未公开的项目信息（会表明我们做过背景调查）",
      "对其 FID、融资处境或公开争议的评价",
      "任何可被写入对方融资／招商材料的书面承诺",
    ]],
  ];
  const cw3 = (CW - 0.7) / 3;
  cols.forEach((c, i) => {
    const x = M + i * (cw3 + 0.35);
    card(s, x, 1.42, cw3, 4.7, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.42, w: cw3, h: 0.8, rectRadius: 0.07, fill: { color: c[1] }, line: { color: c[1] } });
    s.addText(c[0], { x: x + 0.22, y: 1.42, w: cw3 - 0.44, h: 0.8, fontFace: F, fontSize: 14.5, bold: true, color: c[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle" });
    s.addText(bullets(c[2]), {
      x: x + 0.26, y: 2.4, w: cw3 - 0.52, h: 3.55, fontFace: F, fontSize: 10, color: GREYD, paraSpaceAfter: 11, margin: 0, valign: "top",
    });
  });
  card(s, M, 6.28, CW, 0.5, TINT2);
  s.addText("原则：现场只收集信息、不产生承诺。任何书面材料离场前先内部过一遍。", {
    x: M + 0.25, y: 6.28, w: CW - 0.5, h: 0.5, fontFace: F, fontSize: 11, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
}

{
  const s = pres.addSlide();
  titleBar(s, "行前准备与会后 48 小时", "执行");
  card(s, M, 1.4, 6.05, 4.5, WHITE);
  s.addShape(pres.ShapeType.roundRect, { x: M, y: 1.4, w: 6.05, h: 0.8, rectRadius: 0.07, fill: { color: NAVY }, line: { color: NAVY } });
  s.addText("行前 checklist", { x: M + 0.25, y: 1.4, w: 5.5, h: 0.8, fontFace: F, fontSize: 14.5, bold: true, color: WHITE, margin: 0, valign: "middle" });
  s.addText(bullets([
    "确认会面时间、地点与出席名单，并对照本册人物档案预判来者",
    "打印本册人物页 + 两页问题清单（纸质，便于现场逐条勾选）",
    "准备可核查的储能业绩清单：项目、容量、投运时间、业主、可否参观",
    "准备认证与合规材料包：CSA、UL9540A、NFPA 855、保险与保函能力",
    "内部对齐价格区间与红线，明确谁有权表态、谁只能记录",
    "准备中英双语技术问题清单，避免现场翻译歧义",
  ]), {
    x: M + 0.28, y: 2.38, w: 5.5, h: 3.4, fontFace: F, fontSize: 10.5, color: GREYD, paraSpaceAfter: 13, margin: 0, valign: "top",
  });

  card(s, M + 6.35, 1.4, CW - 6.35, 4.5, WHITE);
  s.addShape(pres.ShapeType.roundRect, { x: M + 6.35, y: 1.4, w: CW - 6.35, h: 0.8, rectRadius: 0.07, fill: { color: TEAL }, line: { color: TEAL } });
  s.addText("会后 48 小时", { x: M + 6.6, y: 1.4, w: 5.5, h: 0.8, fontFace: F, fontSize: 14.5, bold: true, color: WHITE, margin: 0, valign: "middle" });
  s.addText(bullets([
    "当天整理纪要：逐条对照问题清单，标注「已答 / 含糊 / 未答」",
    "更新人物档案：职位、汇报关系、决策权限、联系方式与现场印象",
    "回答三个必答问题：Alap Shah 角色、项目规模与时间表、CD@ 归属",
    "给出结论：1 GWh 对应假设 A / B / C 哪一种，并说明依据",
    "确定投入等级：按普通订单还是战略机会推进，报请内部决策",
    "向对方发送后续邮件：确认共识事项与待办，不含新的价格承诺",
  ]), {
    x: M + 6.63, y: 2.38, w: CW - 6.95, h: 3.4, fontFace: F, fontSize: 10.5, color: GREYD, paraSpaceAfter: 13, margin: 0, valign: "top",
  });

  card(s, M, 6.05, CW, 0.78, "FBEEE6");
  s.addText("判断标准：如果回程时仍无法回答「这 1 GWh 到底给什么负荷、为什么不用发电机、谁签字」，那么这次考察未达成目标，需要安排第二次。", {
    x: M + 0.25, y: 6.05, w: CW - 0.5, h: 0.78, fontFace: F, fontSize: 11, bold: true, color: AMBERD, margin: 0, valign: "middle",
  });
}

{
  const s = pres.addSlide();
  titleBar(s, "资料来源与已知信息缺口", "附录");
  card(s, M, 1.4, 6.05, 3.4, TINT);
  s.addText("本册资料来源", { x: M + 0.28, y: 1.52, w: 5.5, h: 0.32, fontFace: F, fontSize: 12.5, bold: true, color: NAVY, margin: 0 });
  s.addText(bullets([
    "《EverWind 人员与出资方背景调查报告》(2026-07-29) —— 本册第二、三部分的全部内容来源",
    "该报告的原始来源：EverWind 官网团队页与新闻稿、加拿大联邦游说登记处、加拿大联邦公司注册处、企业新闻稿、行业与主流媒体、美国专利与监管备案、LinkedIn 公开页、B2B 商业名录",
    "我方内部周会纪要与往来邮件 (2026 年 7 月)",
  ]), {
    x: M + 0.28, y: 1.92, w: 5.5, h: 2.7, fontFace: F, fontSize: 9.5, color: GREYD, paraSpaceAfter: 8, margin: 0, valign: "top",
  });

  card(s, M + 6.35, 1.4, CW - 6.35, 3.4, "FBEEE6");
  s.addText("已知缺口（现场需补齐）", { x: M + 6.63, y: 1.52, w: 5.2, h: 0.32, fontFace: F, fontSize: 12.5, bold: true, color: AMBERD, margin: 0 });
  s.addText(bullets([
    "Alap Shah 在 EverWind 的真实头衔与职权（身份匹配度高但未经证实）",
    "CD@everwindfuels.com 的实际归属（推断为企业发展部职能邮箱）",
    "Brad Williams 的职业履历（公开渠道无记录，仅有 B2B 名录条目）",
    "Jan-Peter DeSouza 在 EverWind 的具体角色",
    "1 GWh 对应的具体项目、厂区位置与负荷清单",
    "并网申请状态、排队序位与 IA 取得时间",
    "采购流程阶段、评标口径与竞争对手情况",
  ]), {
    x: M + 6.63, y: 1.92, w: CW - 6.95, h: 2.7, fontFace: F, fontSize: 9.5, color: GREYD, paraSpaceAfter: 6, margin: 0, valign: "top",
  });

  card(s, M, 5.0, CW, 1.65, NAVY);
  s.addText("使用说明", { x: M + 0.3, y: 5.14, w: 5, h: 0.34, fontFace: F, fontSize: 12.5, bold: true, color: AMBER, margin: 0 });
  s.addText(bullets([
    "本册为内部准备材料，含我方判断与评级，不得提供给对方或第三方",
    "所有「推测」「疑为」「待确认」字样均表示尚未证实，现场不得作为既定事实引用",
    "星级为基于现有信息的内部评估，非对方正式层级 —— 不要在现场展示或提及",
    "回程后请据实修订本册人物档案，作为下一轮商务谈判的基础",
  ]), {
    x: M + 0.3, y: 5.5, w: CW - 0.6, h: 1.05, fontFace: F, fontSize: 9.5, color: "C6DAE6", paraSpaceAfter: 4, margin: 0, valign: "top",
  });
}

/* CLOSING */
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.ShapeType.ellipse, { x: 9.9, y: -2.0, w: 6.2, h: 6.2, fill: { color: NAVY2 }, line: { color: NAVY2 } });
  s.addShape(pres.ShapeType.ellipse, { x: 11.6, y: 4.2, w: 3.6, h: 3.6, fill: { color: "0E3050" }, line: { color: "0E3050" } });
  s.addText("带回三个答案", {
    x: M, y: 1.5, w: 9, h: 0.9, fontFace: F, fontSize: 36, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  const qs = [
    ["这 1 GWh 到底给什么负荷？为什么不用发电机？", "—— 决定项目的真实性质"],
    ["数据中心方向是真的吗？规模与时间表？", "—— 决定我方的投入等级"],
    ["谁签字、钱从哪来、谁能否决？", "—— 决定我方的收款风险"],
  ];
  let y = 2.8;
  qs.forEach((q, i) => {
    numCircle(s, M, y + 0.04, 0.5, i + 1, AMBER, NAVY);
    s.addText(q[0], { x: M + 0.78, y: y, w: 7.4, h: 0.42, fontFace: F, fontSize: 16, bold: true, color: WHITE, margin: 0, valign: "middle" });
    s.addText(q[1], { x: M + 8.3, y: y, w: 3.4, h: 0.42, fontFace: F, fontSize: 11, color: TEALLT, margin: 0, valign: "middle" });
    y += 0.85;
  });
  s.addText("EverWind 现场考察 · 哈利法克斯 · 2026 年 8 月 3–6 日", {
    x: M, y: 6.1, w: 9, h: 0.34, fontFace: F, fontSize: 11, color: "7E93A4", margin: 0,
  });
}

pres.writeFile({ fileName: "/tmp/claude-0/-home-user-EW/1858f928-d005-5161-8671-1a9fff97a6c5/scratchpad/ew/EverWind_现场考察准备.pptx" })
  .then((f) => console.log("WROTE", f));
