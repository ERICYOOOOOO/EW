const pptxgen = require("pptxgenjs");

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
const M = 0.62; // margin
const CW = W - M * 2; // content width

const sh = () => ({ type: "outer", color: "0A2540", blur: 10, offset: 2, angle: 90, opacity: 0.13 });

/* ---------------- helpers ---------------- */
function titleBar(slide, text, kicker) {
  if (kicker) {
    slide.addText(kicker, {
      x: M, y: 0.34, w: CW, h: 0.26,
      fontFace: F, fontSize: 11, bold: true, color: TEAL, charSpacing: 1.6, margin: 0,
    });
  }
  slide.addText(text, {
    x: M, y: kicker ? 0.6 : 0.44, w: CW, h: 0.62,
    fontFace: F, fontSize: 27, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
}

function foot(slide, text) {
  slide.addText(text, {
    x: M, y: 6.94, w: CW, h: 0.34,
    fontFace: F, fontSize: 8.5, color: "8A98A5", margin: 0, valign: "middle",
  });
}

function card(slide, x, y, w, h, fill) {
  slide.addShape(pres.ShapeType.roundRect, {
    x, y, w, h, rectRadius: 0.07,
    fill: { color: fill || TINT }, line: { color: fill || TINT }, shadow: sh(),
  });
}

function numCircle(slide, x, y, d, n, bg, fg) {
  slide.addShape(pres.ShapeType.ellipse, {
    x, y, w: d, h: d, fill: { color: bg }, line: { color: bg },
  });
  slide.addText(String(n), {
    x, y, w: d, h: d, fontFace: F, fontSize: d > 0.45 ? 15 : 11, bold: true,
    color: fg || WHITE, align: "center", valign: "middle", margin: 0,
  });
}

function divider(num, title, sub, bullets) {
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.ShapeType.ellipse, {
    x: 10.5, y: -1.5, w: 5.2, h: 5.2, fill: { color: NAVY2 }, line: { color: NAVY2 },
  });
  s.addShape(pres.ShapeType.ellipse, {
    x: 11.9, y: 4.4, w: 3.0, h: 3.0, fill: { color: "0E3050" }, line: { color: "0E3050" },
  });
  s.addText(String(num).padStart(2, "0"), {
    x: M, y: 2.0, w: 2.2, h: 1.5, fontFace: F, fontSize: 68, bold: true,
    color: AMBER, margin: 0, valign: "middle",
  });
  s.addText(title, {
    x: M, y: 3.35, w: 8.6, h: 0.8, fontFace: F, fontSize: 34, bold: true,
    color: WHITE, margin: 0, valign: "middle",
  });
  s.addText(sub, {
    x: M, y: 4.18, w: 8.6, h: 0.5, fontFace: F, fontSize: 13, color: TEALLT, margin: 0,
  });
  if (bullets) {
    s.addText(bullets.map((b, i) => ({
      text: b, options: { bullet: { code: "25AA" }, breakLine: i !== bullets.length - 1 },
    })), {
      x: M, y: 4.85, w: 8.8, h: 1.4, fontFace: F, fontSize: 11.5, color: "B9CBD8",
      paraSpaceAfter: 5, margin: 0,
    });
  }
  return s;
}

/* =========================================================
   1. COVER
   ========================================================= */
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.ShapeType.ellipse, { x: 9.7, y: -2.2, w: 6.6, h: 6.6, fill: { color: NAVY2 }, line: { color: NAVY2 } });
  s.addShape(pres.ShapeType.ellipse, { x: 11.4, y: 3.9, w: 4.2, h: 4.2, fill: { color: "0E3050" }, line: { color: "0E3050" } });
  s.addShape(pres.ShapeType.ellipse, { x: 10.9, y: 1.55, w: 1.5, h: 1.5, fill: { color: AMBER }, line: { color: AMBER } });

  s.addText("内部资料 · 仅供考察团使用", {
    x: M, y: 1.15, w: 8, h: 0.3, fontFace: F, fontSize: 11, bold: true,
    color: AMBER, charSpacing: 1.8, margin: 0,
  });
  s.addText("EverWind 现场考察准备", {
    x: M, y: 1.6, w: 9.6, h: 1.0, fontFace: F, fontSize: 42, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  s.addText("对方以「建设 AI 数据中心」名义询价储能 —— 我们去核实什么、问什么、带回什么", {
    x: M, y: 2.66, w: 9.4, h: 0.5, fontFace: F, fontSize: 14, color: TEALLT, margin: 0,
  });

  const meta = [
    ["地点", "加拿大 · 哈利法克斯 (Halifax, NS)"],
    ["时间", "2026 年 8 月 3 – 6 日"],
    ["项目号", "GoCA-25-002-AIDC-EW-01"],
    ["对手方", "EverWind Fuels（母公司 TDL Partners）"],
  ];
  meta.forEach((m, i) => {
    const x = M + (i % 2) * 4.75;
    const y = 3.75 + Math.floor(i / 2) * 0.82;
    s.addText(m[0], { x, y, w: 1.5, h: 0.28, fontFace: F, fontSize: 10, color: "7E93A4", margin: 0 });
    s.addText(m[1], { x, y: y + 0.27, w: 4.5, h: 0.34, fontFace: F, fontSize: 13.5, bold: true, color: WHITE, margin: 0 });
  });

  s.addText("编制：Gotion Canada  |  版本 v1.0  |  2026-07-30", {
    x: M, y: 6.55, w: 8, h: 0.3, fontFace: F, fontSize: 10, color: "6E8496", margin: 0,
  });
  s.addNotes("本页为封面。强调：本次是「带着疑问去核实」，不是单纯的商务拜访。全场核心任务是判断 EverWind 的储能需求是否真实、可融资、可交付。");
}

/* =========================================================
   2. EXECUTIVE SUMMARY
   ========================================================= */
{
  const s = pres.addSlide();
  titleBar(s, "一页结论：出发前必须记住的五件事", "EXECUTIVE SUMMARY");

  const items = [
    ["“AIDC”这个名义大概率不成立", "公司公开披露、法定申报文件、省级监管表态三个层次均无 AI 数据中心支撑；已有报告结论维持不变。", RED],
    ["但需求本身可能是真的 —— 只是不叫 AIDC", "Point Tupper 公开方案中本就含 50MW / 100MWh 储能，选址与产业动机成立。储能需求真实，用途标签存疑。", AMBER],
    ["技术参数自相矛盾，这是最强抓手", "对方要 10 小时时长、约 24 次/年循环。这是「应急/孤岛备电」曲线，不是 AI 数据中心（典型 2–4 小时、高频循环）。", AMBER],
    ["对方尚未 FID、尚无已签约 offtake", "风电与氢氨项目均未做最终投资决定，德国 Uniper / E.ON 仍停留在 MOU。付款与排产风险必须前置。", RED],
    ["我方三大合规风险要当面交底", "CSA 逐产品认证、加拿大对华电池加税悬而未决、Gotion 政治敏感度。这三项决定项目能否真正落地。", TEAL],
  ];

  let y = 1.42;
  items.forEach((it, i) => {
    card(s, M, y, CW, 1.0, i % 2 === 0 ? TINT : "FFFFFF");
    numCircle(s, M + 0.26, y + 0.28, 0.44, i + 1, it[2]);
    s.addText(it[0], {
      x: M + 0.86, y: y + 0.13, w: 4.95, h: 0.72, fontFace: F, fontSize: 13.5, bold: true,
      color: NAVY, margin: 0, valign: "middle",
    });
    s.addText(it[1], {
      x: M + 5.95, y: y + 0.11, w: CW - 6.25, h: 0.78, fontFace: F, fontSize: 10.5,
      color: GREYD, margin: 0, valign: "middle",
    });
    y += 1.07;
  });

  foot(s, "结论综合自：已有《人员与出资方调查报告》《全景调查报告》《EverWind_信息整理》要点、公司公开披露、加拿大联邦/省级公开文件，以及我方内部会议纪要（2026-07-30）。");
  s.addNotes("如果只讲一页，就讲这页。第3条（10小时 / 24次年循环）是现场最有力的切入点——用技术问题去问商业真相，对方很难绕开。");
}

/* =========================================================
   3. AGENDA
   ========================================================= */
{
  const s = pres.addSlide();
  titleBar(s, "本册结构", "目录");

  const secs = [
    ["行程与目标", "我们为什么被邀请、这趟必须拿到什么", ["三个考察目标", "接触时间线", "会面对象与我方分工"]],
    ["对手方：组织与人", "谁说了算、谁能签字、谁只是传话", ["公司速览", "控股结构", "关键人物与背景"]],
    ["资金与项目真实进度", "钱从哪来、批文到哪一步、有没有 FID", ["资金来源表", "项目与审批状态", "三个硬事实"]],
    ["核心疑点：到底是不是 AIDC", "已有结论 + 新增技术反证 + 情景推演", ["三层无支撑", "参数反证", "现场必问清单"]],
    ["我方口径、风险与执行", "能说什么、不能说什么、回来做什么", ["交付窗口", "三大合规风险", "行前与会后清单"]],
  ];

  let y = 1.4;
  secs.forEach((sec, i) => {
    card(s, M, y, CW, 1.0, WHITE);
    numCircle(s, M + 0.28, y + 0.28, 0.44, i + 1, i === 3 ? AMBER : TEAL);
    s.addText(sec[0], {
      x: M + 0.88, y: y + 0.14, w: 3.5, h: 0.36, fontFace: F, fontSize: 15, bold: true, color: NAVY, margin: 0,
    });
    s.addText(sec[1], {
      x: M + 0.88, y: y + 0.52, w: 5.0, h: 0.34, fontFace: F, fontSize: 10, color: GREY, margin: 0,
    });
    s.addText(sec[2].join("　·　"), {
      x: M + 6.2, y: y + 0.2, w: CW - 6.5, h: 0.6, fontFace: F, fontSize: 10.5, color: TEAL, margin: 0, valign: "middle",
    });
    y += 1.07;
  });
  foot(s, "结构沿用已有《EverWind_信息整理》的四段式（组织结构 / 资金来源 / 项目情况 / 项目疑问），并增加第五部分「我方口径与执行」以服务本次现场考察。");
}

/* =========================================================
   SECTION 1
   ========================================================= */
divider(1, "行程与目标", "Why we are going — and what must come back",
  ["对方主动询价，名义是「为 AI 数据中心配套储能」", "我方需求方向：10 小时时长方案、2580 机型重新报价", "目标窗口：今年 10 月下 PO → 明年 2–3 月出货"]);

/* 1.1 三个目标 */
{
  const s = pres.addSlide();
  titleBar(s, "这趟必须拿回来的三样东西", "考察目标");

  const goals = [
    ["验证需求真伪", TEAL, [
      "储能到底服务于哪一个负荷？",
      "10 小时 / 24 次年循环从何而来？",
      "是否已进入 NSP 并网排队？",
      "与已公开的 50MW/100MWh 是同一笔吗？",
    ]],
    ["锁定技术边界", NAVY2, [
      "并网点电压等级与短路容量",
      "变压器由谁供、认证归谁",
      "EMS / SCADA 接口与归属",
      "消防、间距、UL9540A 报告要求",
    ]],
    ["摸清决策链与钱", AMBER, [
      "谁签字：项目层还是 TDL 层？",
      "本笔采购的资金来自哪一笔融资？",
      "是否绑定 FID / offtake 前置条件？",
      "预付款比例与付款节点能否接受？",
    ]],
  ];

  const gw = (CW - 0.7) / 3;
  goals.forEach((g, i) => {
    const x = M + i * (gw + 0.35);
    card(s, x, 1.45, gw, 4.6, WHITE);
    s.addShape(pres.ShapeType.roundRect, {
      x, y: 1.45, w: gw, h: 0.92, rectRadius: 0.07,
      fill: { color: g[1] }, line: { color: g[1] },
    });
    s.addText(g[0], {
      x: x + 0.24, y: 1.45, w: gw - 0.48, h: 0.92, fontFace: F, fontSize: 17, bold: true,
      color: WHITE, margin: 0, valign: "middle",
    });
    s.addText(g[2].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== g[2].length - 1 },
    })), {
      x: x + 0.28, y: 2.55, w: gw - 0.56, h: 3.35, fontFace: F, fontSize: 11.5,
      color: GREYD, paraSpaceAfter: 15, margin: 0, valign: "top",
    });
  });

  card(s, M, 6.2, CW, 0.62, TINT2);
  s.addText("判断标准：任何一条拿不到明确答案，都不构成「可排产」的依据 —— 宁可回来补问，不要在现场给出可被引用的承诺。", {
    x: M + 0.25, y: 6.2, w: CW - 0.5, h: 0.62, fontFace: F, fontSize: 11.5, bold: true,
    color: NAVY, margin: 0, valign: "middle",
  });
  s.addNotes("三个目标按优先级排序：需求真伪 > 技术边界 > 决策链。如果时间不够，优先保证第一列问完。");
}

/* 1.2 时间线 + 分工 */
{
  const s = pres.addSlide();
  titleBar(s, "接触时间线与现场分工", "背景");

  s.addText("接触脉络", { x: M, y: 1.4, w: 6, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: TEAL, margin: 0 });

  const tl = [
    ["前期", "对方就「数据中心配套储能」发起询价，我方立项 GoCA-25-002-AIDC-EW-01"],
    ["技术交流", "确认 10 小时时长方案；PCS 侧无障碍，电池侧按 24 次/年循环评估可行"],
    ["报价阶段", "需按 2580 机型重新报价；原材料上涨导致价格区间上浮 10–30%"],
    ["本次", "赴哈利法克斯当面会谈（8/3–8/6），了解细节并推进排产节奏"],
    ["目标", "10 月下 PO → FOB 约 10 周 + 海运约 4 周 → 明年 2–3 月出货"],
  ];

  let y = 1.78;
  tl.forEach((t, i) => {
    s.addShape(pres.ShapeType.ellipse, {
      x: M + 0.06, y: y + 0.13, w: 0.22, h: 0.22,
      fill: { color: i === 3 ? AMBER : TEAL }, line: { color: i === 3 ? AMBER : TEAL },
    });
    if (i < tl.length - 1) {
      s.addShape(pres.ShapeType.rect, {
        x: M + 0.163, y: y + 0.35, w: 0.014, h: 0.62, fill: { color: TINT2 }, line: { color: TINT2 },
      });
    }
    s.addText(t[0], {
      x: M + 0.45, y: y + 0.02, w: 1.15, h: 0.32, fontFace: F, fontSize: 11.5, bold: true,
      color: i === 3 ? AMBERD : NAVY, margin: 0,
    });
    s.addText(t[1], {
      x: M + 1.65, y: y, w: 5.0, h: 0.72, fontFace: F, fontSize: 10.5, color: GREYD, margin: 0,
    });
    y += 0.97;
  });

  s.addText("现场分工建议", { x: 7.65, y: 1.4, w: 5.2, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: TEAL, margin: 0 });
  const roles = [
    ["主谈 / 商务", "把控节奏与议题顺序；不当场承诺价格与交期"],
    ["技术", "追 10 小时与循环次数的来源；并网点与消防口径"],
    ["合规 / 认证", "CSA 逐产品认证路径、现场认证（field evaluation）可行性"],
    ["记录", "逐条记录对方原话与口径差异，会后 24h 内回传"],
  ];
  let ry = 1.78;
  roles.forEach((r) => {
    card(s, 7.65, ry, 5.06, 0.92, TINT);
    s.addText(r[0], { x: 7.87, y: ry + 0.12, w: 4.6, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: NAVY, margin: 0 });
    s.addText(r[1], { x: 7.87, y: ry + 0.42, w: 4.6, h: 0.42, fontFace: F, fontSize: 10, color: GREY, margin: 0 });
    ry += 1.03;
  });

  foot(s, "时间线要点取自我方内部周会纪要（2026-07-30）；交期与价格区间为内部口径，现场不作承诺。");
}

/* =========================================================
   SECTION 2
   ========================================================= */
divider(2, "对手方：组织与人", "Who they are, who decides, who only relays",
  ["EverWind Fuels：总部哈利法克斯，创始人兼 CEO Trent Vichie", "母公司 TDL Partners（特拉华注册 / 得州奥斯汀地址，公开信息极少）", "已知邮件联系人 7 位 —— 现场需确认各自权限"]);

/* 2.1 公司速览 */
{
  const s = pres.addSlide();
  titleBar(s, "EverWind Fuels 速览", "公司");

  const stats = [
    ["650+ MW", "一期陆上风电容量"],
    ["> 20 亿加元", "一期总资本开支"],
    ["24 万吨/年", "Point Tupper 一期绿氨设计产能"],
    ["尚未 FID", "风电与氢氨项目均未最终投资决定"],
  ];
  const sw = (CW - 0.75) / 4;
  stats.forEach((st, i) => {
    const x = M + i * (sw + 0.25);
    card(s, x, 1.42, sw, 1.32, i === 3 ? "FBEEE6" : TINT);
    s.addText(st[0], {
      x: x + 0.16, y: 1.55, w: sw - 0.32, h: 0.62, fontFace: F, fontSize: i === 3 ? 24 : 27, bold: true,
      color: i === 3 ? RED : NAVY, margin: 0, valign: "middle", align: "center",
    });
    s.addText(st[1], {
      x: x + 0.14, y: 2.16, w: sw - 0.28, h: 0.46, fontFace: F, fontSize: 10, color: GREY,
      margin: 0, align: "center", valign: "top",
    });
  });

  const rows = [
    ["成立与定位", "绿氢 / 绿氨生产与出口平台，主战场加拿大新斯科舍省（Nova Scotia）"],
    ["核心资产", "Point Tupper 绿色燃料项目（由原 NuStar 油品储运码头改造）+ 多个陆上风电项目"],
    ["电力方案", "新建约 800 MW：650 MW 风电 + 150 MW 光伏 + 50 MW / 100 MWh 储能"],
    ["主要市场", "面向德国出口绿氨；与 Uniper、E.ON 就 50 万吨/年签有 MOU（仍非约束性长约）"],
    ["近期融资", "2026 年 3 月获 Nuveen 能源基础设施信贷 1.75 亿美元（约 2.4 亿加元）战略投资"],
    ["公开争议", "绿氢口径遭德媒质疑；2025 年 8 月被向加拿大竞争局提出「漂绿」投诉"],
  ];
  const tRows = rows.map((r) => ([
    { text: r[0], options: { fontFace: F, fontSize: 10.5, bold: true, color: NAVY, valign: "middle" } },
    { text: r[1], options: { fontFace: F, fontSize: 10.5, color: GREYD, valign: "middle" } },
  ]));
  s.addTable(tRows, {
    x: M, y: 3.0, w: CW, colW: [2.25, CW - 2.25],
    border: { type: "solid", color: "DCE5EC", pt: 1 },
    fill: { color: WHITE }, rowH: 0.56, margin: 0.09, valign: "middle",
  });

  foot(s, "来源：EverWind 官网与新闻稿、Nuveen/EverWind 2026-03 联合公告、CBC / Global News / Halifax Examiner 报道、Ammonia Energy Association。");
  s.addNotes("「尚未 FID」是本页最重要的一格。对方所有宏大数字都建立在未做最终投资决定的前提上。");
}

/* 2.2 控股结构 */
{
  const s = pres.addSlide();
  titleBar(s, "控股结构：从个人到项目实体", "资金与股权链条");

  const lv = [
    ["Trent Vichie", "创始人 / CEO　前 Stonepeak 联合创始人、Blackstone 基建高级董事总经理", NAVY, 0],
    ["TDL Partners（Delaware）", "登记为 EverWind 母公司，地址美国得州奥斯汀；公开信息极少，实际出资人结构不透明", NAVY2, 1],
    ["EverWind Fuels / EverWind NS Holdings Ltd.", "加拿大运营与持股主体，对外签署环评申报、并网与融资文件", TEAL, 2],
    ["项目层实体", "Point Tupper 绿色燃料项目 · Bear Lake / Windy Ridge / Kmtnuk / Upper Afton 风电 · Setapuktuk 及 Guysborough 二期 · Strait Crossing 输电线 · EverWind Terminals Canada Co.", TEALLT, 3],
  ];

  let y = 1.45;
  lv.forEach((l, i) => {
    const inset = i * 0.5;
    const h = i === 3 ? 1.2 : 0.9;
    s.addShape(pres.ShapeType.roundRect, {
      x: M + inset, y, w: CW - inset * 2, h, rectRadius: 0.07,
      fill: { color: i === 3 ? TINT : l[2] }, line: { color: i === 3 ? TINT2 : l[2] }, shadow: sh(),
    });
    s.addText(l[0], {
      x: M + inset + 0.28, y: y + 0.12, w: CW - inset * 2 - 0.56, h: 0.36,
      fontFace: F, fontSize: 14.5, bold: true, color: i === 3 ? NAVY : WHITE, margin: 0,
    });
    s.addText(l[1], {
      x: M + inset + 0.28, y: y + 0.46, w: CW - inset * 2 - 0.56, h: i === 3 ? 0.66 : 0.38,
      fontFace: F, fontSize: 10, color: i === 3 ? GREYD : "C6DAE6", margin: 0, valign: "top",
    });
    if (i < 3) {
      s.addShape(pres.ShapeType.rect, {
        x: W / 2 - 0.02, y: y + h, w: 0.04, h: 0.17, fill: { color: "C3D2DC" }, line: { color: "C3D2DC" },
      });
    }
    y += h + 0.17;
  });

  card(s, M, 6.0, CW, 0.72, "FBEEE6");
  s.addText("现场要问清：本笔采购由哪一层实体签约？项目层实体是否为单一目的公司（SPV）、有无母公司担保？——这直接决定我方的收款风险。", {
    x: M + 0.25, y: 6.0, w: CW - 0.5, h: 0.72, fontFace: F, fontSize: 11.5, bold: true,
    color: AMBERD, margin: 0, valign: "middle",
  });
  foot(s, "结构依据：加拿大联邦游说登记（TDL Partners Delaware 列为母公司）、新斯科舍省环评申报主体、公司公开新闻稿。层级为公开信息推断，非工商登记全貌。");
  s.addNotes("重点：TDL Partners 极不透明。如果合同对手方是项目层 SPV 且无母公司担保，预付款条款必须收紧。");
}

/* 2.3 人物一览 */
{
  const s = pres.addSlide();
  titleBar(s, "关键人物一览（按重要程度排序）", "组织结构");

  const people = [
    ["Trent Vichie", "创始人 / CEO", "★★★★★", "最终决策人；融资与战略对外发声均由其主导", RED],
    ["John Kulka", "Project Director, Green Fuels", "★★★★☆", "绿色燃料项目总负责；已确认为我方邮件联系人", AMBER],
    ["Jan-Peter DeSouza", "待确认", "★★★☆☆", "邮件收件人，疑为项目 / 工程条线", TEAL],
    ["Alap Shah", "待确认", "★★★☆☆", "邮件收件人，疑为技术或采购条线", TEAL],
    ["Daniel Lee", "待确认", "★★★☆☆", "邮件收件人，参与本次询价沟通", TEAL],
    ["Brad Williams", "待确认", "★★☆☆☆", "邮件收件人，条线不明", GREY],
    ["Chris Douglass", "待确认", "★★☆☆☆", "邮件收件人，条线不明", GREY],
  ];

  const head = [
    { text: "姓名", options: { fontFace: F, fontSize: 10, bold: true, color: WHITE, fill: { color: NAVY }, valign: "middle" } },
    { text: "职位", options: { fontFace: F, fontSize: 10, bold: true, color: WHITE, fill: { color: NAVY }, valign: "middle" } },
    { text: "重要程度", options: { fontFace: F, fontSize: 10, bold: true, color: WHITE, fill: { color: NAVY }, valign: "middle", align: "center" } },
    { text: "推测职责 / 现场核实点", options: { fontFace: F, fontSize: 10, bold: true, color: WHITE, fill: { color: NAVY }, valign: "middle" } },
  ];
  const body = people.map((p, i) => ([
    { text: p[0], options: { fontFace: F, fontSize: 10.5, bold: true, color: NAVY, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: p[1], options: { fontFace: F, fontSize: 10, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: p[2], options: { fontFace: F, fontSize: 11, color: p[4], valign: "middle", align: "center", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: p[3], options: { fontFace: F, fontSize: 10, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
  ]));

  s.addTable([head, ...body], {
    x: M, y: 1.45, w: CW, colW: [2.0, 2.6, 1.25, CW - 5.85],
    border: { type: "solid", color: "DCE5EC", pt: 1 }, rowH: 0.5, margin: 0.09, valign: "middle",
  });

  card(s, M, 5.65, CW, 0.9, "FBEEE6");
  s.addText("信息缺口：除 Trent Vichie 与 John Kulka 外，其余 5 位仅掌握邮箱，职位与权限均未经证实。现场第一件事是要名片并确认「谁对本项目的技术口径与商务签字负责」。", {
    x: M + 0.25, y: 5.65, w: CW - 0.5, h: 0.9, fontFace: F, fontSize: 11.5, bold: true,
    color: AMBERD, margin: 0, valign: "middle",
  });
  foot(s, "名单来源：我方与 EverWind 往来邮件收件人清单；星级为基于现有信息的内部评估，非对方正式层级。");
  s.addNotes("星级是我们自己的判断，不要在现场展示或提及。见面后立即修订这张表。");
}

/* 2.4 Vichie */
{
  const s = pres.addSlide();
  titleBar(s, "Trent Vichie —— 创始人兼 CEO", "人物卡 · ★★★★★");

  card(s, M, 1.45, 4.5, 4.55, NAVY);
  s.addShape(pres.ShapeType.ellipse, { x: M + 1.45, y: 1.78, w: 1.6, h: 1.6, fill: { color: TEAL }, line: { color: TEAL } });
  s.addText("TV", { x: M + 1.45, y: 1.78, w: 1.6, h: 1.6, fontFace: F, fontSize: 34, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0 });
  s.addText("Trent Vichie", { x: M + 0.25, y: 3.55, w: 4.0, h: 0.4, fontFace: F, fontSize: 20, bold: true, color: WHITE, align: "center", margin: 0 });
  s.addText("Founder & CEO, EverWind Fuels", { x: M + 0.25, y: 3.95, w: 4.0, h: 0.3, fontFace: F, fontSize: 11, color: TEALLT, align: "center", margin: 0 });
  s.addText([
    { text: "澳大利亚籍基础设施投资人", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "累计募集机构资金逾 150 亿美元", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "投资人出身，非工程或运营出身", options: { bullet: { code: "25AA" }, breakLine: false } },
  ], { x: M + 0.35, y: 4.4, w: 3.8, h: 1.4, fontFace: F, fontSize: 10.5, color: "B9CBD8", paraSpaceAfter: 7, margin: 0 });

  const blocks = [
    ["职业履历", TEAL, [
      "Macquarie Bank 董事总经理",
      "The Blackstone Group 基建业务高级董事总经理",
      "与 Michael Dorrell 于 2011 年联合创办 Stonepeak Infrastructure Partners",
      "46 岁自 Stonepeak「退休」，保留对该机构及其基金的投资",
      "2021 年前后创立 EverWind Fuels",
    ]],
    ["对我方的意义", AMBER, [
      "决策风格偏金融交易：看重条款、结构与融资可行性，胜过设备参数",
      "对外叙事能力强 —— 公开表述与实际进度之间存在落差（多次时间表未兑现）",
      "若其本人出席，议题会迅速转向价格与付款条件，需提前准备红线",
    ]],
  ];
  let by = 1.45;
  blocks.forEach((b) => {
    const h = b === blocks[0] ? 2.5 : 1.95;
    card(s, M + 4.78, by, CW - 4.78, h, WHITE);
    s.addShape(pres.ShapeType.ellipse, { x: M + 5.0, y: by + 0.26, w: 0.2, h: 0.2, fill: { color: b[1] }, line: { color: b[1] } });
    s.addText(b[0], { x: M + 5.32, y: by + 0.14, w: 4, h: 0.4, fontFace: F, fontSize: 13, bold: true, color: NAVY, margin: 0, valign: "middle" });
    s.addText(b[2].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== b[2].length - 1 },
    })), {
      x: M + 5.0, y: by + 0.6, w: CW - 5.35, h: h - 0.75, fontFace: F, fontSize: 10.5,
      color: GREYD, paraSpaceAfter: 8, margin: 0,
    });
    by += h + 0.1;
  });

  foot(s, "来源：EverWind 官网团队页、PitchBook / Cape Breton Spectator 公开报道、Nuveen 交易新闻稿。个人兴趣爱好未见公开披露。");
}

/* 2.5 Kulka */
{
  const s = pres.addSlide();
  titleBar(s, "John Kulka —— 绿色燃料项目总监", "人物卡 · ★★★★☆");

  card(s, M, 1.45, 4.5, 4.55, NAVY2);
  s.addShape(pres.ShapeType.ellipse, { x: M + 1.45, y: 1.78, w: 1.6, h: 1.6, fill: { color: AMBER }, line: { color: AMBER } });
  s.addText("JK", { x: M + 1.45, y: 1.78, w: 1.6, h: 1.6, fontFace: F, fontSize: 34, bold: true, color: NAVY, align: "center", valign: "middle", margin: 0 });
  s.addText("John Kulka", { x: M + 0.25, y: 3.55, w: 4.0, h: 0.4, fontFace: F, fontSize: 20, bold: true, color: WHITE, align: "center", margin: 0 });
  s.addText("Project Director, Green Fuels", { x: M + 0.25, y: 3.95, w: 4.0, h: 0.3, fontFace: F, fontSize: 11, color: TEALLT, align: "center", margin: 0 });
  s.addText([
    { text: "25 年以上加拿大西部石化与油气行业经验", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "主导过加拿大同类规模领先的石化开发项目", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "强调安全与大型项目管理", options: { bullet: { code: "25AA" }, breakLine: false } },
  ], { x: M + 0.35, y: 4.4, w: 3.85, h: 1.45, fontFace: F, fontSize: 10.5, color: "B9CBD8", paraSpaceAfter: 7, margin: 0 });

  const blocks = [
    ["职责与影响力", TEAL, [
      "负责推进新斯科舍省 EverWind 各绿色燃料项目的前端开发",
      "工程与建设条线的实际抓手 —— 技术口径大概率由其定调",
      "已确认在我方邮件沟通链中，是本次现场最可能的对口人",
    ]],
    ["沟通建议", AMBER, [
      "以工程语言切入：负荷曲线、并网点、消防与间距、调试计划",
      "他更可能给出真实的用途说明 —— 「这套储能到底带什么负荷」应向他问",
      "破冰话题：其业余爱好为收藏与修复老式 Hi-Fi 音响器材，以及滑雪、山地骑行",
    ]],
  ];
  let by = 1.45;
  blocks.forEach((b) => {
    const h = b === blocks[0] ? 2.1 : 2.35;
    card(s, M + 4.78, by, CW - 4.78, h, WHITE);
    s.addShape(pres.ShapeType.ellipse, { x: M + 5.0, y: by + 0.26, w: 0.2, h: 0.2, fill: { color: b[1] }, line: { color: b[1] } });
    s.addText(b[0], { x: M + 5.32, y: by + 0.14, w: 4, h: 0.4, fontFace: F, fontSize: 13, bold: true, color: NAVY, margin: 0, valign: "middle" });
    s.addText(b[2].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== b[2].length - 1 },
    })), {
      x: M + 5.0, y: by + 0.6, w: CW - 5.35, h: h - 0.75, fontFace: F, fontSize: 10.5,
      color: GREYD, paraSpaceAfter: 8, margin: 0,
    });
    by += h + 0.1;
  });

  foot(s, "来源：EverWind 官网团队页个人简介（含爱好）、我方邮件往来记录。");
  s.addNotes("Kulka 是本次最有价值的对话对象——工程口径的人通常比商务口径的人更难绕开技术矛盾。");
}

/* 2.6 其他联系人 */
{
  const s = pres.addSlide();
  titleBar(s, "其余邮件联系人：待现场确认", "人物卡 · 信息缺口");

  const rows = [
    ["Jan-Peter DeSouza", "★★★☆☆", "姓名在邮件链中出现频次较高，疑为项目 / 工程条线", "是否负责本项目技术定义？向谁汇报？"],
    ["Alap Shah", "★★★☆☆", "疑为技术或采购条线", "是否为采购归口？有无供应商准入流程？"],
    ["Daniel Lee", "★★★☆☆", "参与本次询价沟通", "在询价流程中的角色：发起、评估还是转达？"],
    ["Brad Williams", "★★☆☆☆", "条线不明", "所属部门与本项目关系"],
    ["Chris Douglass", "★★☆☆☆", "条线不明", "所属部门与本项目关系"],
    ["「CD」", "★☆☆☆☆", "仅见缩写邮箱，身份不明；或与 Chris Douglass 为同一人", "是否同一人？若否，实际身份？"],
  ];

  const head = ["联系人", "重要程度", "现有认知", "现场必问"].map((h, i) => ({
    text: h, options: {
      fontFace: F, fontSize: 10, bold: true, color: WHITE, fill: { color: NAVY },
      valign: "middle", align: i === 1 ? "center" : "left",
    },
  }));
  const body = rows.map((r, i) => ([
    { text: r[0], options: { fontFace: F, fontSize: 10.5, bold: true, color: NAVY, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[1], options: { fontFace: F, fontSize: 11, color: i < 3 ? TEAL : GREY, valign: "middle", align: "center", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[2], options: { fontFace: F, fontSize: 10, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[3], options: { fontFace: F, fontSize: 10, color: AMBERD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
  ]));

  s.addTable([head, ...body], {
    x: M, y: 1.45, w: CW, colW: [2.35, 1.2, 4.2, CW - 7.75],
    border: { type: "solid", color: "DCE5EC", pt: 1 }, rowH: 0.55, margin: 0.09, valign: "middle",
  });

  card(s, M, 5.55, CW, 1.05, TINT2);
  s.addText("会前动作：把这张表打印出来带上。每见一人，当场补齐「职位 / 汇报对象 / 对本项目的决策权」三项，并索取名片。回程当天整理成通讯录回传国内。", {
    x: M + 0.25, y: 5.55, w: CW - 0.5, h: 1.05, fontFace: F, fontSize: 12, bold: true,
    color: NAVY, margin: 0, valign: "middle",
  });
  foot(s, "本页全部为信息缺口，尚无公开来源可验证。EverWind 官网团队页未收录上述人员的公开简介。");
}

/* =========================================================
   SECTION 3
   ========================================================= */
divider(3, "资金与项目真实进度", "Follow the money, then follow the permits",
  ["融资到位：Nuveen 1.75 亿美元（2026-03）+ 联邦 1.25 亿加元贷款", "审批推进顺利：多个风电项目与 2GW 跨海输电线已获环评批复", "但：尚未 FID、尚无已签约 offtake —— 这是最大的一处落差"]);

/* 3.1 资金来源 */
{
  const s = pres.addSlide();
  titleBar(s, "资金来源：已知与待证实", "资金");

  const rows = [
    ["Nuveen 能源基础设施信贷", "1.75 亿美元 / 约 2.4 亿加元", "已到位", "2026-03 公告；经 EPIC II 基金投资，该基金由多家加拿大养老金与保险公司作为基石出资人", GREEN],
    ["加拿大联邦政府", "1.25 亿加元（贷款）", "已宣布", "2024-10 由联邦住房、基建与社区部长宣布；属贷款而非拨款", GREEN],
    ["清洁氢投资税收抵免（ITC）", "按合格资本开支的 40%", "已申报", "2025 年初完成申报，宣称减排 99%，据此适用最高 40% 档", AMBER],
    ["Export Development Canada 等", "未披露", "口径不一", "公开数据库将 EDC、欧盟、加拿大交通部列为相关方，性质需厘清", AMBER],
    ["TDL Partners / 股东权益", "未披露", "不透明", "母公司出资结构与实际控制人未公开，为本次尽调最大盲区", RED],
    ["一期总资本开支", "> 20 亿加元", "计划", "对应 650+ MW 陆上风电；Point Tupper 氢氨装置另计", NAVY],
  ];

  const head = ["来源 / 工具", "金额", "状态", "说明"].map((h) => ({
    text: h, options: { fontFace: F, fontSize: 10, bold: true, color: WHITE, fill: { color: NAVY }, valign: "middle" },
  }));
  const body = rows.map((r, i) => ([
    { text: r[0], options: { fontFace: F, fontSize: 10.5, bold: true, color: NAVY, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[1], options: { fontFace: F, fontSize: 10, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[2], options: { fontFace: F, fontSize: 10, bold: true, color: r[4], valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[3], options: { fontFace: F, fontSize: 9.5, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
  ]));

  s.addTable([head, ...body], {
    x: M, y: 1.42, w: CW, colW: [2.6, 1.6, 1.15, CW - 5.35],
    border: { type: "solid", color: "DCE5EC", pt: 1 }, rowH: 0.57, margin: 0.09, valign: "middle",
  });

  card(s, M, 5.72, CW, 0.95, "FBEEE6");
  s.addText("关键判断：已到位资金主要指向「风电一期建设」，并非储能采购。必须问清本笔储能采购的资金来源、是否已列入已批预算，以及付款是否依赖后续融资节点。", {
    x: M + 0.25, y: 5.72, w: CW - 0.5, h: 0.95, fontFace: F, fontSize: 11.5, bold: true,
    color: AMBERD, margin: 0, valign: "middle",
  });
  foot(s, "来源：EverWind / Nuveen 2026-03-03 联合公告、Global News 与 BNN Bloomberg 报道、Halifax Examiner、加拿大政府公开补助数据库、Ammonia Energy Association。");
}

/* 3.2 项目与审批 */
{
  const s = pres.addSlide();
  titleBar(s, "项目组合与审批状态", "项目情况");

  const rows = [
    ["Point Tupper 绿色燃料项目", "Richmond County（原 NuStar 码头改造）", "一期 24 万吨/年绿氨", "环评已批（2023）；FEED 已完成（Black & Veatch）；建设目标 2027 年启动"],
    ["Bear Lake 风电", "与 Membertou 原住民社区合作", "一期", "环评已获批准"],
    ["Windy Ridge 风电", "—", "一期", "环评已获批准"],
    ["Kmtnuk 风电", "与 Membertou 合作", "一期", "环评已获批准（2023-12）"],
    ["Upper Afton 风电", "—", "一期", "2026 年初进入环评程序"],
    ["Setapuktuk 风电", "Guysborough County", "二期", "环评获批（2025-11）；被称为省内规模最大陆上风电"],
    ["Guysborough 风电群", "与原住民社区合作", "二期", "规划上限约 2.5 GW（含 Wind Farm 2 / 3）"],
    ["Strait Crossing 输电线", "跨 Canso 海峡，约 1.5 km", "配套", "345 kV 双回、合计 2,000 MW；塔高约 210 m；环评 2025-04 获批，2026-01 联邦认定无重大不利影响"],
  ];

  const head = ["项目", "位置 / 伙伴", "阶段", "审批与进度"].map((h) => ({
    text: h, options: { fontFace: F, fontSize: 9.5, bold: true, color: WHITE, fill: { color: NAVY }, valign: "middle" },
  }));
  const body = rows.map((r, i) => ([
    { text: r[0], options: { fontFace: F, fontSize: 9.5, bold: true, color: NAVY, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[1], options: { fontFace: F, fontSize: 9, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[2], options: { fontFace: F, fontSize: 9, color: TEAL, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[3], options: { fontFace: F, fontSize: 9, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
  ]));

  s.addTable([head, ...body], {
    x: M, y: 1.42, w: CW, colW: [2.75, 2.5, 0.85, CW - 6.1],
    border: { type: "solid", color: "DCE5EC", pt: 1 }, rowH: 0.47, margin: 0.08, valign: "middle",
  });

  card(s, M, 6.02, CW, 0.7, TINT2);
  s.addText("注意：全部为「已获批准建设」，不等于「已决定建设」。审批完备与资本承诺是两件事 —— 见下页。", {
    x: M + 0.25, y: 6.02, w: CW - 0.5, h: 0.7, fontFace: F, fontSize: 11.5, bold: true,
    color: NAVY, margin: 0, valign: "middle",
  });
  foot(s, "来源：EverWind 官网项目页与新闻稿、新斯科舍省环境与气候变化厅环评公示、CBC News、加拿大影响评估机构（IAAC）登记信息。个别项目环评批复月份在不同来源间存在出入，以省级公示为准。");
}

/* 3.3 三个硬事实 */
{
  const s = pres.addSlide();
  titleBar(s, "三个必须记住的硬事实", "风险");

  const facts = [
    ["尚未做出最终投资决定（FID）", RED, [
      "截至公开报道，风电与氢氨项目均未 FID",
      "对方自述：「只有先锁定 offtake 并据此完成融资，项目才会开建」",
      "含义：所有排产计划都建立在一个尚未闭合的前提上",
    ]],
    ["尚无已签约的长期承购（offtake）", RED, [
      "与 Uniper、E.ON 就 50 万吨/年绿氨签有 MOU，仍非约束性长约",
      "2026 年初公开表述：尚未签下氢的客户",
      "含义：项目现金流来源未确定",
    ]],
    ["时间表反复推迟", AMBER, [
      "原计划 2024 年首批风电与装置投运，未兑现",
      "Point Tupper 投产口径从 2025 / 2026 推至 2028；建设开工推至 2027",
      "含义：对方给出的时间节点需按历史打折看待",
    ]],
  ];

  const fw = (CW - 0.7) / 3;
  facts.forEach((f, i) => {
    const x = M + i * (fw + 0.35);
    card(s, x, 1.45, fw, 3.5, WHITE);
    s.addShape(pres.ShapeType.roundRect, {
      x, y: 1.45, w: fw, h: 1.0, rectRadius: 0.07, fill: { color: f[1] }, line: { color: f[1] },
    });
    s.addText(f[0], {
      x: x + 0.22, y: 1.45, w: fw - 0.44, h: 1.0, fontFace: F, fontSize: 14.5, bold: true,
      color: WHITE, margin: 0, valign: "middle",
    });
    s.addText(f[2].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== f[2].length - 1 },
    })), {
      x: x + 0.26, y: 2.6, w: fw - 0.52, h: 2.25, fontFace: F, fontSize: 10.5,
      color: GREYD, paraSpaceAfter: 13, margin: 0, valign: "top",
    });
  });

  card(s, M, 5.2, CW, 1.5, NAVY);
  s.addText("对我方的直接含义", {
    x: M + 0.3, y: 5.35, w: 5, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: AMBER, margin: 0,
  });
  s.addText([
    { text: "报价可以给，但排产必须绑定「有效预付款到账」而非「口头 PO 意向」", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "若对方要求长有效期报价，需附带原材料价格调整条款（当前区间已上浮 10–30%）", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "警惕「先给个方案和价格用于内部立项 / 融资」——我方文件可能被用作对外融资材料", options: { bullet: { code: "25AA" }, breakLine: false } },
  ], {
    x: M + 0.3, y: 5.72, w: CW - 0.6, h: 0.9, fontFace: F, fontSize: 10.5, color: "C6DAE6",
    paraSpaceAfter: 5, margin: 0,
  });
  foot(s, "来源：CBC News（2025-10 报道 FID 状态）、Global News（2026-03）、The Energy Mix、Ammonia Energy Association、Halifax Examiner。");
  s.addNotes("这页要在现场心里过一遍。特别是第三条——我方报价文件很可能被用来支撑对方的融资叙事。");
}

/* 3.4 电力与储能账 */
{
  const s = pres.addSlide();
  titleBar(s, "他们公开的电力与储能方案", "对照");

  card(s, M, 1.42, 6.1, 2.6, TINT);
  s.addText("公开披露的一期电源结构（约 800 MW）", {
    x: M + 0.28, y: 1.58, w: 5.5, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: NAVY, margin: 0,
  });
  const mix = [["650 MW", "陆上风电", TEAL], ["150 MW", "光伏", TEALLT], ["50 MW / 100 MWh", "电池储能", AMBER]];
  let mx = M + 0.28;
  mix.forEach((m) => {
    s.addShape(pres.ShapeType.roundRect, { x: mx, y: 2.06, w: 1.82, h: 1.28, rectRadius: 0.06, fill: { color: WHITE }, line: { color: "DCE5EC" } });
    s.addText(m[0], { x: mx + 0.04, y: 2.22, w: 1.74, h: 0.6, fontFace: F, fontSize: 13.5, bold: true, color: m[2], align: "center", valign: "middle", margin: 0 });
    s.addText(m[1], { x: mx + 0.08, y: 2.84, w: 1.66, h: 0.32, fontFace: F, fontSize: 10.5, color: GREY, align: "center", margin: 0 });
    mx += 1.94;
  });
  s.addText("注：该 50MW/100MWh 为「2 小时」配置，与本次询价的 10 小时方案不是同一件事。", {
    x: M + 0.28, y: 3.44, w: 5.6, h: 0.4, fontFace: F, fontSize: 9.5, color: AMBERD, margin: 0,
  });

  card(s, M + 6.35, 1.42, CW - 6.35, 2.6, WHITE);
  s.addText("氢氨装置的负荷特性（FEED 结论）", {
    x: M + 6.63, y: 1.58, w: 5.2, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: NAVY, margin: 0,
  });
  s.addText([
    { text: "电解槽可在 10 分钟内降至零负荷", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "合成氨装置最低仅需约 15 MW 电网供电，同样可在 10 分钟内到位", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "含义：主工艺本身高度可调，对长时储能的刚性需求有限", options: { bullet: { code: "25AA" }, breakLine: false } },
  ], {
    x: M + 6.63, y: 2.02, w: CW - 6.95, h: 1.85, fontFace: F, fontSize: 10.5, color: GREYD,
    paraSpaceAfter: 12, margin: 0, valign: "top",
  });

  card(s, M, 4.2, CW, 2.5, NAVY);
  s.addText("对照本次询价的需求", {
    x: M + 0.3, y: 4.38, w: 6, h: 0.36, fontFace: F, fontSize: 14, bold: true, color: AMBER, margin: 0,
  });
  const cmp = [
    ["时长", "10 小时", "AI 数据中心典型为 2–4 小时"],
    ["年循环次数", "约 24 次", "数据中心削峰 / 套利场景通常数百次"],
    ["推断用途", "应急备电 / 孤岛支撑", "而非日常调峰或算力负荷保障"],
  ];
  let cy = 4.85;
  cmp.forEach((c) => {
    s.addText(c[0], { x: M + 0.3, y: cy, w: 1.7, h: 0.42, fontFace: F, fontSize: 11, color: "8FA9BC", margin: 0, valign: "middle" });
    s.addText(c[1], { x: M + 2.05, y: cy, w: 3.4, h: 0.42, fontFace: F, fontSize: 13, bold: true, color: WHITE, margin: 0, valign: "middle" });
    s.addText(c[2], { x: M + 5.55, y: cy, w: CW - 5.85, h: 0.42, fontFace: F, fontSize: 10.5, color: "C6DAE6", margin: 0, valign: "middle" });
    cy += 0.56;
  });

  foot(s, "左栏与中栏来源：EverWind 公开项目资料及 FEED 阶段披露（经 Ammonia Energy Association 等转述）；右下对照来源：我方内部技术交流纪要与行业通行配置。");
  s.addNotes("这页是第4部分的铺垫。先摆事实：公开方案里的储能是2小时50MW，而对方现在要10小时——差异必须解释。");
}

/* =========================================================
   SECTION 4
   ========================================================= */
divider(4, "核心疑点：到底是不是 AIDC", "The central question of this trip",
  ["已有报告结论：三个层次均无 AI 数据中心支撑", "新增技术反证：10 小时 / 24 次年循环不符合 AIDC 负荷特征", "但选址条件与产业动机成立 —— 需求可能真实，标签存疑"]);

/* 4.1 结论 */
{
  const s = pres.addSlide();
  titleBar(s, "结论：大概率不是独立的 AI 数据中心项目", "疑点 · 判断");

  card(s, M, 1.42, CW, 0.9, NAVY);
  s.addText("公司披露、法定申报文件与省级监管表态三个层次均无支撑；且清洁氢税收抵免的 40% 档申报，在经济上将该地块锁定于制氢用途。但选址条件与产业动机成立。", {
    x: M + 0.3, y: 1.42, w: CW - 0.6, h: 0.9, fontFace: F, fontSize: 12.5, bold: true,
    color: WHITE, margin: 0, valign: "middle",
  });

  const ev = [
    ["① 公司披露层", "EverWind 全部公开项目页、新闻稿与融资公告，主题均为绿氢 / 绿氨与配套风电、输电。未见任何 AI 数据中心项目披露。", TEAL],
    ["② 法定申报层", "省级环评申报、跨海输电线申报、联邦影响评估登记的申报用途，均为制氢制氨与配套输电，未出现数据中心负荷。", TEAL],
    ["③ 省级监管表态", "2026 年 6 月，省长 Tim Houston 明确表示省政府并未积极推进 AI 数据中心：「不是今天的事，甚至不是明天的事」，且手上没有在审提案。", TEAL],
    ["④ 税收抵免锁定", "清洁氢 ITC 40% 档要求碳强度低于 0.75 kg CO₂e/kg H₂；且设有 20 年追回条款 —— 若资产在 20 年内转为非制氢 / 非制氨用途、出口或处置，须退还抵免。", AMBER],
  ];

  let y = 2.5;
  ev.forEach((e) => {
    card(s, M, y, CW, 1.0, e[2] === AMBER ? "FBEEE6" : WHITE);
    s.addText(e[0], {
      x: M + 0.28, y: y + 0.12, w: 2.3, h: 0.76, fontFace: F, fontSize: 13, bold: true,
      color: e[2] === AMBER ? AMBERD : NAVY, margin: 0, valign: "middle",
    });
    s.addText(e[1], {
      x: M + 2.65, y: y + 0.1, w: CW - 2.95, h: 0.8, fontFace: F, fontSize: 10.5,
      color: GREYD, margin: 0, valign: "middle",
    });
    y += 1.07;
  });

  foot(s, "①②沿用已有《全景调查报告》结论；③ 来源：CBC News / Global News 2026-06 报道；④ 来源：加拿大税务局及自然资源部清洁氢 ITC 指引（40% 档 CI 门槛与 20 年追回规则）。");
  s.addNotes("第④条是最硬的经济学论据：拿了40%的清洁氢ITC，20年内把地块改作数据中心要退税。这不是「不愿意」，是「不划算」。");
}

/* 4.2 技术反证 */
{
  const s = pres.addSlide();
  titleBar(s, "新增技术反证：参数本身不像数据中心", "疑点 · 技术");

  card(s, M, 1.42, 6.05, 2.05, "FBEEE6");
  s.addText("对方提出的需求", { x: M + 0.28, y: 1.56, w: 5.4, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: AMBERD, margin: 0 });
  s.addText("10 小时时长 · 约 24 次 / 年循环", {
    x: M + 0.28, y: 1.9, w: 5.5, h: 0.55, fontFace: F, fontSize: 20, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
  s.addText("我方技术交流中确认：PCS 侧无障碍；电池侧因年循环仅约 24 次，寿命与衰减不构成问题。", {
    x: M + 0.28, y: 2.5, w: 5.5, h: 0.8, fontFace: F, fontSize: 10, color: GREYD, margin: 0,
  });

  card(s, M + 6.3, 1.42, CW - 6.3, 2.05, TINT);
  s.addText("AI 数据中心的通行配置", { x: M + 6.58, y: 1.56, w: 5.2, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: TEAL, margin: 0 });
  s.addText("2 – 4 小时 · 高频循环", {
    x: M + 6.58, y: 1.9, w: 5.2, h: 0.55, fontFace: F, fontSize: 20, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
  s.addText("用于毫秒级切换、削峰、发电机启动衔接与电网服务；部分超大型项目延长至 4–8 小时，但循环频次远高于每年 24 次。", {
    x: M + 6.58, y: 2.5, w: CW - 6.6, h: 0.8, fontFace: F, fontSize: 10, color: GREYD, margin: 0,
  });

  card(s, M, 3.7, CW, 1.5, WHITE);
  s.addText("这条曲线更像什么？", { x: M + 0.28, y: 3.84, w: 5, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: NAVY, margin: 0 });
  s.addText([
    { text: "10 小时 × 每年仅 24 次 = 典型的「极少动用、一旦动用要顶很久」——应急备电 / 孤岛运行 / 保安负荷", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "对化工与制氢制氨装置而言，这更接近「安全停车电源」或「厂用电孤网支撑」的需求画像", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "也可能对应一个尚未并网、需自持供电的负荷 —— 若真是数据中心，则应是离网 / 弱网场景，而非并网算力中心", options: { bullet: { code: "25AA" }, breakLine: false } },
  ], {
    x: M + 0.28, y: 4.2, w: CW - 0.56, h: 0.95, fontFace: F, fontSize: 10.5, color: GREYD,
    paraSpaceAfter: 6, margin: 0,
  });

  card(s, M, 5.42, CW, 1.28, NAVY);
  s.addText("现场用法", { x: M + 0.3, y: 5.56, w: 4, h: 0.32, fontFace: F, fontSize: 12.5, bold: true, color: AMBER, margin: 0 });
  s.addText("不要直接质疑「你们不是数据中心」。改为技术提问：「10 小时和 24 次/年这两个数是怎么定出来的？对应的负荷是什么、允许断电多久？」——让对方自己描述负荷，答案自然浮现。", {
    x: M + 0.3, y: 5.9, w: CW - 0.6, h: 0.72, fontFace: F, fontSize: 11.5, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  foot(s, "左栏来源：我方内部技术交流纪要（2026-07-30）；右栏来源：Uptime Institute、FlexGen、Data Center Knowledge 等公开行业资料。");
  s.addNotes("这是全场最重要的一页。用技术问题问出商业真相，比直接质疑有效得多。");
}

/* 4.3 三种情景 */
{
  const s = pres.addSlide();
  titleBar(s, "三种情景推演与我方应对", "疑点 · 情景");

  const sc = [
    ["情景 A", "确为自用配套储能", "为 Point Tupper 或风电项目配套，「AIDC」只是内部沟通用的项目代号或对外说法。", "可能性：较高", "按常规工商业 / 电源侧项目推进；重点转向 CSA 认证与交付节奏。", TEAL],
    ["情景 B", "为潜在数据中心客户做前期方案", "EverWind 在为第三方（潜在算力客户）搭方案、探价格，用于自身招商或融资叙事。", "可能性：中等", "谨慎供价：明确报价有效期、注明非约束性，防止文件被外部引用。", AMBER],
    ["情景 C", "真实但尚未公开的离网数据中心", "确有项目，但因未获省级支持、未进并网排队而未公开；10 小时时长与离网供电吻合。", "可能性：较低但不可排除", "若成立，需重新评估容量、消防、并网与本地化要求，现有报价口径不适用。", RED],
  ];

  const cw2 = (CW - 0.7) / 3;
  sc.forEach((c, i) => {
    const x = M + i * (cw2 + 0.35);
    card(s, x, 1.45, cw2, 4.55, WHITE);
    s.addShape(pres.ShapeType.roundRect, {
      x, y: 1.45, w: cw2, h: 1.15, rectRadius: 0.07, fill: { color: c[5] }, line: { color: c[5] },
    });
    s.addText(c[0], { x: x + 0.22, y: 1.56, w: cw2 - 0.44, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: i === 1 ? NAVY : WHITE, margin: 0 });
    s.addText(c[1], { x: x + 0.22, y: 1.86, w: cw2 - 0.44, h: 0.62, fontFace: F, fontSize: 13.5, bold: true, color: i === 1 ? NAVY : WHITE, margin: 0, valign: "middle" });

    s.addText(c[2], { x: x + 0.24, y: 2.74, w: cw2 - 0.48, h: 1.1, fontFace: F, fontSize: 10.5, color: GREYD, margin: 0, valign: "top" });
    s.addText(c[3], { x: x + 0.24, y: 3.9, w: cw2 - 0.48, h: 0.32, fontFace: F, fontSize: 10.5, bold: true, color: c[5], margin: 0, valign: "top" });
    s.addShape(pres.ShapeType.rect, { x: x + 0.24, y: 4.3, w: cw2 - 0.48, h: 0.012, fill: { color: "DCE5EC" }, line: { color: "DCE5EC" } });
    s.addText("我方应对", { x: x + 0.24, y: 4.4, w: cw2 - 0.48, h: 0.28, fontFace: F, fontSize: 10, bold: true, color: NAVY, margin: 0, valign: "top" });
    s.addText(c[4], { x: x + 0.24, y: 4.72, w: cw2 - 0.48, h: 1.15, fontFace: F, fontSize: 10, color: GREYD, margin: 0, valign: "top" });
  });

  card(s, M, 6.2, CW, 0.62, TINT2);
  s.antiAlias = true;
  s.addText("无论落在哪一种情景，我方现场口径一致：先把负荷、并网与签约主体问清楚，再谈价格与交期。", {
    x: M + 0.25, y: 6.2, w: CW - 0.5, h: 0.62, fontFace: F, fontSize: 11.5, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
  s.addNotes("可能性评估是我方内部判断，不要在现场表述。三种情景对应三套不同的后续动作。");
}

/* 4.4 问题清单 1 */
{
  const s = pres.addSlide();
  titleBar(s, "现场必问清单（一）：需求与技术", "提问 · 1/2");

  const groups = [
    ["A. 负荷与用途", TEAL, [
      "这套储能最终带的是什么负荷？在厂区平面上位于哪里？",
      "10 小时时长的依据是什么？对应多长的允许断电时间？",
      "每年约 24 次循环是怎么估算的 —— 按故障率还是按调度计划？",
      "与公开方案中的 50 MW / 100 MWh 是同一笔需求吗？如果不是，两者关系是什么？",
    ]],
    ["B. 并网与电气", NAVY2, [
      "并网点在哪、电压等级多少？是否已向 Nova Scotia Power 提交接入申请？",
      "在并网排队中的序位与预计取得 IA（并网协议）的时间？",
      "是并网运行、离网运行，还是可切换的孤岛模式？",
      "短路容量、接地方式、谐波与电能质量要求？",
    ]],
    ["C. 边界与配套", AMBER, [
      "变压器、开关柜由谁供货？认证责任归属如何划分？",
      "EMS / SCADA 由谁集成？是否已选定第三方（含既有报价方案）？",
      "消防方案与 UL 9540A 大规模燃烧试验报告的具体要求？",
      "土建、基础与安装由谁承担？是否需要我方提供安装指导？",
    ]],
  ];

  const gh = 1.65;
  let y = 1.42;
  groups.forEach((g) => {
    card(s, M, y, CW, gh, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x: M, y, w: 2.35, h: gh, rectRadius: 0.07, fill: { color: g[1] }, line: { color: g[1] } });
    s.addText(g[0], {
      x: M + 0.2, y, w: 1.95, h: gh, fontFace: F, fontSize: 14, bold: true,
      color: g[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle",
    });
    s.addText(g[2].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== g[2].length - 1 },
    })), {
      x: M + 2.6, y: y + 0.14, w: CW - 2.9, h: gh - 0.28, fontFace: F, fontSize: 10.5,
      color: GREYD, paraSpaceAfter: 5, margin: 0,
    });
    y += gh + 0.16;
  });

  foot(s, "建议由技术同事主问 A、B 两组；C 组涉及责任划分，宜由商务与技术共同在场时提出。");
}

/* 4.5 问题清单 2 */
{
  const s = pres.addSlide();
  titleBar(s, "现场必问清单（二）：商务、资金与决策", "提问 · 2/2");

  const groups = [
    ["D. 项目与资金", TEAL, [
      "本笔采购属于哪个项目？资金是否已列入已批预算？",
      "是否以 FID 或 offtake 签约为前置条件？若是，预计何时闭合？",
      "签约主体是哪一层实体？是否为 SPV？能否提供母公司担保？",
      "可接受的预付款比例与付款节点？能否开立信用证或保函？",
    ]],
    ["E. 采购流程与竞争", NAVY2, [
      "本次是询价、初步方案还是正式招标？后续流程与时间表？",
      "是否有供应商准入 / 合规审查流程（含对中资供应商的额外要求）？",
      "同时在接触哪些供应商？评标口径是总价还是全生命周期成本？",
      "对 FEOC 合规、产地或本地含量是否有硬性要求？",
    ]],
    ["F. 认证与合规", AMBER, [
      "对 CSA 认证的具体要求：整机认证，还是可接受现场认证（field evaluation）？",
      "AHJ（当地主管机构）是哪一个？是否已有沟通结论？",
      "对我方作为中资供应商，是否预见省级或联邦层面的审查障碍？",
      "对交付时点的硬约束是什么？延期的后果条款如何设计？",
    ]],
  ];

  const gh = 1.65;
  let y = 1.42;
  groups.forEach((g) => {
    card(s, M, y, CW, gh, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x: M, y, w: 2.35, h: gh, rectRadius: 0.07, fill: { color: g[1] }, line: { color: g[1] } });
    s.addText(g[0], {
      x: M + 0.2, y, w: 1.95, h: gh, fontFace: F, fontSize: 14, bold: true,
      color: g[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle",
    });
    s.addText(g[2].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== g[2].length - 1 },
    })), {
      x: M + 2.6, y: y + 0.14, w: CW - 2.9, h: gh - 0.28, fontFace: F, fontSize: 10.5,
      color: GREYD, paraSpaceAfter: 5, margin: 0,
    });
    y += gh + 0.16;
  });

  foot(s, "F 组问题决定项目能否真正落地，务必当面问到明确答复，并在会议纪要中原话记录。");
  s.addNotes("D组的「签约主体」和F组的「CSA口径」是两个最容易被含糊带过、但后果最重的问题。");
}

/* =========================================================
   SECTION 5
   ========================================================= */
divider(5, "我方口径、风险与执行", "What we say, what we hold back, what we bring home",
  ["交付窗口：10 月 PO → FOB 约 10 周 + 海运约 4 周 → 明年 2–3 月出货", "三大合规风险：CSA 认证 · 对华电池加税 · 政治敏感度", "会后 48 小时内完成纪要回传与内部对齐"]);

/* 5.1 商务现状 */
{
  const s = pres.addSlide();
  titleBar(s, "商务现状与交付窗口", "我方");

  const kpis = [
    ["约 10 周", "PO 后至 FOB"],
    ["约 4 周", "海运在途"],
    ["+10 ~ 30%", "原材料带来的价格上浮"],
    ["2027 年 2–3 月", "目标出货窗口"],
  ];
  const kw = (CW - 0.75) / 4;
  kpis.forEach((k, i) => {
    const x = M + i * (kw + 0.25);
    card(s, x, 1.42, kw, 1.25, i === 2 ? "FBEEE6" : TINT);
    s.addText(k[0], {
      x: x + 0.12, y: 1.54, w: kw - 0.24, h: 0.6, fontFace: F, fontSize: 19, bold: true,
      color: i === 2 ? AMBERD : NAVY, align: "center", valign: "middle", margin: 0,
    });
    s.addText(k[1], { x: x + 0.12, y: 2.12, w: kw - 0.24, h: 0.42, fontFace: F, fontSize: 10, color: GREY, align: "center", margin: 0 });
  });

  const rows = [
    ["产品口径", "按 2580 机型重新报价；10 小时时长方案技术可行（PCS 侧无障碍，电池侧按约 24 次/年循环评估无问题）"],
    ["节奏安排", "争取今年 10 月下 PO，以便明年 2–3 月出货；排产以有效预付款到账为准"],
    ["价格", "受原材料上涨影响区间上浮 10–30%；对外先给相对宽松的区间，保留后续压价空间"],
    ["变压器", "需提前锁定规格，避免与最终方案出入过大；标准化产品，技术对接不复杂"],
    ["EMS", "已取得第三方 EMS 报价（一次性实施与网络费用约 43.9 万美元，另有年度许可与运维费用），可作为对比基准"],
    ["其他", "另有 1–2 MW / 2 小时试点项目及医院微燃机 + 储能等场景在谈，可作为本地业绩铺垫"],
  ];
  const tRows = rows.map((r, i) => ([
    { text: r[0], options: { fontFace: F, fontSize: 10.5, bold: true, color: NAVY, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
    { text: r[1], options: { fontFace: F, fontSize: 10, color: GREYD, valign: "middle", fill: { color: i % 2 ? WHITE : TINT } } },
  ]));
  s.addTable(tRows, {
    x: M, y: 2.9, w: CW, colW: [1.85, CW - 1.85],
    border: { type: "solid", color: "DCE5EC", pt: 1 }, rowH: 0.58, margin: 0.09, valign: "middle",
  });

  foot(s, "全部为我方内部口径，来源：内部周会纪要（2026-07-30）与往来邮件。现场不主动披露成本结构与内部时间表。");
}

/* 5.2 三大风险 */
{
  const s = pres.addSlide();
  titleBar(s, "三大合规风险：决定项目能否真正落地", "风险");

  const risks = [
    ["CSA 认证", RED, "最紧迫", [
      "加拿大侧要求逐产品单独认证：PCS 的 UL 认证可兼容 CSA，但变压器的 UL 与 CSA 相互独立",
      "近期技术交流中才被提出，属于新增要求，此前未纳入排产假设",
      "已发现现场认证（field evaluation）路径，费用约数千美元量级，可作为过渡方案",
      "行动：现场确认对方与 AHJ 的具体口径，避免整机认证与现场认证之间反复",
    ]],
    ["对华电池关税", AMBER, "悬而未决", [
      "加拿大对中国电动车的 100% 附加税已于 2026 年 3 月 1 日取消，回落至 6.1% 最惠国税率并设配额",
      "但针对电池、电池零部件与光伏产品的附加税此前已启动征询，截至目前尚未最终落地",
      "含义：这是一个尚未关闭的政策风险敞口，长周期合同必须写入税费调整条款",
    ]],
    ["政治与合规环境", TEAL, "结构性", [
      "我方在加拿大面临的政府支持度有限，目前仍在向省级与联邦层面做说明工作",
      "美国方面已通过立法限制国防部采购中国电池企业产品，外溢影响需持续观察",
      "对策：加快 CSA 认证与本地化配套，即使美国市场受限，仍能维持对加拿大的供货能力",
    ]],
  ];

  let y = 1.42;
  risks.forEach((r) => {
    const h = r === risks[0] ? 1.95 : 1.55;
    card(s, M, y, CW, h, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x: M, y, w: 2.5, h, rectRadius: 0.07, fill: { color: r[1] }, line: { color: r[1] } });
    s.addText(r[0], {
      x: M + 0.2, y: y + 0.24, w: 2.1, h: 0.46, fontFace: F, fontSize: 15, bold: true,
      color: r[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle",
    });
    s.addText(r[2], {
      x: M + 0.2, y: y + 0.72, w: 2.1, h: 0.34, fontFace: F, fontSize: 10.5,
      color: r[1] === AMBER ? NAVY : "D6E5EE", margin: 0,
    });
    s.addText(r[3].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== r[3].length - 1 },
    })), {
      x: M + 2.75, y: y + 0.13, w: CW - 3.05, h: h - 0.26, fontFace: F, fontSize: 10.5,
      color: GREYD, paraSpaceAfter: 5, margin: 0,
    });
    y += h + 0.16;
  });

  foot(s, "来源：我方内部周会纪要（2026-07-30）；加拿大财政部关税公告与 2024 年附加税征询文件；CSA Group 与 UL 公开标准资料；美国 2025 财年国防授权法案相关条款。");
  s.addNotes("CSA 是最紧迫的一条——它可能直接卡住交付。现场一定要问出对方能否接受 field evaluation。");
}

/* 5.3 口径 */
{
  const s = pres.addSlide();
  titleBar(s, "现场口径：能说 / 谨慎说 / 不说", "话术");

  const cols = [
    ["可以主动说", GREEN, [
      "技术可行性：10 小时方案在 PCS 与电池侧均无障碍",
      "产品与认证进展：CSA 推进计划、现场认证路径",
      "交付能力：标准工期节奏（不承诺具体日期）",
      "本地服务：预防性维护、现场检修、定期巡检与备件更换",
      "仿真等技术服务通常随技术协议一并提供",
    ]],
    ["谨慎表述", AMBER, [
      "价格：只给区间，并注明受原材料波动影响、有效期有限",
      "交期：以「收到有效预付款后 X 周」表述，不给绝对日期",
      "产能排期：不透露其他客户占用情况的细节",
      "FEOC 合规版本的时间表：按当前口径谨慎表述，不做超前承诺",
    ]],
    ["不要说", RED, [
      "任何对成本结构、毛利与内部底价的暗示",
      "对「是不是数据中心」的直接质疑或我方的内部判断",
      "对方尚未公开的项目信息（表明我们做过背景调查）",
      "对其 FID、融资或政治处境的评价",
      "任何可被写入对方融资 / 招商材料的书面承诺",
    ]],
  ];

  const cw3 = (CW - 0.7) / 3;
  cols.forEach((c, i) => {
    const x = M + i * (cw3 + 0.35);
    card(s, x, 1.45, cw3, 4.75, WHITE);
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.45, w: cw3, h: 0.82, rectRadius: 0.07, fill: { color: c[1] }, line: { color: c[1] } });
    s.addText(c[0], {
      x: x + 0.22, y: 1.45, w: cw3 - 0.44, h: 0.82, fontFace: F, fontSize: 15, bold: true,
      color: c[1] === AMBER ? NAVY : WHITE, margin: 0, valign: "middle",
    });
    s.addText(c[2].map((t, j) => ({
      text: t, options: { bullet: { code: "25AA" }, breakLine: j !== c[2].length - 1 },
    })), {
      x: x + 0.26, y: 2.45, w: cw3 - 0.52, h: 3.65, fontFace: F, fontSize: 10.5,
      color: GREYD, paraSpaceAfter: 13, margin: 0, valign: "top",
    });
  });

  card(s, M, 6.35, CW, 0.5, TINT2);
  s.addText("原则：现场只收集信息、不产生承诺。任何书面材料离场前先内部过一遍。", {
    x: M + 0.25, y: 6.35, w: CW - 0.5, h: 0.5, fontFace: F, fontSize: 11.5, bold: true, color: NAVY, margin: 0, valign: "middle",
  });
}

/* 5.4 checklist */
{
  const s = pres.addSlide();
  titleBar(s, "行前准备与会后 48 小时", "执行");

  card(s, M, 1.42, 6.05, 4.4, WHITE);
  s.addShape(pres.ShapeType.roundRect, { x: M, y: 1.42, w: 6.05, h: 0.8, rectRadius: 0.07, fill: { color: NAVY }, line: { color: NAVY } });
  s.addText("行前 checklist", { x: M + 0.25, y: 1.42, w: 5.5, h: 0.8, fontFace: F, fontSize: 15, bold: true, color: WHITE, margin: 0, valign: "middle" });
  s.addText([
    "确认会面时间、地点与出席名单（对方 / 我方）",
    "打印本册 + 人物待确认表 + 问题清单（纸质，便于现场记录）",
    "准备产品与认证材料：2580 机型资料、CSA 推进说明、案例集",
    "内部对齐价格区间与红线，明确谁有权表态、谁只能记录",
    "准备中英双语的技术问题清单，避免现场翻译歧义",
    "确认保密要求：哪些材料可留给对方，哪些只做展示",
  ].map((t, j, a) => ({ text: t, options: { bullet: { code: "25AA" }, breakLine: j !== a.length - 1 } })), {
    x: M + 0.28, y: 2.4, w: 5.5, h: 3.35, fontFace: F, fontSize: 11, color: GREYD, paraSpaceAfter: 14, margin: 0, valign: "top",
  });

  card(s, M + 6.35, 1.42, CW - 6.35, 4.4, WHITE);
  s.addShape(pres.ShapeType.roundRect, { x: M + 6.35, y: 1.42, w: CW - 6.35, h: 0.8, rectRadius: 0.07, fill: { color: TEAL }, line: { color: TEAL } });
  s.addText("会后 48 小时", { x: M + 6.6, y: 1.42, w: 5.5, h: 0.8, fontFace: F, fontSize: 15, bold: true, color: WHITE, margin: 0, valign: "middle" });
  s.addText([
    "当天整理会议纪要：逐条对照问题清单，标注「已答 / 含糊 / 未答」",
    "更新人物表：职位、汇报关系、决策权限、联系方式",
    "给出情景判断：落在 A / B / C 哪一种，并说明依据",
    "输出三份内部结论：需求是否真实、能否排产、认证路径如何走",
    "向对方发送后续邮件：确认共识事项与待办，不含新的价格承诺",
    "同步认证与合规团队，启动 CSA 路径的正式评估",
  ].map((t, j, a) => ({ text: t, options: { bullet: { code: "25AA" }, breakLine: j !== a.length - 1 } })), {
    x: M + 6.63, y: 2.4, w: CW - 6.95, h: 3.35, fontFace: F, fontSize: 11, color: GREYD, paraSpaceAfter: 14, margin: 0, valign: "top",
  });

  card(s, M, 6.0, CW, 0.82, "FBEEE6");
  s.addText("判断标准：如果回程时仍无法回答「这套储能到底带什么负荷、谁签字、钱从哪来」，那么这次考察未达成目标，需要安排第二次。", {
    x: M + 0.25, y: 6.0, w: CW - 0.5, h: 0.82, fontFace: F, fontSize: 11.5, bold: true, color: AMBERD, margin: 0, valign: "middle",
  });
}

/* 5.5 来源与缺口 */
{
  const s = pres.addSlide();
  titleBar(s, "资料来源与已知信息缺口", "附录");

  card(s, M, 1.42, 6.05, 3.5, TINT);
  s.addText("本册资料来源", { x: M + 0.28, y: 1.56, w: 5.5, h: 0.32, fontFace: F, fontSize: 13, bold: true, color: NAVY, margin: 0 });
  s.addText([
    "已有《EverWind 人员与出资方调查报告》《EverWind Fuels 全景调查报告》《EverWind_信息整理》的结论要点",
    "我方内部周会纪要与往来邮件（2026 年 7 月）",
    "EverWind 官网项目页、团队页与新闻稿",
    "CBC News、Global News、Halifax Examiner、The Energy Mix 等公开报道",
    "新斯科舍省环评公示、加拿大影响评估机构登记、联邦游说登记",
    "加拿大税务局 / 自然资源部清洁氢 ITC 指引；财政部关税公告",
  ].map((t, j, a) => ({ text: t, options: { bullet: { code: "25AA" }, breakLine: j !== a.length - 1 } })), {
    x: M + 0.28, y: 1.98, w: 5.5, h: 2.85, fontFace: F, fontSize: 10, color: GREYD, paraSpaceAfter: 9, margin: 0, valign: "top",
  });

  card(s, M + 6.35, 1.42, CW - 6.35, 3.5, "FBEEE6");
  s.addText("已知缺口（现场需补齐）", { x: M + 6.63, y: 1.56, w: 5.2, h: 0.32, fontFace: F, fontSize: 13, bold: true, color: AMBERD, margin: 0 });
  s.addText([
    "5 位邮件联系人的真实职位与决策权限",
    "TDL Partners 的出资人结构与实际控制关系",
    "本笔储能对应的具体项目、厂区位置与负荷清单",
    "并网申请状态与 IA 取得时间",
    "对方的采购流程、评标口径与竞争对手情况",
    "AHJ 对 CSA 认证与现场认证的正式口径",
    "个别风电项目环评批复月份在不同来源间存在出入",
  ].map((t, j, a) => ({ text: t, options: { bullet: { code: "25AA" }, breakLine: j !== a.length - 1 } })), {
    x: M + 6.63, y: 1.98, w: CW - 6.95, h: 2.85, fontFace: F, fontSize: 10, color: GREYD, paraSpaceAfter: 9, margin: 0, valign: "top",
  });

  card(s, M, 5.1, CW, 1.6, NAVY);
  s.addText("使用说明", { x: M + 0.3, y: 5.26, w: 5, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: AMBER, margin: 0 });
  s.addText([
    { text: "本册为内部准备材料，含我方判断与评级，不得提供给对方或第三方", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "所有「推测」「疑为」「待确认」字样均表示尚未证实，现场不得作为既定事实引用", options: { bullet: { code: "25AA" }, breakLine: true } },
    { text: "回程后请据实修订本册，作为下一轮商务谈判的基础", options: { bullet: { code: "25AA" }, breakLine: false } },
  ], {
    x: M + 0.3, y: 5.64, w: CW - 0.6, h: 0.95, fontFace: F, fontSize: 10.5, color: "C6DAE6", paraSpaceAfter: 6, margin: 0,
  });
}

/* =========================================================
   CLOSING
   ========================================================= */
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.ShapeType.ellipse, { x: 9.9, y: -2.0, w: 6.2, h: 6.2, fill: { color: NAVY2 }, line: { color: NAVY2 } });
  s.addShape(pres.ShapeType.ellipse, { x: 11.6, y: 4.2, w: 3.6, h: 3.6, fill: { color: "0E3050" }, line: { color: "0E3050" } });

  s.addText("带回三个答案", {
    x: M, y: 1.55, w: 9, h: 0.9, fontFace: F, fontSize: 38, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  const qs = [
    ["这套储能到底带什么负荷？", "—— 决定需求是否真实"],
    ["谁签字、钱从哪来？", "—— 决定我方的收款风险"],
    ["CSA 与认证怎么走？", "—— 决定能否真正交付"],
  ];
  let y = 2.85;
  qs.forEach((q, i) => {
    numCircle(s, M, y + 0.06, 0.5, i + 1, AMBER, NAVY);
    s.addText(q[0], { x: M + 0.78, y: y, w: 6.2, h: 0.4, fontFace: F, fontSize: 18, bold: true, color: WHITE, margin: 0, valign: "middle" });
    s.addText(q[1], { x: M + 7.05, y: y, w: 4.5, h: 0.4, fontFace: F, fontSize: 12, color: TEALLT, margin: 0, valign: "middle" });
    y += 0.82;
  });

  s.addText("EverWind 现场考察 · 哈利法克斯 · 2026 年 8 月 3–6 日", {
    x: M, y: 6.1, w: 9, h: 0.34, fontFace: F, fontSize: 11.5, color: "7E93A4", margin: 0,
  });
  s.addNotes("收尾页。这三个问题就是本次考察的验收标准。");
}

pres.writeFile({ fileName: "/tmp/claude-0/-home-user-EW/1858f928-d005-5161-8671-1a9fff97a6c5/scratchpad/ew/EverWind_现场考察准备.pptx" })
  .then((f) => console.log("WROTE", f));
