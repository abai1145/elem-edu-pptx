/**
 * 《五年制小教大三硬骨头 · 极简素底主线快速复现 4 大母版标杆》 (v2 挑刺精修零瑕疵版)
 * (`05_showcase_decks/Uni_Pedagogy_Minimal_Repro_4P/build_uni_minimal_repro_4p.js`)
 *
 * 100% 纯正【极简素底主线】（纯白 #FFFFFF + 学院藏蓝 #164E8A 单一主色系统 + 0.5pt 细丝与微浮层 #F1F5F9）
 * 直接复现自第八卷新精读的 5 节高口碑教程核心关键帧，并迁移至五年制小教大三 4 大硬骨头场景：
 *   - Slide 1 (复现自 BV1Ag4y1u72L #13 纯白×极浅冰蓝全出血无框双栏 + 原生绑定零竖线三线表) -> 教育见习提问实证调研
 *   - Slide 2 (复现自 BV18R4y1N7Xd #15 纯白单主色 4+8 观点结论 × 2×2 圆环数据阵) -> 教育研究方法问卷核心发现
 *   - Slide 3 (复现自 BV1vN4y1L7fv 双层导航 + BV18qnizxEo1 五环双轨师生泳道图) -> 师范生技能大赛匿名说课总览
 *   - Slide 4 (复现自 BV1Cx4y1B7zT 清华答辩风 + BV18qnizxEo1 1pt 虚线容器技术路线图) -> 大创/教改课题开题技术路线
 */
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const PptxGenJS = require("pptxgenjs");

const LAB_ROOT = path.resolve(__dirname, "../..");
const vh = require(path.join(LAB_ROOT, "skills/elem-edu-pptx/scripts/vault_helper.js"));

const DECK_DIR = __dirname;
const GEN_DIR = path.join(DECK_DIR, "svg_assets");
const OUT_PPTX = path.join(DECK_DIR, "Uni_Pedagogy_Minimal_Repro_4P.pptx");

fs.mkdirSync(GEN_DIR, { recursive: true });

// Pure Single-Hue Minimal Mainline Palette (Academic Navy + Crisp Crimson focal accent only)
const C = {
  WHITE: "FFFFFF",
  SUB_BG: "F8FAFC",
  SURFACE: "F1F5F9",
  ICE_SPLIT: "EEF5FC",
  TEACH_LANE: "EEF3F9",
  STUD_LANE: "F3F6FA",
  BREAK_BG: "FEF2F2",
  INK: "182232",
  BODY: "334155",
  MUTED: "64748B",
  LINE: "CBD5E1",
  LINE_LIGHT: "E2E8F0",
  NAVY: "164E8A",
  NAVY_SUB: "3B6E9C",
  CRIMSON: "C2412D",
};

const F_SANS = "Microsoft YaHei";
const F_NUM = "Calibri";
const F_KAI = "STKaiti";

function addAcademicHeader(slide, pres, { tag, navItems, activeIdx, actionTitle, pageNo }) {
  slide.addText(tag, {
    x: 0.667, y: 0.24, w: 5.5, h: 0.32,
    fontFace: F_SANS, fontSize: 14, color: C.MUTED, valign: "middle", margin: 0,
  });
  if (navItems && navItems.length) {
    const runs = [];
    navItems.forEach((item, idx) => {
      if (idx > 0) runs.push({ text: "   /   ", options: { color: C.LINE, bold: false } });
      runs.push({
        text: item,
        options: { color: idx === activeIdx ? C.NAVY : C.MUTED, bold: idx === activeIdx },
      });
    });
    slide.addText(runs, {
      x: 6.2, y: 0.24, w: 6.467, h: 0.32,
      fontFace: F_SANS, fontSize: 14, align: "right", valign: "middle", margin: 0,
    });
  }
  slide.addShape(pres.ShapeType.line, {
    x: 0.667, y: 0.62, w: 12.0, h: 0, line: { color: C.LINE_LIGHT, width: 0.6 },
  });
  slide.addShape(pres.ShapeType.rect, {
    x: 0.667, y: 0.80, w: 0.07, h: 0.44, fill: { color: C.NAVY }, line: { color: C.NAVY, transparency: 100 },
  });
  slide.addText(actionTitle, {
    x: 0.86, y: 0.74, w: 11.7, h: 0.56,
    fontFace: F_SANS, fontSize: 24, bold: true, color: C.INK, valign: "middle", margin: 0,
  });
  slide.addText(String(pageNo).padStart(2, "0"), {
    x: 11.95, y: 7.05, w: 0.72, h: 0.3,
    fontFace: F_NUM, fontSize: 14, bold: true, color: C.MUTED, align: "right", margin: 0,
  });
}

async function build() {
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "elem-edu-pptx v6.2";
  pres.title = "五年制小学教育大三专业线 · 极简素底快速复现标杆";

  const gauges = [
    { pct: 78.5, txt: "78.5%", file: "g1.png", color: "#" + C.NAVY },
    { pct: 84.2, txt: "84.2%", file: "g2.png", color: "#" + C.NAVY },
    { pct: 63.0, txt: "63.0%", file: "g3.png", color: "#" + C.CRIMSON },
    { pct: 91.4, txt: "91.4%", file: "g4.png", color: "#" + C.NAVY },
  ].map((g) =>
    vh.buildRadialGauge(path.join(GEN_DIR, g.file), {
      pct: g.pct, centerText: g.txt, primaryHex: g.color, accentHex: g.color, trackHex: "#E2E8F0", sizePx: 420,
    })
  );

  // =========================================================================
  // SLIDE 1: #FFFFFF x #EEF5FC Full-Bleed Split + Cell-Bound 3-Line Table
  // =========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };

    s.addShape(pres.ShapeType.rect, {
      x: 7.15, y: 0, w: 6.183, h: 7.5,
      fill: { color: C.ICE_SPLIT }, line: { color: C.ICE_SPLIT, transparency: 100 },
    });

    addAcademicHeader(s, pres, {
      tag: "教育见习调研 · 课堂提问观察编码",
      navItems: ["研究设计", "实证发现", "归因机制", "改进建议"],
      activeIdx: 1,
      actionTitle: "高阶追问偏少，68.4% 的提问仍停留在浅层记忆复述",
      pageNo: 1,
    });

    // 2 KPI blocks
    s.addShape(pres.ShapeType.rect, {
      x: 0.667, y: 1.62, w: 2.85, h: 1.02, fill: { color: C.NAVY }, line: { color: C.NAVY, transparency: 100 },
    });
    s.addText([
      { text: "38 节\n", options: { fontFace: F_NUM, fontSize: 26, bold: true, color: C.WHITE } },
      { text: "四年级常态课样本", options: { fontFace: F_SANS, fontSize: 14, color: "DCE8F5" } },
    ], { x: 0.85, y: 1.68, w: 2.5, h: 0.9, valign: "middle", margin: 0 });

    s.addShape(pres.ShapeType.rect, {
      x: 3.72, y: 1.62, w: 2.95, h: 1.02, fill: { color: C.SURFACE }, line: { color: C.SURFACE, transparency: 100 },
    });
    s.addText([
      { text: "n = 1,140\n", options: { fontFace: F_NUM, fontSize: 26, bold: true, color: C.NAVY } },
      { text: "有效提问编码总数", options: { fontFace: F_SANS, fontSize: 14, color: C.BODY } },
    ], { x: 3.9, y: 1.68, w: 2.6, h: 0.9, valign: "middle", margin: 0 });

    // Cell-bound Academic 3-Line Table (top 1.5pt, header bottom 0.75pt, last row bottom 1.5pt — zero floating lines!)
    const bHdr = [
      { type: "solid", pt: 1.5, color: C.INK },
      { type: "none" },
      { type: "solid", pt: 0.8, color: C.INK },
      { type: "none" },
    ];
    const bMid = [
      { type: "none" },
      { type: "none" },
      { type: "solid", pt: 0.5, color: C.LINE_LIGHT },
      { type: "none" },
    ];
    const bBot = [
      { type: "none" },
      { type: "none" },
      { type: "solid", pt: 1.5, color: C.INK },
      { type: "none" },
    ];

    const tblRows = [
      [
        { text: "提问认知层级", options: { bold: true, align: "left", fill: { color: C.SURFACE }, color: C.INK, border: bHdr } },
        { text: "频次 (n)", options: { bold: true, align: "right", fill: { color: C.SURFACE }, color: C.INK, border: bHdr } },
        { text: "占比", options: { bold: true, align: "right", fill: { color: C.SURFACE }, color: C.INK, border: bHdr } },
        { text: "候答", options: { bold: true, align: "right", fill: { color: C.SURFACE }, color: C.INK, border: bHdr } },
      ],
      [
        { text: "事实回忆型", options: { align: "left", color: C.BODY, border: bMid } },
        { text: "512", options: { fontFace: F_NUM, bold: true, align: "right", color: C.BODY, border: bMid } },
        { text: "44.9%", options: { fontFace: F_NUM, bold: true, align: "right", color: C.BODY, border: bMid } },
        { text: "1.4s", options: { fontFace: F_NUM, align: "right", color: C.MUTED, border: bMid } },
      ],
      [
        { text: "常规理解型", options: { align: "left", color: C.BODY, border: bMid } },
        { text: "268", options: { fontFace: F_NUM, bold: true, align: "right", color: C.BODY, border: bMid } },
        { text: "23.5%", options: { fontFace: F_NUM, bold: true, align: "right", color: C.BODY, border: bMid } },
        { text: "2.1s", options: { fontFace: F_NUM, align: "right", color: C.MUTED, border: bMid } },
      ],
      [
        { text: "应用分析型", options: { align: "left", color: C.BODY, border: bMid } },
        { text: "236", options: { fontFace: F_NUM, bold: true, align: "right", color: C.BODY, border: bMid } },
        { text: "20.7%", options: { fontFace: F_NUM, bold: true, align: "right", color: C.BODY, border: bMid } },
        { text: "3.2s", options: { fontFace: F_NUM, align: "right", color: C.MUTED, border: bMid } },
      ],
      [
        { text: "高阶评价创造", options: { bold: true, align: "left", fill: { color: C.BREAK_BG }, color: C.CRIMSON, border: bBot } },
        { text: "124", options: { fontFace: F_NUM, bold: true, align: "right", fill: { color: C.BREAK_BG }, color: C.CRIMSON, border: bBot } },
        { text: "10.9%", options: { fontFace: F_NUM, bold: true, align: "right", fill: { color: C.BREAK_BG }, color: C.CRIMSON, border: bBot } },
        { text: "1.8s", options: { fontFace: F_NUM, bold: true, align: "right", fill: { color: C.BREAK_BG }, color: C.CRIMSON, border: bBot } },
      ],
    ];
    s.addTable(tblRows, {
      x: 0.667, y: 3.05, w: 6.0, colW: [2.25, 1.25, 1.3, 1.2], rowH: 0.62,
      fontFace: F_SANS, fontSize: 15, valign: "middle",
    });

    // Right Ice-Blue Zone: Crisp takeaways (explicit line breaks prevent 1-char orphans & leading commas!)
    s.addText("两个关键失衡", {
      x: 7.6, y: 1.62, w: 4.9, h: 0.45, fontFace: F_SANS, fontSize: 18, bold: true, color: C.NAVY, margin: 0,
    });
    const findings = [
      { k: "候答时间不足 2 秒", v: "高阶问题抛出后，教师常等不及思考\n便匆忙自问自答。" },
      { k: "追问链条单向闭合", v: "多止步于“对不对”，缺少“你是怎么\n想出来的”深度追问。" },
    ];
    findings.forEach((f, idx) => {
      const fy = 2.28 + idx * 1.35;
      s.addText([
        { text: f.k + "\n", options: { fontFace: F_SANS, fontSize: 16, bold: true, color: C.INK } },
        { text: f.v, options: { fontFace: F_SANS, fontSize: 14.5, color: C.BODY } },
      ], { x: 7.6, y: fy, w: 5.05, h: 1.15, valign: "top", lineSpacingMultiple: 1.28, margin: 0, objectName: `S1_F${idx}` });
    });

    // Classroom Student Interview Quote (clean two-line break, zero leading comma!)
    s.addShape(pres.ShapeType.rect, {
      x: 7.6, y: 5.12, w: 5.05, h: 1.45, fill: { color: C.WHITE }, line: { color: C.WHITE, transparency: 100 },
    });
    s.addShape(pres.ShapeType.rect, {
      x: 7.6, y: 5.12, w: 0.07, h: 1.45, fill: { color: C.CRIMSON }, line: { color: C.CRIMSON, transparency: 100 },
    });
    s.addText([
      { text: "“老师刚问完为什么，我还没想好怎么说，\n同桌就被叫起来回答了。”\n", options: { fontFace: F_KAI, fontSize: 15.5, color: C.INK } },
      { text: "—— 课后学生访谈（四年级 S09 · 男生）", options: { fontFace: F_SANS, fontSize: 14, color: C.MUTED } },
    ], { x: 7.85, y: 5.20, w: 4.7, h: 1.3, valign: "middle", lineSpacingMultiple: 1.24, margin: 0 });

    s.addNotes("左半纯白呈现 1140 次课堂提问的三线统计表，右半极浅冰蓝无框区呈现定性访谈印证。");
  }

  // =========================================================================
  // SLIDE 2: 4+8 Conclusion Anchor x 2x2 Minimal Ring Matrix (Zero Orphan Chars!)
  // =========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };

    addAcademicHeader(s, pres, {
      tag: "《教育研究方法》汇报 · 阅读问卷 (n = 186)",
      navItems: ["问题提出", "变量测量", "核心发现", "教学启示"],
      activeIdx: 2,
      actionTitle: "家庭共读陪伴比藏书量更能预测四年级学生的整本书完读率",
      pageNo: 2,
    });

    s.addText([
      { text: "回归分析显示：\n每周 ≥3 次亲子共读讨论，\n课外深读显著领先 ", options: { color: C.INK } },
      { text: "(p < 0.01)", options: { fontFace: F_NUM, color: C.NAVY, bold: true } },
      { text: "。", options: { color: C.INK } },
    ], {
      x: 0.667, y: 1.68, w: 4.1, h: 1.75,
      fontFace: F_SANS, fontSize: 18, bold: true, lineSpacingMultiple: 1.38, valign: "top", margin: 0,
    });

    const bullets = [
      "只买书不共读，批注率仅 63.0%",
      "班级图书角借阅覆盖率达 91.4%",
      "同伴分享显著拉升阅读内驱力",
    ];
    bullets.forEach((b, i) => {
      const by = 3.85 + i * 0.88;
      s.addShape(pres.ShapeType.ellipse, {
        x: 0.70, y: by + 0.16, w: 0.12, h: 0.12, fill: { color: C.NAVY }, line: { color: C.NAVY, transparency: 100 },
      });
      s.addText(b, {
        x: 0.96, y: by, w: 3.8, h: 0.5, fontFace: F_SANS, fontSize: 15.5, color: C.BODY, valign: "middle", margin: 0,
      });
    });

    s.addShape(pres.ShapeType.line, {
      x: 5.0, y: 1.65, w: 0, h: 4.95, line: { color: C.LINE_LIGHT, width: 0.75 },
    });

    const ringItems = [
      { label: "高频共读占比", sub: "每周固定陪伴 ≥3 次", img: gauges[0], id: "S2_R1" },
      { label: "整本书完读率", sub: "达标 40 万字/学期", img: gauges[1], id: "S2_R2" },
      { label: "主动批注比例", sub: "当前最薄弱迁移环节", img: gauges[2], warn: true, id: "S2_R3" },
      { label: "图书角借阅率", sub: "课间自主取阅活跃度", img: gauges[3], id: "S2_R4" },
    ];
    ringItems.forEach((it, idx) => {
      const col = idx % 2;
      const row = Math.floor(idx / 2);
      const rx = 5.38 + col * 3.76;
      const ry = 1.72 + row * 2.55;
      s.addImage({ path: it.img, x: rx, y: ry, w: 1.52, h: 1.52, objectName: it.id });
      s.addText([
        { text: it.label + "\n", options: { fontFace: F_SANS, fontSize: 16.5, bold: true, color: it.warn ? C.CRIMSON : C.INK } },
        { text: it.sub, options: { fontFace: F_SANS, fontSize: 14, color: C.MUTED } },
      ], { x: rx + 1.64, y: ry + 0.22, w: 2.02, h: 1.15, valign: "middle", lineSpacingMultiple: 1.32, margin: 0 });
    });

    s.addNotes("白底极简 4+8 圆环数据阵：全页无一个多余方框，灰轨单主色圆环配陶红短板高亮，3 秒看清四项指标。");
  }

  // =========================================================================
  // SLIDE 3: 5-Stage Dual-Track Swimlane (Unified Academic Navy System!)
  // =========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };

    addAcademicHeader(s, pres, {
      tag: "统编小学语文四年级下册 ·《囊萤夜读》",
      navItems: ["教材学情", "素养目标", "教学过程", "板书评价"],
      activeIdx: 2,
      actionTitle: "以“读通—品人—联己”五环双轨任务链，驱动 40 分钟文言探究",
      pageNo: 3,
    });

    const xCol0 = 1.68;
    const stepX = 2.22;
    const colW = 2.02;
    s.addShape(pres.ShapeType.rect, {
      x: +(xCol0 + 2 * stepX - 0.08).toFixed(3), y: 1.48, w: colW + 0.16, h: 5.32,
      fill: { color: C.BREAK_BG }, line: { color: C.BREAK_BG, transparency: 100 },
    });

    // Left Swimlane Track Labels
    s.addShape(pres.ShapeType.rect, {
      x: 0.667, y: 1.55, w: 0.82, h: 0.44, fill: { color: C.SURFACE }, line: { color: C.SURFACE, transparency: 100 },
    });
    s.addText("时间", { x: 0.667, y: 1.55, w: 0.82, h: 0.44, fontFace: F_SANS, fontSize: 14, bold: true, color: C.INK, align: "center", valign: "middle", margin: 0 });

    s.addShape(pres.ShapeType.rect, {
      x: 0.667, y: 2.15, w: 0.82, h: 1.62, fill: { color: C.TEACH_LANE }, line: { color: C.TEACH_LANE, transparency: 100 },
    });
    s.addText("教师\n支架", { x: 0.667, y: 2.15, w: 0.82, h: 1.62, fontFace: F_SANS, fontSize: 15, bold: true, color: C.NAVY, align: "center", valign: "middle", margin: 0 });

    s.addShape(pres.ShapeType.rect, {
      x: 0.667, y: 4.02, w: 0.82, h: 1.72, fill: { color: C.STUD_LANE }, line: { color: C.STUD_LANE, transparency: 100 },
    });
    s.addText("学生\n探究", { x: 0.667, y: 4.02, w: 0.82, h: 1.72, fontFace: F_SANS, fontSize: 15, bold: true, color: C.NAVY_SUB, align: "center", valign: "middle", margin: 0 });

    s.addShape(pres.ShapeType.rect, {
      x: 0.667, y: 5.90, w: 0.82, h: 0.82, fill: { color: C.SURFACE }, line: { color: C.SURFACE, transparency: 100 },
    });
    s.addText("课堂\n评价", { x: 0.667, y: 5.90, w: 0.82, h: 0.82, fontFace: F_SANS, fontSize: 14, bold: true, color: C.MUTED, align: "center", valign: "middle", margin: 0 });

    // Subtle slate-gray dashed interaction axis (harmonious with Navy!)
    s.addShape(pres.ShapeType.line, {
      x: 0.667, y: 3.90, w: 12.0, h: 0, line: { color: "94A3B8", width: 1.0, dashType: "dash" },
    });

    const stages = [
      { t: "01 诵读正音 · 5'", teach: "出示古籍竖排字卡\n范读停顿节奏", stud: "认读“恭勤不倦”\n读准四字韵律", eval: "朗读星级互评" },
      { t: "02 借注疏义 · 8'", teach: "提供看注释与扩词\n两条解词支架", stud: "同桌合译难句\n圈出夜读动作", eval: "同桌互译检核" },
      { t: "03 品人悟志 · 15'", teach: "追问夏夜捉萤细节\n搭古今读书对比台", stud: "补白想象画面\n配乐入情背诵", eval: "朗读与写话达标", key: true },
      { t: "04 群文联读 · 8'", teach: "联读《铁杵成针》\n提炼勤学内核", stud: "小组思辨讨论：\n今天如何“借光”", eval: "思辨发言记录" },
      { t: "05 延展作业 · 4'", teach: "布置必做+选做\n分层文化实践单", stud: "讲故事给家人听\n搜集勤学典故", eval: "课后自主选做" },
    ];

    stages.forEach((st, i) => {
      const xi = +(xCol0 + i * stepX).toFixed(3);
      const topCol = st.key ? C.CRIMSON : C.NAVY;
      const studBarCol = st.key ? C.CRIMSON : C.NAVY_SUB;

      s.addText(st.t, {
        shape: pres.ShapeType.rect,
        x: xi, y: 1.55, w: colW, h: 0.44,
        fill: { color: topCol }, line: { color: topCol, transparency: 100 },
        fontFace: F_SANS, fontSize: 14, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0,
      });

      s.addShape(pres.ShapeType.rect, {
        x: xi, y: 2.15, w: colW, h: 1.62, fill: { color: C.WHITE }, line: { color: C.LINE_LIGHT, width: 0.6 },
      });
      s.addShape(pres.ShapeType.rect, {
        x: xi, y: 2.15, w: colW, h: 0.06, fill: { color: topCol }, line: { color: topCol, transparency: 100 },
      });
      s.addText(st.teach, {
        x: xi + 0.1, y: 2.28, w: colW - 0.2, h: 1.38,
        fontFace: F_SANS, fontSize: 14, color: C.INK, align: "center", valign: "middle", lineSpacingMultiple: 1.28, margin: 0,
      });

      s.addShape(pres.ShapeType.rect, {
        x: xi, y: 4.02, w: colW, h: 1.72, fill: { color: C.WHITE }, line: { color: C.LINE_LIGHT, width: 0.6 },
      });
      s.addShape(pres.ShapeType.rect, {
        x: xi, y: 4.02, w: colW, h: 0.06, fill: { color: studBarCol }, line: { color: studBarCol, transparency: 100 },
      });
      s.addText(st.stud, {
        x: xi + 0.1, y: 4.15, w: colW - 0.2, h: 1.48,
        fontFace: F_SANS, fontSize: 14, bold: st.key, color: C.INK, align: "center", valign: "middle", lineSpacingMultiple: 1.28, margin: 0,
      });

      s.addText(st.eval, {
        shape: pres.ShapeType.rect,
        x: xi, y: 5.90, w: colW, h: 0.82,
        fill: { color: st.key ? "FDE8E8" : C.SURFACE }, line: { color: C.SURFACE, transparency: 100 },
        fontFace: F_SANS, fontSize: 14, bold: st.key, color: st.key ? C.CRIMSON : C.BODY, align: "center", valign: "middle", margin: 0,
      });
    });

    s.addNotes("说课竞赛匿名亮白底总览：五环双轨师生泳道图 10 秒内交代清楚 40 分钟时间分配、核心重难点突破与教评一致性。");
  }

  // =========================================================================
  // SLIDE 4: 1pt Dashed Container Research Roadmap (Clean Outer Feedback Loop!)
  // =========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };

    addAcademicHeader(s, pres, {
      tag: "大创项目 / 本科课题开题答辩 · 研究设计",
      navItems: ["选题缘由", "文献综述", "技术路线", "预期创新"],
      activeIdx: 2,
      actionTitle: "四阶递进、双轮迭代：小学数学审题微干预研究技术路线",
      pageNo: 4,
    });

    const phases = [
      {
        stage: "01 准备阶段\n(3–4 月)",
        m1: "新课标与文献梳理\n(CNKI / 核心期刊)",
        m2: "编制审题障碍量表\n与访谈提纲",
        out: "《文献综述与研究框架》",
        core: false,
      },
      {
        stage: "02 诊断阶段\n(5–6 月)",
        m1: "四年级 4 个班前测\n(SPSS 信效度检验)",
        m2: "错题出声思维记录\n与个案访谈",
        out: "《审题难点诊断报告》",
        core: false,
      },
      {
        stage: "03 干预阶段\n(9–11 月)",
        m1: "画图可视化审题\n三轮行动研究干预",
        m2: "实验班 vs 对照班\n同课异构观察",
        out: "《12 课时审题课例集》",
        core: true,
      },
      {
        stage: "04 验证阶段\n(12–1 月)",
        m1: "后测独立样本 t 检验\n与迁移效度评估",
        m2: "提炼小学中段数学\n审题支架策略库",
        out: "《结题论文与策略集》",
        core: false,
      },
    ];

    phases.forEach((p, r) => {
      const yr = +(1.58 + r * 1.35).toFixed(3);
      const bh = 1.04;
      const barCol = p.core ? C.CRIMSON : C.NAVY;

      // Left Stage Block
      s.addShape(pres.ShapeType.rect, {
        x: 0.667, y: yr, w: 1.80, h: bh, fill: { color: C.SURFACE }, line: { color: C.SURFACE, transparency: 100 },
      });
      s.addShape(pres.ShapeType.rect, {
        x: 0.667, y: yr, w: 0.08, h: bh, fill: { color: barCol }, line: { color: barCol, transparency: 100 },
      });
      s.addText(p.stage, {
        x: 0.78, y: yr, w: 1.62, h: bh,
        fontFace: F_SANS, fontSize: 15, bold: true, color: p.core ? C.CRIMSON : C.INK, align: "center", valign: "middle", margin: 0,
      });

      // Center 1.0pt Dashed Grouping Container
      s.addShape(pres.ShapeType.rect, {
        x: 2.68, y: yr, w: 6.52, h: bh,
        fill: { color: p.core ? C.BREAK_BG : C.SUB_BG },
        line: { color: p.core ? C.CRIMSON : "94A3B8", width: 1.0, dashType: "dash" },
      });

      s.addText(p.m1, {
        shape: pres.ShapeType.rect,
        x: 2.86, y: +(yr + 0.12).toFixed(3), w: 2.86, h: 0.80,
        fill: { color: p.core ? C.NAVY : C.WHITE },
        line: { color: p.core ? C.NAVY : C.LINE, width: 0.75 },
        fontFace: F_SANS, fontSize: 14, bold: p.core, color: p.core ? C.WHITE : C.INK,
        align: "center", valign: "middle", margin: 0,
      });

      s.addShape(pres.ShapeType.line, {
        x: 5.77, y: +(yr + 0.52).toFixed(3), w: 0.34, h: 0,
        line: { color: C.NAVY, width: 1.25, endArrowType: "triangle" },
      });

      s.addText(p.m2, {
        shape: pres.ShapeType.rect,
        x: 6.16, y: +(yr + 0.12).toFixed(3), w: 2.86, h: 0.80,
        fill: { color: C.WHITE },
        line: { color: C.LINE, width: 0.75 },
        fontFace: F_SANS, fontSize: 14, color: C.INK,
        align: "center", valign: "middle", margin: 0,
      });

      // Vertical arrow with breathing room (0.04" pad top & bottom)
      if (r < 3) {
        s.addShape(pres.ShapeType.line, {
          x: 5.94, y: +(yr + bh + 0.04).toFixed(3), w: 0, h: 0.23,
          line: { color: C.NAVY, width: 1.5, endArrowType: "triangle" },
        });
      }

      // Link to Right Deliverable
      s.addShape(pres.ShapeType.line, {
        x: 9.24, y: +(yr + 0.52).toFixed(3), w: 0.32, h: 0,
        line: { color: "94A3B8", width: 1.0, dashType: "dash", endArrowType: "triangle" },
      });

      // Right Deliverable Block (w=2.55 ensures book-title brackets fit cleanly on 1 line!)
      s.addText(p.out, {
        shape: pres.ShapeType.rect,
        x: 9.60, y: yr, w: 2.55, h: bh,
        fill: { color: p.core ? "FDE8E8" : C.SURFACE },
        line: { color: p.core ? C.CRIMSON : C.LINE_LIGHT, width: 0.75 },
        fontFace: F_SANS, fontSize: 14, bold: p.core, color: p.core ? C.CRIMSON : C.INK,
        align: "center", valign: "middle", margin: 0,
      });
    });

    // Clean Outer Iterative Feedback Channel (x = 12.18 -> 12.56 -> 12.18, zero box-crossing!)
    const yRow2Mid = +(1.58 + 1 * 1.35 + 0.52).toFixed(3);
    const yRow3Mid = +(1.58 + 2 * 1.35 + 0.52).toFixed(3);
    s.addShape(pres.ShapeType.line, {
      x: 12.18, y: yRow3Mid, w: 0.38, h: 0, line: { color: C.CRIMSON, width: 1.25, dashType: "dash" },
    });
    s.addShape(pres.ShapeType.line, {
      x: 12.56, y: yRow2Mid, w: 0, h: +(yRow3Mid - yRow2Mid).toFixed(3), line: { color: C.CRIMSON, width: 1.25, dashType: "dash" },
    });
    s.addShape(pres.ShapeType.line, {
      x: 12.18, y: yRow2Mid, w: 0.38, h: 0, line: { color: C.CRIMSON, width: 1.25, dashType: "dash", beginArrowType: "triangle" },
    });

    s.addNotes("原生矢量技术路线图：用 1pt 虚线分组框替代 Visio 截图，导师要求调换任意环节文字时 5 秒即可直接修改，最外侧通道展示反思迭代闭环。");
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("Saved raw PPTX:", OUT_PPTX);

  const motionKit = path.join(LAB_ROOT, "skills/elem-edu-pptx/scripts/ppt_motion_kit.py");
  const motionSpec = {
    1: { transition: "fade", cascade: [{ shapes: ["S1_F0", "S1_F1"], preset: "float_up", stagger_ms: 120, dur: 450 }] },
    2: { transition: "fade", cascade: [{ shapes: ["S2_R1", "S2_R2", "S2_R3", "S2_R4"], preset: "zoom_in", stagger_ms: 110, dur: 440 }] },
    3: { transition: "push_left" },
    4: { transition: "pull_left" },
  };
  const specFile = path.join(GEN_DIR, "motion_plan.json");
  fs.writeFileSync(specFile, JSON.stringify(motionSpec, null, 2));
  execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", specFile, "--out", OUT_PPTX], { stdio: "inherit" });
  console.log("=== ALL DONE (v2 Refined): Uni_Pedagogy_Minimal_Repro_4P.pptx ===");
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
