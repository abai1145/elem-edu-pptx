/**
 * Archetype J — Apple Keynote Odometer Data Storytelling & Homeroom Teacher Growth Atlas
 * Topic: 五年制小学教育专业 · 班主任育人叙事与学年实证汇报
 *        《看见微光：一间小学教室的365天成长图谱》
 *
 * Core Visual & Technical Pillars:
 *   - 12-Column Swiss Editorial Grid on Warm Alabaster Canvas (#F6F7F9) + Pure White Bento (#FFFFFF)
 *   - Academic Navy (#1E3A5F) + Warm Terracotta (#C0563B) + Deep Charcoal (#1E293B), WCAG >= 4.5:1
 *   - S1: 4+8 Swiss Golden Grid + Oversized Cropped Negative-Space Anchor "365"
 *   - S2 -> S3: Apple Keynote Odometer Rolling Number Morph (018 -> 486) with Seamless Same-Color Masks
 *   - S4: "One Grid, One Child" 9x5=45 Classroom Waffle Grid + Rounded Gradient Radial Gauge (93.3%)
 *   - S5: Economist-Grade Before/After Dumbbell Comparison Plot + 4-Column Attribution Insights
 *   - S6: Hand-Torn Deckle-Edge Student Diary Card (STKaiti) + Teacher Red-Ink Note & Seal (zoom_in)
 *   - Strict >= 14pt typography, <= 175 visible chars/slide, zero AI clutter, full Notes script.
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const ASSETS_DIR = path.join(OUT_DIR, "generated_assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_J_Keynote_Data_Storytelling.pptx");
const MOTION_SPEC = path.join(OUT_DIR, "motion_story.json");
const MOTION_KIT_PY = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");

fs.mkdirSync(ASSETS_DIR, { recursive: true });

// ============================================================================
// 1. Nordic Editorial Palette & Typography
// ============================================================================
const C = {
  BG: "F6F7F9",         // 纯洁暖灰白纯色画布（与 S2/S3 遮罩完全同色无痕）
  WHITE: "FFFFFF",      // 纯白 Bento 浮层
  NAVY: "1E3A5F",       // 学院藏蓝
  NAVY_SOFT: "EBF1F6",  // 淡藏蓝微衬底
  TERRA: "C0563B",      // 温暖陶土红
  TERRA_SOFT: "FDF3EF", // 极浅暖陶土衬底
  TERRA_LINE: "E8C5BA", // 淡陶土细框
  INK: "1E293B",        // 深炭正文
  MUTED: "475569",      // 次要深灰（高对比 >= 7:1）
  CAPTION: "64748B",    // 说明文字灰
  LINE: "E2E8F0",       // 极细分割线
  BORDER: "CBD5E1",     // 浅灰边框 / 华夫饼陪伴灰
  ANCHOR_365: "DCE4EE", // 封面 365 低不透明度负空间锚点色（~14% 对比）
  TORN_FILL: "FFFDF7",  // 手工撕纸暖米白
  TORN_EDGE: "E2D9C5",  // 手工撕纸边缘色
};

const F = {
  SERIF: "Noto Serif SC",
  SANS: "Noto Sans SC",
  NUM: "Calibri",
  KAITI: "STKaiti",
};

// ============================================================================
// 2. 12-Column Swiss Editorial Master Grid (13.333" x 7.5")
// ============================================================================
const GRID = {
  MARGIN_L: 0.80,
  GUTTER: 0.22,
  COL_W: 0.776,
};

function colX(c) {
  return Number((GRID.MARGIN_L + (c - 1) * (GRID.COL_W + GRID.GUTTER)).toFixed(3));
}

function colSpanW(n) {
  return Number((n * GRID.COL_W + (n - 1) * GRID.GUTTER).toFixed(3));
}

// ============================================================================
// 3. Locked Top Navigation Bar (S2..S6, zero animation)
// ============================================================================
const NAV_ITEMS = [
  "01 破冰起点",
  "02 跃升时刻",
  "03 温度阵图",
  "04 习惯跃迁",
  "05 看见微光",
];

function addLockedTopNav(slide, pres, activeIdx) {
  const startX = colX(1);
  const stepX = 1.96;
  const navY = 0.34;
  const lineY = 0.78;

  slide.addShape(pres.ShapeType.line, {
    x: colX(1),
    y: lineY,
    w: colSpanW(12),
    h: 0,
    line: { color: C.LINE, width: 0.75 },
  });

  NAV_ITEMS.forEach((label, idx) => {
    const isActive = idx === activeIdx;
    const ix = Number((startX + idx * stepX).toFixed(3));
    slide.addText(
      [
        {
          text: label,
          options: {
            fontFace: F.SANS,
            fontSize: 14,
            bold: isActive,
            color: isActive ? C.NAVY : C.CAPTION,
          },
        },
      ],
      {
        x: ix,
        y: navY,
        w: 1.65,
        h: 0.36,
        align: "left",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );
    if (isActive) {
      slide.addShape(pres.ShapeType.line, {
        x: ix,
        y: lineY,
        w: 1.24,
        h: 0,
        line: { color: C.TERRA, width: 2.2 },
      });
    }
  });
}

// ============================================================================
// 4. Odometer Rolling Strip Helper (S2 & S3)
// ============================================================================
const ODO_CONFIG = {
  yWin: 3.05,
  hWin: 1.40,
  yZero: 3.135, // v2 Calibrated baseline: shifted +0.065" down for exact vertical centering in 1.40" window
  lStep: 1.555, // v2 Calibrated line step for 92pt Calibri Bold
  stripX: [3.90, 5.40, 6.90],
  stripW: 1.35,
};

function addOdometerBackdrop(slide, pres) {
  // Bottom layer: crisp white digit window slots
  ODO_CONFIG.stripX.forEach((sx) => {
    slide.addShape(pres.ShapeType.rect, {
      x: sx,
      y: ODO_CONFIG.yWin,
      w: ODO_CONFIG.stripW,
      h: ODO_CONFIG.hWin,
      fill: { color: C.WHITE },
      line: { color: C.BORDER, width: 1.0 },
    });
  });
}

function addOdometerStrips(slide, digits) {
  const stripText = "0\n1\n2\n3\n4\n5\n6\n7\n8\n9";
  digits.forEach((d, idx) => {
    const yPos = Number((ODO_CONFIG.yZero - d * ODO_CONFIG.lStep).toFixed(3));
    slide.addText(
      [
        {
          text: stripText,
          options: {
            fontFace: F.NUM,
            fontSize: 92,
            bold: true,
            color: C.NAVY,
          },
        },
      ],
      {
        objectName: `!!Odo_${idx + 1}`,
        x: ODO_CONFIG.stripX[idx],
        y: yPos,
        w: ODO_CONFIG.stripW,
        h: 16.0,
        align: "center",
        valign: "top",
        lineSpacingMultiple: 1.0,
        margin: 0,
        isTextBox: true,
      }
    );
  });
}

function addOdometerMasks(slide, pres) {
  // Seamless solid masks matching background #F6F7F9 with 0 border
  slide.addShape(pres.ShapeType.rect, {
    x: 0,
    y: 0,
    w: 13.333,
    h: ODO_CONFIG.yWin,
    fill: { color: C.BG },
    line: { color: C.BG, width: 0 },
  });
  slide.addShape(pres.ShapeType.rect, {
    x: 0,
    y: ODO_CONFIG.yWin + ODO_CONFIG.hWin,
    w: 13.333,
    h: Number((7.5 - (ODO_CONFIG.yWin + ODO_CONFIG.hWin)).toFixed(3)),
    fill: { color: C.BG },
    line: { color: C.BG, width: 0 },
  });

  // Crisp top/bottom hairline borders right along the window edge (above masks)
  ODO_CONFIG.stripX.forEach((sx) => {
    slide.addShape(pres.ShapeType.line, {
      x: sx,
      y: ODO_CONFIG.yWin,
      w: ODO_CONFIG.stripW,
      h: 0,
      line: { color: C.BORDER, width: 1.0 },
    });
    slide.addShape(pres.ShapeType.line, {
      x: sx,
      y: ODO_CONFIG.yWin + ODO_CONFIG.hWin,
      w: ODO_CONFIG.stripW,
      h: 0,
      line: { color: C.BORDER, width: 1.0 },
    });
  });
}

// ============================================================================
// 5. Main Builder
// ============================================================================
async function main() {
  // Generate custom data visualization & editorial assets via vault
  const gaugePng = vault.buildRadialGauge(path.join(ASSETS_DIR, "radial_gauge_93_3.png"), {
    pct: 93.3,
    subLabel: "喜爱阅读率",
    primaryHex: `#${C.NAVY}`,
    accentHex: `#${C.TERRA}`,
    trackHex: `#${C.LINE}`,
  });

  const wafflePng = vault.buildWaffleGrid(path.join(ASSETS_DIR, "waffle_45_pupils.png"), {
    cols: 9,
    rows: 5,
    activeCount: 42,
    highlightCount: 6,
    activeHex: `#${C.NAVY}`,
    highlightHex: `#${C.TERRA}`,
    inactiveHex: `#${C.BORDER}`,
    cellPx: 54,
    gapPx: 12,
  });

  const dumbbellPng = vault.buildDumbbellChart(path.join(ASSETS_DIR, "dumbbell_4dims.png"), {
    items: [
      { label: "日均整书阅读", before: 12, after: 38, unit: "分" },
      { label: "晨读主动分享", before: 18, after: 82, unit: "%" },
      { label: "课间追跑冲突", before: 9, after: 1, unit: "次" },
      { label: "亲子共读频次", before: 22, after: 76, unit: "%" },
    ],
    maxVal: 92,
    beforeHex: "#94A3B8",
    afterHex: `#${C.NAVY}`,
    accentHex: `#${C.TERRA}`,
    wPx: 1280,
    hPx: 540,
  });

  const tornPng = vault.buildTornPaperCard(path.join(ASSETS_DIR, "torn_diary_card.png"), {
    wPx: 880,
    hPx: 380,
    fillHex: `#${C.TORN_FILL}`,
    borderHex: `#${C.TORN_EDGE}`,
    roughness: 11,
    seed: 23,
  });

  // Two-tone Phosphor duotone icons synchronized to #1E3A5F + #C0563B
  const icons = {
    bookOpen: vault.renderPhosphor("book-open-text", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    sparkle: vault.renderPhosphor("sparkle", `#${C.TERRA}`, `#${C.NAVY}`, 256),
    warningCircle: vault.renderPhosphor("hourglass-low", `#${C.TERRA}`, `#${C.NAVY}`, 256),
    clock: vault.renderPhosphor("clock-countdown", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    megaphone: vault.renderPhosphor("megaphone", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    heartHandshake: vault.renderPhosphor("hand-heart", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    usersThree: vault.renderPhosphor("users-three", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    compass: vault.renderPhosphor("compass", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    notePencil: vault.renderPhosphor("note-pencil", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    sealStar: vault.renderPhosphor("seal-check", `#${C.TERRA}`, `#${C.TERRA}`, 256),
  };

  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
  pres.title = "看见微光：一间小学教室的365天成长图谱";
  pres.author = "五年制小学教育专业 · 班主任育人故事与学年实证汇报";

  // ==========================================================================
  // SLIDE 1: 4+8 Swiss Golden Grid × Cropped Negative-Space Cover (0 clicks)
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };

    // Bottom-right giant cropped negative-space anchor "365"
    s.addText(
      [
        {
          text: "365",
          options: {
            fontFace: F.NUM,
            fontSize: 240,
            bold: true,
            color: C.ANCHOR_365,
          },
        },
      ],
      {
        x: 7.20,
        y: 3.10,
        w: 6.30,
        h: 4.40,
        align: "right",
        valign: "bottom",
        margin: 0,
        isTextBox: true,
      }
    );

    // Subtle Swiss vertical rule on column 1 left margin
    s.addShape(pres.ShapeType.rect, {
      x: colX(1),
      y: 1.18,
      w: 0.08,
      h: 0.28,
      fill: { color: C.TERRA },
      line: { color: C.TERRA, width: 0 },
    });

    s.addText(
      [
        {
          text: "五年制小学教育专业 · 班主任育人故事与学年实证汇报",
          options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.TERRA },
        },
      ],
      {
        x: Number((colX(1) + 0.20).toFixed(3)),
        y: 1.12,
        w: colSpanW(7),
        h: 0.40,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Left 1-7 cols: Main Title & Subtitle
    s.addText(
      [
        {
          text: "看见微光：\n一间小学教室的\n成长图谱",
          options: { fontFace: F.SERIF, fontSize: 44, bold: true, color: C.NAVY },
        },
      ],
      {
        x: colX(1),
        y: 1.88,
        w: colSpanW(7),
        h: 2.85,
        lineSpacingMultiple: 1.24,
        valign: "top",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        {
          text: "三（2）班 45 名学生一学年阅读与习惯跟踪实录",
          options: { fontFace: F.SANS, fontSize: 18, color: C.MUTED },
        },
      ],
      {
        x: colX(1),
        y: 4.92,
        w: colSpanW(7),
        h: 0.48,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Left-bottom metadata hairline & block
    s.addShape(pres.ShapeType.line, {
      x: colX(1),
      y: 5.76,
      w: colSpanW(6),
      h: 0,
      line: { color: C.BORDER, width: 0.9 },
    });

    s.addText(
      [
        { text: "追踪周期  ", options: { fontFace: F.SANS, fontSize: 14, color: C.CAPTION } },
        { text: "2025.09 — 2026.06", options: { fontFace: F.NUM, fontSize: 15, bold: true, color: C.INK } },
        { text: "     |     ", options: { fontFace: F.SANS, fontSize: 14, color: C.BORDER } },
        { text: "观察样本  ", options: { fontFace: F.SANS, fontSize: 14, color: C.CAPTION } },
        { text: "45 位学生", options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.NAVY } },
      ],
      {
        x: colX(1),
        y: 5.98,
        w: colSpanW(7),
        h: 0.42,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Right 8-12 cols: Swiss Prologue Bento Card
    s.addShape(pres.ShapeType.roundRect, {
      x: colX(8),
      y: 1.18,
      w: colSpanW(5),
      h: 2.38,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: C.LINE, width: 1.0 },
    });
    s.addImage({
      path: icons.bookOpen,
      x: Number((colX(8) + 0.34).toFixed(3)),
      y: 1.48,
      w: 0.44,
      h: 0.44,
    });
    s.addText(
      [
        {
          text: "教育序言",
          options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.NAVY },
        },
      ],
      {
        x: Number((colX(8) + 0.90).toFixed(3)),
        y: 1.48,
        w: 2.60,
        h: 0.44,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );
    s.addText(
      [
        {
          text: "不以分数定义进步，\n只用三百六十五天真实记录，\n看见每一束微光被点亮的轨迹。",
          options: { fontFace: F.SANS, fontSize: 16, color: C.INK },
        },
      ],
      {
        x: Number((colX(8) + 0.34).toFixed(3)),
        y: 2.08,
        w: Number((colSpanW(5) - 0.68).toFixed(3)),
        h: 1.22,
        lineSpacingMultiple: 1.42,
        valign: "top",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "各位老师、同学大家好！今天我要汇报的主题是《看见微光：一间小学教室的成长图谱》。\n" +
      "这是一份基于五年制小学教育专业教育实习与班主任工作实践的学年实证记录，追踪对象是我所带的三（2）班全班 45 名学生。\n" +
      "过去一学年，365 个日夜里，我没有把评价只交给考卷，而是试图通过持续的班级观察和阅读陪伴，记录一间普通教室如何从喧嚣浮躁走向安静生长。"
    );
  }

  // ==========================================================================
  // SLIDE 2: Odometer Start ("0 1 8" books) — Seamless Mask Layering
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };

    // 1. Odometer white window cards
    addOdometerBackdrop(s, pres);
    // 2. Vertical 0..9 rolling strips positioned at [0, 1, 8]
    addOdometerStrips(s, [0, 1, 8]);
    // 3. Same-color #F6F7F9 seamless masks hiding inactive digits
    addOdometerMasks(s, pres);

    // 4. Everything above masks (Nav, Header, Unit, Bottom Summary)
    addLockedTopNav(s, pres, 0);

    s.addText(
      [
        {
          text: "建班第一个月 · 班级图书角初始摸底",
          options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.TERRA },
        },
      ],
      {
        x: colX(1),
        y: 1.16,
        w: colSpanW(12),
        h: 0.38,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        {
          text: "九月开学，全班自主共读整书仅",
          options: { fontFace: F.SERIF, fontSize: 34, bold: true, color: C.NAVY },
        },
      ],
      {
        x: colX(1),
        y: 1.66,
        w: colSpanW(12),
        h: 0.72,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Unit next to 3rd digit window
    s.addText(
      [
        {
          text: "本",
          options: { fontFace: F.SERIF, fontSize: 28, bold: true, color: C.MUTED },
        },
      ],
      {
        x: 8.48,
        y: 3.30,
        w: 0.80,
        h: 0.90,
        align: "left",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Bottom Diagnosis Bento Bar (cols 2..11)
    s.addShape(pres.ShapeType.roundRect, {
      x: colX(2),
      y: 5.08,
      w: colSpanW(10),
      h: 1.50,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: C.LINE, width: 1.0 },
    });
    s.addImage({
      path: icons.warningCircle,
      x: Number((colX(2) + 0.40).toFixed(3)),
      y: 5.55,
      w: 0.56,
      h: 0.56,
    });
    s.addText(
      [
        {
          text: "人均不足半本，后排 6 名男孩几乎从未翻开整本书\n",
          options: { fontFace: F.SANS, fontSize: 18, bold: true, color: C.INK },
        },
        {
          text: "班级图书角在开学初几乎成了教室角落的摆设，课余注意力大都停留在碎片信息上。",
          options: { fontFace: F.SANS, fontSize: 15, color: C.MUTED },
        },
      ],
      {
        x: Number((colX(2) + 1.22).toFixed(3)),
        y: 5.26,
        w: Number((colSpanW(10) - 1.56).toFixed(3)),
        h: 1.14,
        lineSpacingMultiple: 1.48,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "故事的起点并不浪漫。九月刚接手三（2）班时，我做了一次班级图书角借阅摸底。\n" +
      "整整一个月，45 个孩子加起来自主读完的整本书只有 18 本，人均 0.4 本。尤其是坐在后排的 6 个男生，整月借阅记录几乎为零。\n" +
      "孩子不是讨厌阅读，而是没人帮他们跨过面对密密麻麻文字时的那道畏难门槛。"
    );
  }

  // ==========================================================================
  // SLIDE 3: Odometer Morph Target ("4 8 6" books, Morph 950ms)
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };

    addOdometerBackdrop(s, pres);
    // Target digits [4, 8, 6] — NO entrance animations on !!Odo_1..3 so Morph glides smoothly!
    addOdometerStrips(s, [4, 8, 6]);
    addOdometerMasks(s, pres);

    addLockedTopNav(s, pres, 1);

    s.addText(
      [
        {
          text: "学年末数据回望 · 全年持续共读追踪",
          options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.TERRA },
        },
      ],
      {
        x: colX(1),
        y: 1.16,
        w: colSpanW(12),
        h: 0.38,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        {
          text: "三百六十五天后，全班累计共读整书达",
          options: { fontFace: F.SERIF, fontSize: 34, bold: true, color: C.NAVY },
        },
      ],
      {
        x: colX(1),
        y: 1.66,
        w: colSpanW(12),
        h: 0.72,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        {
          text: "本",
          options: { fontFace: F.SERIF, fontSize: 28, bold: true, color: C.NAVY },
        },
      ],
      {
        x: 8.48,
        y: 3.30,
        w: 0.65,
        h: 0.90,
        align: "left",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Jump Growth Pill Badge next to unit
    s.addText(
      [
        {
          text: "跃升 27 倍",
          options: { fontFace: F.SANS, fontSize: 16, bold: true, color: C.WHITE },
        },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "S3_Badge",
        x: 9.22,
        y: 3.47,
        w: 1.56,
        h: 0.56,
        rectRadius: 0.28,
        fill: { color: C.TERRA },
        line: { color: C.TERRA, width: 0 },
        align: "center",
        valign: "middle",
        margin: 0,
      }
    );

    // Bottom Summary Bento Bar
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "S3_SummaryBg",
      x: colX(2),
      y: 5.08,
      w: colSpanW(10),
      h: 1.50,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: C.TERRA_LINE, width: 1.2 },
    });
    s.addImage({
      objectName: "S3_SummaryIcon",
      path: icons.sparkle,
      x: Number((colX(2) + 0.40).toFixed(3)),
      y: 5.55,
      w: 0.56,
      h: 0.56,
    });
    s.addText(
      [
        {
          text: "从人均 0.4 本到 10.8 本，阅读真正走进了日常\n",
          options: { fontFace: F.SANS, fontSize: 18, bold: true, color: C.NAVY },
        },
        {
          text: "每天午后二十分钟的静默共读与周五图书漂流会，让“不想读”慢慢变成了“抢着借”。",
          options: { fontFace: F.SANS, fontSize: 15, color: C.MUTED },
        },
      ],
      {
        objectName: "S3_SummaryText",
        x: Number((colX(2) + 1.22).toFixed(3)),
        y: 5.26,
        w: Number((colSpanW(10) - 1.56).toFixed(3)),
        h: 1.14,
        lineSpacingMultiple: 1.48,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "经过一学年坚持不懈的午读陪伴和每周漂流分享，数字在学年结束时发生了奇妙的滚动跃迁：\n" +
      "从建班首月的 018 本，一路滚升到全班累计共读整书 486 本，整整跃升了 27 倍，人均阅读量从 0.4 本增长到 10.8 本。\n" +
      "更让我欣慰的，不是这串总数本身，而是这背后究竟有多少孩子真正坐了下来。"
    );
  }

  // ==========================================================================
  // SLIDE 4: 9x5 Waffle Grid (45 Pupils) × Radial Gauge (93.3%) Bento Diptych
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addLockedTopNav(s, pres, 2);

    s.addText(
      [
        {
          text: "不是冰冷百分比，而是 45 张课桌的温度回响",
          options: { fontFace: F.SERIF, fontSize: 26, bold: true, color: C.NAVY },
        },
      ],
      {
        x: colX(1),
        y: 0.98,
        w: colSpanW(12),
        h: 0.56,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Left Bento Card (Cols 1-7): Waffle Grid
    const leftX = colX(1);
    const leftW = colSpanW(7);
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "S4_LeftBg",
      x: leftX,
      y: 1.72,
      w: leftW,
      h: 5.18,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: C.LINE, width: 1.0 },
    });

    s.addText(
      [
        {
          text: "三（2）班一格一孩子：45 人阅读点亮阵图",
          options: { fontFace: F.SANS, fontSize: 18, bold: true, color: C.NAVY },
        },
      ],
      {
        objectName: "S4_LeftTitle",
        x: Number((leftX + 0.36).toFixed(3)),
        y: 1.94,
        w: Number((leftW - 0.72).toFixed(3)),
        h: 0.44,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Waffle Image (614 x 350 -> aspect 1.754 -> w: 4.92", h: 2.805")
    s.addImage({
      objectName: "S4_WaffleImg",
      path: wafflePng,
      x: Number((leftX + (leftW - 4.92) / 2).toFixed(3)),
      y: 2.48,
      w: 4.92,
      h: 2.805,
    });

    // 3 Legend Rows below Waffle
    const legends = [
      { id: 1, y: 5.44, color: C.TERRA, text: "6 位曾最抗拒看书的后排男孩全部点亮" },
      { id: 2, y: 5.86, color: C.NAVY, text: "36 位同学建立起稳定的每日自主阅读习惯" },
      { id: 3, y: 6.28, color: C.BORDER, text: "3 位基础薄弱生正由同桌结对持续陪伴中" },
    ];
    legends.forEach((lg) => {
      s.addShape(pres.ShapeType.roundRect, {
        objectName: `S4_Legend${lg.id}_Dot`,
        x: Number((leftX + 0.56).toFixed(3)),
        y: Number((lg.y + 0.07).toFixed(3)),
        w: 0.22,
        h: 0.22,
        rectRadius: 0.05,
        fill: { color: lg.color },
        line: { color: lg.color, width: 0 },
      });
      s.addText(
        [
          {
            text: lg.text,
            options: {
              fontFace: F.SANS,
              fontSize: 15,
              bold: lg.id === 1,
              color: lg.id === 1 ? C.TERRA : C.INK,
            },
          },
        ],
        {
          objectName: `S4_Legend${lg.id}_Txt`,
          x: Number((leftX + 0.92).toFixed(3)),
          y: lg.y,
          w: Number((leftW - 1.25).toFixed(3)),
          h: 0.36,
          valign: "middle",
          margin: 0,
          isTextBox: true,
        }
      );
    });

    // Right Bento Card (Cols 8-12): Radial Gauge 93.3%
    const rightX = colX(8);
    const rightW = colSpanW(5);
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "S4_RightBg",
      x: rightX,
      y: 1.72,
      w: rightW,
      h: 5.18,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: C.LINE, width: 1.0 },
    });

    s.addText(
      [
        {
          text: "自主阅读喜爱率终测",
          options: { fontFace: F.SANS, fontSize: 18, bold: true, color: C.NAVY },
        },
      ],
      {
        objectName: "S4_RightTitle",
        x: Number((rightX + 0.36).toFixed(3)),
        y: 1.94,
        w: Number((rightW - 0.72).toFixed(3)),
        h: 0.44,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Gauge 1:1 square (slightly larger for crisp center label)
    s.addImage({
      objectName: "S4_GaugeImg",
      path: gaugePng,
      x: Number((rightX + (rightW - 3.16) / 2).toFixed(3)),
      y: 2.46,
      w: 3.16,
      h: 3.16,
    });

    s.addText(
      [
        {
          text: "42 / 45 人在期末匿名问卷中，将“午读时光”选为一天里最期待的二十分钟。",
          options: { fontFace: F.SANS, fontSize: 15, color: C.MUTED },
        },
      ],
      {
        objectName: "S4_RightDesc",
        x: Number((rightX + 0.42).toFixed(3)),
        y: 5.72,
        w: Number((rightW - 0.84).toFixed(3)),
        h: 0.96,
        lineSpacingMultiple: 1.42,
        align: "center",
        valign: "top",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "做班主任汇报，我不想只扔给评委一个冷冰冰的百分比。左边的 9×5 华夫饼阵图里，每一颗圆角方格都实实在在对应教室里的一张课桌、一个活生生的孩子。\n" +
      "最让我动容的，是左上角这 6 颗陶土红方格——他们曾是班里最抗拒拿书的后排小调皮，如今全部实现了整书通关；蓝色方格是稳定养成每日阅读习惯的 36 名同学；右侧还剩 3 颗浅灰格，我们绝不放弃，已由同桌一对一结对陪读。\n" +
      "综合来看，45 个孩子里有 42 人发自内心爱上了午读，自主阅读喜爱率达到 93.3%。"
    );
  }

  // ==========================================================================
  // SLIDE 5: Economist Dumbbell Chart × 4-Col Attribution Insights
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addLockedTopNav(s, pres, 3);

    s.addText(
      [
        {
          text: "阅读撬动习惯：四维整学年实证跃迁",
          options: { fontFace: F.SERIF, fontSize: 26, bold: true, color: C.NAVY },
        },
      ],
      {
        x: colX(1),
        y: 0.98,
        w: colSpanW(12),
        h: 0.56,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Left 4 Columns: 3 Attribution Insights (zero orphan wraps)
    const leftInsights = [
      {
        idx: 1,
        y: 1.88,
        icon: icons.clock,
        head: "时间沉淀",
        body: "日均整书阅读延展至 38 分钟，\n学生专注阈值提升逾三倍。",
        hasRule: true,
      },
      {
        idx: 2,
        y: 3.55,
        icon: icons.megaphone,
        head: "表达破茧",
        body: "晨读登台分享率跃升至 82%，\n内向同学也敢于举手表达。",
        hasRule: true,
      },
      {
        idx: 3,
        y: 5.22,
        icon: icons.heartHandshake,
        head: "行为润泽",
        body: "课间冲突月均大幅降至 1 次，\n静气逐步融入班级的日常。",
        hasRule: false,
      },
    ];

    const colLeftX = colX(1);
    const colLeftW = colSpanW(4);

    leftInsights.forEach((it) => {
      s.addImage({
        objectName: `S5_L${it.idx}_Icon`,
        path: it.icon,
        x: colLeftX,
        y: it.y,
        w: 0.44,
        h: 0.44,
      });
      s.addText(
        [
          {
            text: it.head,
            options: { fontFace: F.SANS, fontSize: 18, bold: true, color: C.NAVY },
          },
        ],
        {
          objectName: `S5_L${it.idx}_Head`,
          x: Number((colLeftX + 0.58).toFixed(3)),
          y: it.y,
          w: Number((colLeftW - 0.58).toFixed(3)),
          h: 0.44,
          valign: "middle",
          margin: 0,
          isTextBox: true,
        }
      );
      s.addText(
        [
          {
            text: it.body,
            options: { fontFace: F.SANS, fontSize: 15, color: C.INK },
          },
        ],
        {
          objectName: `S5_L${it.idx}_Body`,
          x: colLeftX,
          y: Number((it.y + 0.54).toFixed(3)),
          w: colLeftW,
          h: 0.78,
          lineSpacingMultiple: 1.42,
          valign: "top",
          margin: 0,
          isTextBox: true,
        }
      );
      if (it.hasRule) {
        s.addShape(pres.ShapeType.line, {
          objectName: `S5_L${it.idx}_Rule`,
          x: colLeftX,
          y: Number((it.y + 1.44).toFixed(3)),
          w: colLeftW,
          h: 0,
          line: { color: C.LINE, width: 0.9 },
        });
      }
    });

    // Right 8 Columns: Pure White Bento Card with Economist Dumbbell Plot
    const chartCardX = colX(5);
    const chartCardW = colSpanW(8);
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "S5_ChartBg",
      x: chartCardX,
      y: 1.76,
      w: chartCardW,
      h: 5.14,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: C.LINE, width: 1.0 },
    });

    s.addText(
      [
        {
          text: "四项习惯前后测对比（N = 45）",
          options: { fontFace: F.SANS, fontSize: 17, bold: true, color: C.NAVY },
        },
      ],
      {
        objectName: "S5_ChartHead",
        x: Number((chartCardX + 0.38).toFixed(3)),
        y: 1.98,
        w: Number((chartCardW - 0.76).toFixed(3)),
        h: 0.42,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Dumbbell chart 1280x540 -> aspect 2.3704 -> w: 7.36", h: 3.105"
    s.addImage({
      objectName: "S5_DumbbellImg",
      path: dumbbellPng,
      x: Number((chartCardX + (chartCardW - 7.36) / 2).toFixed(3)),
      y: 2.62,
      w: 7.36,
      h: 3.105,
    });

    s.addText(
      [
        {
          text: "数据源自 2025.09 至 2026.06 班级观察日志",
          options: { fontFace: F.SANS, fontSize: 14, color: C.CAPTION },
        },
      ],
      {
        objectName: "S5_ChartSource",
        x: Number((chartCardX + 0.38).toFixed(3)),
        y: 6.26,
        w: Number((chartCardW - 0.76).toFixed(3)),
        h: 0.36,
        align: "right",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "阅读的改变从来不止于看书本身，它像水波一样静静润泽了整个班级的行为习惯。\n" +
      "看这张经济学人风格的前后测哑铃图：一年来，孩子的日均静坐阅读时间从 12 分钟拉长到 38 分钟，晨读主动上台分享率从 18% 跃升至 82%，亲子共读频次从 22% 升至 76%；\n" +
      "更微妙的连带变化发生在大课间——以前课间追跑磕碰月均高达 9 次，如今降至 1 次。当教室里有了一张安静的书桌，躁动也就悄悄退潮了。"
    );
  }

  // ==========================================================================
  // SLIDE 6: Hand-Torn Diary Card × Teacher Red-Ink Note × 3 Action Pillars
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addLockedTopNav(s, pres, 4);

    s.addText(
      [
        {
          text: "一页真实日记里的拔节声",
          options: { fontFace: F.SERIF, fontSize: 26, bold: true, color: C.NAVY },
        },
      ],
      {
        x: colX(1),
        y: 0.98,
        w: colSpanW(12),
        h: 0.56,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Left Half (Cols 1-6): Hand-Torn Paper Diary Note (880x380 -> w: 5.95", h: 2.569")
    const tornX = Number((colX(1) - 0.06).toFixed(3));
    const tornY = 1.88;
    const tornW = 5.95;
    const tornH = 2.569;
    s.addImage({
      path: tornPng,
      x: tornX,
      y: tornY,
      w: tornW,
      h: tornH,
    });

    // Student Diary Text inside Torn Paper Card (STKaiti)
    s.addText(
      [
        {
          text: "“以前字像蚂蚁，\n今天读完《夏洛的网》，\n我在书角掉了眼泪。”",
          options: { fontFace: F.KAITI, fontSize: 21, color: C.INK },
        },
      ],
      {
        x: Number((tornX + 0.52).toFixed(3)),
        y: Number((tornY + 0.34).toFixed(3)),
        w: Number((tornW - 1.04).toFixed(3)),
        h: 1.48,
        lineSpacingMultiple: 1.38,
        valign: "top",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        {
          text: "—— 小宇",
          options: { fontFace: F.KAITI, fontSize: 16, color: C.MUTED },
        },
      ],
      {
        x: Number((tornX + 0.52).toFixed(3)),
        y: Number((tornY + 1.84).toFixed(3)),
        w: Number((tornW - 1.14).toFixed(3)),
        h: 0.38,
        align: "right",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Lower-right Teacher Red-Ink Note & Seal Stamp (zoom_in), bottom-aligned at y=6.70"
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "S6_StampBg",
      x: Number((colX(1) + 0.36).toFixed(3)),
      y: 4.82,
      w: Number((colSpanW(6) - 0.36).toFixed(3)),
      h: 1.88,
      rectRadius: 0.06,
      fill: { color: C.TERRA_SOFT },
      line: { color: C.TERRA_LINE, width: 1.2 },
    });

    s.addImage({
      objectName: "S6_StampStar",
      path: icons.sealStar,
      x: Number((colX(1) + 0.68).toFixed(3)),
      y: 5.42,
      w: 0.68,
      h: 0.68,
    });

    s.addText(
      [
        {
          text: "“谢谢你的眼泪，\n老师看见那束光了。”",
          options: { fontFace: F.KAITI, fontSize: 21, bold: true, color: C.TERRA },
        },
      ],
      {
        objectName: "S6_TeacherNote",
        x: Number((colX(1) + 1.56).toFixed(3)),
        y: 5.06,
        w: Number((colSpanW(6) - 1.82).toFixed(3)),
        h: 1.40,
        lineSpacingMultiple: 1.38,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    // Right Half (Cols 7-12): 3 Action Pillars, top/bottom aligned with Left Half (1.88" .. 6.70")
    const rightColX = colX(7);
    const rightColW = colSpanW(6);

    s.addText(
      [
        {
          text: "微光班级建设行动清单",
          options: { fontFace: F.SANS, fontSize: 18, bold: true, color: C.NAVY },
        },
      ],
      {
        x: rightColX,
        y: 1.88,
        w: rightColW,
        h: 0.42,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    const actions = [
      {
        idx: 1,
        y: 2.44,
        icon: icons.usersThree,
        title: "每日静默共读",
        desc: "每日共读二十分钟，以在场替代催促。",
      },
      {
        idx: 2,
        y: 3.94,
        icon: icons.compass,
        title: "兴趣破冰书单",
        desc: "选配探险科普漫画，先点亮阅读兴趣。",
      },
      {
        idx: 3,
        y: 5.44,
        icon: icons.notePencil,
        title: "微光纸条反馈",
        desc: "暖心短批替代红叉，护住点滴进步。",
      },
    ];

    actions.forEach((act) => {
      s.addShape(pres.ShapeType.roundRect, {
        objectName: `S6_Act${act.idx}_Bg`,
        x: rightColX,
        y: act.y,
        w: rightColW,
        h: 1.26,
        rectRadius: 0.06,
        fill: { color: C.WHITE },
        line: { color: C.LINE, width: 1.0 },
      });
      s.addImage({
        objectName: `S6_Act${act.idx}_Icon`,
        path: act.icon,
        x: Number((rightColX + 0.34).toFixed(3)),
        y: Number((act.y + 0.37).toFixed(3)),
        w: 0.52,
        h: 0.52,
      });
      s.addText(
        [
          {
            text: `${act.title}\n`,
            options: { fontFace: F.SANS, fontSize: 17, bold: true, color: C.NAVY },
          },
          {
            text: act.desc,
            options: { fontFace: F.SANS, fontSize: 15, color: C.MUTED },
          },
        ],
        {
          objectName: `S6_Act${act.idx}_Text`,
          x: Number((rightColX + 1.06).toFixed(3)),
          y: Number((act.y + 0.12).toFixed(3)),
          w: Number((rightColW - 1.36).toFixed(3)),
          h: 1.02,
          lineSpacingMultiple: 1.40,
          valign: "middle",
          margin: 0,
          isTextBox: true,
        }
      );
    });

    s.addNotes(
      "最后，我想用一页最让我珍视的真实日记收尾。这是开学初那 6 个后排小男孩之一的小宇，在学期末写进读书笔记里的一句话：\n" +
      "“以前字像蚂蚁，今天读完《夏洛的网》，我在书角掉了眼泪。”\n" +
      "我在他的本子右下角用红笔回了一句：“谢谢你的眼泪，老师看见那束光了。” 并盖上了一颗微光星章。\n" +
      "回头看这 365 天，我提炼出三条可带入未来小学教室的行动做法：每天二十分钟师生静默共读、针对慢热孩子的破冰书单、以及用微光暖批取代冷冰冰的红叉。愿我们都能做那个俯下身去、看见孩子微光的人。谢谢大家！"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT_OK -> " + OUT_PPTX);

  if (fs.existsSync(MOTION_KIT_PY) && fs.existsSync(MOTION_SPEC)) {
    execFileSync("python", [MOTION_KIT_PY, OUT_PPTX, "--spec-file", MOTION_SPEC], { stdio: "inherit" });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
