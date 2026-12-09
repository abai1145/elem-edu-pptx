/**
 * Archetype C — High-Density Academic Research & Graduation Defense Benchmark (v2 Polished)
 * Topic: 五年制小学教育专业毕业论文答辩 / 深度教研汇报
 *        《小学语文跨学科学习任务群的设计困境与课堂破局》
 *
 * Implements all 4 Steady-State Dense Layout Weapons (115~175 chars/slide on S2-S6),
 * strict >=14pt typography, zero decorative English tags, zero AI meta-phrases,
 * zero orphan character wraps, synchronized unDraw vector scene + two-tone Phosphor duotone icons,
 * and smooth native OOXML transitions & damped cascades.
 */
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const sharp = require(path.join(LAB_ROOT, "node_modules", "sharp"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const OUT_PPTX = path.join(OUT_DIR, "Archetype_C_Dense_Academic_Defense.pptx");
const MOTION_SPEC = path.join(OUT_DIR, "motion.json");
const MOTION_KIT_PY = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");

// Academic Editorial Palette (Navy Ink + Warm Terracotta <=5% + 4% Micro-Contrast Surfaces)
const C = {
  WHITE: "FFFFFF",
  MIST_A: "F1F5F9",     // 4% luminance micro-contrast surface
  MIST_B: "EDF2F7",     // Bento micro-contrast surface
  MIST_HERO: "E6EEF6",  // Anchor Bento & table conclusion column surface
  WARM_MIST: "FAF5F0",  // Subtle warm surface for child interview quote
  NAVY: "1E3A5F",       // Academic primary authority color
  NAVY_MID: "4A6B91",   // Secondary bar color
  NAVY_SOFT: "859EBA",  // Tertiary bar color
  TERRA: "C0563B",      // Warm ochre/terracotta accent (<= 5% area, non-garish)
  TERRA_PALE: "F6EAE6", // Soft warm tint pillow
  INK: "0F172A",        // Primary dark ink
  BODY: "334155",       // Crisp body charcoal
  MUTED: "64748B",      // Inactive nav & provenance caption
  LINE: "E2E8F0",       // 0.75pt hairline divider
  LINE_MID: "CBD5E1",   // Axis & dotted table rule
};

// Local Verified Typography Hierarchy
const F = {
  SERIF: "Noto Serif SC",
  SANS: "Noto Sans SC",
  NUM: "Georgia",
  KAITI: "STKaiti",
};

const NAV_ITEMS = [
  "01 问题审视",
  "02 归因剖析",
  "03 破局框架",
  "04 课例实证",
  "05 成效反思",
];

/**
 * Pixel-locked Top Spatial Navigation Bar (S2..S6)
 * - Strictly >= 14pt, zero entrance animation, identical (x, y) across all content slides.
 * - Total non-whitespace chars = 30.
 */
function addLockedTopNav(slide, pres, activeIdx) {
  const startX = 0.80;
  const stepX = 1.92;
  const navY = 0.34;
  const lineY = 0.78;

  slide.addShape(pres.ShapeType.line, {
    x: 0.80, y: lineY, w: 11.73, h: 0,
    line: { color: C.LINE, width: 0.75 },
  });

  NAV_ITEMS.forEach((label, idx) => {
    const isActive = idx === activeIdx;
    const ix = startX + idx * stepX;
    slide.addText(
      [{ text: label, options: { fontFace: F.SANS, fontSize: 14, bold: isActive, color: isActive ? C.NAVY : C.MUTED } }],
      {
        x: ix, y: navY, w: 1.60, h: 0.36,
        align: "left", valign: "middle", margin: 0, isTextBox: true,
      }
    );
    if (isActive) {
      slide.addShape(pres.ShapeType.line, {
        x: ix, y: lineY, w: 1.26, h: 0,
        line: { color: C.TERRA, width: 2.2 },
      });
    }
  });
}

async function main() {
  // 1. Prepare zero-white-bg vector assets synchronized to #1E3A5F + #C0563B
  const coverMeshBg = vault.texturePath("editorial_sunlight_mesh");
  const undrawEduPath = await vault.fetchUndrawScene("education", `#${C.NAVY}`, 900, 0);
  const eduMeta = await sharp(undrawEduPath).metadata();
  const eduAspect = eduMeta.height / eduMeta.width;

  const icons = {
    puzzle: vault.renderPhosphor("puzzle-piece", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    target: vault.renderPhosphor("crosshair", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    rubric: vault.renderPhosphor("clipboard-text", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    compass: vault.renderPhosphor("compass", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    student: vault.renderPhosphor("student", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    stairs: vault.renderPhosphor("stairs", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    check: vault.renderPhosphor("seal-check", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    book: vault.renderPhosphor("book-open-text", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    palette: vault.renderPhosphor("palette", `#${C.NAVY}`, `#${C.TERRA}`, 256),
    featherWhite: vault.renderPhosphor("feather", "#FFFFFF", "#FDBA74", 256),
    quotes: vault.renderPhosphor("quotes", `#${C.TERRA}`, `#${C.NAVY}`, 256),
  };

  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
  pres.title = "小学语文跨学科学习任务群的设计困境与课堂破局";
  pres.author = "五年制小学教育专业毕业答辩";

  // ===========================================================================
  // SLIDE 1: Academic Defense Cover (54 chars, >=15pt, 0 click animations)
  // ===========================================================================
  {
    const s = pres.addSlide();
    s.background = { path: coverMeshBg };

    // Offset subtle 4% mist backing block behind 68% of the unDraw illustration
    s.addShape(pres.ShapeType.roundRect, {
      x: 8.15, y: 2.15, w: 4.38, h: 3.35,
      rectRadius: 0.08,
      fill: { color: C.MIST_B, transparency: 15 },
      line: { color: C.MIST_B, width: 0 },
    });

    const illuW = 4.95;
    const illuH = Number((illuW * eduAspect).toFixed(3));
    s.addImage({
      path: undrawEduPath,
      x: 7.48, y: 1.72, w: illuW, h: illuH,
    });

    // Left Academic Typography Block
    s.addShape(pres.ShapeType.rect, {
      x: 0.88, y: 1.72, w: 0.07, h: 0.26,
      fill: { color: C.TERRA }, line: { color: C.TERRA, width: 0 },
    });
    s.addText(
      [{ text: "五年制小学教育专业 · 教学研究答辩", options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.TERRA } }],
      { x: 1.08, y: 1.66, w: 6.10, h: 0.38, margin: 0, valign: "middle", isTextBox: true }
    );

    s.addText(
      [{
        text: "小学语文跨学科学习任务群的\n设计困境与课堂破局",
        options: { fontFace: F.SERIF, fontSize: 34, bold: true, color: C.NAVY },
      }],
      {
        x: 0.88, y: 2.32, w: 6.45, h: 1.85,
        lineSpacingMultiple: 1.32, margin: 0, valign: "top", isTextBox: true,
      }
    );

    s.addShape(pres.ShapeType.line, {
      x: 0.88, y: 4.65, w: 4.60, h: 0,
      line: { color: C.LINE_MID, width: 0.85 },
    });

    s.addText(
      [
        { text: "统编教材行动研究", options: { fontFace: F.SANS, fontSize: 16, bold: true, color: C.BODY } },
        { text: "   |   ", options: { fontFace: F.SANS, fontSize: 15, color: C.LINE_MID } },
        { text: "答辩人：林知夏", options: { fontFace: F.SANS, fontSize: 16, color: C.BODY } },
      ],
      { x: 0.88, y: 4.92, w: 6.20, h: 0.44, margin: 0, valign: "middle", isTextBox: true }
    );

    s.addNotes(
      "【封面开场白】各位答辩导师好！我是五年制小学教育专业答辩人林知夏。本次毕业论文与教学研究汇报的题目是《小学语文跨学科学习任务群的设计困境与课堂破局》。研究立足教育实习一线观察，围绕新课标跨学科学习任务群在常态课中的落地症结展开归因，并以统编四年级现代诗配画课例开展行动研究验证。"
    );
  }

  // ===========================================================================
  // SLIDE 2: Weapon 2 — 35:65 Asymmetric Left-Anchor / Right-Stream Hanging Split
  // Transition: "pull_left" | 1-click 130ms staggered float_up (165 chars, 0 orphan wraps!)
  // ===========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 0);

    // Left 34% Column: Balanced 10+10 char 2-line Action Title (zero 3rd-line orphan!)
    s.addText(
      [{
        text: "跨学科设计陷浅表拼盘\n语文核心素养易致失焦",
        options: { fontFace: F.SERIF, fontSize: 25, bold: true, color: C.NAVY },
      }],
      {
        x: 0.80, y: 1.32, w: 4.18, h: 1.18,
        lineSpacingMultiple: 1.35, margin: 0, valign: "top", isTextBox: true,
      }
    );

    s.addShape(pres.ShapeType.line, {
      x: 0.80, y: 2.68, w: 0.72, h: 0,
      line: { color: C.TERRA, width: 2.0 },
    });

    s.addText(
      [{
        text: "剖析实习校 18 节常态课发现：\n活动叠加未能转化为深度语用。",
        options: { fontFace: F.SANS, fontSize: 15, color: C.MUTED },
      }],
      {
        x: 0.80, y: 2.94, w: 4.12, h: 0.96,
        lineSpacingMultiple: 1.45, margin: 0, valign: "top", isTextBox: true,
      }
    );
    // (Bottom-left y=4.05..7.10 intentionally preserved as pure contiguous macro whitespace!)

    // Crisp vertical gutter hairline
    s.addShape(pres.ShapeType.line, {
      x: 5.08, y: 1.30, w: 0, h: 5.45,
      line: { color: C.LINE, width: 0.75 },
    });

    // Right 60% Column: 3 Hanging Argument Rows (Phosphor duotone + 19pt anchor + 15.5pt 2-line diagnosis)
    const rows = [
      {
        idx: 1,
        icon: icons.puzzle,
        term: "拼盘叠加",
        desc: "音美活动挤占大半品读课时，\n学科仅作物理拼接而无融合。",
      },
      {
        idx: 2,
        icon: icons.target,
        term: "素养失焦",
        desc: "脱离语言品味与读写转化，\n语文课退化为手工展示课。",
      },
      {
        idx: 3,
        icon: icons.rubric,
        term: "量规缺位",
        desc: "仅凭成品美观度做主观打分，\n缺乏指向语用表现的量规。",
      },
    ];

    rows.forEach((r, i) => {
      const ry = 1.46 + i * 1.88;
      s.addShape(pres.ShapeType.ellipse, {
        x: 5.54, y: ry + 0.14, w: 0.44, h: 0.44,
        fill: { color: C.MIST_A }, line: { color: C.MIST_A, width: 0 },
        objectName: `S2_Dot${r.idx}`,
      });
      s.addImage({
        path: r.icon,
        x: 5.42, y: ry + 0.04, w: 0.48, h: 0.48,
        objectName: `S2_Icon${r.idx}`,
      });
      s.addText(
        [{ text: r.term, options: { fontFace: F.SANS, fontSize: 19, bold: true, color: C.NAVY } }],
        {
          x: 6.08, y: ry + 0.06, w: 1.45, h: 0.46,
          margin: 0, valign: "middle", isTextBox: true,
          objectName: `S2_Term${r.idx}`,
        }
      );
      s.addText(
        [{ text: r.desc, options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY } }],
        {
          x: 7.66, y: ry + 0.02, w: 4.86, h: 0.98,
          lineSpacingMultiple: 1.42, margin: 0, valign: "top", isTextBox: true,
          objectName: `S2_Desc${r.idx}`,
        }
      );
      if (i < 2) {
        s.addShape(pres.ShapeType.line, {
          x: 5.42, y: ry + 1.42, w: 7.10, h: 0,
          line: { color: C.LINE, width: 0.75 },
          objectName: `S2_Rule${r.idx}`,
        });
      }
    });

    s.addNotes(
      "【问题审视讲稿】第一部分审视课堂现实困境。在对实习基地校 18 节小学语文跨学科常态课的课堂观察中，我们发现普遍存在三大突出症结：一是拼盘化浅表叠加，画画唱歌挤占了宝贵的文本品读时间；二是语文核心素养失焦，脱离了语言文字揣摩，把语文课上成了美术手工课；三是过程性量规缺位，教师往往只看作品画得好不好看，缺乏指向语言运用的评价标准。"
    );
  }

  // ===========================================================================
  // SLIDE 3: Breakout Top Bar (+20% Piercing Container) + Left 2x2 Naked Attribution
  // Transition: "fade" | 4 bars wipe_btt (100ms stagger) -> after callout (166 chars)
  // ===========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 1);

    // Full-width crisp Action Title
    s.addText(
      [{ text: "七成教师困于学科边界模糊与量规缺失", options: { fontFace: F.SERIF, fontSize: 26, bold: true, color: C.NAVY } }],
      { x: 0.80, y: 1.02, w: 11.73, h: 0.54, margin: 0, valign: "middle", isTextBox: true }
    );

    // Left Hero Callout Pill (compact w=4.35" so the 1pt callout line stretches cleanly across to Bar 1!)
    s.addText(
      [
        { text: "首位症结：", options: { fontFace: F.SANS, fontSize: 15.5, bold: true, color: C.TERRA } },
        { text: "语用与跨科比重失衡", options: { fontFace: F.SANS, fontSize: 15.5, bold: true, color: C.NAVY } },
      ],
      {
        x: 0.80, y: 1.98, w: 4.35, h: 0.58,
        shape: pres.ShapeType.roundRect, rectRadius: 0.06,
        fill: { color: C.TERRA_PALE }, line: { color: C.TERRA_PALE, width: 0 },
        margin: [6, 14, 6, 16], valign: "middle",
        objectName: "S3_CalloutBox",
      }
    );

    // Left 2x2 Naked Attribution Grid (zero boxes, single-line 10-char crisp phrases)
    const causes = [
      { x: 0.80, y: 2.98, title: "课标误读", desc: "误将多科拼盘当作融合" },
      { x: 3.66, y: 2.98, title: "支架断层", desc: "缺乏读写转化中介工具" },
      { x: 0.80, y: 4.66, title: "协同壁垒", desc: "单科备课缺少美育联动" },
      { x: 3.66, y: 4.66, title: "评价滞后", desc: "沿用单一纸笔结果测验" },
    ];

    causes.forEach((c) => {
      s.addShape(pres.ShapeType.line, {
        x: c.x, y: c.y, w: 0.42, h: 0,
        line: { color: C.NAVY, width: 1.6 },
      });
      s.addText(
        [{ text: c.title, options: { fontFace: F.SANS, fontSize: 18.5, bold: true, color: C.NAVY } }],
        { x: c.x, y: c.y + 0.14, w: 2.60, h: 0.40, margin: 0, valign: "middle", isTextBox: true }
      );
      s.addText(
        [{ text: c.desc, options: { fontFace: F.SANS, fontSize: 15, color: C.BODY } }],
        { x: c.x, y: c.y + 0.60, w: 2.75, h: 0.44, margin: 0, valign: "top", isTextBox: true }
      );
    });

    // Right Shallow Mist Container (top edge at y = 2.58", baseline at y = 5.66", inner height = 3.08")
    const boxX = 6.82, boxY = 2.58, boxW = 5.71, boxH = 3.82;
    const baseY = 5.66;
    s.addShape(pres.ShapeType.roundRect, {
      x: boxX, y: boxY, w: boxW, h: boxH,
      rectRadius: 0.06,
      fill: { color: C.MIST_A }, line: { color: C.MIST_A, width: 0 },
    });

    [3.35, 4.12, 4.89].forEach((gy) => {
      s.addShape(pres.ShapeType.line, {
        x: boxX + 0.30, y: gy, w: boxW - 0.60, h: 0,
        line: { color: C.LINE, width: 0.6 },
      });
    });

    s.addShape(pres.ShapeType.line, {
      x: boxX + 0.26, y: baseY, w: boxW - 0.52, h: 0,
      line: { color: C.LINE_MID, width: 1.0 },
    });

    // 4 Survey Bars: Bar 1 h=3.70" -> top y=1.96", piercing boxY=2.58" by 0.62" (+20.1% breakout!)
    const bars = [
      { idx: 1, val: "76.2%", lbl: "边界失衡", h: 3.70, col: C.TERRA,     hero: true },
      { idx: 2, val: "64.8%", lbl: "量规缺失", h: 2.58, col: C.NAVY,      hero: false },
      { idx: 3, val: "51.4%", lbl: "支架断层", h: 2.04, col: C.NAVY_MID,  hero: false },
      { idx: 4, val: "38.6%", lbl: "协同不足", h: 1.54, col: C.NAVY_SOFT, hero: false },
    ];

    bars.forEach((b, i) => {
      const bx = boxX + 0.48 + i * 1.32;
      const bw = 0.72;
      const by = Number((baseY - b.h).toFixed(3));

      s.addShape(pres.ShapeType.rect, {
        x: bx, y: by, w: bw, h: b.h,
        fill: { color: b.col }, line: { color: b.col, width: 0 },
        objectName: `S3_Bar${b.idx}`,
      });

      s.addText(
        [{ text: b.val, options: { fontFace: F.NUM, fontSize: b.hero ? 17 : 15, bold: true, color: b.hero ? C.TERRA : C.NAVY } }],
        {
          x: bx - 0.22, y: by - 0.40, w: bw + 0.44, h: 0.34,
          align: "center", valign: "middle", margin: 0, isTextBox: true,
          objectName: `S3_Val${b.idx}`,
        }
      );

      s.addText(
        [{ text: b.lbl, options: { fontFace: F.SANS, fontSize: 14, bold: b.hero, color: b.hero ? C.INK : C.BODY } }],
        {
          x: bx - 0.26, y: baseY + 0.12, w: bw + 0.52, h: 0.42,
          align: "center", valign: "middle", margin: 0, isTextBox: true,
        }
      );
    });

    // Sleek 1pt Horizontal Callout Line spanning x=5.32..7.30 at y=2.27 (zero collision with 76.2% above!)
    s.addShape(pres.ShapeType.line, {
      x: 5.32, y: 2.27, w: 1.98, h: 0,
      line: { color: C.TERRA, width: 1.0 },
      objectName: "S3_CalloutLine",
    });
    s.addShape(pres.ShapeType.ellipse, {
      x: 5.22, y: 2.21, w: 0.12, h: 0.12,
      fill: { color: C.TERRA }, line: { color: C.TERRA, width: 0 },
      objectName: "S3_CalloutDot",
    });

    s.addText(
      [{ text: "实习片区教师问卷（N=105）", options: { fontFace: F.SANS, fontSize: 14, color: C.MUTED } }],
      { x: 6.82, y: 6.56, w: 5.71, h: 0.36, align: "right", valign: "middle", margin: 0, isTextBox: true }
    );

    s.addNotes(
      "【归因剖析讲稿】为什么跨学科任务群在常态课中容易走样？我们对教育实习片区 105 位小学语文教师进行了问卷与深度访谈调研。数据显示，高达 76.2% 的教师首要受困于语文语用主线与跨科活动比重的边界失衡，64.8% 缺乏配套过程性评价量规。深层归因在于课标理解偏差、读写转化支架断层、单科备课壁垒以及传统纸笔评价滞后。"
    );
  }

  // ===========================================================================
  // SLIDE 4: Weapon 3 — 4% Micro-Contrast Bento Asymmetric Matrix (#FFFFFF vs #EDF2F7)
  // Transition: "blinds_vert" | cascade fly_bottom (70% damping) (169 chars, 0 orphan wraps!)
  // ===========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 2);

    s.addText(
      [{ text: "以语文要素为圆心构建四维破局框架", options: { fontFace: F.SERIF, fontSize: 26, bold: true, color: C.NAVY } }],
      { x: 0.80, y: 1.02, w: 11.73, h: 0.54, margin: 0, valign: "middle", isTextBox: true }
    );

    // Left Tall Primary Bento Cell (Bento 1: w=4.05", 9-char balanced lines w/ soft breaks)
    s.addText(
      [
        { text: "01 锚定语用主线", options: { fontFace: F.SANS, fontSize: 20, bold: true, color: C.NAVY, breakLine: true, paraSpaceAfter: 12 } },
        { text: "紧扣单元语文要素，", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY, breakLine: true } },
        { text: "跨科严控三成以内，", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY, breakLine: true } },
        { text: "全程回流语言建构。", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY } },
      ],
      {
        x: 0.80, y: 1.84, w: 4.05, h: 4.96,
        shape: pres.ShapeType.roundRect, rectRadius: 0.06,
        fill: { color: C.MIST_HERO }, line: { color: C.MIST_HERO, width: 0 },
        margin: [74, 22, 24, 26], valign: "top", lineSpacingMultiple: 1.48,
        objectName: "S4_Bento1",
      }
    );
    s.addImage({
      path: icons.compass,
      x: 1.14, y: 2.12, w: 0.54, h: 0.54,
      objectName: "S4_Icon1",
    });
    s.addText(
      [{ text: "语用为本 · 跨科为桥", options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.TERRA } }],
      {
        x: 1.10, y: 5.88, w: 3.45, h: 0.58,
        shape: pres.ShapeType.roundRect, rectRadius: 0.05,
        fill: { color: C.WHITE }, line: { color: C.WHITE, width: 0 },
        align: "center", valign: "middle", margin: 0,
        objectName: "S4_Bento1_Badge",
      }
    );

    // Right Top-Left Bento Cell (Bento 2: w=3.86", asymmetric wider cell, 9-char lines)
    s.addText(
      [
        { text: "02 真实情境驱动", options: { fontFace: F.SANS, fontSize: 18.5, bold: true, color: C.NAVY, breakLine: true, paraSpaceAfter: 10 } },
        { text: "创设诗画策展情境，", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY, breakLine: true } },
        { text: "唤醒品词析句动力。", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY } },
      ],
      {
        x: 5.09, y: 1.84, w: 3.86, h: 2.36,
        shape: pres.ShapeType.roundRect, rectRadius: 0.06,
        fill: { color: C.MIST_B }, line: { color: C.MIST_B, width: 0 },
        margin: [62, 18, 18, 24], valign: "top", lineSpacingMultiple: 1.45,
        objectName: "S4_Bento2",
      }
    );
    s.addImage({
      path: icons.student,
      x: 5.41, y: 2.06, w: 0.46, h: 0.46,
      objectName: "S4_Icon2",
    });

    // Right Top-Right Bento Cell (Bento 3: widened to w=3.36" + 9-char lines -> zero orphan wraps!)
    s.addText(
      [
        { text: "03 阶梯支架赋能", options: { fontFace: F.SANS, fontSize: 18.5, bold: true, color: C.NAVY, breakLine: true, paraSpaceAfter: 10 } },
        { text: "搭建意象提取支架，", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY, breakLine: true } },
        { text: "化解读写视觉断层。", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY } },
      ],
      {
        x: 9.17, y: 1.84, w: 3.36, h: 2.36,
        shape: pres.ShapeType.roundRect, rectRadius: 0.06,
        fill: { color: C.MIST_B }, line: { color: C.MIST_B, width: 0 },
        margin: [62, 16, 18, 22], valign: "top", lineSpacingMultiple: 1.45,
        objectName: "S4_Bento3",
      }
    );
    s.addImage({
      path: icons.stairs,
      x: 9.47, y: 2.06, w: 0.46, h: 0.46,
      objectName: "S4_Icon3",
    });

    // Right Bottom Wide Bento Cell (Bento 4: w=7.44", clean single-line crisp thesis)
    s.addText(
      [
        { text: "04 表现评价嵌入", options: { fontFace: F.SANS, fontSize: 18.5, bold: true, color: C.NAVY, breakLine: true, paraSpaceAfter: 10 } },
        { text: "前置双维量规，同步观测品词与构图契合度。", options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY } },
      ],
      {
        x: 5.09, y: 4.44, w: 7.44, h: 2.36,
        shape: pres.ShapeType.roundRect, rectRadius: 0.06,
        fill: { color: C.MIST_B }, line: { color: C.MIST_B, width: 0 },
        margin: [68, 24, 18, 24], valign: "top", lineSpacingMultiple: 1.45,
        objectName: "S4_Bento4",
      }
    );
    s.addImage({
      path: icons.check,
      x: 5.41, y: 4.70, w: 0.46, h: 0.46,
      objectName: "S4_Icon4",
    });

    s.addNotes(
      "【破局框架讲稿】针对上述四大归因，本研究提出以语文要素为圆心的四维课堂破局框架：第一，锚定语用主线，将跨学科活动占比严格约束在 30% 以内，确保跨科是桥梁、语用是归宿；第二，用校园诗画策展等真实生活情境驱动深度阅读；第三，配发意象提取与构图转化阶梯支架；第四，将双维表现性评价量规前置嵌入课堂全过程。"
    );
  }

  // ===========================================================================
  // SLIDE 5: Weapon 1 — Anchor Belt + Open Borderless 3-Column Lesson Evidence
  // Lesson: 统编四年级《现代诗二首·秋江的晚上》诗配画跨学科实证
  // Transition: "push_up" | Belt wipe_ltr + 3 columns cascade float_up (163 chars)
  // ===========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 3);

    s.addText(
      [{ text: "统编四上《秋江的晚上》诗配画重构实证", options: { fontFace: F.SERIF, fontSize: 26, bold: true, color: C.NAVY } }],
      { x: 0.80, y: 1.02, w: 11.73, h: 0.54, margin: 0, valign: "middle", isTextBox: true }
    );

    // Upper Deep Navy Anchor Belt
    s.addText(
      [
        { text: "总纲链路：  ", options: { fontFace: F.SANS, fontSize: 18, bold: true, color: "FDBA74" } },
        { text: "品析动词诗眼   →   提炼色彩构图   →   创作诗画小品   →   双维量规互评", options: { fontFace: F.SANS, fontSize: 18.5, bold: true, color: C.WHITE } },
      ],
      {
        x: 0.80, y: 1.80, w: 11.73, h: 1.28,
        shape: pres.ShapeType.roundRect, rectRadius: 0.06,
        fill: { color: C.NAVY }, line: { color: C.NAVY, width: 0 },
        margin: [10, 80, 10, 32], valign: "middle",
        objectName: "S5_Belt",
      }
    );
    s.addImage({
      path: icons.featherWhite,
      x: 11.72, y: 2.18, w: 0.52, h: 0.52,
      objectName: "S5_BeltIcon",
    });

    // Lower Open Borderless 3-Column Breakdown (separated Head & Body textboxes for crisp magazine line spacing!)
    const cols = [
      {
        idx: 1,
        icon: icons.book,
        head: "语用根基",
        body: "品析驮与翻动词填意象卡，\n体悟斜阳归鸟动态画面。",
      },
      {
        idx: 2,
        icon: icons.palette,
        head: "美育协同",
        body: "依诗中冷暖词调配秋江色，\n用留白构图外化诗歌意境。",
      },
      {
        idx: 3,
        icon: icons.check,
        head: "评价闭环",
        body: "凭双维星级量规开展互评，\n撰写解说词实现读写回流。",
      },
    ];

    cols.forEach((col, i) => {
      const cx = 0.80 + i * 4.10;

      s.addImage({
        path: col.icon,
        x: cx, y: 3.58, w: 0.52, h: 0.52,
        objectName: `S5_Icon${col.idx}`,
      });

      s.addText(
        [{ text: col.head, options: { fontFace: F.SANS, fontSize: 19.5, bold: true, color: C.NAVY } }],
        {
          x: cx, y: 4.24, w: 3.50, h: 0.44,
          margin: 0, valign: "middle", isTextBox: true,
          objectName: `S5_Head${col.idx}`,
        }
      );

      // 0.75pt warm terracotta short breathing line cleanly positioned between anchor term and body
      s.addShape(pres.ShapeType.line, {
        x: cx, y: 4.82, w: 0.62, h: 0,
        line: { color: C.TERRA, width: 0.85 },
        objectName: `S5_Line${col.idx}`,
      });

      s.addText(
        [{ text: col.body, options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY } }],
        {
          x: cx, y: 5.04, w: 3.52, h: 1.15,
          margin: 0, valign: "top", lineSpacingMultiple: 1.45, isTextBox: true,
          objectName: `S5_Col${col.idx}`,
        }
      );
    });

    s.addNotes(
      "【课例实证讲稿】第四部分展示统编版语文四年级上册《现代诗二首·秋江的晚上》跨学科重构实证。上部主腰带统摄四步核心教学链路；下部三步落地闭环：第一步扎牢语用根基，引导学生聚焦“驮着斜阳”“双翅一翻”等精妙动词填写意象提取卡；第二步美育协同，依据诗句冷暖色调配橙红与江水留白；第三步评价闭环，对照星级量规互评并撰写画作解说词，让美术创作真正反哺语言表达。"
    );
  }

  // ===========================================================================
  // SLIDE 6: Three-Line Academic Table + STKaiti Child Interview Micro-Quote
  // Transition: "fade" | Full-height highlight column + 1-decimal right-aligned (168 chars)
  // ===========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 4);

    s.addText(
      [{ text: "实验班语用迁移与诗意审美显著提升", options: { fontFace: F.SERIF, fontSize: 25, bold: true, color: C.NAVY } }],
      { x: 0.80, y: 1.02, w: 7.10, h: 0.54, margin: 0, valign: "middle", isTextBox: true }
    );

    s.addText(
      [{ text: "教育实习四年级前后测（N=168, p<0.01）", options: { fontFace: F.SANS, fontSize: 14, color: C.MUTED } }],
      { x: 7.55, y: 1.08, w: 4.98, h: 0.42, align: "right", valign: "middle", margin: 0, isTextBox: true }
    );

    // Underlying Full-Height Highlight Column behind Col 3 ("重构后实验班")
    s.addShape(pres.ShapeType.rect, {
      x: 7.03, y: 1.72, w: 2.80, h: 3.04,
      fill: { color: C.MIST_HERO }, line: { color: C.MIST_HERO, width: 0 },
    });

    const bNone = { type: "none" };
    const bTop  = { type: "solid", color: C.NAVY, pt: 1.5 };
    const bHead = { type: "solid", color: C.NAVY, pt: 1.0 };
    const bDot  = { type: "dash",  color: C.LINE_MID, pt: 0.5 };
    const bBot  = { type: "solid", color: C.NAVY, pt: 1.5 };

    const makeRow = (dim, ctrl, exp, diff, isHeader, isLast) => {
      const topBorder = isHeader ? bTop : bNone;
      const botBorder = isHeader ? bHead : (isLast ? bBot : bDot);
      const borders = [topBorder, bNone, botBorder, bNone];
      const baseCell = {
        fill: { color: "FFFFFF", transparency: 100 },
        valign: "middle",
        border: borders,
      };
      return [
        {
          text: dim,
          options: {
            ...baseCell,
            align: "left",
            margin: [8, 12, 8, 12],
            fontFace: F.SANS,
            fontSize: 15.5,
            bold: isHeader,
            color: isHeader ? C.NAVY : C.INK,
          },
        },
        {
          text: ctrl,
          options: {
            ...baseCell,
            align: "right",
            margin: [8, 22, 8, 12],
            fontFace: isHeader ? F.SANS : F.NUM,
            fontSize: isHeader ? 15.5 : 16,
            bold: isHeader,
            color: C.MUTED,
          },
        },
        {
          text: exp,
          options: {
            ...baseCell,
            align: "right",
            margin: [8, 26, 8, 12],
            fontFace: isHeader ? F.SANS : F.NUM,
            fontSize: isHeader ? 15.5 : 16.5,
            bold: true,
            color: C.NAVY,
          },
        },
        {
          text: diff,
          options: {
            ...baseCell,
            align: "right",
            margin: [8, 14, 8, 12],
            fontFace: isHeader ? F.SANS : F.NUM,
            fontSize: isHeader ? 15.5 : 16,
            bold: true,
            color: isHeader ? C.NAVY : C.TERRA,
          },
        },
      ];
    };

    s.addTable(
      [
        makeRow("评估维度", "对照班", "重构后实验班", "净增幅", true, false),
        makeRow("意象品析", "71.4", "88.6", "+17.2", false, false),
        makeRow("读写迁移", "66.8", "85.3", "+18.5", false, false),
        makeRow("探究投入", "74.5", "91.0", "+16.5", false, true),
      ],
      {
        x: 0.80, y: 1.80, w: 11.73,
        colW: [3.73, 2.50, 2.80, 2.70],
        rowH: [0.68, 0.72, 0.72, 0.72],
      }
    );

    // Lower Child Interview Micro-Quote (vertically centered icon + STKaiti quote)
    s.addText(
      [
        {
          text: "“先品透‘驮着斜阳’再画留白，我读懂了秋江安静的美！”",
          options: { fontFace: F.KAITI, fontSize: 17, color: C.INK },
        },
        {
          text: "  —— 课后访谈",
          options: { fontFace: F.SANS, fontSize: 14.5, bold: true, color: C.TERRA },
        },
      ],
      {
        x: 0.80, y: 5.26, w: 11.73, h: 1.24,
        shape: pres.ShapeType.roundRect, rectRadius: 0.06,
        fill: { color: C.WARM_MIST }, line: { color: C.WARM_MIST, width: 0 },
        margin: [56, 24, 12, 12], valign: "middle",
        objectName: "S6_QuoteBox",
      }
    );
    s.addShape(pres.ShapeType.rect, {
      x: 0.80, y: 5.26, w: 0.08, h: 1.24,
      fill: { color: C.TERRA }, line: { color: C.TERRA, width: 0 },
      objectName: "S6_QuoteBar",
    });
    s.addImage({
      path: icons.quotes,
      x: 1.08, y: 5.68, w: 0.40, h: 0.40,
      objectName: "S6_QuoteIcon",
    });

    s.addNotes(
      "【成效反思讲稿】最后一页呈现教育实习四年级 4 个教学班共 168 名学生的前后测对比实证。零竖线学术三线表显示，重构后实验班在诗歌意象品析、跨媒介读写迁移与课堂探究投入三个维度上均较对照班提升 16.5 至 18.5 分，配对样本 t 检验达到 p 小于 0.01 显著水平。正如课后学生访谈所言，先品透语言再留白创作，让跨学科学习真正守住了语文的根与魂。恳请各位导师批评指正！"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT ->", OUT_PPTX);

  // Inject native OOXML transitions & damped staggered animations via 1-line engine
  execFileSync("python", [MOTION_KIT_PY, OUT_PPTX, "--spec-file", MOTION_SPEC], {
    stdio: "inherit",
  });
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
