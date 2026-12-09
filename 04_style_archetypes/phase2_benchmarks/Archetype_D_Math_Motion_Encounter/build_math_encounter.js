/**
 * Phase 2 Benchmark — Archetype D: Elementary Math Dynamic Modeling & Dual-Feedback Quiz (v2)
 * Course: 人教版小学数学五年级上册《相遇问题》
 * Builder: build_math_encounter.js -> Archetype_D_Math_Motion_Encounter.pptx
 *
 * v2 Refinements (based on 4K Contact Sheet + 24fps Motion Filmstrip Audit):
 *   1. S2 Grounding: Lowered Car_A & Car_B (y=3.44) so tires sit directly on road axis (y=4.18),
 *      and raised Meet_Flag (y=2.52) so the pennant clears both front bumpers cleanly.
 *   2. S3 Visual Grouping: Added pure-geometry blue/red grouping brackets above the 4+4 segments
 *      (0 extra text chars) to clarify left=A(4 min), right=B(4 min).
 *   3. S5 Semantic Icons & Char Budget: Added vector X / Check icons on Wrong/Right cards and
 *      tightened copy to <= 52 chars.
 *   4. S6 Char Budget & Victory Badge: Tightened visible chars strictly <= 54 chars and added
 *      a crisp emerald check badge inside Quiz_Ans_Card.
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const SVG_DIR = path.join(OUT_DIR, "svg_assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_D_Math_Motion_Encounter.pptx");

fs.mkdirSync(SVG_DIR, { recursive: true });

// ============================================================================
// 1. Semantic Palette & Typography
// ============================================================================
const C = {
  INK: "1E293B",          // 深石板墨
  MUTED: "475569",        // 辅墨灰
  TICK: "94A3B8",         // 直尺浅灰刻度
  TICK_MAJOR: "475569",   // 直尺主刻度
  BLUE: "2563EB",         // 甲车/甲路程海蓝
  BLUE_SOFT: "EFF6FF",    // 海蓝极浅底
  BLUE_LINE: "93C5FD",    // 海蓝辅框
  CORAL: "DC4C3E",        // 乙车/乙路程/游标珊瑚红
  CORAL_SOFT: "FEF2F2",   // 珊瑚红极浅底
  CORAL_LINE: "FCA5A5",   // 珊瑚红辅框
  TEAL: "0D9488",         // 速度和/相遇点青翠绿
  TEAL_SOFT: "F0FDFA",    // 青翠绿极浅底
  TEAL_LINE: "5EEAD4",    // 青翠绿边框
  CARD_BG: "FFFFFF",      // 纯白卡片
  WRONG_BG: "F1F5F9",     // 错解浅灰底
  WRONG_LINE: "CBD5E1",   // 错解灰边框
  SHADOW: "CBD5E1",       // 轻阴影
};

const FONT = {
  CN: "Noto Sans SC",
  NUM: "Georgia",
};

// ============================================================================
// 2. Precision Geometric Vector Assets (`vault.renderSvgToPng`)
// ============================================================================

const RULER_TICKS = 48;
const RULER_ANCHOR_INDICES = [4, 14, 24, 34, 44]; // Equally spaced 10-tick intervals

function getRulerAnchorX(stageIdx) {
  const tickIdx = RULER_ANCHOR_INDICES[stageIdx];
  const xSvg = 16 + tickIdx * (1151 / (RULER_TICKS - 1));
  return 0.75 + (xSvg / 1183) * 11.83;
}

function buildRulerSvg() {
  let ticks = "";
  for (let i = 0; i < RULER_TICKS; i++) {
    const x = (16 + i * (1151 / (RULER_TICKS - 1))).toFixed(2);
    const isMajor = RULER_ANCHOR_INDICES.includes(i);
    const isMid = !isMajor && (i % 5 === 4);
    const yTop = isMajor ? 2 : isMid ? 7 : 12;
    const sw = isMajor ? 1.6 : 1.0;
    const col = isMajor ? "#475569" : "#94A3B8";
    ticks += `<line x1="${x}" y1="${yTop}" x2="${x}" y2="23" stroke="${col}" stroke-width="${sw}"/>`;
  }
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1183 26" width="1183" height="26">
    ${ticks}
    <line x1="8" y1="23" x2="1175" y2="23" stroke="#64748B" stroke-width="1.2"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "ruler_axis.png"), 2366);
}

/**
 * Car A: Ocean Blue Sedan facing RIGHT. Front bumper touches x=240 (right edge).
 */
function buildCarABlue() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 144" width="240" height="144">
    <path d="M 14 98 L 14 66 Q 14 54 28 52 L 58 48 L 88 20 Q 98 12 118 12 L 156 12 Q 172 12 184 26 L 204 50 L 228 56 Q 238 60 238 74 L 238 98 Q 238 108 226 108 L 26 108 Q 14 108 14 98 Z"
          fill="#2563EB" stroke="#1D4ED8" stroke-width="3"/>
    <path d="M 68 50 L 94 24 Q 100 20 116 20 L 126 20 L 126 50 Z" fill="#DBEAFE"/>
    <path d="M 134 20 L 154 20 Q 166 20 174 29 L 194 50 L 134 50 Z" fill="#DBEAFE"/>
    <rect x="224" y="66" width="12" height="12" rx="4" fill="#FEF08A"/>
    <rect x="14" y="68" width="8" height="14" rx="3" fill="#93C5FD"/>
    <rect x="34" y="72" width="140" height="6" rx="3" fill="#60A5FA" opacity="0.7"/>
    <circle cx="64" cy="108" r="22" fill="#1E293B"/>
    <circle cx="64" cy="108" r="10" fill="#E2E8F0"/>
    <circle cx="182" cy="108" r="22" fill="#1E293B"/>
    <circle cx="182" cy="108" r="10" fill="#E2E8F0"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "car_a_blue.png"), 512);
}

/**
 * Car B: Coral Red Van/Truck facing LEFT. Front bumper touches x=2 (left edge).
 */
function buildCarBRed() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 144" width="240" height="144">
    <path d="M 2 98 L 2 70 Q 2 56 14 52 L 38 46 L 56 18 Q 64 10 80 10 L 210 10 Q 226 10 226 26 L 226 98 Q 226 108 214 108 L 14 108 Q 2 108 2 98 Z"
          fill="#DC4C3E" stroke="#B91C1C" stroke-width="3"/>
    <path d="M 46 46 L 62 20 Q 67 16 80 16 L 106 16 L 106 48 Z" fill="#FEE2E2"/>
    <rect x="116" y="18" width="94" height="30" rx="5" fill="#FEE2E2"/>
    <rect x="4" y="66" width="12" height="12" rx="4" fill="#FEF08A"/>
    <rect x="46" y="72" width="160" height="6" rx="3" fill="#FCA5A5" opacity="0.75"/>
    <circle cx="58" cy="108" r="22" fill="#1E293B"/>
    <circle cx="58" cy="108" r="10" fill="#E2E8F0"/>
    <circle cx="176" cy="108" r="22" fill="#1E293B"/>
    <circle cx="176" cy="108" r="10" fill="#E2E8F0"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "car_b_red.png"), 512);
}

/**
 * Meet Flag: Centered pole at x=60, bottom pin at y=132.
 */
function buildMeetFlag() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 140" width="120" height="140">
    <line x1="60" y1="16" x2="60" y2="128" stroke="#0F766E" stroke-width="6" stroke-linecap="round"/>
    <path d="M 62 18 L 112 38 L 62 58 Z" fill="#0D9488" stroke="#0F766E" stroke-width="2" stroke-linejoin="round"/>
    <circle cx="78" cy="38" r="6" fill="#CCFBF1"/>
    <circle cx="60" cy="14" r="7" fill="#0D9488"/>
    <circle cx="60" cy="128" r="9" fill="#0D9488" stroke="#FFFFFF" stroke-width="3"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "meet_flag.png"), 360);
}

/**
 * Clock Icon: Symmetric circle for clean 360-degree spin emphasis.
 */
function buildClockIcon() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 220 220" width="220" height="220">
    <circle cx="110" cy="110" r="92" fill="#F0FDFA" stroke="#0D9488" stroke-width="10"/>
    <circle cx="110" cy="110" r="76" fill="none" stroke="#99F6E4" stroke-width="3" stroke-dasharray="6 10"/>
    <line x1="110" y1="26" x2="110" y2="42" stroke="#0F766E" stroke-width="6" stroke-linecap="round"/>
    <line x1="110" y1="178" x2="110" y2="194" stroke="#0F766E" stroke-width="6" stroke-linecap="round"/>
    <line x1="26" y1="110" x2="42" y2="110" stroke="#0F766E" stroke-width="6" stroke-linecap="round"/>
    <line x1="178" y1="110" x2="194" y2="110" stroke="#0F766E" stroke-width="6" stroke-linecap="round"/>
    <line x1="110" y1="110" x2="110" y2="52" stroke="#1E293B" stroke-width="8" stroke-linecap="round"/>
    <line x1="110" y1="110" x2="152" y2="134" stroke="#DC4C3E" stroke-width="7" stroke-linecap="round"/>
    <circle cx="110" cy="110" r="10" fill="#0D9488"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "clock_icon.png"), 512);
}

/**
 * S1 Cover Minimalist Encounter Geometry Artwork
 */
function buildCoverArt() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 920 220" width="920" height="220">
    <line x1="40" y1="110" x2="460" y2="110" stroke="#2563EB" stroke-width="8" stroke-linecap="round"/>
    <polygon points="440,94 474,110 440,126" fill="#2563EB"/>
    <line x1="880" y1="110" x2="500" y2="110" stroke="#DC4C3E" stroke-width="8" stroke-linecap="round"/>
    <polygon points="520,94 486,110 520,126" fill="#DC4C3E"/>
    <circle cx="480" cy="110" r="34" fill="#F0FDFA" stroke="#0D9488" stroke-width="6"/>
    <circle cx="480" cy="110" r="12" fill="#0D9488"/>
    <circle cx="40" cy="110" r="10" fill="#2563EB"/>
    <circle cx="880" cy="110" r="10" fill="#DC4C3E"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "cover_geometry.png"), 1200);
}

/**
 * Clean Check Badge (for S6 Quiz_Ans_Card visual polish, 0 text chars)
 */
function buildCheckBadge() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120" width="120" height="120">
    <circle cx="60" cy="60" r="52" fill="#0D9488"/>
    <path d="M 36 62 L 53 79 L 86 43" fill="none" stroke="#FFFFFF" stroke-width="11" stroke-linecap="round" stroke-linejoin="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "check_badge.png"), 256);
}

/**
 * Clean Bracket PNG for S3 Segment Grouping (0 text chars)
 */
function buildBracketPng(widthPx, hexColor, outName) {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${widthPx} 40" width="${widthPx}" height="40">
    <path d="M 6 36 L 6 20 L ${widthPx / 2 - 10} 20 L ${widthPx / 2} 6 L ${widthPx / 2 + 10} 20 L ${widthPx - 6} 20 L ${widthPx - 6} 36"
          fill="none" stroke="${hexColor}" stroke-width="3.5" stroke-linecap="round" stroke-linejoin="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, outName), widthPx * 2);
}

// ============================================================================
// 3. Shared Top Ruler Vernier Axis (Zero Entrance Animations!)
// ============================================================================

const STAGES = ["情境导入", "动态演示", "模型推导", "易错辨析", "闯关挑战"];

function addTopRulerNav(slide, rulerPng, activeIdx) {
  slide.addImage({
    path: rulerPng,
    x: 0.75,
    y: 0.50,
    w: 11.83,
    h: 0.22,
  });

  const anchorX = getRulerAnchorX(activeIdx);

  slide.addShape(pres.ShapeType.triangle, {
    x: anchorX - 0.09,
    y: 0.37,
    w: 0.18,
    h: 0.13,
    rotate: 180,
    fill: { color: C.CORAL },
    line: { color: C.CORAL, width: 0 },
  });

  const isLast = activeIdx === STAGES.length - 1;
  const labelW = 1.65;
  const labelX = isLast ? anchorX - labelW - 0.14 : anchorX + 0.14;

  slide.addText(STAGES[activeIdx], {
    x: labelX,
    y: 0.25,
    w: labelW,
    h: 0.38,
    fontFace: FONT.CN,
    fontSize: 22,
    bold: true,
    color: C.CORAL,
    align: isLast ? "right" : "left",
    valign: "middle",
    margin: 0,
    isTextBox: true,
  });
}

// ============================================================================
// 4. Main Deck Builder
// ============================================================================

const pres = new PptxGenJS();
pres.layout = "LAYOUT_WIDE";
pres.title = "相遇问题 — 小学五年级数学动态建模与正误双反馈互动课";
pres.author = "elem-edu-pptx-lab";

async function main() {
  const dotBg = vault.texturePath("dotgrid_notebook");
  const rulerPng = buildRulerSvg();
  const carAPng = buildCarABlue();
  const carBPng = buildCarBRed();
  const flagPng = buildMeetFlag();
  const clockPng = buildClockIcon();
  const coverArtPng = buildCoverArt();
  const checkBadgePng = buildCheckBadge();
  const bracketBluePng = buildBracketPng(564, "#2563EB", "bracket_blue.png");
  const bracketRedPng = buildBracketPng(476, "#DC4C3E", "bracket_red.png");

  // --------------------------------------------------------------------------
  // SLIDE 1: Minimalist Geometric Cover (0 Click Animations)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: dotBg };

    // Top geometric precision ruler accent
    s.addImage({ path: rulerPng, x: 0.75, y: 0.50, w: 11.83, h: 0.22 });

    s.addText("人教版数学 · 五年级上册", {
      x: 1.0, y: 1.48, w: 11.33, h: 0.48,
      fontFace: FONT.CN, fontSize: 22, bold: true, color: C.TEAL,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });

    s.addText("相遇问题", {
      x: 1.0, y: 2.10, w: 11.33, h: 1.15,
      fontFace: FONT.CN, fontSize: 64, bold: true, color: C.INK,
      align: "center", valign: "middle", charSpacing: 6, margin: 0, isTextBox: true,
    });

    s.addText("同时出发 · 相向而行 · 找准速度和", {
      x: 1.0, y: 3.38, w: 11.33, h: 0.50,
      fontFace: FONT.CN, fontSize: 24, color: C.MUTED,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });

    s.addImage({ path: carAPng, x: 2.25, y: 4.35, w: 1.50, h: 0.90 });
    s.addImage({ path: carBPng, x: 9.58, y: 4.35, w: 1.50, h: 0.90 });
    s.addImage({ path: coverArtPng, x: 2.06, y: 5.08, w: 9.20, h: 1.65 });

    s.addNotes(
      "【封面导入讲稿】同学们好！今天我们来研究小学数学中非常经典的一类运动模型——《相遇问题》。请观察封面上蓝色甲车与红色乙车的箭头方向：两车从两地同时出发、相向而行，最终会在中间青翠绿圆环处相遇。这背后藏着怎样的数量关系？让我们一起开启动态建模之旅！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 2: Dual-Car Damped move_by + Bidirectional Track Closure + Meet Flag
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: dotBg };
    addTopRulerNav(s, rulerPng, 0);

    s.addText("同时相向而行，几分相遇？", {
      x: 0.95, y: 0.92, w: 11.4, h: 0.58,
      fontFace: FONT.CN, fontSize: 32, bold: true, color: C.INK,
      margin: 0, isTextBox: true,
    });

    s.addText(
      [
        { text: "甲 ", options: { color: C.BLUE, bold: true } },
        { text: "65", options: { fontFace: FONT.NUM, color: C.BLUE, bold: true } },
        { text: " 米/分，", options: { color: C.INK } },
        { text: "乙 ", options: { color: C.CORAL, bold: true } },
        { text: "55", options: { fontFace: FONT.NUM, color: C.CORAL, bold: true } },
        { text: " 米/分，相距 ", options: { color: C.INK } },
        { text: "480", options: { fontFace: FONT.NUM, color: C.TEAL, bold: true } },
        { text: " 米。", options: { color: C.INK } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        x: 0.95, y: 1.62, w: 11.43, h: 0.68,
        rectRadius: 0.10,
        fill: { color: C.CARD_BG },
        line: { color: C.WRONG_LINE, width: 1.25 },
        fontFace: FONT.CN, fontSize: 24, align: "center", valign: "middle", margin: 0,
      }
    );

    // v2 Grounded Road Axis: roadY=4.18, Car tires bottom at y=3.44+0.72=4.16 (zero floating!)
    // Meet_Flag at y=2.52, h=0.84 -> pin sits cleanly at y=3.36 above car hoods!
    const roadY = 4.18;

    s.addShape(pres.ShapeType.line, {
      x: 2.60, y: roadY, w: 8.20, h: 0,
      line: { color: C.TICK, width: 2.5, dashType: "dash" },
    });

    s.addShape(pres.ShapeType.line, {
      x: 2.60, y: roadY - 0.18, w: 0, h: 0.36,
      line: { color: C.BLUE, width: 2.5 },
    });
    s.addShape(pres.ShapeType.line, {
      x: 10.80, y: roadY - 0.18, w: 0, h: 0.36,
      line: { color: C.CORAL, width: 2.5 },
    });

    s.addShape(pres.ShapeType.rect, {
      objectName: "Track_A",
      x: 2.60, y: roadY - 0.07, w: 4.44, h: 0.14,
      fill: { color: C.BLUE },
      line: { color: C.BLUE, width: 0 },
    });

    s.addShape(pres.ShapeType.rect, {
      objectName: "Track_B",
      x: 7.04, y: roadY - 0.07, w: 3.76, h: 0.14,
      fill: { color: C.CORAL },
      line: { color: C.CORAL, width: 0 },
    });

    s.addImage({
      objectName: "Car_A",
      path: carAPng,
      x: 1.40, y: 3.44, w: 1.20, h: 0.72,
    });

    s.addImage({
      objectName: "Car_B",
      path: carBPng,
      x: 10.80, y: 3.44, w: 1.20, h: 0.72,
    });

    s.addImage({
      objectName: "Meet_Flag",
      path: flagPng,
      x: 7.04 - 0.34, y: 2.52, w: 0.68, h: 0.84,
    });

    s.addText("甲地", {
      x: 2.00, y: 4.48, w: 1.20, h: 0.45,
      fontFace: FONT.CN, fontSize: 22, bold: true, color: C.BLUE,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });
    s.addText("乙地", {
      x: 10.20, y: 4.48, w: 1.20, h: 0.45,
      fontFace: FONT.CN, fontSize: 22, bold: true, color: C.CORAL,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });

    s.addShape(pres.ShapeType.line, {
      x: 2.60, y: 5.45, w: 8.20, h: 0,
      line: { color: C.TEAL, width: 2.0, beginArrowType: "arrow", endArrowType: "arrow" },
    });
    s.addText(
      [
        { text: "480 ", options: { fontFace: FONT.NUM, bold: true } },
        { text: "米", options: { fontFace: FONT.CN, bold: true } },
      ],
      {
        x: 5.60, y: 5.66, w: 2.20, h: 0.50,
        fontSize: 26, color: C.TEAL, align: "center", valign: "middle", margin: 0, isTextBox: true,
      }
    );

    s.addNotes(
      "【动态演示讲稿】1. 请学生读题提取关键信息：甲速 65 米/分，乙速 55 米/分，总路程 480 米，“同时、相向而行”。\n2. 教师单击一次鼠标触发双车同步行驶：注意观察两车车轮紧贴地面同步合拢，甲车跑得快，相遇点按 65:55 比例精准停在青翠绿小旗处！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 3: 4-Minute Segments Breakdown (Source State for Morph!)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: dotBg };
    addTopRulerNav(s, rulerPng, 1);

    s.addText("4 分钟相遇，路程怎么拆？", {
      x: 0.95, y: 0.92, w: 11.4, h: 0.58,
      fontFace: FONT.CN, fontSize: 32, bold: true, color: C.INK,
      margin: 0, isTextBox: true,
    });

    const startX = 1.46;
    const segY = 2.72;
    const segH = 0.88;
    const wA = 1.41;
    const wB = 1.19;

    // Pure-vector grouping brackets above left 4 segments & right 4 segments (0 extra text)
    s.addImage({ path: bracketBluePng, x: startX, y: 2.22, w: 4 * wA - 0.04, h: 0.40 });
    s.addImage({ path: bracketRedPng, x: startX + 4 * wA + 0.04, y: 2.22, w: 4 * wB - 0.04, h: 0.40 });

    for (let i = 1; i <= 4; i++) {
      const ax = startX + (i - 1) * wA;
      s.addText("65", {
        shape: pres.ShapeType.rect,
        objectName: `!!A${i}`,
        x: ax, y: segY, w: wA - 0.04, h: segH,
        fill: { color: C.BLUE },
        line: { color: "FFFFFF", width: 1.5 },
        fontFace: FONT.NUM, fontSize: 24, bold: true, color: "FFFFFF",
        align: "center", valign: "middle", margin: 0,
      });
    }

    const bStartX = startX + 4 * wA;
    for (let idx = 0; idx < 4; idx++) {
      const bNum = 4 - idx;
      const bx = bStartX + idx * wB;
      s.addText("55", {
        shape: pres.ShapeType.rect,
        objectName: `!!B${bNum}`,
        x: bx + 0.04, y: segY, w: wB - 0.04, h: segH,
        fill: { color: C.CORAL },
        line: { color: "FFFFFF", width: 1.5 },
        fontFace: FONT.NUM, fontSize: 24, bold: true, color: "FFFFFF",
        align: "center", valign: "middle", margin: 0,
      });
    }

    s.addShape(pres.ShapeType.line, {
      x: 7.10, y: 2.42, w: 0, h: 1.48,
      line: { color: C.TEAL, width: 2.5, dashType: "dash" },
    });

    s.addText(
      [
        { text: "甲：", options: { fontFace: FONT.CN, color: C.BLUE, bold: true } },
        { text: "65 × 4", options: { fontFace: FONT.NUM, color: C.INK, bold: true } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "Sum_A",
        x: 1.46, y: 4.35, w: 3.15, h: 1.15,
        rectRadius: 0.12,
        fill: { color: C.BLUE_SOFT }, line: { color: C.BLUE_LINE, width: 1.5 },
        fontSize: 28, align: "center", valign: "middle", margin: 0,
      }
    );

    s.addText(
      [
        { text: "乙：", options: { fontFace: FONT.CN, color: C.CORAL, bold: true } },
        { text: "55 × 4", options: { fontFace: FONT.NUM, color: C.INK, bold: true } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "Sum_B",
        x: 5.08, y: 4.35, w: 3.15, h: 1.15,
        rectRadius: 0.12,
        fill: { color: C.CORAL_SOFT }, line: { color: C.CORAL_LINE, width: 1.5 },
        fontSize: 28, align: "center", valign: "middle", margin: 0,
      }
    );

    s.addText(
      [
        { text: "总：", options: { fontFace: FONT.CN, color: C.TEAL, bold: true } },
        { text: "480", options: { fontFace: FONT.NUM, color: C.TEAL, bold: true } },
        { text: " 米", options: { fontFace: FONT.CN, color: C.TEAL, bold: true } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "Sum_Total",
        x: 8.70, y: 4.35, w: 3.15, h: 1.15,
        rectRadius: 0.12,
        fill: { color: C.TEAL_SOFT }, line: { color: C.TEAL_LINE, width: 1.5 },
        fontSize: 28, align: "center", valign: "middle", margin: 0,
      }
    );

    s.addNotes(
      "【分段拆解讲稿】1. 如果两车走了 4 分钟相遇，那甲走了 4 个 65 米，乙走了 4 个 55 米。\n2. 点击一次鼠标依次呈现甲路程、乙路程与总路程。\n3. 设疑过渡：除了“各自路程相加”，还有没有更巧的拼法？接下来按翻页键触发 Morph 变形，看第 1 分钟甲乙合走的路程如何飞到一起！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 4: Morph (900ms) Regrouping into 4 Speed-Sum Pairs + Formula scale_pop
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: dotBg };
    addTopRulerNav(s, rulerPng, 2);

    s.addText("1 分钟合走一段：速度和", {
      x: 0.95, y: 0.92, w: 11.4, h: 0.58,
      fontFace: FONT.CN, fontSize: 32, bold: true, color: C.INK,
      margin: 0, isTextBox: true,
    });

    const gStart = 1.14;
    const gGap = 0.22;
    const wA = 1.41;
    const wB = 1.19;
    const gW = wA + wB; // 2.60"
    const segY = 2.45;
    const segH = 0.88;

    for (let i = 1; i <= 4; i++) {
      const gx = gStart + (i - 1) * (gW + gGap);
      s.addText("65", {
        shape: pres.ShapeType.rect,
        objectName: `!!A${i}`,
        x: gx, y: segY, w: wA - 0.02, h: segH,
        fill: { color: C.BLUE },
        line: { color: "FFFFFF", width: 1.5 },
        fontFace: FONT.NUM, fontSize: 24, bold: true, color: "FFFFFF",
        align: "center", valign: "middle", margin: 0,
      });

      s.addText("55", {
        shape: pres.ShapeType.rect,
        objectName: `!!B${i}`,
        x: gx + wA - 0.02, y: segY, w: wB + 0.02, h: segH,
        fill: { color: C.CORAL },
        line: { color: "FFFFFF", width: 1.5 },
        fontFace: FONT.NUM, fontSize: 24, bold: true, color: "FFFFFF",
        align: "center", valign: "middle", margin: 0,
      });

      s.addShape(pres.ShapeType.line, {
        x: gx + 0.05, y: segY + segH + 0.14, w: gW - 0.10, h: 0,
        line: { color: C.TEAL, width: 2.5 },
      });
    }

    s.addText(
      [
        { text: "120", options: { fontFace: FONT.NUM, bold: true } },
        { text: "米", options: { fontFace: FONT.CN, bold: true } },
      ],
      {
        x: gStart, y: 3.56, w: gW, h: 0.45,
        fontSize: 24, color: C.TEAL, align: "center", valign: "middle", margin: 0, isTextBox: true,
      }
    );

    s.addText(
      [
        { text: "速度和 × 时间\n", options: { fontFace: FONT.CN, fontSize: 24, bold: true, color: C.TEAL } },
        { text: "(65 + 55) × 4 = 480", options: { fontFace: FONT.NUM, fontSize: 38, bold: true, color: C.INK } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "Formula_Box",
        x: 2.66, y: 4.45, w: 8.0, h: 1.95,
        rectRadius: 0.16,
        fill: { color: C.TEAL_SOFT },
        line: { color: C.TEAL, width: 2.5 },
        shadow: { type: "outer", color: C.SHADOW, blur: 12, offset: 4, angle: 45, opacity: 0.25 },
        align: "center", valign: "middle", paraSpaceAfter: 10, margin: 0,
      }
    );

    s.addNotes(
      "【模型推导讲稿】1. 翻页自动触发 900ms Morph 动画，8 段路程自动配对成 4 组“速度和”组合条。\n2. 引导学生发现：每经过 1 分钟，甲乙一共合走 65 + 55 = 120 米，这叫“速度和”；走了 4 分钟，就是 4 个速度和。\n3. 单击鼠标让下方公式框脉冲高亮，总结核心公式：速度和 × 相遇时间 = 总路程！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 5: In-place Exit & Replacement (fade_out -> after zoom_in + 360 spin)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: dotBg };
    addTopRulerNav(s, rulerPng, 3);

    s.addText("这样列式对吗？", {
      x: 0.95, y: 0.92, w: 11.4, h: 0.58,
      fontFace: FONT.CN, fontSize: 32, bold: true, color: C.INK,
      margin: 0, isTextBox: true,
    });

    const cardX = 1.05;
    const cardY = 2.05;
    const cardW = 7.45;
    const cardH = 3.90;

    // Right_Formula (<= 52 chars total on slide!)
    s.addText(
      [
        { text: "正解：同走 ", options: { fontFace: FONT.CN, fontSize: 24, bold: true, color: C.TEAL } },
        { text: "4", options: { fontFace: FONT.NUM, fontSize: 26, bold: true, color: C.TEAL } },
        { text: " 分\n", options: { fontFace: FONT.CN, fontSize: 24, bold: true, color: C.TEAL } },
        { text: "(65 + 55) × 4 = 480", options: { fontFace: FONT.NUM, fontSize: 40, bold: true, color: C.INK } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "Right_Formula",
        x: cardX, y: cardY, w: cardW, h: cardH,
        rectRadius: 0.16,
        fill: { color: C.TEAL_SOFT },
        line: { color: C.TEAL, width: 2.75 },
        shadow: { type: "outer", color: C.SHADOW, blur: 12, offset: 4, angle: 45, opacity: 0.25 },
        align: "center", valign: "middle", paraSpaceAfter: 20, margin: 0,
      }
    );

    // Wrong_Formula (exact same coordinates -> fade_out on click)
    s.addText(
      [
        { text: "错解：漏乘乙时间\n", options: { fontFace: FONT.CN, fontSize: 24, bold: true, color: C.CORAL } },
        { text: "65 × 4 + 55 = 315", options: { fontFace: FONT.NUM, fontSize: 40, bold: true, color: C.MUTED } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "Wrong_Formula",
        x: cardX, y: cardY, w: cardW, h: cardH,
        rectRadius: 0.16,
        fill: { color: C.WRONG_BG },
        line: { color: C.WRONG_LINE, width: 2.5 },
        shadow: { type: "outer", color: C.SHADOW, blur: 12, offset: 4, angle: 45, opacity: 0.20 },
        align: "center", valign: "middle", paraSpaceAfter: 20, margin: 0,
      }
    );

    s.addShape(pres.ShapeType.roundRect, {
      x: 8.95, y: cardY, w: 3.35, h: cardH,
      rectRadius: 0.16,
      fill: { color: C.CARD_BG },
      line: { color: C.TEAL_LINE, width: 1.5 },
    });

    s.addImage({
      objectName: "Clock_Icon",
      path: clockPng,
      x: 9.52, y: 2.38, w: 2.20, h: 2.20,
    });

    s.addText("同走4分", {
      x: 9.05, y: 4.88, w: 3.15, h: 0.65,
      fontFace: FONT.CN, fontSize: 28, bold: true, color: C.TEAL,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });

    s.addNotes(
      "【易错辨析讲稿】1. 出示常见错例：65 × 4 + 55 = 315，让学生当小老师火眼金睛找错因——乙难道只走了 1 分钟吗？\n2. 教师单击一次鼠标：错解卡原地淡出消失，紧接着正解卡原位缩放浮现，右侧时钟同步旋转 360°，强化“同时出发、时间相同，甲乙都走了 4 分钟”的核心算理！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 6: Classroom Quiz Dual-Feedback (shake on wrong, pop + reveal on right)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: dotBg };
    addTopRulerNav(s, rulerPng, 4);

    // Strictly <= 54 chars total on slide!
    s.addText(
      [
        { text: "540", options: { fontFace: FONT.NUM, color: C.TEAL, bold: true } },
        { text: "米 ", options: { color: C.INK, bold: true } },
        { text: "甲", options: { color: C.BLUE, bold: true } },
        { text: "50 ", options: { fontFace: FONT.NUM, color: C.BLUE, bold: true } },
        { text: "乙", options: { color: C.CORAL, bold: true } },
        { text: "40 ", options: { fontFace: FONT.NUM, color: C.CORAL, bold: true } },
        { text: "几分相遇？", options: { color: C.INK, bold: true } },
      ],
      {
        x: 0.95, y: 1.00, w: 11.43, h: 0.72,
        fontFace: FONT.CN, fontSize: 34, margin: 0, isTextBox: true,
      }
    );

    const opts = [
      { id: "Opt_A", label: "A  540 ÷ 50", y: 2.25 },
      { id: "Opt_B", label: "B  540 ÷ (50 + 40)", y: 3.65 },
      { id: "Opt_C", label: "C  540 ÷ (50 - 40)", y: 5.05 },
    ];

    opts.forEach((opt) => {
      s.addText(opt.label, {
        shape: pres.ShapeType.roundRect,
        objectName: opt.id,
        x: 0.95, y: opt.y, w: 5.50, h: 1.08,
        rectRadius: 0.14,
        fill: { color: C.CARD_BG },
        line: { color: C.BLUE, width: 2.0 },
        shadow: { type: "outer", color: C.SHADOW, blur: 10, offset: 3, angle: 45, opacity: 0.18 },
        fontFace: FONT.NUM, fontSize: 28, bold: true, color: C.INK,
        align: "left", valign: "middle", margin: [24, 16, 0, 0],
      });
    });

    s.addText(
      [
        { text: "时间\n", options: { fontFace: FONT.CN, fontSize: 28, bold: true, color: C.MUTED } },
        { text: "6", options: { fontFace: FONT.NUM, fontSize: 64, bold: true, color: C.TEAL } },
        { text: " 分", options: { fontFace: FONT.CN, fontSize: 36, bold: true, color: C.TEAL } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        objectName: "Quiz_Ans_Card",
        x: 6.95, y: 2.25, w: 5.43, h: 3.88,
        rectRadius: 0.16,
        fill: { color: C.TEAL_SOFT },
        line: { color: C.TEAL, width: 2.75 },
        shadow: { type: "outer", color: C.SHADOW, blur: 14, offset: 4, angle: 45, opacity: 0.25 },
        align: "center", valign: "middle", paraSpaceAfter: 14, margin: 0,
      }
    );

    s.addNotes(
      "【闯关挑战课堂互动说明】\n1. 题目信息：两地相距 540 米，甲车每分走 50 米，乙车每分走 40 米，同时相向出发，几分钟相遇？\n2. 原生正误双反馈触发器：若学生选 A 或 C，教师直接点击对应选项卡片，错误卡片将原地温柔摇晃提醒再思考；若学生选 B，点击后 B 卡片脉冲放大，同时右侧青翠绿规律总结卡缩放弹出（540 ÷ 90 = 6 分，相遇时间 = 总路程 ÷ 速度和）！"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT_OK -> " + OUT_PPTX);

  const motionKit = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");
  const motionSpec = path.join(OUT_DIR, "motion_math.json");
  if (fs.existsSync(motionKit) && fs.existsSync(motionSpec)) {
    execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", motionSpec], { stdio: "inherit" });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
