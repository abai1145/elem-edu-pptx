/**
 * Phase 2 Benchmark — Archetype F: Championship Dual-Link Shuoke (国赛特等奖双轨联动说课)
 * Topic: 统编版小学语文四年级上册第六单元《望洞庭》（10 分钟随课赋色说课展示）
 * Builder: build_dongting_shuoke.js -> Archetype_F_Championship_Shuoke_DualLink.pptx
 *
 * Core Innovations:
 *   1. Song-Painting Palette ("随课赋色"): Deep Pine-Soot Ink Teal (#1F3A38) + Qingluo Mineral Green (#3E7268)
 *      + Cinnabar Seal Accent (#B83B2A, <=5%), layered on Pure Jade White (#FFFFFF) & 4% Xuan Mist (#F4F5F2).
 *   2. Dual-Locked Navigation System (100% Zero Entrance Animation):
 *      - Top Primary Chinese Nav (14pt): 01 教材学情 / 02 目标重难 / 03 教学过程 / 04 板书评价
 *      - Custom Transparent SVG "Dongting Mountain-Water Four-Stage Evolution Bar" across S4 & S5,
 *        with `!!BottomActiveDot` smoothly sliding via Morph between Stage 02 and Stage 03!
 *   3. Authentic Dual-Link Picture-in-Picture Evidence from `Archetype_A_Dongting_Scroll.pptx`:
 *      - S1: Layered Cover + Scroll Thumbnail Mockups on Deep Pine-Teal Cinema Backdrop
 *      - S4: S2 Mizige Literacy + S3/S4 Seamless Continuous Panoramic Scroll Composite (32:9 exact aspect)
 *      - S5: S5 Song Woodblock Spread + S6 Bamboo-Cord Interactive Poetry Slips
 *   4. Zero Guillotine Offenses: ALL text >= 14pt, 95-165 chars/content slide, zero all-caps English tags,
 *      zero UI click prompts, zero AI meta-phrases, full 10-min verbatim speech script in Speaker Notes.
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const sharp = require(path.join(LAB_ROOT, "node_modules", "sharp"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const THUMBS_DIR = path.join(OUT_DIR, "thumbs");
const ASSETS_DIR = path.join(OUT_DIR, "assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_F_Championship_Shuoke_DualLink.pptx");
const MOTION_SPEC = path.join(OUT_DIR, "motion_shuoke.json");
const MOTION_KIT_PY = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");
const RENDER_AUDIT_PY = path.join(LAB_ROOT, "02_engine_and_tools", "render_and_audit.py");
const SOURCE_COURSEWARE = path.join(
  LAB_ROOT,
  "04_style_archetypes",
  "phase2_benchmarks",
  "Archetype_A_Dongting_Scroll",
  "Archetype_A_Dongting_Scroll.pptx"
);

fs.mkdirSync(ASSETS_DIR, { recursive: true });

// ============================================================================
// 1. Song-Painting Palette ("随课赋色") & Typography
// ============================================================================
const C = {
  WHITE: "FFFFFF",
  MIST: "F4F5F2",        // 4% Xuan Mist surface
  MIST_GREEN: "E9F0EC",  // Subtle Qingluo green mist surface
  MIST_WARM: "FBF1EE",   // Subtle cinnabar mist surface (small card only, <=5%)
  PINE_TEAL: "1F3A38",   // Deep Song Pine-Soot Teal (Authoritative Primary & Chalkboard)
  QINGLUO: "3E7268",     // Qingluo Mineral Green (Secondary Accent)
  CINNABAR: "B83B2A",    // Cinnabar Seal Red (<=5% Highlight Accent)
  INK: "1C2B29",         // Primary dark ink
  BODY: "2F403D",        // Crisp readable body charcoal-teal
  MUTED: "5E706C",       // Inactive nav & scholarly caption
  LINE: "DDE3DF",        // 0.75pt hairline divider
  LINE_MID: "B9C7C1",    // Dotted table / accent rule
  BOARD_TEXT: "FAF6ED",  // Warm ivory chalk on dark pine chalkboard
  BOARD_GREEN: "B8D4CC", // Soft mineral green chalk
  BOARD_GOLD: "EBD7A7",  // Warm pale gold chalk
  BOARD_FRAME: "B8A378", // Subtle Song wood frame accent
};

const F = {
  SERIF: "Noto Serif SC",
  SANS: "Noto Sans SC",
  KAITI: "STKaiti",
  NUM: "Georgia",
};

const TOP_NAV_ITEMS = [
  "01 教材学情",
  "02 目标重难",
  "03 教学过程",
  "04 板书评价",
];

const PROCESS_STAGES = [
  "01 初读知韵",
  "02 入画观景",
  "03 品喻悟情",
  "04 寻踪成诵",
];

// ============================================================================
// 2. Courseware Thumbnail Extraction & Perspective Shadow Compositing
// ============================================================================
function ensureCoursewareThumbs() {
  const needed = [1, 2, 3, 4, 5, 6].map((i) => path.join(THUMBS_DIR, `slide_0${i}.png`));
  if (needed.every((p) => fs.existsSync(p))) return;
  fs.mkdirSync(THUMBS_DIR, { recursive: true });
  execFileSync(
    "python",
    [RENDER_AUDIT_PY, SOURCE_COURSEWARE, "--mode", "classroom", "--out", THUMBS_DIR],
    { stdio: "inherit" }
  );
}

/**
 * Wraps a 16:9 (or 32:9) image in rounded corners, fine border, and soft drop shadow,
 * returning exact pixel-derived aspect ratio so PowerPoint NEVER stretches it.
 */
async function makeShadowedMockup(srcPath, outPath, contentW, contentH, opts = {}) {
  const padX = opts.padX ?? 28;
  const padTop = opts.padTop ?? 18;
  const padBot = opts.padBot ?? 38;
  const radius = opts.radius ?? 14;
  const borderColor = opts.borderColor ?? "#CBD5CE";
  const borderWidth = opts.borderWidth ?? 2;
  const shadowOpacity = opts.shadowOpacity ?? 0.24;
  const shadowBlur = opts.shadowBlur ?? 14;
  const shadowDy = opts.shadowDy ?? 10;

  const totalW = contentW + padX * 2;
  const totalH = contentH + padTop + padBot;

  const resizedBuf = await sharp(srcPath)
    .resize(contentW, contentH, { fit: "fill" })
    .ensureAlpha()
    .png()
    .toBuffer();

  // Rounded corner mask
  const maskSvg = Buffer.from(
    `<svg width="${contentW}" height="${contentH}" xmlns="http://www.w3.org/2000/svg">
      <rect x="0" y="0" width="${contentW}" height="${contentH}" rx="${radius}" ry="${radius}" fill="white"/>
    </svg>`
  );
  const roundedCard = await sharp(resizedBuf)
    .composite([{ input: maskSvg, blend: "dest-in" }])
    .png()
    .toBuffer();

  // Crisp hairline frame overlay
  const borderSvg = Buffer.from(
    `<svg width="${contentW}" height="${contentH}" xmlns="http://www.w3.org/2000/svg">
      <rect x="${borderWidth / 2}" y="${borderWidth / 2}" width="${contentW - borderWidth}" height="${contentH - borderWidth}"
            rx="${radius}" ry="${radius}" fill="none" stroke="${borderColor}" stroke-width="${borderWidth}"/>
    </svg>`
  );
  const framedCard = await sharp(roundedCard)
    .composite([{ input: borderSvg, blend: "over" }])
    .png()
    .toBuffer();

  // Soft Gaussian shadow layer
  const shadowSvg = Buffer.from(
    `<svg width="${totalW}" height="${totalH}" xmlns="http://www.w3.org/2000/svg">
      <rect x="${padX}" y="${padTop + shadowDy}" width="${contentW}" height="${contentH}"
            rx="${radius}" ry="${radius}" fill="rgba(18, 32, 30, ${shadowOpacity})"/>
    </svg>`
  );
  const shadowBuf = await sharp(shadowSvg).blur(shadowBlur).png().toBuffer();

  await sharp({
    create: {
      width: totalW,
      height: totalH,
      channels: 4,
      background: { r: 0, g: 0, b: 0, alpha: 0 },
    },
  })
    .composite([
      { input: shadowBuf, left: 0, top: 0 },
      { input: framedCard, left: padX, top: padTop },
    ])
    .png()
    .toFile(outPath);

  return {
    path: outPath,
    pxW: totalW,
    pxH: totalH,
    aspect: totalH / totalW,
  };
}

/**
 * Stitches S3 & S4 (each 1920x1080) side-by-side seamlessly (32:9 panoramic composite)
 * so the continuous lower blue-green Dongting scroll flows unbroken from S3 into S4!
 */
async function makeSeamlessScrollMockup(s3Path, s4Path, outPath) {
  const halfW = 960;
  const h = 540;
  const fullW = halfW * 2; // 1920 x 540 -> exact 32:9 ratio

  const b3 = await sharp(s3Path).resize(halfW, h).toBuffer();
  const b4 = await sharp(s4Path).resize(halfW, h).toBuffer();

  // Subtle vertical mounting fold seam ONLY in upper text area (y: 0..275), leaving lower scroll 100% seamless
  const seamSvg = Buffer.from(
    `<svg width="${fullW}" height="${h}" xmlns="http://www.w3.org/2000/svg">
      <line x1="${halfW}" y1="16" x2="${halfW}" y2="275" stroke="#B7C4BC" stroke-width="1.5" stroke-dasharray="6 5" opacity="0.75"/>
    </svg>`
  );

  const rawJoined = path.join(ASSETS_DIR, "_raw_scroll_joined.png");
  await sharp({
    create: { width: fullW, height: h, channels: 4, background: { r: 246, g: 241, b: 229, alpha: 1 } },
  })
    .composite([
      { input: b3, left: 0, top: 0 },
      { input: b4, left: halfW, top: 0 },
      { input: seamSvg, left: 0, top: 0 },
    ])
    .png()
    .toFile(rawJoined);

  const res = await makeShadowedMockup(rawJoined, outPath, 1520, 428, {
    padX: 24,
    padTop: 14,
    padBot: 30,
    radius: 12,
    borderColor: "#B7C5BE",
    borderWidth: 2,
    shadowOpacity: 0.22,
    shadowBlur: 12,
    shadowDy: 8,
  });
  fs.unlinkSync(rawJoined);
  return res;
}

// ============================================================================
// 3. Custom Transparent SVG Assets (Mountain-Water Bottom Curve + Cinnabar Seal)
// ============================================================================
function buildMountainWaveCurvePng() {
  // 1920 x 96 canvas mapped to x: 0.80..12.533 (w=11.733"), y: 6.42..7.01 (h=0.587")
  // Four evenly spaced stage anchor nodes on x = 240, 720, 1200, 1680 (all sitting cleanly on y = 44!)
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 96" width="1920" height="96">
    <defs>
      <linearGradient id="mtnFill" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#3E7268" stop-opacity="0.14"/>
        <stop offset="50%" stop-color="#1F3A38" stop-opacity="0.09"/>
        <stop offset="100%" stop-color="#3E7268" stop-opacity="0.14"/>
      </linearGradient>
    </defs>
    <!-- Soft distant mountain-water silhouette behind the wave line -->
    <path d="M 30 56 C 140 28, 290 22, 440 44 C 580 64, 720 14, 880 34 C 1030 52, 1180 18, 1340 42 C 1490 62, 1640 22, 1890 48 L 1890 78 L 30 78 Z"
          fill="url(#mtnFill)"/>
    <!-- Secondary delicate ripple line -->
    <path d="M 40 52 C 170 64, 340 30, 520 48 C 680 62, 860 28, 1050 48 C 1230 66, 1440 30, 1660 48 C 1760 56, 1830 50, 1880 46"
          fill="none" stroke="#9BB5AD" stroke-width="1.5" stroke-opacity="0.65"/>
    <!-- Primary continuous Dongting mountain-water curve passing cleanly through the 4 node centers (y=44) -->
    <path d="M 30 44 C 110 44, 175 44, 240 44 C 365 44, 430 22, 515 26 C 595 30, 640 44, 720 44 C 815 44, 885 60, 975 56 C 1065 52, 1120 44, 1200 44 C 1295 44, 1365 20, 1455 24 C 1545 28, 1600 44, 1680 44 C 1755 44, 1825 44, 1890 44"
          fill="none" stroke="#3E7268" stroke-width="2.6" stroke-linecap="round" stroke-opacity="0.88"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSETS_DIR, "dongting_wave_curve.png"), 1920);
}

function buildPoemSoulSealPng() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 240" width="240" height="240">
    <!-- Hand-carved Song cinnabar seal stamp with generous inner margin -->
    <rect x="14" y="14" width="212" height="212" rx="18" fill="#B83B2A"/>
    <rect x="28" y="28" width="184" height="184" rx="10" fill="none" stroke="#FAF6ED" stroke-width="3.2" stroke-opacity="0.85"/>
    <text x="120" y="103" text-anchor="middle" font-family="Noto Serif SC, STKaiti, serif" font-size="60" font-weight="bold" fill="#FAF6ED">诗</text>
    <text x="120" y="176" text-anchor="middle" font-family="Noto Serif SC, STKaiti, serif" font-size="60" font-weight="bold" fill="#FAF6ED">魂</text>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSETS_DIR, "seal_shihun.png"), 240);
}

// ============================================================================
// 4. Pixel-Locked Dual Navigation Builders (0 Entrance Animation!)
// ============================================================================
function addLockedTopNav(slide, pres, activeIdx) {
  const startX = 0.80;
  const stepX = 2.02;
  const navY = 0.28;
  const lineY = 0.72;

  slide.addShape(pres.ShapeType.line, {
    x: 0.80,
    y: lineY,
    w: 11.733,
    h: 0,
    line: { color: C.LINE, width: 0.75 },
  });

  TOP_NAV_ITEMS.forEach((label, idx) => {
    const isActive = idx === activeIdx;
    const ix = startX + idx * stepX;
    slide.addText(
      [
        {
          text: label,
          options: {
            fontFace: F.SANS,
            fontSize: 14,
            bold: isActive,
            color: isActive ? C.PINE_TEAL : C.MUTED,
          },
        },
      ],
      {
        x: ix,
        y: navY,
        w: 1.72,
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
        w: 1.32,
        h: 0,
        line: { color: C.CINNABAR, width: 2.2 },
      });
    }
  });
}

/**
 * Custom Dongting Mountain-Water Four-Stage Evolution Bottom Bar (S4 & S5 Pixel-Locked!)
 * - Renders transparent mountain-water SVG curve spanning x=0.80..12.533.
 * - 4 Nodes at x = 2.266, 5.200, 8.133, 11.066 (exact match to SVG x = 240, 720, 1200, 1680!).
 * - Active node carries `objectName: "!!BottomActiveDot"` (0 entrance anim!) for Morph gliding S4 -> S5.
 */
function addLockedBottomWaveNav(slide, pres, wavePngPath, activeStageIdx) {
  const barX = 0.80;
  const barY = 6.36;
  const barW = 11.733;
  const barH = 0.587; // 1920:96 exact ratio!

  slide.addImage({
    path: wavePngPath,
    x: barX,
    y: barY,
    w: barW,
    h: barH,
  });

  // SVG node centers: 240, 720, 1200, 1680 out of 1920 -> frac = 0.125, 0.375, 0.625, 0.875
  // Vertical center y=44 out of 96 -> barY + barH * (44/96) = 6.36 + 0.269 = 6.629"
  const nodeFracs = [0.125, 0.375, 0.625, 0.875];
  const nodeCenterY = barY + barH * (44 / 96);

  nodeFracs.forEach((frac, idx) => {
    const cx = barX + barW * frac;
    const isCompleted = idx < activeStageIdx;
    const isActive = idx === activeStageIdx;

    if (!isActive) {
      const r = 0.08;
      slide.addShape(pres.ShapeType.ellipse, {
        x: Number((cx - r).toFixed(3)),
        y: Number((nodeCenterY - r).toFixed(3)),
        w: r * 2,
        h: r * 2,
        fill: { color: isCompleted ? C.QINGLUO : C.WHITE },
        line: { color: C.QINGLUO, width: 1.5 },
      });
    }

    slide.addText(
      [
        {
          text: PROCESS_STAGES[idx],
          options: {
            fontFace: F.SANS,
            fontSize: 14,
            bold: isActive,
            color: isActive ? C.CINNABAR : isCompleted ? C.PINE_TEAL : C.MUTED,
          },
        },
      ],
      {
        x: Number((cx - 1.15).toFixed(3)),
        y: 6.92,
        w: 2.30,
        h: 0.36,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );
  });

  // Active Cinnabar Seal Dot (`!!BottomActiveDot` for smooth Morph cursor glide across S4 -> S5!)
  const activeCx = barX + barW * nodeFracs[activeStageIdx];
  const haloR = 0.145;
  slide.addShape(pres.ShapeType.ellipse, {
    objectName: "!!BottomActiveHalo",
    x: Number((activeCx - haloR).toFixed(3)),
    y: Number((nodeCenterY - haloR).toFixed(3)),
    w: haloR * 2,
    h: haloR * 2,
    fill: { color: C.CINNABAR, transparency: 76 },
    line: { color: C.CINNABAR, width: 1.2 },
  });
  const dotR = 0.085;
  slide.addShape(pres.ShapeType.ellipse, {
    objectName: "!!BottomActiveDot",
    x: Number((activeCx - dotR).toFixed(3)),
    y: Number((nodeCenterY - dotR).toFixed(3)),
    w: dotR * 2,
    h: dotR * 2,
    fill: { color: C.CINNABAR },
    line: { color: C.WHITE, width: 1.2 },
  });
}

// ============================================================================
// 5. Main Presentation Builder
// ============================================================================
async function main() {
  ensureCoursewareThumbs();

  // Prepare proportional shadowed courseware evidence mockups (100% aspect-locked!)
  const s1ScrollThumb = await makeShadowedMockup(
    path.join(THUMBS_DIR, "slide_04.png"),
    path.join(ASSETS_DIR, "mockup_s1_scroll.png"),
    860,
    484,
    { padX: 24, padTop: 14, padBot: 34, radius: 12, borderColor: "#5C8A80", borderWidth: 2, shadowOpacity: 0.42, shadowBlur: 16, shadowDy: 12 }
  );
  const s1CoverThumb = await makeShadowedMockup(
    path.join(THUMBS_DIR, "slide_01.png"),
    path.join(ASSETS_DIR, "mockup_s1_cover.png"),
    960,
    540,
    { padX: 26, padTop: 16, padBot: 36, radius: 12, borderColor: "#E3ECE8", borderWidth: 2, shadowOpacity: 0.45, shadowBlur: 18, shadowDy: 12 }
  );
  const s4MizigeThumb = await makeShadowedMockup(
    path.join(THUMBS_DIR, "slide_02.png"),
    path.join(ASSETS_DIR, "mockup_s4_mizige.png"),
    960,
    540,
    { padX: 22, padTop: 12, padBot: 28, radius: 12, borderColor: "#C2CFC8", borderWidth: 2, shadowOpacity: 0.20, shadowBlur: 10, shadowDy: 8 }
  );
  const s4SeamlessScroll = await makeSeamlessScrollMockup(
    path.join(THUMBS_DIR, "slide_03.png"),
    path.join(THUMBS_DIR, "slide_04.png"),
    path.join(ASSETS_DIR, "mockup_s4_seamless_scroll.png")
  );
  const s5BookThumb = await makeShadowedMockup(
    path.join(THUMBS_DIR, "slide_05.png"),
    path.join(ASSETS_DIR, "mockup_s5_book.png"),
    960,
    540,
    { padX: 22, padTop: 12, padBot: 28, radius: 12, borderColor: "#C2CFC8", borderWidth: 2, shadowOpacity: 0.22, shadowBlur: 12, shadowDy: 8 }
  );
  const s5SlipsThumb = await makeShadowedMockup(
    path.join(THUMBS_DIR, "slide_06.png"),
    path.join(ASSETS_DIR, "mockup_s5_slips.png"),
    960,
    540,
    { padX: 22, padTop: 12, padBot: 28, radius: 12, borderColor: "#C2CFC8", borderWidth: 2, shadowOpacity: 0.24, shadowBlur: 12, shadowDy: 8 }
  );

  const waveCurvePng = buildMountainWaveCurvePng();
  const sealShihunPng = buildPoemSoulSealPng();

  // Two-tone Phosphor Duotone Icons (#1F3A38 primary + #B83B2A / #3E7268 accent)
  const icons = {
    book: vault.renderPhosphor("book-open-text", `#${C.PINE_TEAL}`, `#${C.CINNABAR}`, 256),
    eye: vault.renderPhosphor("eye", `#${C.PINE_TEAL}`, `#${C.CINNABAR}`, 256),
    mountains: vault.renderPhosphor("mountains", `#${C.CINNABAR}`, `#${C.PINE_TEAL}`, 256),
    compass: vault.renderPhosphor("compass", `#${C.PINE_TEAL}`, `#${C.QINGLUO}`, 256),
    feather: vault.renderPhosphor("feather", `#${C.PINE_TEAL}`, `#${C.QINGLUO}`, 256),
    brain: vault.renderPhosphor("brain", `#${C.PINE_TEAL}`, `#${C.QINGLUO}`, 256),
    chats: vault.renderPhosphor("chats-circle", `#${C.CINNABAR}`, `#${C.PINE_TEAL}`, 256),
  };

  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE"; // 13.333" x 7.5"
  pres.title = "统编版小学语文四年级上册《望洞庭》随课赋色说课";
  pres.author = "全国师范生教学技能大赛说课展示";

  // ==========================================================================
  // SLIDE 1: 宋韵双面对撞电影感封面 (左54%玉白 + 右46%深松烟黛青，0 点击动画)
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };

    // Right 46% Deep Pine-Soot Teal Cinema Panel (x: 7.20 -> 13.333)
    s.addShape(pres.ShapeType.rect, {
      x: 7.20,
      y: 0,
      w: 6.133,
      h: 7.50,
      fill: { color: C.PINE_TEAL },
      line: { color: C.PINE_TEAL, width: 0 },
    });

    // Subtle vertical Qingluo accent hairline at split boundary
    s.addShape(pres.ShapeType.rect, {
      x: 7.16,
      y: 0,
      w: 0.04,
      h: 7.50,
      fill: { color: C.QINGLUO },
      line: { color: C.QINGLUO, width: 0 },
    });

    // Left 54% Editorial Typography Block
    s.addShape(pres.ShapeType.rect, {
      x: 0.84,
      y: 1.54,
      w: 0.08,
      h: 0.28,
      fill: { color: C.CINNABAR },
      line: { color: C.CINNABAR, width: 0 },
    });
    s.addText(
      [
        {
          text: "全国师范生教学技能大赛 · 随课赋色说课",
          options: { fontFace: F.SANS, fontSize: 15, bold: true, color: C.CINNABAR },
        },
      ],
      { x: 1.04, y: 1.48, w: 5.70, h: 0.40, valign: "middle", margin: 0, isTextBox: true }
    );

    // Main Title (32pt Noto Serif SC)
    s.addText(
      [
        {
          text: "《望洞庭》\n",
          options: { fontFace: F.SERIF, fontSize: 40, bold: true, color: C.PINE_TEAL },
        },
        {
          text: "以画入诗 · 顺学而导教学设计",
          options: { fontFace: F.SERIF, fontSize: 28, bold: true, color: C.QINGLUO },
        },
      ],
      {
        x: 0.84,
        y: 2.24,
        w: 5.95,
        h: 1.85,
        lineSpacingMultiple: 1.38,
        paraSpaceAfter: 8,
        valign: "top",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addShape(pres.ShapeType.line, {
      x: 0.84,
      y: 4.54,
      w: 4.80,
      h: 0,
      line: { color: C.LINE, width: 1.0 },
    });

    s.addText(
      [
        {
          text: "统编版小学语文四年级上册第六单元",
          options: { fontFace: F.SANS, fontSize: 16, bold: true, color: C.BODY, breakLine: true },
        },
        {
          text: "[唐] 刘禹锡   |   10 分钟说课展示",
          options: { fontFace: F.SANS, fontSize: 15, color: C.MUTED },
        },
      ],
      {
        x: 0.84,
        y: 4.84,
        w: 5.85,
        h: 0.96,
        lineSpacingMultiple: 1.55,
        margin: 0,
        isTextBox: true,
      }
    );

    // Right 46%: Layered Courseware Evidence Mockups (exact pixel aspect!)
    const backW = 4.45;
    const backH = Number((backW * s1ScrollThumb.aspect).toFixed(3));
    s.addImage({
      path: s1ScrollThumb.path,
      x: 8.38,
      y: 3.46,
      w: backW,
      h: backH,
    });

    const frontW = 4.85;
    const frontH = Number((frontW * s1CoverThumb.aspect).toFixed(3));
    s.addImage({
      path: s1CoverThumb.path,
      x: 7.52,
      y: 1.36,
      w: frontW,
      h: frontH,
    });

    s.addNotes(
      "【封面开场白（约 1 分钟）】\n" +
      "各位评委老师好！今天我说课的课题是统编版小学语文四年级上册第六单元古诗《望洞庭》。\n" +
      "“湖光秋月两相和，潭面无风镜未磨。”刘禹锡用短短二十八个字，绘就了一幅清丽绝伦的秋夜洞庭山水画。\n" +
      "为了让四年级的孩子真正走进这幅画卷，我在课件与教学设计中尝试“随课赋色、双轨联动”的理念：提取宋代青绿山水的松烟黛青、青螺石绿为主色调，结合连绵长卷推入、古籍跨页对照与自由触发诗笺，让古诗教学在画面与言语的共生中自然发生。下面我将从教材学情、目标重难、教学过程及板书评价四个板块展开十分钟的教学阐释。"
    );
  }

  // ==========================================================================
  // SLIDE 2: 01 教材与学情 · 35:65 悬挂分栏 + 精准学情卡点
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 0);

    // Left 34% Column: Action Title + Textbook Coordinate + Contiguous Whitespace
    s.addText(
      [
        {
          text: "立足想象画面\n破解古诗跨度",
          options: { fontFace: F.SERIF, fontSize: 26, bold: true, color: C.PINE_TEAL },
        },
      ],
      {
        x: 0.80,
        y: 1.24,
        w: 4.18,
        h: 1.18,
        lineSpacingMultiple: 1.36,
        margin: 0,
        valign: "top",
        isTextBox: true,
      }
    );

    s.addShape(pres.ShapeType.line, {
      x: 0.80,
      y: 2.62,
      w: 0.72,
      h: 0,
      line: { color: C.CINNABAR, width: 2.0 },
    });

    // Subtle 4% Xuan Mist Pill Box for Textbook & Element (clean 3-line wrap, zero orphan!)
    s.addText(
      [
        {
          text: "单元坐标 · 四上六单元\n",
          options: { fontFace: F.SANS, fontSize: 16, bold: true, color: C.QINGLUO, paraSpaceAfter: 8 },
        },
        {
          text: "紧扣“想象画面”要素，聚焦写景抒情与比喻迁移。",
          options: { fontFace: F.SANS, fontSize: 15, color: C.BODY },
        },
      ],
      {
        x: 0.80,
        y: 2.94,
        w: 4.02,
        h: 1.72,
        shape: pres.ShapeType.roundRect,
        rectRadius: 0.06,
        fill: { color: C.MIST },
        line: { color: C.MIST, width: 0 },
        margin: [18, 20, 18, 22],
        lineSpacingMultiple: 1.48,
        valign: "top",
        isTextBox: true,
      }
    );
    // (Bottom-left y: 4.80..7.10 intentionally kept clean for breathing whitespace)

    // Vertical divider hairline
    s.addShape(pres.ShapeType.line, {
      x: 5.14,
      y: 1.24,
      w: 0,
      h: 5.60,
      line: { color: C.LINE, width: 0.75 },
    });

    // Right 60% Column: 3 Hanging Rows (Icon + Anchor Term + Concise Body)
    const rows = [
      {
        idx: 1,
        icon: icons.book,
        term: "字音识记基点",
        termColor: C.PINE_TEAL,
        desc: "能自主预习，但“潭”“螺”音形及“西”部结构易混。",
      },
      {
        idx: 2,
        icon: icons.eye,
        term: "静态画面感知",
        termColor: C.PINE_TEAL,
        desc: "易直译字义，难悟“镜未磨”温润朦胧之感。",
      },
      {
        idx: 3,
        icon: icons.mountains,
        term: "比喻尺度断层",
        termColor: C.CINNABAR,
        desc: "难跨越八百里洞庭至银盘青螺的审美跨度。",
      },
    ];

    rows.forEach((r, i) => {
      const ry = 1.38 + i * 1.92;
      s.addShape(pres.ShapeType.ellipse, {
        objectName: `S2_R${r.idx}_Dot`,
        x: 5.54,
        y: ry + 0.14,
        w: 0.44,
        h: 0.44,
        fill: { color: i === 2 ? C.MIST_WARM : C.MIST },
        line: { color: i === 2 ? C.MIST_WARM : C.MIST, width: 0 },
      });
      s.addImage({
        objectName: `S2_R${r.idx}_Icon`,
        path: r.icon,
        x: 5.42,
        y: ry + 0.02,
        w: 0.50,
        h: 0.50,
      });
      s.addText(
        [{ text: r.term, options: { fontFace: F.SANS, fontSize: 19, bold: true, color: r.termColor } }],
        {
          objectName: `S2_R${r.idx}_Term`,
          x: 6.10,
          y: ry + 0.04,
          w: 1.95,
          h: 0.46,
          valign: "middle",
          margin: 0,
          isTextBox: true,
        }
      );
      s.addText(
        [{ text: r.desc, options: { fontFace: F.SANS, fontSize: 15.5, color: C.BODY } }],
        {
          objectName: `S2_R${r.idx}_Desc`,
          x: 8.12,
          y: ry + 0.02,
          w: 4.41,
          h: 1.04,
          lineSpacingMultiple: 1.45,
          valign: "top",
          margin: 0,
          isTextBox: true,
        }
      );
      if (i < 2) {
        s.addShape(pres.ShapeType.line, {
          objectName: `S2_R${r.idx}_Rule`,
          x: 5.42,
          y: ry + 1.46,
          w: 7.11,
          h: 0,
          line: { color: C.LINE, width: 0.75 },
        });
      }
    });

    s.addNotes(
      "【01 说教材与学情（约 2 分钟）】\n" +
      "首先看教材与学情。《望洞庭》编排在统编版四年级上册第六单元《古诗三首》之中，本单元围绕自然风光与山水情怀，核心语文要素正是“一边读一边想象画面”。刘禹锡此诗前两句写近观之湖月，后两句写遥望之山水，全诗无一“画”字却句句成画，是落实单元要素的绝佳载体。\n" +
      "再来精准把脉四年级学情，我梳理出三个真实卡点：第一，识字基点上，四年级学生虽有独立预习能力，但“潭（tán）”的前鼻音、“螺（luó）”的边音以及“潭”右上“西”字两竖内收的字形结构仍易混淆；第二，画面感知上，孩子能读懂水月相映的表面意思，却难以体会“镜未磨”里古铜镜般温润朦胧的光泽感；第三，也是最核心的审美思维断层——学生习惯线性直觉，很难瞬间把方圆八百里的浩瀚洞庭与案头“白银盘”、小小“一青螺”建立“以小见大”的比喻映射。找准这三大卡点，教学设计便有了靶向锚点。"
    );
  }

  // ==========================================================================
  // SLIDE 3: 02 素养目标与重难点破局 · 4% 微差 Bento 矩阵 + scale_pop 脉冲强调
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 1);

    s.addText(
      [
        {
          text: "四维素养固本，双支架破重难",
          options: { fontFace: F.SERIF, fontSize: 27, bold: true, color: C.PINE_TEAL },
        },
      ],
      { x: 0.80, y: 0.96, w: 11.73, h: 0.54, valign: "middle", margin: 0, isTextBox: true }
    );

    // Left Primary Bento: Four Core Literacy Objectives (balanced vertical rhythm, concise ~158 total slide chars)
    s.addText(
      [
        {
          text: "核心素养目标\n",
          options: { fontFace: F.SERIF, fontSize: 21, bold: true, color: C.PINE_TEAL, paraSpaceAfter: 24 },
        },
        {
          text: "01 文化自信    ",
          options: { fontFace: F.SANS, fontSize: 17.5, bold: true, color: C.QINGLUO },
        },
        {
          text: "涵泳秋月，体认山水韵。\n",
          options: { fontFace: F.SANS, fontSize: 16, color: C.BODY, paraSpaceAfter: 24 },
        },
        {
          text: "02 语言运用    ",
          options: { fontFace: F.SANS, fontSize: 17.5, bold: true, color: C.QINGLUO },
        },
        {
          text: "正音识字，品析和镜翠。\n",
          options: { fontFace: F.SANS, fontSize: 16, color: C.BODY, paraSpaceAfter: 24 },
        },
        {
          text: "03 思维能力    ",
          options: { fontFace: F.SANS, fontSize: 17.5, bold: true, color: C.QINGLUO },
        },
        {
          text: "建立实景银盘青螺映射。\n",
          options: { fontFace: F.SANS, fontSize: 16, color: C.BODY, paraSpaceAfter: 24 },
        },
        {
          text: "04 审美创造    ",
          options: { fontFace: F.SANS, fontSize: 17.5, bold: true, color: C.QINGLUO },
        },
        {
          text: "诵读成画，达悠远诗境。",
          options: { fontFace: F.SANS, fontSize: 16, color: C.BODY },
        },
      ],
      {
        objectName: "S3_Bento_Left",
        x: 0.80,
        y: 1.70,
        w: 6.45,
        h: 5.15,
        shape: pres.ShapeType.roundRect,
        rectRadius: 0.06,
        fill: { color: C.MIST },
        line: { color: C.MIST, width: 0 },
        margin: [34, 28, 28, 32],
        lineSpacingMultiple: 1.52,
        valign: "middle",
        isTextBox: true,
      }
    );

    // Right Top Bento: Teaching Focus (4% Qingluo green tint)
    s.addText(
      [
        {
          text: "◆ 教学重点 · 画面联结\n",
          options: { fontFace: F.SANS, fontSize: 19, bold: true, color: C.PINE_TEAL, paraSpaceAfter: 12 },
        },
        {
          text: "借长卷推入串联近观湖月与遥望山水。",
          options: { fontFace: F.SANS, fontSize: 16, color: C.BODY },
        },
      ],
      {
        objectName: "S3_Card_Focus",
        x: 7.49,
        y: 1.70,
        w: 5.04,
        h: 2.38,
        shape: pres.ShapeType.roundRect,
        rectRadius: 0.06,
        fill: { color: C.MIST_GREEN },
        line: { color: C.MIST_GREEN, width: 0 },
        margin: [32, 24, 24, 26],
        lineSpacingMultiple: 1.50,
        valign: "middle",
        isTextBox: true,
      }
    );

    // Right Bottom Bento: Teaching Difficulty (`S3_DiffCard` single-object for clean v3.5 `scale_pop`!)
    s.addText(
      [
        {
          text: "◆ 教学难点 · 奇喻迁移\n",
          options: { fontFace: F.SANS, fontSize: 19, bold: true, color: C.CINNABAR, paraSpaceAfter: 12 },
        },
        {
          text: "宋刻双页对照悟透以小见大之妙。",
          options: { fontFace: F.SANS, fontSize: 16, color: C.INK },
        },
      ],
      {
        objectName: "S3_DiffCard",
        x: 7.49,
        y: 4.30,
        w: 5.04,
        h: 2.55,
        shape: pres.ShapeType.roundRect,
        rectRadius: 0.06,
        fill: { color: C.MIST_WARM },
        line: { color: C.CINNABAR, width: 1.0 },
        margin: [32, 24, 24, 26],
        lineSpacingMultiple: 1.50,
        valign: "middle",
        isTextBox: true,
      }
    );

    s.addNotes(
      "【02 说素养目标与重难点破局（约 1.5 分钟）】\n" +
      "紧扣新课标核心素养要求，我制定了四维一体教学目标：文化自信上涵泳洞庭秋月，体认东方山水意蕴；语言运用上正音识字，紧扣“和、镜、翠”品词析句；思维能力上建立实景与“白银盘”“一青螺”的比喻映射；审美创造上实现诵读成画、情融于景。\n" +
      "基于上述目标，本课的教学重点在于借助关键词句展开画面想象，使静止文字在学生脑海里流动成画——我通过自研“青绿长卷跨页推入”破局；而教学难点则直指“以小见大”奇喻的思维迁移与体悟（此时轻按触发脉冲高亮难点卡）——我专门设计了“宋刻古籍双页对照＋银盘青螺意象图”，变抽象修辞为可视思维脚手架。"
    );
  }

  // ==========================================================================
  // SLIDE 4: 03 教学过程一：初读正音与连绵长卷入画 · 画中画立体实证
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 2);
    addLockedBottomWaveNav(s, pres, waveCurvePng, 1); // Active Stage 02: 02 入画观景

    // Left Picture-in-Picture Area (x: 0.80 .. 6.90)
    // Upper: S2 Mizige Literacy (16:9 exact)
    const mW = 4.25;
    const mH = Number((mW * s4MizigeThumb.aspect).toFixed(3));
    s.addImage({
      path: s4MizigeThumb.path,
      x: 0.80,
      y: 0.92,
      w: mW,
      h: mH,
    });

    // Lower: Seamless S3 + S4 Continuous Scroll Composite (32:9 exact)
    const scW = 6.28;
    const scH = Number((scW * s4SeamlessScroll.aspect).toFixed(3));
    s.addImage({
      path: s4SeamlessScroll.path,
      x: 0.80,
      y: 3.42,
      w: scW,
      h: scH,
    });

    // Scholarly Figure Caption (>= 14pt, zero AI self-brag!)
    s.addText(
      [
        {
          text: "图1：米字格字源支架与青绿长卷跨页推入设计",
          options: { fontFace: F.SANS, fontSize: 14, color: C.MUTED },
        },
      ],
      { x: 0.86, y: 5.50, w: 6.15, h: 0.36, align: "left", valign: "middle", margin: 0, isTextBox: true }
    );

    // Right Analytical Breakdown (x: 7.35 .. 12.53)
    s.addText(
      [
        {
          text: "字源稳基，长卷推入解意象",
          options: { fontFace: F.SERIF, fontSize: 24, bold: true, color: C.PINE_TEAL },
        },
      ],
      { x: 7.35, y: 0.96, w: 5.18, h: 0.52, valign: "middle", margin: 0, isTextBox: true }
    );

    const layers = [
      {
        idx: 1,
        head: "01 情境支架",
        body: "米字格固音形，长卷推入衔接近湖与远山。",
      },
      {
        idx: 2,
        head: "02 朗读梯度",
        body: "定准停连节奏，读出月夜静谧与山水翠色。",
      },
      {
        idx: 3,
        head: "03 生成评价",
        body: "据图说画面，即时点拨水色光泽与空间感。",
      },
    ];

    layers.forEach((lay, i) => {
      const ly = 1.72 + i * 1.48;
      s.addText(
        [
          {
            text: lay.head + "\n",
            options: { fontFace: F.SANS, fontSize: 18, bold: true, color: i === 0 ? C.CINNABAR : C.QINGLUO, paraSpaceAfter: 6 },
          },
          {
            text: lay.body,
            options: { fontFace: F.SANS, fontSize: 15, color: C.BODY },
          },
        ],
        {
          objectName: `S4_Layer${lay.idx}`,
          x: 7.35,
          y: ly,
          w: 5.18,
          h: 1.28,
          shape: pres.ShapeType.roundRect,
          rectRadius: 0.06,
          fill: { color: C.MIST },
          line: { color: C.MIST, width: 0 },
          margin: [14, 20, 14, 22],
          lineSpacingMultiple: 1.42,
          valign: "middle",
          isTextBox: true,
        }
      );
    });

    s.addNotes(
      "【03 教学过程一：初读知韵与长卷入画（约 2.5 分钟）】\n" +
      "下面重点汇报教学过程的前两个递进环节。请大家看屏幕左侧的配套课堂课件实证：\n" +
      "第一环节“初读知韵”，我把生字教学置于古帖米字格与四线三格情境中（指向图1上方），重点校正“潭”的前鼻音、“螺”的边音，并借助田字格线条示范“潭”字右上“西”两竖内收的笔势，夯实写字基础。\n" +
      "第二环节“入画观景”（底部山水波纹导航点亮“02 入画观景”），这是我为本课独创的“连绵青绿山水长卷跨页推入”设计（指向图1下方拼接长卷）。当课堂讲授“湖光秋月两相和，潭面无风镜未磨”时，屏幕下方呈现的是静谧的秋月湖水；当过渡到“遥望洞庭山水翠”时，随着 PowerPoint 平滑推入切换，右侧山腰与下一页峰峦、君山青螺在亚像素级无缝衔接！\n" +
      "在教法上分三层推进：情境支架解决空间转换，朗读梯度读出“镜未磨”之轻柔与“山水翠”之开阔，再借看图说画开展即时生成评价，让想象真正落地。"
    );
  }

  // ==========================================================================
  // SLIDE 5: 03 教学过程二：古籍跨页破奇喻与诗眼盲盒 · 顺学而导实证
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 2);
    addLockedBottomWaveNav(s, pres, waveCurvePng, 2); // Active Stage 03: 03 品喻悟情 (Morph glide!)

    // Left Picture-in-Picture Area (S5 Song Book + S6 Trigger Slips, staggered stereo shadow)
    const bW = 4.45;
    const bH = Number((bW * s5BookThumb.aspect).toFixed(3));
    s.addImage({
      path: s5BookThumb.path,
      x: 0.80,
      y: 0.96,
      w: bW,
      h: bH,
    });

    const slW = 4.45;
    const slH = Number((slW * s5SlipsThumb.aspect).toFixed(3));
    s.addImage({
      path: s5SlipsThumb.path,
      x: 2.38,
      y: 3.16,
      w: slW,
      h: slH,
    });

    s.addText(
      [
        {
          text: "图2：宋刻双页比喻支架与自由触发诗笺设计",
          options: { fontFace: F.SANS, fontSize: 14, color: C.MUTED },
        },
      ],
      { x: 0.86, y: 5.76, w: 6.15, h: 0.36, align: "left", valign: "middle", margin: 0, isTextBox: true }
    );

    // Right Cognitive & Interactive Analysis (x: 7.35 .. 12.53)
    s.addText(
      [
        {
          text: "图喻对照悟妙笔，盲盒触发顺学导",
          options: { fontFace: F.SERIF, fontSize: 23, bold: true, color: C.PINE_TEAL },
        },
      ],
      { x: 7.35, y: 0.96, w: 5.18, h: 0.52, valign: "middle", margin: 0, isTextBox: true }
    );

    // Module 1: Visualization of Metaphor ("以小见大")
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "S5_M1_Bg",
      x: 7.35,
      y: 1.72,
      w: 5.18,
      h: 2.02,
      rectRadius: 0.06,
      fill: { color: C.MIST_GREEN },
      line: { color: C.MIST_GREEN, width: 0 },
    });
    s.addImage({
      objectName: "S5_M1_Icon",
      path: icons.brain,
      x: 7.62,
      y: 1.98,
      w: 0.46,
      h: 0.46,
    });
    s.addText(
      [{ text: "以小见大思维径", options: { fontFace: F.SANS, fontSize: 18.5, bold: true, color: C.PINE_TEAL } }],
      { objectName: "S5_M1_Head", x: 8.20, y: 1.98, w: 4.10, h: 0.44, valign: "middle", margin: 0, isTextBox: true }
    );
    s.addText(
      [
        {
          text: "宋刻双页并置洞庭与银盘、君山与青螺，显化大景微缩之妙。",
          options: { fontFace: F.SANS, fontSize: 15, color: C.BODY },
        },
      ],
      {
        objectName: "S5_M1_Body",
        x: 7.62,
        y: 2.58,
        w: 4.68,
        h: 0.96,
        lineSpacingMultiple: 1.48,
        valign: "top",
        margin: 0,
        isTextBox: true,
      }
    );

    // Module 2: Nonlinear Student-Driven Trigger ("顺学而导")
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "S5_M2_Bg",
      x: 7.35,
      y: 3.96,
      w: 5.18,
      h: 2.02,
      rectRadius: 0.06,
      fill: { color: C.MIST_WARM },
      line: { color: C.MIST_WARM, width: 0 },
    });
    s.addImage({
      objectName: "S5_M2_Icon",
      path: icons.chats,
      x: 7.62,
      y: 4.22,
      w: 0.46,
      h: 0.46,
    });
    s.addText(
      [{ text: "诗眼盲盒顺学导", options: { fontFace: F.SANS, fontSize: 18.5, bold: true, color: C.CINNABAR } }],
      { objectName: "S5_M2_Head", x: 8.20, y: 4.22, w: 4.10, h: 0.44, valign: "middle", margin: 0, isTextBox: true }
    );
    s.addText(
      [
        {
          text: "“和、镜、翠”三枚诗笺支持自由序触发，依学情即时生成。",
          options: { fontFace: F.SANS, fontSize: 15, color: C.INK },
        },
      ],
      {
        objectName: "S5_M2_Body",
        x: 7.62,
        y: 4.82,
        w: 4.68,
        h: 0.96,
        lineSpacingMultiple: 1.48,
        valign: "top",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "【03 教学过程二：品喻悟情与寻踪成诵（约 2 分钟）】\n" +
      "伴随页面平滑推演，底部洞庭山水波纹导航自动推进到第三阶“品喻悟情”。这一板块着力突破本课教学难点。\n" +
      "首先看图2左上的宋刻古籍双页设计：左页以清雅水墨画出白银盘托青螺意象，右页通过箭头精准建立“洞庭湖面→白银盘”“翠绿君山→一青螺”的视觉对应，学生立刻惊叹：原来诗人把八百里浩瀚洞庭微缩成案头珍玩，这便是“以小见大”的匠心！\n" +
      "紧接着进入“寻踪成诵”环节，请看图2右下的三枚竹竿丝绦诗笺——“品「和」”“赏「镜」”“观「翠」”。在真实课堂中，学生的思维往往不是按老师预设的线性顺序展开的；因此我为三枚诗笺绑定了 PowerPoint 原生自由顺序触发器：学生先感悟到哪个诗眼，教师就轻触对应诗笺，下方赏析卡片随之柔和绽放，真正实现“以学定教、顺学而导”，水到渠成地达成配乐成诵。"
    );
  }

  // ==========================================================================
  // SLIDE 6: 04 动态生长宋风板书 × 教学评一致性三线量规表
  // ==========================================================================
  {
    const s = pres.addSlide();
    s.background = { color: C.WHITE };
    addLockedTopNav(s, pres, 3);

    s.addText(
      [
        {
          text: "宋风板书凝诗魂，三线量规评优",
          options: { fontFace: F.SERIF, fontSize: 27, bold: true, color: C.PINE_TEAL },
        },
      ],
      { x: 0.80, y: 0.96, w: 11.73, h: 0.54, valign: "middle", margin: 0, isTextBox: true }
    );

    // LEFT HALF: Deep Pine-Green Song Chalkboard Frame (x: 0.80, y: 1.72, w: 5.75, h: 5.10)
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.80,
      y: 1.72,
      w: 5.75,
      h: 5.10,
      rectRadius: 0.08,
      fill: { color: C.PINE_TEAL },
      line: { color: C.BOARD_FRAME, width: 2.2 },
    });
    // Inner fine gold frame
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.94,
      y: 1.86,
      w: 5.47,
      h: 4.82,
      rectRadius: 0.05,
      fill: { color: C.PINE_TEAL, transparency: 100 },
      line: { color: C.BOARD_FRAME, width: 0.75 },
    });

    // Chalkboard Growing Elements (`wipe_ltr` + `zoom_in` + `scale_pop` on Seal!)
    s.addText(
      [{ text: "望洞庭 · 刘禹锡", options: { fontFace: F.KAITI, fontSize: 24, bold: true, color: C.BOARD_TEXT } }],
      { objectName: "S6_Bb_Title", x: 1.24, y: 2.12, w: 4.85, h: 0.54, valign: "middle", margin: 0, isTextBox: true }
    );
    s.addText(
      [{ text: "湖光秋月 — 两相和(静)", options: { fontFace: F.KAITI, fontSize: 19.5, color: C.BOARD_GREEN } }],
      { objectName: "S6_Bb_Branch1", x: 1.28, y: 2.94, w: 4.85, h: 0.48, valign: "middle", margin: 0, isTextBox: true }
    );
    s.addText(
      [{ text: "潭面无风 — 镜未磨(柔)", options: { fontFace: F.KAITI, fontSize: 19.5, color: C.BOARD_GREEN } }],
      { objectName: "S6_Bb_Branch2", x: 1.28, y: 3.60, w: 4.85, h: 0.48, valign: "middle", margin: 0, isTextBox: true }
    );
    s.addText(
      [{ text: "白银盘里 — 一青螺(翠)", options: { fontFace: F.KAITI, fontSize: 19.5, color: C.BOARD_GOLD } }],
      { objectName: "S6_Bb_Branch3", x: 1.28, y: 4.26, w: 4.85, h: 0.48, valign: "middle", margin: 0, isTextBox: true }
    );
    s.addShape(pres.ShapeType.line, {
      objectName: "S6_Bb_Line",
      x: 1.28,
      y: 5.02,
      w: 4.75,
      h: 0,
      line: { color: C.BOARD_FRAME, width: 1.0, dashType: "dash" },
    });
    s.addText(
      [{ text: "以小见大 · 诗画交融", options: { fontFace: F.KAITI, fontSize: 21, bold: true, color: C.BOARD_TEXT } }],
      { objectName: "S6_Bb_Summary", x: 1.28, y: 5.34, w: 3.60, h: 0.56, valign: "middle", margin: 0, isTextBox: true }
    );
    // Single-object Cinnabar Seal PNG for `zoom_in` + `scale_pop`
    s.addImage({
      objectName: "S6_Seal",
      path: sealShihunPng,
      x: 5.06,
      y: 5.26,
      w: 0.88,
      h: 0.88,
    });

    // RIGHT HALF: Academic Three-Line Performance Evaluation Rubric Table (ZERO vertical rules!)
    // Underlying 4% Qingluo highlight column behind Col 3 ("★★★卓越")
    s.addShape(pres.ShapeType.rect, {
      x: 10.13,
      y: 1.72,
      w: 2.40,
      h: 3.44,
      fill: { color: C.MIST_GREEN },
      line: { color: C.MIST_GREEN, width: 0 },
    });

    const bNone = { type: "none" };
    const bTop = { type: "solid", color: C.PINE_TEAL, pt: 1.5 };
    const bHead = { type: "solid", color: C.PINE_TEAL, pt: 1.0 };
    const bDot = { type: "dash", color: C.LINE_MID, pt: 0.5 };
    const bBot = { type: "solid", color: C.PINE_TEAL, pt: 1.5 };

    const makeRubricRow = (dim, passDesc, excelDesc, isHeader, isLast) => {
      const topBorder = isHeader ? bTop : bNone;
      const botBorder = isHeader ? bHead : isLast ? bBot : bDot;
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
            margin: [10, 10, 10, 10],
            fontFace: F.SANS,
            fontSize: 15,
            bold: true,
            color: C.PINE_TEAL,
          },
        },
        {
          text: passDesc,
          options: {
            ...baseCell,
            align: "left",
            margin: [10, 12, 10, 10],
            fontFace: F.SANS,
            fontSize: 14,
            bold: isHeader,
            color: isHeader ? C.PINE_TEAL : C.BODY,
          },
        },
        {
          text: excelDesc,
          options: {
            ...baseCell,
            align: "left",
            margin: [10, 10, 10, 14],
            fontFace: F.SANS,
            fontSize: 14,
            bold: true,
            color: isHeader ? C.CINNABAR : C.PINE_TEAL,
          },
        },
      ];
    };

    s.addTable(
      [
        makeRubricRow("评价维度", "★达标", "★★★卓越", true, false),
        makeRubricRow("朗读节奏", "停连准确", "抑扬读出静美", false, false),
        makeRubricRow("意象品析", "说出比喻", "悟透微缩之妙", false, false),
        makeRubricRow("吟诵迁移", "熟读成诵", "配画吟诵传情", false, true),
      ],
      {
        x: 6.86,
        y: 1.72,
        w: 5.67,
        colW: [1.45, 1.82, 2.40],
        rowH: [0.68, 0.92, 0.92, 0.92],
      }
    );

    // Lower Reflection Quote Pillow (4% Xuan Mist + left cinnabar accent rule)
    s.addText(
      [
        {
          text: "以画入诗，顺学而导，守住语用与审美双根。",
          options: { fontFace: F.KAITI, fontSize: 17, color: C.INK },
        },
      ],
      {
        x: 6.86,
        y: 5.44,
        w: 5.67,
        h: 1.38,
        shape: pres.ShapeType.roundRect,
        rectRadius: 0.06,
        fill: { color: C.MIST },
        line: { color: C.MIST, width: 0 },
        margin: [18, 22, 18, 28],
        lineSpacingMultiple: 1.48,
        valign: "middle",
        isTextBox: true,
      }
    );
    s.addShape(pres.ShapeType.rect, {
      x: 6.86,
      y: 5.44,
      w: 0.08,
      h: 1.38,
      fill: { color: C.CINNABAR },
      line: { color: C.CINNABAR, width: 0 },
    });

    s.addNotes(
      "【04 板书设计与教学评一致性（约 1 分钟）】\n" +
      "最后汇报板书与评价设计。随着课堂生成，左半侧的宋风黑板框内依次动态生长出诗题与三组核心意象：湖光秋月之“静”、潭面无风之“柔”、白银青螺之“翠”，最终凝练为“以小见大·诗画交融”八字诗眼，加盖“诗魂”朱砂印章点睛。\n" +
      "右侧则是贯彻“教学评一致性”的三线表现性评价量规表：从“朗读节奏”“意象品析”“吟诵迁移”三个维度设立达标与卓越三星梯度，让学生在课前明标准、课中依标学、课后按标评。\n" +
      "总而言之，本课设计立足随课赋色与画境联动，守住了小学语文古诗教学的语用之根与审美之魂。我的说课到此结束，恳请各位评委老师批评指正！"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT ->", OUT_PPTX);

  execFileSync("python", [MOTION_KIT_PY, OUT_PPTX, "--spec-file", MOTION_SPEC], {
    stdio: "inherit",
  });
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
