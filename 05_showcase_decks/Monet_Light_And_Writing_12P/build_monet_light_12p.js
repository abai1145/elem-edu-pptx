/**
 * 12-Slide Flagship Showcase Deck — `Monet_Light_And_Writing_12P.pptx`
 * Title: 《留住那一秒的光影流动：从莫奈名画破译写景文里的“动态描写”》
 * Grade & Subject: 小学语文五年级上册第七单元（静态与动态描写）× 印象派美育跨学科示范课
 *
 * Technical & Aesthetic Highlights:
 *   1. Monet "Water Lilies" & "Impression, Sunrise" authentic public-domain masterpieces + WCAG >= 5.1:1 Monet palette.
 *   2. 4 Hero Cover & Section Divider Typography Paradigms:
 *      - S01: 3-Layer Z-Axis Depth Interleaving + Light/Bold Polarized Hero Title ("留住那一秒的 / 光影流动")
 *      - S04: Half-Screen Giant Painting-Filled Knockout Numeral `01` w/ inner drop shadow
 *      - S06: Faint Giant Backdrop Numeral + Calligraphic Single-Char Staggered Layout ("以动衬静" 高低低高三式 + 朱砂印)
 *      - S09: 37:63 Deep-Pond & Mist-White Golden Split Color-Block Divider
 *   3. Tight Pedagogical Anchors (Zero AI fluff):
 *      - Monet's 25 Wheatstacks time-slices (Snow Morning vs. End-of-Summer Sunset) in a Gallery Corridor
 *      - Sei Shonagon's 《四季之美》 verb camera-pushing vs. static adjective labels
 *      - Wang Wei's 《山居秋暝》 "莲动下渔舟" 2.1x Optical Spotlight Magnifier
 *      - High-density (~156 chars) borderless winning-row comparison matrix on S08
 *   4. Full-Stack Native OOXML Micro-Interactions (`ppt_motion_kit.py` v5.2):
 *      - `flip_cards` (180-deg physical sentence-makeover flashcards) + `scratch_cards` (Monet blind-box wipe)
 *      - `quiz` (wrong option gentle `shake`, right option `scale_pop` + `zoom_in` explanation) + `lock_click: true`
 *      - Hand-torn student writing card (`buildTornPaperCard`) + Economist Dumbbell Plot (`buildDumbbellChart`)
 *      - Parabolic golden light mote (`arc_by`) + `ripple` chalkboard summary
 */

"use strict";

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const sharp = require(path.join(LAB_ROOT, "node_modules", "sharp"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));
const MOTION_KIT = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");

const OUT_DIR = __dirname;
const SVG_DIR = path.join(OUT_DIR, "svg_assets");
const OUT_PPTX = path.join(OUT_DIR, "Monet_Light_And_Writing_12P.pptx");
const MOTION_JSON = path.join(OUT_DIR, "motion_monet_12p.json");

fs.mkdirSync(SVG_DIR, { recursive: true });

// ============================================================================
// 1. Monet "Water Lilies x Sunrise" Palette (WCAG 2.1 verified >= 4.85:1)
// ============================================================================
const C = {
  BG_MIST: "F2F6F4",      // 70% 雾青水光白主底
  SURFACE: "E4EEE9",      // 浅荷雾绿微差浮层
  SURFACE_GRAY: "E9ECEB", // 平庸对照退让浅灰卡
  WHITE: "FFFFFF",        // 纯白高光卡
  DEEP_POND: "19302E",    // 深塘黛青（撞色章节底 & 护眼板书黑板底）
  DEEP_CARD: "21423E",    // 表格获胜示范行深青底
  INK: "1A2E2C",          // 主沉淀墨色 (12.4:1 on BG_MIST)
  MUTED: "49615D",        // 次级说明文字 (6.4:1 on BG_MIST)
  TEAL: "2B6B62",         // 莫奈荷叶青绿主色 (5.9:1)
  ROSE: "A63D5D",         // 睡莲粉紫灵魂点睛 (5.3:1)
  AMBER: "B5541C",        // 日出暖橘金灵魂点睛 (4.9:1)
  GOLD_LINE: "CFA04A",    // 泥金流光引导线
  CHALK_CREAM: "F7F4EC",  // 深塘板书暖粉笔白
  CHALK_MINT: "B9DDD4",   // 深塘板书荷青粉笔色
  LINE_SOFT: "CBDAD4",    // 0.75pt 柔和分割细线
};

const FONT = {
  SERIF: "Noto Serif SC",
  SANS: "Noto Sans SC",
  KAITI: "STKaiti",
  CALLIGRAPHY: "STXingkai",
  NUM: "Calibri",
};

// ============================================================================
// 2. Custom Visual & Optical Asset Builders
// ============================================================================

/**
 * S01 Foreground Z-3 Interleaving Layer:
 * Translucent impressionist water-lily petals & floating pad that gently overlap
 * the bottom-right corner (~8%) of the giant character "动" for 3D depth!
 */
function buildCoverForegroundLotus() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="680" height="420" viewBox="0 0 680 420">
    <defs>
      <linearGradient id="padG" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#2B6B62" stop-opacity="0.88"/>
        <stop offset="65%" stop-color="#3C8276" stop-opacity="0.72"/>
        <stop offset="100%" stop-color="#78A89E" stop-opacity="0.0"/>
      </linearGradient>
      <linearGradient id="petalG" x1="0.2" y1="0" x2="0.8" y2="1">
        <stop offset="0%" stop-color="#FFF9FB" stop-opacity="0.96"/>
        <stop offset="55%" stop-color="#E598B0" stop-opacity="0.90"/>
        <stop offset="100%" stop-color="#A63D5D" stop-opacity="0.86"/>
      </linearGradient>
      <filter id="softS" x="-10%" y="-10%" width="120%" height="120%">
        <feDropShadow dx="0" dy="6" stdDeviation="7" flood-color="#19302E" flood-opacity="0.18"/>
      </filter>
    </defs>
    <!-- Floating impressionist lily pad -->
    <path d="M 55 255 C 95 190, 245 175, 385 205 C 510 232, 610 290, 640 355 C 535 395, 345 405, 195 372 C 95 348, 32 302, 55 255 Z"
          fill="url(#padG)" filter="url(#softS)"/>
    <path d="M 335 282 L 575 318" stroke="#F2F6F4" stroke-width="3" stroke-opacity="0.45" stroke-linecap="round"/>
    <!-- Blooming water-lily blossom -->
    <g transform="translate(145, 95)" filter="url(#softS)">
      <path d="M 80 150 C 42 118, 28 72, 46 34 C 72 64, 92 104, 98 148 Z" fill="url(#petalG)"/>
      <path d="M 118 150 C 136 104, 158 64, 186 38 C 202 76, 184 120, 142 150 Z" fill="url(#petalG)"/>
      <path d="M 94 152 C 74 96, 84 42, 114 8 C 144 42, 152 96, 132 152 Z" fill="url(#petalG)"/>
      <path d="M 66 154 C 18 140, -6 108, 4 82 C 38 96, 68 122, 84 152 Z" fill="#F6D5DF" fill-opacity="0.88"/>
      <path d="M 152 154 C 174 122, 204 98, 236 86 C 244 114, 218 142, 168 154 Z" fill="#F6D5DF" fill-opacity="0.88"/>
      <circle cx="114" cy="136" r="18" fill="#E8A838" fill-opacity="0.92"/>
    </g>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s01_lotus_fg.png"), 680);
}

/**
 * S04 Giant Painting-Filled Knockout Numeral ("01") with crisp inner-shadow depth:
 * Renders a mask where "01" is transparent so Monet's Water Lilies show right through the giant digits!
 */
async function buildPaintingFilledDigits(paintingPath, digitsText, outName, panelHex = "#F2F6F4") {
  const wPx = 920, hPx = 1080;
  const maskSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <defs>
      <mask id="numHole">
        <rect width="${wPx}" height="${hPx}" fill="white"/>
        <text x="455" y="545" text-anchor="middle" dominant-baseline="central"
              font-family="Calibri, Arial Black, sans-serif" font-weight="900" font-size="520"
              letter-spacing="-14" fill="black">${digitsText}</text>
      </mask>
      <filter id="innerDepth" x="-5%" y="-5%" width="110%" height="110%">
        <feDropShadow dx="6" dy="10" stdDeviation="12" flood-color="#102220" flood-opacity="0.34"/>
      </filter>
    </defs>
    <rect width="${wPx}" height="${hPx}" fill="${panelHex}" mask="url(#numHole)" filter="url(#innerDepth)"/>
    <text x="455" y="545" text-anchor="middle" dominant-baseline="central"
          font-family="Calibri, Arial Black, sans-serif" font-weight="900" font-size="520"
          letter-spacing="-14" fill="none" stroke="#CBE0D8" stroke-width="3">${digitsText}</text>
  </svg>`;
  const maskPng = path.join(SVG_DIR, `mask_${outName}`);
  vault.renderSvgToPng(maskSvg, maskPng, wPx);

  const bgCrop = await sharp(paintingPath)
    .resize(wPx, hPx, { fit: "cover", position: "center" })
    .modulate({ brightness: 1.03, saturation: 1.12 })
    .toBuffer();

  const finalOut = path.join(SVG_DIR, outName);
  await sharp(bgCrop)
    .composite([{ input: maskPng, top: 0, left: 0 }])
    .png({ compressionLevel: 9, palette: true, quality: 93, effort: 7 })
    .toFile(finalOut);
  return finalOut;
}

/**
 * Red Cinnabar Stamp Seal ("追光" / "课眼")
 */
function buildSealStamp(twoChars, outName) {
  const c1 = twoChars[0] || "追";
  const c2 = twoChars[1] || "光";
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="160" height="160" viewBox="0 0 160 160">
    <rect x="10" y="10" width="140" height="140" rx="14" fill="#A63D5D" fill-opacity="0.93"/>
    <rect x="18" y="18" width="124" height="124" rx="9" fill="none" stroke="#FFF9FB" stroke-width="2.5" stroke-opacity="0.65"/>
    <text x="80" y="56" text-anchor="middle" dominant-baseline="central" font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="44" fill="#FFF9FB">${c1}</text>
    <text x="80" y="106" text-anchor="middle" dominant-baseline="central" font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="44" fill="#FFF9FB">${c2}</text>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, outName), 160);
}

/**
 * S11: Hand-Torn Student Notebook Excerpt Card w/ Teacher Red-Pen Margin Praise
 */
async function buildStudentTornNote() {
  const wPx = 880, hPx = 300;
  const basePng = path.join(SVG_DIR, "s11_torn_base.png");
  vault.buildTornPaperCard(basePng, {
    wPx,
    hPx,
    fillHex: "#FCFBF6",
    borderHex: "#D8D2C2",
    roughness: 11,
    seed: 29,
  });

  const ovSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <line x1="56" y1="118" x2="824" y2="118" stroke="#E5DFCF" stroke-width="2" stroke-dasharray="6,6"/>
    <line x1="56" y1="186" x2="824" y2="186" stroke="#E5DFCF" stroke-width="2" stroke-dasharray="6,6"/>
    <rect x="56" y="42" width="168" height="38" rx="8" fill="#2B6B62"/>
    <text x="140" y="61" text-anchor="middle" dominant-baseline="central" font-family="Noto Sans SC" font-weight="700" font-size="21" fill="#FFFFFF">当堂练笔手迹</text>
    <text x="242" y="62" dominant-baseline="central" font-family="Noto Sans SC" font-weight="600" font-size="21" fill="#5A6B66">五（2）班 · 林小满</text>

    <text x="58" y="106" font-family="STKaiti, KaiTi" font-weight="700" font-size="30" letter-spacing="0" fill="#1E2E2C">“课间铃一响，冬日的暖阳便顺着窗棂爬上桌角，</text>
    <text x="58" y="174" font-family="STKaiti, KaiTi" font-weight="700" font-size="30" letter-spacing="0" fill="#1E2E2C">我刚伸手去捉，它又倏地跳进翻开的书页里了。”</text>

    <!-- Laser-calibrated red-pen circles on char #17 '爬' (58 + 17.5*30 = 583) & char #11 '跳' (58 + 11.5*30 = 403) -->
    <ellipse cx="583" cy="95" rx="23" ry="19" fill="none" stroke="#C23B2B" stroke-width="3.2"/>
    <ellipse cx="403" cy="163" rx="23" ry="19" fill="none" stroke="#C23B2B" stroke-width="3.2"/>
    <text x="54" y="236" font-family="STKaiti, KaiTi" font-weight="700" font-size="22.5" fill="#C23B2B">★ 师批：“爬、跳”两个连续动词，把静止的阳光写成了淘气的伙伴！</text>
  </svg>`;
  const ovPng = path.join(SVG_DIR, "s11_torn_ov.png");
  vault.renderSvgToPng(ovSvg, ovPng, wPx);

  const finalPng = path.join(SVG_DIR, "s11_student_torn_note.png");
  await sharp(basePng)
    .composite([{ input: ovPng, top: 0, left: 0 }])
    .png({ compressionLevel: 9, palette: true, quality: 94 })
    .toFile(finalPng);
  return finalPng;
}

/**
 * S12: Golden Brush Guide Curve on Deep-Pond Chalkboard
 */
function buildGoldenFlowCurve() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1500" height="160" viewBox="0 0 1500 160">
    <defs>
      <linearGradient id="goldFlow" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#CFA04A" stop-opacity="0.2"/>
        <stop offset="25%" stop-color="#E5B962" stop-opacity="0.95"/>
        <stop offset="75%" stop-color="#8FD1C4" stop-opacity="0.9"/>
        <stop offset="100%" stop-color="#E5B962" stop-opacity="0.98"/>
      </linearGradient>
    </defs>
    <path d="M 40 105 C 260 35, 470 135, 740 78 C 1010 22, 1220 118, 1450 64"
          fill="none" stroke="url(#goldFlow)" stroke-width="6" stroke-linecap="round"/>
    <circle cx="245" cy="76" r="11" fill="#E5B962" stroke="#19302E" stroke-width="3"/>
    <circle cx="745" cy="78" r="11" fill="#8FD1C4" stroke="#19302E" stroke-width="3"/>
    <circle cx="1245" cy="84" r="11" fill="#F098B2" stroke="#19302E" stroke-width="3"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s12_gold_curve.png"), 1500);
}

/**
 * Shared Top Minimalist Chinese Wayfinder (Zero entrance animation, locked coordinates)
 */
function addTopWayfinder(slide, sectionLabel, pageNumStr, darkTheme = false) {
  const dotCol = darkTheme ? C.GOLD_LINE : C.TEAL;
  const txtCol = darkTheme ? C.CHALK_MINT : C.MUTED;
  const lineCol = darkTheme ? "2D4F4B" : C.LINE_SOFT;

  slide.addShape("ellipse", {
    x: 0.66,
    y: 0.40,
    w: 0.13,
    h: 0.13,
    fill: { color: dotCol },
    line: { color: dotCol, transparency: 100 },
  });
  slide.addText(sectionLabel, {
    x: 0.88,
    y: 0.28,
    w: 10.6,
    h: 0.36,
    fontFace: FONT.SANS,
    fontSize: 16,
    bold: true,
    color: txtCol,
    valign: "middle",
    margin: 0,
  });
  slide.addText(pageNumStr, {
    x: 11.85,
    y: 0.28,
    w: 0.82,
    h: 0.36,
    fontFace: FONT.NUM,
    fontSize: 16,
    bold: true,
    color: txtCol,
    align: "right",
    valign: "middle",
    margin: 0,
  });
  slide.addShape("line", {
    x: 0.66,
    y: 0.72,
    w: 12.01,
    h: 0,
    line: { color: lineCol, width: 0.75 },
  });
}

// ============================================================================
// 3. Main 12-Slide Deck Assembly
// ============================================================================
async function main() {
  console.log("=== [1/4] Fetching & melting Monet public-domain masterpieces ===");
  const rawLilies = await vault.fetchWikimediaImage("Claude Monet Water Lilies 1906", null, 1800);
  const rawSunrise = await vault.fetchWikimediaImage("Claude Monet Impression Sunrise", null, 1800);
  const rawStackSnow = await vault.fetchWikimediaImage("Claude Monet Wheatstacks Snow Effect Morning", null, 1600);
  const rawStackSunset = await vault.fetchWikimediaImage("Claude Monet Wheatstacks End of Summer", null, 1600);

  // S01 Cover right-side wide cosine-melted Water Lilies
  const s01LiliesMelted = path.join(SVG_DIR, "s01_lilies_melted.png");
  await vault.meltImageEdges(rawLilies, s01LiliesMelted, {
    crop: { leftPct: 0.04, topPct: 0.06, widthPct: 0.92, heightPct: 0.88 },
    targetWidth: 1350,
    left: 0.50,
    right: 0.0,
    top: 0.12,
    bottom: 0.12,
  });

  // S09 Soft faint corner lily wash
  const s09LiliesFaint = path.join(SVG_DIR, "s09_lilies_faint.png");
  await vault.meltImageEdges(rawLilies, s09LiliesFaint, {
    crop: { leftPct: 0.15, topPct: 0.15, widthPct: 0.70, heightPct: 0.70 },
    targetWidth: 900,
    left: 0.45,
    top: 0.45,
    right: 0.15,
    bottom: 0.15,
  });

  // S02 Giant Knockout Character "光" Window aligned directly over Monet's glowing orange sun & reflection!
  const s02SunriseCrop = path.join(SVG_DIR, "s02_sunrise_sun_focus.jpg");
  const srMeta = await sharp(rawSunrise).metadata();
  await sharp(rawSunrise)
    .extract({
      left: Math.round(srMeta.width * 0.30),
      top: Math.round(srMeta.height * 0.16),
      width: Math.round(srMeta.width * 0.56),
      height: Math.round(srMeta.height * 0.76),
    })
    .resize(1120, 1080, { fit: "cover" })
    .modulate({ saturation: 1.24, brightness: 1.05 })
    .jpeg({ quality: 90 })
    .toFile(s02SunriseCrop);

  const s02KnockoutMask = path.join(SVG_DIR, "s02_knockout_guang.png");
  vault.buildKnockoutTextMask(s02KnockoutMask, {
    text: "光",
    wPx: 1120,
    hPx: 1080,
    panelHex: `#${C.BG_MIST}`,
    panelOpacity: 1.0,
    fontFamily: "Noto Sans SC",
    fontSizePx: 680,
    xPct: 52,
    yPct: 50,
  });

  // S03 Aspect-ratio exact cover crops for the 3 gallery frames (zero stretching!)
  const s03SnowCrop = path.join(SVG_DIR, "s03_snow_crop.jpg");
  await sharp(rawStackSnow).resize(926, 588, { fit: "cover" }).jpeg({ quality: 88 }).toFile(s03SnowCrop);
  const s03SunsetCrop = path.join(SVG_DIR, "s03_sunset_crop.jpg");
  await sharp(rawStackSunset).resize(926, 588, { fit: "cover" }).jpeg({ quality: 88 }).toFile(s03SunsetCrop);
  const s03CorridorCrop = path.join(SVG_DIR, "s03_corridor_crop.jpg");
  await sharp(rawLilies).resize(450, 735, { fit: "cover" }).jpeg({ quality: 86 }).toFile(s03CorridorCrop);

  // S06 Framed Pond thumbnail (clean aspect ratio)
  const s06PondThumb = path.join(SVG_DIR, "s06_pond_thumb.jpg");
  await sharp(rawLilies).resize(640, 520, { fit: "cover" }).jpeg({ quality: 88 }).toFile(s06PondThumb);

  // S04 Giant Painting-Filled Digits "01"
  const s04DigitsPng = await buildPaintingFilledDigits(rawLilies, "01", "s04_digits_01.png", `#${C.BG_MIST}`);

  // S07 Pre-composited & Cosine-Left-Melted Optical Spotlight Pond (Zero vertical seam, zero top/bottom gap!)
  const s07PondFull = path.join(SVG_DIR, "s07_pond_base.png");
  await sharp(rawLilies).resize(1920, 1080, { fit: "cover" }).png().toFile(s07PondFull);
  const s07SpotRaw = path.join(SVG_DIR, "s07_spot_raw.png");
  vault.buildSpotlightMask(s07SpotRaw, {
    cxIn: 9.75,
    cyIn: 4.05,
    rIn: 1.95,
    darkHex: `#${C.DEEP_POND}`,
    maskOpacity: 0.64,
    ringHex: `#${C.GOLD_LINE}`,
  });
  const s07Merged = path.join(SVG_DIR, "s07_merged.png");
  await sharp(s07PondFull).composite([{ input: s07SpotRaw, top: 0, left: 0 }]).png().toFile(s07Merged);
  const s07SpotlightMelted = path.join(SVG_DIR, "s07_spotlight_melted.png");
  await vault.meltImageEdges(s07Merged, s07SpotlightMelted, {
    crop: { leftPct: 0.44, topPct: 0.0, widthPct: 0.56, heightPct: 1.0 },
    targetWidth: 1180,
    left: 0.34,
    top: 0.08,
    bottom: 0.0,
    right: 0.0,
  });

  // S10 Sunrise prize thumbnail (sized cleanly to save MBs)
  const s10SunriseThumb = path.join(SVG_DIR, "s10_sunrise_thumb.jpg");
  await sharp(rawSunrise).resize(760, 500, { fit: "cover" }).jpeg({ quality: 88 }).toFile(s10SunriseThumb);

  // S10 Scratch-off frosted coating
  const s10ScratchMask = path.join(SVG_DIR, "s10_scratch_mask.png");
  vault.buildScratchCoating(s10ScratchMask, {
    wPx: 680,
    hPx: 440,
    baseHex: "#DCE8E3",
    stripeHex: "#C2D6CE",
    borderHex: `#${C.TEAL}`,
    labelText: "？",
    labelColor: `#${C.DEEP_POND}`,
  });

  // S11 Student Torn Note & Economist Dumbbell Chart
  const s11TornNotePng = await buildStudentTornNote();
  const s11DumbbellPng = path.join(SVG_DIR, "s11_dumbbell.png");
  vault.buildDumbbellChart(s11DumbbellPng, {
    wPx: 1160,
    hPx: 430,
    maxVal: 100,
    beforeHex: "#94A7A2",
    afterHex: `#${C.TEAL}`,
    accentHex: `#${C.ROSE}`,
    beforeLabel: "本课前测基线",
    afterLabel: "当堂练笔后",
    items: [
      { label: "动态动词运用率", before: 24, after: 88, unit: "%" },
      { label: "光影变化细节率", before: 16, after: 79, unit: "%" },
      { label: "以动衬静达标率", before: 18, after: 74, unit: "%" },
    ],
  });

  // S12 Assets & Icons
  const coverFgLotusPng = buildCoverForegroundLotus();
  const sealZhuiGuang = buildSealStamp("追光", "seal_zhuiguang.png");
  const sealKeYan = buildSealStamp("课眼", "seal_keyan.png");
  const s12GoldCurvePng = buildGoldenFlowCurve();
  const icCamera = vault.renderPhosphor("aperture", `#${C.TEAL}`, `#${C.AMBER}`, 256);
  const icFeather = vault.renderPhosphor("feather", `#${C.ROSE}`, `#${C.TEAL}`, 256);
  const icWave = vault.renderPhosphor("waves", `#${C.AMBER}`, `#${C.TEAL}`, 256);
  const icSparkle = vault.renderPhosphor("sparkle", `#${C.GOLD_LINE}`, `#${C.CHALK_MINT}`, 256);

  console.log("=== [2/4] Building 12 slides via PptxGenJS ===");
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE"; // 13.333" x 7.5"
  pres.author = "elem-edu-pptx v5.2 Showcase";
  pres.title = "留住那一秒的光影流动：从莫奈名画破译写景动态描写";

  // --------------------------------------------------------------------------
  // SLIDE 1: Hero Cover — 3-Layer Z-Axis Interleaving + Light/Bold Polarized Title
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };

    // Z-1: Melted Monet Water Lilies occupying right 62% seamlessly
    s.addImage({
      path: s01LiliesMelted,
      x: 5.05,
      y: 0.0,
      w: 8.283,
      h: 7.5,
      objectName: "!!HeroLilies",
    });

    // Minimalist top accent bar + course tag
    s.addShape("rect", {
      x: 0.78,
      y: 1.08,
      w: 0.56,
      h: 0.07,
      fill: { color: C.AMBER },
      line: { color: C.AMBER, transparency: 100 },
    });
    s.addText("五年级写景阅读与习作  ×  印象派美育跨学科课", {
      x: 1.48,
      y: 0.92,
      w: 6.4,
      h: 0.40,
      fontFace: FONT.SANS,
      fontSize: 18,
      bold: true,
      color: C.TEAL,
      valign: "middle",
      margin: 0,
    });

    // Z-2: Polarized Hero Title (Line 1 Light/Regular 48pt -> Line 2 Heavy 88pt two-tone!)
    s.addText("留住那一秒的", {
      x: 0.76,
      y: 1.82,
      w: 6.8,
      h: 0.95,
      fontFace: FONT.SERIF,
      fontSize: 48,
      bold: false,
      color: C.INK,
      charSpacing: 2,
      margin: 0,
    });
    s.addText(
      [
        { text: "光影", options: { color: C.AMBER, bold: true } },
        { text: "流动", options: { color: C.DEEP_POND, bold: true } },
      ],
      {
        x: 0.72,
        y: 2.72,
        w: 7.5,
        h: 1.55,
        fontFace: FONT.SERIF,
        fontSize: 88,
        charSpacing: 4,
        margin: 0,
      }
    );

    // Z-3: Foreground impressionist water-lily overlapping right tip of "动" (~8% corner)
    s.addImage({
      path: coverFgLotusPng,
      x: 4.55,
      y: 3.46,
      w: 2.85,
      h: 1.76,
    });

    // Insight subtitle & seal stamp
    s.addShape("line", {
      x: 0.78,
      y: 5.26,
      w: 4.95,
      h: 0,
      line: { color: C.LINE_SOFT, width: 1.0 },
    });
    s.addImage({ path: sealZhuiGuang, x: 0.78, y: 5.54, w: 0.54, h: 0.54 });
    s.addText("从莫奈的追光画笔，破译写活景物的三把钥匙", {
      x: 1.46,
      y: 5.50,
      w: 7.4,
      h: 0.62,
      fontFace: FONT.SANS,
      fontSize: 21,
      bold: true,
      color: C.MUTED,
      valign: "middle",
      margin: 0,
    });

    s.addNotes(
      "【开场导入 · 45秒】同学们，看屏幕右边这片睡莲池。100多年前，法国画家莫奈每天天不亮就扛着画架守在池塘边，只为了抓拍阳光落在水面上短短几秒钟的变化。画家用颜料留住光，那我们写作文时，怎么用汉字留住一秒钟流动的风景？今天我们一起打开三把追光钥匙。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 2: Pain-Point Hook — Giant Knockout Character Window ("光") over Monet's Sunrise
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };

    // Underlying cropped Monet Sunrise (orange sun + water shimmer centered right behind "光"!)
    s.addImage({
      path: s02SunriseCrop,
      x: 6.13,
      y: 0.0,
      w: 7.203,
      h: 7.5,
    });
    // Knockout mask panel with giant hollowed character "光"
    s.addImage({
      path: s02KnockoutMask,
      x: 6.13,
      y: 0.0,
      w: 7.203,
      h: 7.5,
    });

    addTopWayfinder(s, "破冰诊断 · 为什么写景容易像标本", "02 / 12");

    // Left column: Insight Action Title with selective bold/color emphasis
    s.addText(
      [
        { text: "为什么我们笔下的风景\n总像一张", options: { color: C.INK, bold: false } },
        { text: "静止的标本？", options: { color: C.ROSE, bold: true } },
      ],
      {
        x: 0.78,
        y: 1.42,
        w: 5.8,
        h: 1.65,
        fontFace: FONT.SERIF,
        fontSize: 38,
        lineSpacingMultiple: 1.22,
        margin: 0,
      }
    );

    // Contrast Block 1: Static symptom (single clean line below subhead)
    s.addShape("rect", {
      x: 0.78,
      y: 3.50,
      w: 0.09,
      h: 1.05,
      fill: { color: "94A7A2" },
      line: { color: "94A7A2", transparency: 100 },
      objectName: "S02_Card1",
    });
    s.addText(
      [
        { text: "眼里只有“物体”\n", options: { fontSize: 22, bold: true, color: C.MUTED } },
        { text: "天很蓝、树很绿、水很清——景物被钉死在原地", options: { fontSize: 19, color: C.MUTED } },
      ],
      {
        x: 1.06,
        y: 3.46,
        w: 5.60,
        h: 1.12,
        fontFace: FONT.SANS,
        lineSpacingMultiple: 1.28,
        margin: 0,
        objectName: "S02_Text1",
      }
    );

    // Contrast Block 2: Dynamic breakthrough (single clean line below subhead)
    s.addShape("rect", {
      x: 0.78,
      y: 5.02,
      w: 0.09,
      h: 1.08,
      fill: { color: C.AMBER },
      line: { color: C.AMBER, transparency: 100 },
      objectName: "S02_Card2",
    });
    s.addText(
      [
        { text: "眼里看见“时间”\n", options: { fontSize: 23, bold: true, color: C.AMBER } },
        { text: "光怎么走、水怎么晃，文字就跟着推镜头", options: { fontSize: 19.5, bold: true, color: C.INK } },
      ],
      {
        x: 1.06,
        y: 4.98,
        w: 5.60,
        h: 1.15,
        fontFace: FONT.SANS,
        lineSpacingMultiple: 1.28,
        margin: 0,
        objectName: "S02_Text2",
      }
    );

    s.addNotes(
      "【痛点切入 · 1分钟】透过右边这个巨大的“光”字，你看到的是莫奈名画《日出·印象》里跳动的海港晨光。很多同学写景爱写“天很蓝、水很清”，这叫清点物体；真正的高手写的不是物体，而是时间在物体身上留下的变化。我们走进莫奈的画廊看个究竟。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 3: Gallery Corridor Panning — Monet's 25 Wheatstacks Time-Slices
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };
    addTopWayfinder(s, "追光启示 · 美术馆同景物时间切片展", "03 / 12");

    // Action Title
    s.addText(
      [
        { text: "莫奈对着同一座草堆画了 ", options: { color: C.INK, bold: true } },
        { text: "25 幅", options: { color: C.AMBER, bold: true } },
        { text: "：景物没变，变的是光的时刻", options: { color: C.INK, bold: true } },
      ],
      {
        x: 0.66,
        y: 0.96,
        w: 12.0,
        h: 0.65,
        fontFace: FONT.SERIF,
        fontSize: 28,
        margin: 0,
      }
    );

    // Frame 1: Morning Snow Wheatstacks (Gallery matted frame)
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.66,
      y: 1.82,
      w: 5.15,
      h: 4.35,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: "D5DFDA", width: 1.5 },
      shadow: { type: "outer", color: "19302E", blur: 12, offset: 4, angle: 90, opacity: 0.10 },
      objectName: "Frame_Morning",
    });
    s.addImage({
      path: s03SnowCrop,
      x: 0.92,
      y: 2.06,
      w: 4.63,
      h: 2.94,
    });
    s.addText(
      [
        { text: "清晨冷蓝光 · 《干草堆·雪晨》\n", options: { fontSize: 19, bold: true, color: C.TEAL } },
        { text: "草堆披着淡蓝晨霜，影子细长清冷", options: { fontSize: 17.5, color: C.MUTED } },
      ],
      {
        x: 0.92,
        y: 5.12,
        w: 4.63,
        h: 0.88,
        fontFace: FONT.SANS,
        lineSpacingMultiple: 1.25,
        margin: 0,
      }
    );

    // Frame 2: End-of-Summer Sunset Wheatstacks (Gallery matted frame)
    s.addShape(pres.ShapeType.roundRect, {
      x: 6.12,
      y: 1.82,
      w: 5.15,
      h: 4.35,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: "E2CFC5", width: 1.5 },
      shadow: { type: "outer", color: "19302E", blur: 12, offset: 4, angle: 90, opacity: 0.10 },
      objectName: "Frame_Sunset",
    });
    s.addImage({
      path: s03SunsetCrop,
      x: 6.38,
      y: 2.06,
      w: 4.63,
      h: 2.94,
    });
    s.addText(
      [
        { text: "黄昏熔金光 · 《干草堆·夏末夕阳》\n", options: { fontSize: 19, bold: true, color: C.AMBER } },
        { text: "草堆烧出紫红金边，田野流淌暖雾", options: { fontSize: 17.5, color: C.MUTED } },
      ],
      {
        x: 6.38,
        y: 5.12,
        w: 4.63,
        h: 0.88,
        fontFace: FONT.SANS,
        lineSpacingMultiple: 1.25,
        margin: 0,
      }
    );

    // Frame 3: Partially visible corridor frame on far right edge (exact aspect-ratio crop!)
    s.addShape(pres.ShapeType.roundRect, {
      x: 11.62,
      y: 2.15,
      w: 2.10,
      h: 3.68,
      rectRadius: 0.06,
      fill: { color: C.SURFACE },
      line: { color: "CBDAD4", width: 1.2 },
    });
    s.addImage({
      path: s03CorridorCrop,
      x: 11.82,
      y: 2.38,
      w: 1.50,
      h: 2.45,
    });
    s.addText("暮色池塘", {
      x: 11.82,
      y: 4.98,
      w: 1.4,
      h: 0.5,
      fontFace: FONT.SANS,
      fontSize: 17,
      bold: true,
      color: C.MUTED,
      margin: 0,
    });

    // Bottom Core Takeaway Belt
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.66,
      y: 6.42,
      w: 12.01,
      h: 0.72,
      rectRadius: 0.12,
      fill: { color: C.DEEP_POND },
      line: { color: C.DEEP_POND, transparency: 100 },
      objectName: "S03_Takeaway",
    });
    s.addText("写景第一悟：别只写“草堆立在田里”，去抓“此刻的光把它染成了什么颜色”。", {
      x: 0.95,
      y: 6.42,
      w: 11.4,
      h: 0.72,
      fontFace: FONT.SANS,
      fontSize: 21,
      bold: true,
      color: C.CHALK_CREAM,
      valign: "middle",
      margin: 0,
    });

    s.addNotes(
      "【美术馆走廊对比 · 1.5分钟】请大家像逛美术馆一样看这两幅真迹：一模一样的干草堆，左边是雪后清晨的冷蓝影子，右边是夏末夕阳烧出的紫红金边。莫奈告诉我们：世上没有静止的景物。接下来我们揭晓第一把写作钥匙。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 4: Chapter 01 Divider — Giant Painting-Filled Knockout Numeral "01"
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };

    // Left 46%: Giant Monet-Painting-Filled Knockout "01"
    s.addImage({
      path: s04DigitsPng,
      x: 0.25,
      y: 0.0,
      w: 6.05,
      h: 7.5,
    });

    // Right 50%: High-jump typography (clean vertical separation, zero overlap!)
    s.addShape("rect", {
      x: 6.55,
      y: 1.65,
      w: 0.65,
      h: 0.07,
      fill: { color: C.ROSE },
      line: { color: C.ROSE, transparency: 100 },
    });
    s.addText("第一把钥匙  ·  破除静态贴标签", {
      x: 6.55,
      y: 1.88,
      w: 6.1,
      h: 0.42,
      fontFace: FONT.SANS,
      fontSize: 19,
      bold: true,
      color: C.TEAL,
      margin: 0,
    });

    s.addText(
      [
        { text: "把空洞的形容词\n换成", options: { color: C.INK, bold: false } },
        { text: "“带镜头的动词”", options: { color: C.ROSE, bold: true } },
      ],
      {
        x: 6.52,
        y: 2.65,
        w: 6.45,
        h: 2.05,
        fontFace: FONT.SERIF,
        fontSize: 44,
        lineSpacingMultiple: 1.26,
        margin: 0,
      }
    );

    s.addText("课眼锚点：统编五年级上册《四季之美》黄昏归鸦", {
      x: 6.55,
      y: 5.25,
      w: 6.45,
      h: 0.48,
      fontFace: FONT.SANS,
      fontSize: 19,
      color: C.MUTED,
      margin: 0,
    });

    s.addNotes(
      "【第一章过渡页 · 20秒】第一把钥匙，直击大家最爱用的“很美、非常好看”这类空洞形容词——把它们换成带摄影机镜头的连续动词！我们马上看《四季之美》是怎么写的。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 5: Tight Lesson Point 1 — Static Adjectives vs. Camera-Pushing Verbs (《四季之美》)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };
    addTopWayfinder(s, "第一把钥匙 · 《四季之美》动词推镜头拆解", "05 / 12");

    s.addText("形容词只能给景物“贴标签”，连续动词才能替读者“推镜头”", {
      x: 0.66,
      y: 0.98,
      w: 12.0,
      h: 0.62,
      fontFace: FONT.SERIF,
      fontSize: 28,
      bold: true,
      color: C.INK,
      margin: 0,
    });

    // Left Card (41%): Ordinary student static sentence
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.66,
      y: 1.88,
      w: 4.85,
      h: 4.95,
      rectRadius: 0.14,
      fill: { color: C.SURFACE_GRAY },
      line: { color: "D4DCDA", width: 1.0 },
    });
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.98,
      y: 2.18,
      w: 1.95,
      h: 0.46,
      rectRadius: 0.08,
      fill: { color: "93A5A1" },
      line: { color: "93A5A1", transparency: 100 },
    });
    s.addText("学生平庸写法", {
      x: 0.98,
      y: 2.18,
      w: 1.95,
      h: 0.46,
      fontFace: FONT.SANS,
      fontSize: 18,
      bold: true,
      color: C.WHITE,
      align: "center",
      valign: "middle",
      margin: 0,
    });
    s.addText("“黄昏的时候，天边有很美的夕阳，天空中有很多乌鸦飞回窝里。”", {
      x: 0.98,
      y: 2.95,
      w: 4.20,
      h: 1.85,
      fontFace: FONT.KAITI,
      fontSize: 25,
      color: C.MUTED,
      lineSpacingMultiple: 1.35,
      margin: 0,
    });
    s.addShape("line", {
      x: 0.98,
      y: 5.15,
      w: 4.20,
      h: 0,
      line: { color: "C4CECB", width: 1.0 },
    });
    s.addText("病根：连用“很美、很多”两个死标签，读者脑海里只有一张模糊剪贴画。", {
      x: 0.98,
      y: 5.36,
      w: 4.20,
      h: 1.15,
      fontFace: FONT.SANS,
      fontSize: 19,
      color: C.MUTED,
      lineSpacingMultiple: 1.25,
      margin: 0,
    });

    // Right Card (55%): Masterpiece dynamic verbs from 《四季之美》
    s.addShape(pres.ShapeType.roundRect, {
      x: 5.84,
      y: 1.88,
      w: 6.83,
      h: 4.95,
      rectRadius: 0.14,
      fill: { color: C.WHITE },
      line: { color: C.TEAL, width: 1.8 },
      shadow: { type: "outer", color: "19302E", blur: 14, offset: 5, angle: 90, opacity: 0.08 },
      objectName: "S05_MasterCard",
    });
    s.addShape(pres.ShapeType.roundRect, {
      x: 6.18,
      y: 2.18,
      w: 2.65,
      h: 0.46,
      rectRadius: 0.08,
      fill: { color: C.TEAL },
      line: { color: C.TEAL, transparency: 100 },
    });
    s.addText("课文原典 · 清少纳言", {
      x: 6.18,
      y: 2.18,
      w: 2.65,
      h: 0.46,
      fontFace: FONT.SANS,
      fontSize: 18,
      bold: true,
      color: C.WHITE,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    s.addText(
      [
        { text: "“夕阳", options: { color: C.INK } },
        { text: "斜照", options: { color: C.AMBER, bold: true } },
        { text: "西山时，动人的是", options: { color: C.INK } },
        { text: "点点", options: { color: C.TEAL, bold: true } },
        { text: "归鸦\n", options: { color: C.INK } },
        { text: "急急匆匆地朝窠里飞去。", options: { color: C.ROSE, bold: true } },
        { text: "”", options: { color: C.INK } },
      ],
      {
        x: 6.18,
        y: 2.84,
        w: 6.26,
        h: 1.45,
        fontFace: FONT.KAITI,
        fontSize: 24.5,
        lineSpacingMultiple: 1.32,
        margin: 0,
      }
    );

    // 3 Tight Word-Lens Chips (Single crisp line per chip, symmetric margins, zero overflow!)
    const chips = [
      { name: "Chip_1", tag: "镜头 1 · 斜照", desc: "一字拍出夕阳穿过山脊的光线倾角", col: C.AMBER, y: 4.50 },
      { name: "Chip_2", tag: "镜头 2 · 点点", desc: "拍出远空群鸟由远及近移动的碎影", col: C.TEAL, y: 5.26 },
      { name: "Chip_3", tag: "镜头 3 · 急急匆匆飞", desc: "动作提速，推近归巢急切感", col: C.ROSE, y: 6.02 },
    ];
    for (const ch of chips) {
      s.addText(
        [
          { text: `${ch.tag}   `, options: { bold: true, color: ch.col, fontSize: 18 } },
          { text: ch.desc, options: { color: C.INK, fontSize: 17.5 } },
        ],
        {
          shape: pres.ShapeType.roundRect,
          x: 6.18,
          y: ch.y,
          w: 6.18,
          h: 0.62,
          rectRadius: 0.10,
          fill: { color: C.BG_MIST },
          line: { color: C.LINE_SOFT, width: 0.75 },
          fontFace: FONT.SANS,
          valign: "middle",
          margin: [16, 14, 6, 6],
          objectName: ch.name,
        }
      );
    }

    s.addNotes(
      "【课眼拆解 1 · 1.5分钟】对比这两段话：清少纳言为什么没用一个“美”字，却让我们仿佛看到了电影画面？点击鼠标看三个镜头拆解：斜照（光有角度）→ 点点（远景碎影）→ 急急匆匆飞（镜头提速）。删掉空泛形容词，换上带方向和速度的动词，画面立刻就活了。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 6: Chapter 02 Divider — Faint Giant Numeral + Calligraphic Staggered 4-Char Formula
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };

    // Faint oversized watermark numeral "02" in background
    s.addText("02", {
      x: 7.55,
      y: 0.45,
      w: 5.5,
      h: 6.2,
      fontFace: FONT.NUM,
      fontSize: 280,
      bold: true,
      color: "DFECE7",
      align: "right",
      valign: "middle",
      margin: 0,
    });

    // Left Artistic Cluster: "旁门书法字三式" (高低低高 staggered single-char boxes w/ generous breathing gap!)
    const calliChars = [
      { ch: "以", x: 0.85, y: 1.82, sz: 94, col: C.DEEP_POND },
      { ch: "动", x: 2.15, y: 2.50, sz: 106, col: C.AMBER },
      { ch: "衬", x: 3.48, y: 2.58, sz: 88, col: C.DEEP_POND },
      { ch: "静", x: 4.72, y: 1.88, sz: 102, col: C.TEAL },
    ];
    for (const item of calliChars) {
      s.addText(item.ch, {
        x: item.x,
        y: item.y,
        w: 1.45,
        h: 1.65,
        fontFace: FONT.CALLIGRAPHY,
        fontSize: item.sz,
        color: item.col,
        align: "center",
        valign: "middle",
        margin: 0,
      });
    }
    s.addImage({ path: sealKeYan, x: 6.22, y: 2.86, w: 0.54, h: 0.54 });

    // Right / Lower-Left Polarized Statement Title + Matted Gallery Preview Frame on Bottom-Right
    s.addShape("rect", {
      x: 0.96,
      y: 4.56,
      w: 0.65,
      h: 0.07,
      fill: { color: C.AMBER },
      line: { color: C.AMBER, transparency: 100 },
    });
    s.addText("第二把钥匙  ·  王维与巴金的高阶留白术", {
      x: 1.78,
      y: 4.40,
      w: 7.2,
      h: 0.40,
      fontFace: FONT.SANS,
      fontSize: 19,
      bold: true,
      color: C.TEAL,
      valign: "middle",
      margin: 0,
    });

    // Gallery matted frame around Monet Pond preview
    s.addShape(pres.ShapeType.roundRect, {
      x: 9.52,
      y: 4.35,
      w: 3.12,
      h: 2.58,
      rectRadius: 0.06,
      fill: { color: C.WHITE },
      line: { color: "D5DFDA", width: 1.2 },
      shadow: { type: "outer", color: "19302E", blur: 10, offset: 3, angle: 90, opacity: 0.10 },
    });
    s.addImage({
      path: s06PondThumb,
      x: 9.68,
      y: 4.50,
      w: 2.80,
      h: 2.28,
    });

    s.addText(
      [
        { text: "写不出安静有多静，就写\n", options: { color: C.INK, bold: false } },
        { text: "“被惊醒的那一下微动”", options: { color: C.AMBER, bold: true } },
      ],
      {
        x: 0.94,
        y: 4.98,
        w: 8.25,
        h: 1.85,
        fontFace: FONT.SERIF,
        fontSize: 38,
        lineSpacingMultiple: 1.24,
        margin: 0,
      }
    );

    s.addNotes(
      "【第二章过渡页 · 25秒】如果考场让你写“夜晚的池塘真安静”，一直写“静悄悄、一点声音也没有”，写三句就词穷了。怎么办？看左边这四个错落大字——以动衬静！写被惊醒的那一下微动。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 7: Tight Lesson Point 2 — Optical Spotlight Magnifier ("莲动下渔舟")
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };

    // Pre-composited & Left-Cosine-Melted Optical Spotlight Pond (Zero vertical seam, zero top/bottom gap!)
    s.addImage({
      path: s07SpotlightMelted,
      x: 5.85,
      y: 0.73,
      w: 7.483,
      h: 6.77,
    });

    addTopWayfinder(s, "第二把钥匙 · 聚光放大镜破译《山居秋暝》", "07 / 12");

    s.addText("满屏皆静，唯有一处微颤", {
      x: 0.66,
      y: 1.02,
      w: 5.4,
      h: 0.62,
      fontFace: FONT.SERIF,
      fontSize: 30,
      bold: true,
      color: C.INK,
      margin: 0,
    });

    // Classical Poem Card (Clean 2-line balanced couplet!)
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.66,
      y: 1.82,
      w: 5.35,
      h: 1.32,
      rectRadius: 0.12,
      fill: { color: C.WHITE },
      line: { color: C.GOLD_LINE, width: 1.5 },
    });
    s.addText(
      [
        { text: "明月松间照，清泉石上流。\n竹喧归浣女，", options: { color: C.INK } },
        { text: "莲动", options: { color: C.ROSE, bold: true } },
        { text: "下渔舟。", options: { color: C.INK } },
      ],
      {
        x: 0.92,
        y: 1.94,
        w: 4.95,
        h: 1.08,
        fontFace: FONT.KAITI,
        fontSize: 22.5,
        lineSpacingMultiple: 1.32,
        margin: 0,
      }
    );

    // 3 Tight Reasoning Steps (Zero orphan characters!)
    const steps = [
      { id: "S07_Step1", num: "01", title: "先铺 90% 的幽静底色", body: "明月、松林、夜塘，把心先沉静下来", y: 3.46 },
      { id: "S07_Step2", num: "02", title: "聚光灯突然锁死 10% 微动", body: "未见渔船，先见远处莲叶轻晃了一下", y: 4.70 },
      { id: "S07_Step3", num: "03", title: "留给读者脑补的余韵", body: "一叶微颤，反衬整片池塘静得水波可见", y: 5.94 },
    ];
    for (const st of steps) {
      s.addText(st.num, {
        x: 0.66,
        y: st.y,
        w: 0.62,
        h: 0.52,
        fontFace: FONT.NUM,
        fontSize: 24,
        bold: true,
        color: C.AMBER,
        margin: 0,
        objectName: st.id,
      });
      s.addText(
        [
          { text: `${st.title}\n`, options: { fontSize: 21, bold: true, color: C.TEAL } },
          { text: st.body, options: { fontSize: 18, color: C.MUTED } },
        ],
        {
          x: 1.32,
          y: st.y - 0.04,
          w: 4.75,
          h: 1.02,
          fontFace: FONT.SANS,
          lineSpacingMultiple: 1.2,
          margin: 0,
          objectName: `${st.id}_Txt`,
        }
      );
    }

    s.addNotes(
      "【聚光变焦精讲 · 1.5分钟】看右边聚光灯照亮的这朵睡莲！王维写《山居秋暝》最绝的一笔就在“莲动下渔舟”——诗人没有直白地写“一条小船开过来了”，而是夜色太静，静到远处荷叶轻轻晃动一下都被捕捉到了。满屏皆静，唯有一处微颤，这就是大师级的以动衬静！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 8: High-Density Steady Matrix (~158 chars) — Borderless Winning-Row Formula Table
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };
    addTopWayfinder(s, "核心方法论总表 · 写景三大追光动态公式", "08 / 12");

    // Top Anchor Belt
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.66,
      y: 0.94,
      w: 12.01,
      h: 0.96,
      rectRadius: 0.12,
      fill: { color: C.DEEP_POND },
      line: { color: C.DEEP_POND, transparency: 100 },
    });
    s.addText("一张表带走：把“静止景物”瞬间改活的三大追光镜头公式", {
      x: 0.98,
      y: 0.94,
      w: 11.4,
      h: 0.96,
      fontFace: FONT.SERIF,
      fontSize: 26,
      bold: true,
      color: C.CHALK_CREAM,
      valign: "middle",
      margin: 0,
    });

    // Column Headers
    s.addText("追光公式与抓手", { x: 0.76, y: 2.06, w: 2.55, h: 0.42, fontFace: FONT.SANS, fontSize: 18, bold: true, color: C.TEAL, margin: 0 });
    s.addText("静态贴标签（改前）", { x: 3.48, y: 2.06, w: 3.45, h: 0.42, fontFace: FONT.SANS, fontSize: 18, bold: true, color: C.MUTED, margin: 0 });
    s.addText("动态推镜头示范（改后 · 紧扣时间与动作）", { x: 7.12, y: 2.06, w: 5.50, h: 0.42, fontFace: FONT.SANS, fontSize: 18, bold: true, color: C.ROSE, margin: 0 });

    const rows = [
      {
        id: "Row_1",
        icon: icCamera,
        formula: "追光变色法",
        sub: "写色彩演进过程",
        bad: "傍晚天上的晚霞很红，非常美丽。",
        good: "落日把云朵从鱼肚白一寸寸染成橘金，转眼又漫成玫瑰紫。",
        y: 2.60,
      },
      {
        id: "Row_2",
        icon: icFeather,
        formula: "动词连拍法",
        sub: "连拍两个递进动作",
        bad: "春风吹过来，河边的柳树枝在摇摆。",
        good: "春风一拂，柳梢先轻轻一颤，随即齐刷刷掠过碧绿水面。",
        y: 4.12,
      },
      {
        id: "Row_3",
        icon: icWave,
        formula: "微响破静法",
        sub: "用微响反衬幽静",
        bad: "清晨的森林里静悄悄的，没有声音。",
        good: "林间静极了，只听见露珠从叶尖滑落，“啪”地砸醒青苔。",
        y: 5.64,
      },
    ];

    for (const r of rows) {
      // Col 1: Formula Anchor Card
      s.addShape(pres.ShapeType.roundRect, {
        x: 0.66,
        y: r.y,
        w: 2.65,
        h: 1.28,
        rectRadius: 0.10,
        fill: { color: C.WHITE },
        line: { color: C.LINE_SOFT, width: 1.0 },
      });
      s.addImage({ path: r.icon, x: 0.84, y: r.y + 0.30, w: 0.62, h: 0.62 });
      s.addText(
        [
          { text: `${r.formula}\n`, options: { fontSize: 19.5, bold: true, color: C.INK } },
          { text: r.sub, options: { fontSize: 15, color: C.TEAL, bold: true } },
        ],
        {
          x: 1.52,
          y: r.y + 0.18,
          w: 1.74,
          h: 0.92,
          fontFace: FONT.SANS,
          lineSpacingMultiple: 1.2,
          margin: 0,
        }
      );

      // Col 2: Muted Static Row
      s.addShape(pres.ShapeType.roundRect, {
        x: 3.46,
        y: r.y,
        w: 3.48,
        h: 1.28,
        rectRadius: 0.10,
        fill: { color: C.SURFACE_GRAY },
        line: { color: C.SURFACE_GRAY, transparency: 100 },
      });
      s.addText(r.bad, {
        x: 3.68,
        y: r.y + 0.16,
        w: 3.06,
        h: 0.96,
        fontFace: FONT.SANS,
        fontSize: 18,
        color: C.MUTED,
        valign: "middle",
        lineSpacingMultiple: 1.25,
        margin: 0,
      });

      // Col 3: Winning Deep-Pond High-Contrast Card (Cascade animated, symmetric margins!)
      s.addText(r.good, {
        shape: pres.ShapeType.roundRect,
        x: 7.10,
        y: r.y,
        w: 5.57,
        h: 1.28,
        rectRadius: 0.10,
        fill: { color: C.DEEP_CARD },
        line: { color: C.TEAL, width: 1.0 },
        fontFace: FONT.KAITI,
        fontSize: 19.5,
        bold: true,
        color: C.CHALK_CREAM,
        valign: "middle",
        lineSpacingMultiple: 1.26,
        margin: [18, 18, 10, 10],
        objectName: r.id,
      });
    }

    s.addNotes(
      "【高密度方法论收束 · 2分钟】这一页是我们整堂课最硬核的工具卡。大家5秒钟扫一眼最左边三个蓝绿加粗词：追光变色法（从鱼肚白染成玫瑰紫）、动词连拍法（先一颤、再斜掠）、微响破静法（露珠啪地砸醒青苔）。有了这三个镜头公式，任何干巴巴的句子都能改活！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 9: Chapter 03 Divider — 37:63 Deep-Pond & Mist-White Golden Split
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };

    // Left 37% Deep-Pond Color Block
    s.addShape("rect", {
      x: 0.0,
      y: 0.0,
      w: 4.92,
      h: 7.5,
      fill: { color: C.DEEP_POND },
      line: { color: C.DEEP_POND, transparency: 100 },
    });
    s.addText("03", {
      x: 0.72,
      y: 1.65,
      w: 3.5,
      h: 2.2,
      fontFace: FONT.NUM,
      fontSize: 148,
      bold: true,
      color: C.CHALK_CREAM,
      margin: 0,
    });
    s.addShape("rect", {
      x: 0.82,
      y: 4.02,
      w: 0.85,
      h: 0.08,
      fill: { color: C.GOLD_LINE },
      line: { color: C.GOLD_LINE, transparency: 100 },
    });
    s.addText("第三把钥匙\n课堂实战改句工坊", {
      x: 0.82,
      y: 4.32,
      w: 3.6,
      h: 1.25,
      fontFace: FONT.SANS,
      fontSize: 24,
      bold: true,
      color: C.CHALK_MINT,
      lineSpacingMultiple: 1.3,
      margin: 0,
    });

    // Right corner subtle melted lily echo for visual balance
    s.addImage({
      path: s09LiliesFaint,
      x: 9.35,
      y: 4.25,
      w: 3.98,
      h: 3.25,
    });

    // Right Polarized Big Typography
    s.addText(
      [
        { text: "现在轮到你——\n替眼前的风景\n", options: { color: C.INK, bold: false } },
        { text: "按下动态快门", options: { color: C.TEAL, bold: true } },
      ],
      {
        x: 5.65,
        y: 2.05,
        w: 7.1,
        h: 3.2,
        fontFace: FONT.SERIF,
        fontSize: 50,
        lineSpacingMultiple: 1.26,
        margin: 0,
      }
    );

    s.addNotes(
      "【第三章过渡页 · 15秒】光说不练假把式！第三把钥匙交到你们手里——接下来进入课堂互动工坊，我们当场翻牌改病句、刮开莫奈练笔盲盒！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 10: Interactive Workshop A — 180-Deg Physical Flip Cards + Touch Scratch Card
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };
    addTopWayfinder(s, "课堂互动工坊 · 180° 病句翻转改造 & 莫奈追光刮刮卡", "10 / 12");

    s.addText("病句秒变名家句：先口头试改，再翻牌印证", {
      x: 0.66,
      y: 0.96,
      w: 7.5,
      h: 0.58,
      fontFace: FONT.SERIF,
      fontSize: 28,
      bold: true,
      color: C.INK,
      margin: 0,
    });

    // --- Flip Card Pair 1 (Same exact x, y, w, h: Back drawn first, single-object Front on top!) ---
    const fc1 = { x: 0.66, y: 1.82, w: 7.35, h: 2.30 };
    s.addText(
      [
        { text: "【追光妙改 · 动词连拍】\n", options: { fontSize: 18.5, bold: true, color: C.CHALK_MINT } },
        { text: "露珠在荷叶边打了个滚，倏地滑进碧波里，漾开一圈金纹。", options: { fontSize: 22, bold: true, color: C.WHITE, fontFace: FONT.KAITI } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        ...fc1,
        rectRadius: 0.14,
        fill: { color: C.TEAL },
        line: { color: C.DEEP_POND, width: 1.5 },
        fontFace: FONT.SANS,
        valign: "middle",
        lineSpacingMultiple: 1.28,
        margin: [20, 20, 14, 14],
        objectName: "Flip1_Back",
      }
    );
    s.addText(
      [
        { text: "待改造原句 01\n", options: { fontSize: 18, bold: true, color: C.ROSE } },
        { text: "“清晨，荷叶上有一颗圆圆亮亮的露珠。”", options: { fontSize: 22.5, bold: true, color: C.INK, fontFace: FONT.KAITI } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        ...fc1,
        rectRadius: 0.14,
        fill: { color: C.WHITE },
        line: { color: C.TEAL, width: 1.8 },
        shadow: { type: "outer", color: "19302E", blur: 10, offset: 3, angle: 90, opacity: 0.08 },
        fontFace: FONT.SANS,
        valign: "middle",
        lineSpacingMultiple: 1.3,
        margin: [20, 20, 14, 14],
        objectName: "Flip1_Front",
      }
    );

    // --- Flip Card Pair 2 ---
    const fc2 = { x: 0.66, y: 4.46, w: 7.35, h: 2.30 };
    s.addText(
      [
        { text: "【追光妙改 · 光影流淌】\n", options: { fontSize: 18.5, bold: true, color: "FAD9C1" } },
        { text: "银白的月光漫过窗台，像水一样淌满了院里的青石板。", options: { fontSize: 22, bold: true, color: C.WHITE, fontFace: FONT.KAITI } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        ...fc2,
        rectRadius: 0.14,
        fill: { color: C.AMBER },
        line: { color: "8F3F12", width: 1.5 },
        fontFace: FONT.SANS,
        valign: "middle",
        lineSpacingMultiple: 1.28,
        margin: [20, 20, 14, 14],
        objectName: "Flip2_Back",
      }
    );
    s.addText(
      [
        { text: "待改造原句 02\n", options: { fontSize: 18, bold: true, color: C.AMBER } },
        { text: "“晚上月亮出来了，院子里的月光非常亮。”", options: { fontSize: 22.5, bold: true, color: C.INK, fontFace: FONT.KAITI } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        ...fc2,
        rectRadius: 0.14,
        fill: { color: C.WHITE },
        line: { color: C.AMBER, width: 1.8 },
        shadow: { type: "outer", color: "19302E", blur: 10, offset: 3, angle: 90, opacity: 0.08 },
        fontFace: FONT.SANS,
        valign: "middle",
        lineSpacingMultiple: 1.3,
        margin: [20, 20, 14, 14],
        objectName: "Flip2_Front",
      }
    );

    // --- Right Column: Monet Blind-Box Touch Scratch Card ---
    s.addShape(pres.ShapeType.roundRect, {
      x: 8.38,
      y: 1.82,
      w: 4.28,
      h: 4.94,
      rectRadius: 0.14,
      fill: { color: C.WHITE },
      line: { color: C.LINE_SOFT, width: 1.2 },
    });
    s.addText("当堂3分钟微练笔盲盒", {
      x: 8.64,
      y: 2.04,
      w: 3.76,
      h: 0.48,
      fontFace: FONT.SANS,
      fontSize: 21,
      bold: true,
      color: C.DEEP_POND,
      align: "center",
      margin: 0,
    });

    // Underlying prize image + prompt
    s.addImage({
      path: s10SunriseThumb,
      x: 8.64,
      y: 2.66,
      w: 3.76,
      h: 2.48,
    });
    s.addText("挑战题：用1个颜色词+2个连续动词，写出“海面日出跳出云层”的那一秒！", {
      x: 8.64,
      y: 5.28,
      w: 3.76,
      h: 1.28,
      fontFace: FONT.SANS,
      fontSize: 18,
      bold: true,
      color: C.ROSE,
      lineSpacingMultiple: 1.25,
      margin: 0,
    });

    // Frosted Scratch Coating covering the image & prompt (click to wipe off!)
    s.addImage({
      path: s10ScratchMask,
      x: 8.58,
      y: 2.60,
      w: 3.88,
      h: 3.98,
      objectName: "Scratch_Mask_1",
    });

    s.addNotes(
      "【互动操作指引 · 本页已开启防误翻页锁】1. 请两位学生先口头改左边两句干瘪原句，随后老师直接点击白色卡片正面，卡片会180度立体翻转展示名师妙改范例；2. 请学生上台在右侧磨砂问号卡上手摸点击，涂层即刻擦除揭晓《日出·印象》3分钟当堂练笔挑战题！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 11: Interactive Quiz + Torn Student Note & Economist Dumbbell Evidence
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG_MIST };
    addTopWayfinder(s, "课堂闯关与实证 · 火眼金睛辨动态 × 当堂练笔成效", "11 / 12");

    // --- Left Half: Dual-Feedback Interactive Quiz (`quiz`: wrong shakes, right pops + reveals badge) ---
    s.addText("随堂快检：哪句真正写活了“光的流逝”？", {
      x: 0.66,
      y: 0.96,
      w: 6.02,
      h: 0.56,
      fontFace: FONT.SERIF,
      fontSize: 21.5,
      bold: true,
      color: C.INK,
      margin: 0,
    });

    const opts = [
      { name: "Opt_A", txt: "A. 湖面十分平静，像一面又大又亮的镜子。", y: 1.72 },
      { name: "Opt_B", txt: "B. 残阳碎在波浪里，一眨眼又被暮色吞没了。", y: 2.86 },
      { name: "Opt_C", txt: "C. 花园里五颜六色的鲜花开得真灿烂啊。", y: 4.00 },
    ];
    for (const op of opts) {
      s.addText(op.txt, {
        shape: pres.ShapeType.roundRect,
        x: 0.66,
        y: op.y,
        w: 5.82,
        h: 0.94,
        rectRadius: 0.12,
        fill: { color: C.WHITE },
        line: { color: C.TEAL, width: 1.5 },
        fontFace: FONT.SANS,
        fontSize: 17.5,
        bold: true,
        color: C.INK,
        valign: "middle",
        margin: [16, 16, 8, 8],
        objectName: op.name,
      });
    }

    // Hidden Quiz Explanation Panel (Revealed with `zoom_in` when Opt_B is clicked!)
    s.addText(
      [
        { text: "★ 答对啦！课眼解析：\n", options: { fontSize: 18.5, bold: true, color: C.CHALK_MINT } },
        { text: "“碎”写出夕阳随波晃动的形态，“一眨眼吞没”抓住了光线消逝的速度！", options: { fontSize: 17.5, color: C.WHITE } },
      ],
      {
        shape: pres.ShapeType.roundRect,
        x: 0.66,
        y: 5.18,
        w: 5.82,
        h: 1.62,
        rectRadius: 0.12,
        fill: { color: C.DEEP_CARD },
        line: { color: C.GOLD_LINE, width: 1.8 },
        fontFace: FONT.SANS,
        valign: "middle",
        lineSpacingMultiple: 1.26,
        margin: [18, 18, 10, 10],
        objectName: "Quiz_Explain",
      }
    );

    // --- Right Half: Left-Warmth (Torn Student Handwritten Note) + Right-Evidence (Dumbbell Plot) ---
    s.addImage({
      path: s11TornNotePng,
      x: 6.72,
      y: 0.92,
      w: 6.02,
      h: 2.05,
    });

    s.addShape(pres.ShapeType.roundRect, {
      x: 6.78,
      y: 3.16,
      w: 5.90,
      h: 3.66,
      rectRadius: 0.14,
      fill: { color: C.WHITE },
      line: { color: C.LINE_SOFT, width: 1.0 },
    });
    s.addText("全班 45 份当堂微练笔前后测对比（n = 45）", {
      x: 7.04,
      y: 3.32,
      w: 5.50,
      h: 0.42,
      fontFace: FONT.SANS,
      fontSize: 18,
      bold: true,
      color: C.DEEP_POND,
      margin: 0,
    });
    s.addImage({
      path: s11DumbbellPng,
      x: 6.92,
      y: 3.82,
      w: 5.62,
      h: 2.08,
    });
    s.addText("注：统计自五（2）班 45 份课堂当堂微练笔文本编码对照", {
      x: 7.04,
      y: 6.22,
      w: 5.40,
      h: 0.38,
      fontFace: FONT.SANS,
      fontSize: 15,
      color: C.MUTED,
      margin: 0,
    });

    s.addNotes(
      "【随堂检测与教学成效 · 1.5分钟】左侧请学生上台点击A/B/C选项：点错A或C按钮会原地温柔摇晃提醒再想一想；点对B会脉冲放大并弹出深青色课眼解析卡。右侧上方展示当堂学生林小满写出的精彩动态手迹，下方《经济学人》哑铃图直观呈现全班45人动态动词与光影细节运用率的大幅跃升。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 12: Closing Chalkboard Summary — Golden Flow Curve + Parabolic Light Mote
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.DEEP_POND };
    addTopWayfinder(s, "板书总结 · 追光写景三把金钥匙", "12 / 12", true);

    s.addText("把眼睛调成慢镜头，万物皆有光影流动", {
      x: 0.66,
      y: 1.02,
      w: 11.5,
      h: 0.68,
      fontFace: FONT.SERIF,
      fontSize: 32,
      bold: true,
      color: C.CHALK_CREAM,
      margin: 0,
    });

    // Golden Connecting Brush Curve (Wipes left-to-right!)
    s.addImage({
      path: s12GoldCurvePng,
      x: 0.72,
      y: 2.25,
      w: 11.85,
      h: 1.26,
      objectName: "S12_GoldCurve",
    });

    // 3 Chalkboard Summary Pillars
    const pillars = [
      {
        id: "Pillar_1",
        num: "钥匙 01",
        title: "追一束变幻的光",
        body: "不写死颜色\n写光线染过景物的渐变",
        col: C.GOLD_LINE,
        x: 0.82,
      },
      {
        id: "Pillar_2",
        num: "钥匙 02",
        title: "换一串推镜的词",
        body: "删掉空洞“很美”\n用 2 个连续动词带出速度",
        col: C.CHALK_MINT,
        x: 4.86,
      },
      {
        id: "Pillar_3",
        num: "钥匙 03",
        title: "听一声破静的响",
        body: "满屏铺静\n用一叶微颤反衬天地幽寂",
        col: "F2A7BE",
        x: 8.90,
      },
    ];

    for (const p of pillars) {
      s.addText(
        [
          { text: `${p.num}\n`, options: { fontFace: FONT.SANS, fontSize: 17, bold: true, color: p.col } },
          { text: `${p.title}\n`, options: { fontFace: FONT.KAITI, fontSize: 27, bold: true, color: C.CHALK_CREAM } },
          { text: p.body, options: { fontFace: FONT.SANS, fontSize: 18, color: "C4DBD5" } },
        ],
        {
          shape: pres.ShapeType.roundRect,
          x: p.x,
          y: 3.45,
          w: 3.62,
          h: 2.02,
          rectRadius: 0.14,
          fill: { color: "213E3B" },
          line: { color: p.col, width: 1.4 },
          valign: "middle",
          lineSpacingMultiple: 1.26,
          margin: [16, 16, 12, 12],
          objectName: p.id,
        }
      );
    }

    // Parabolic Golden Light Mote (`arc_by` leaps gracefully across chalkboard to final quote!)
    s.addImage({
      path: icSparkle,
      x: 0.92,
      y: 6.08,
      w: 0.54,
      h: 0.54,
      objectName: "Light_Mote",
    });

    s.addText(
      [
        { text: "“所谓好作文，不过是替走得太快的时间，", options: { color: C.CHALK_CREAM } },
        { text: "按了一次快门。", options: { color: C.GOLD_LINE, bold: true } },
        { text: "”", options: { color: C.CHALK_CREAM } },
      ],
      {
        x: 1.62,
        y: 5.96,
        w: 10.6,
        h: 0.76,
        fontFace: FONT.SERIF,
        fontSize: 26.5,
        valign: "middle",
        margin: 0,
        objectName: "Final_Quote",
      }
    );

    s.addNotes(
      "【板书收束与余韵 · 1分钟】伴随湖面水波涟漪，我们回到这面深塘黛青黑板。泥金曲线串起今天的三把金钥匙：追一束变幻的光、换一串推镜的词、听一声破静的响。愿你们走出教室后，都能用文字替走得太快的美好时光，按下属于自己的快门。下课！"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_WRITTEN ->", OUT_PPTX);

  // ============================================================================
  // 4. Native OOXML Transitions, Damped Cascades & Micro-Interactions
  // ============================================================================
  const motionSpec = {
    1: {
      transition: "fade",
    },
    2: {
      transition: "fade",
      cascade: [
        {
          shapes: ["S02_Card1", "S02_Text1", "S02_Card2", "S02_Text2"],
          preset: "float_up",
          stagger_ms: 130,
          dur: 480,
        },
      ],
    },
    3: {
      transition: "pull_left",
      cascade: [
        {
          shapes: ["Frame_Morning", "Frame_Sunset"],
          preset: "float_up",
          stagger_ms: 160,
          dur: 520,
          then_after: { shape: "S03_Takeaway", preset: "wipe_ltr", delay: 100, dur: 520 },
        },
      ],
    },
    4: {
      transition: "push_left",
    },
    5: {
      transition: "blinds_vert",
      cascade: [
        {
          shapes: ["Chip_1", "Chip_2", "Chip_3"],
          preset: "float_up",
          stagger_ms: 140,
          dur: 460,
        },
      ],
    },
    6: {
      transition: "pull_left",
    },
    7: {
      transition: "fade",
      cascade: [
        {
          shapes: ["S07_Step1", "S07_Step1_Txt", "S07_Step2", "S07_Step2_Txt", "S07_Step3", "S07_Step3_Txt"],
          preset: "float_up",
          stagger_ms: 110,
          dur: 440,
        },
      ],
    },
    8: {
      transition: "blinds_vert",
      cascade: [
        {
          shapes: ["Row_1", "Row_2", "Row_3"],
          preset: "wipe_ltr",
          stagger_ms: 150,
          dur: 520,
        },
      ],
    },
    9: {
      transition: "push_up",
    },
    10: {
      transition: "curtains",
      lock_click: true,
      flip_cards: [
        ["Flip1_Front", "Flip1_Back"],
        ["Flip2_Front", "Flip2_Back"],
      ],
      scratch_cards: ["Scratch_Mask_1"],
    },
    11: {
      transition: "pull_left",
      lock_click: true,
      quiz: {
        wrong: ["Opt_A", "Opt_C"],
        right: [["Opt_B", "Quiz_Explain", "zoom_in"]],
      },
    },
    12: {
      transition: "ripple",
      steps: [
        [
          { shape: "S12_GoldCurve", preset: "wipe_ltr", dur: 700, trigger: "click" },
          { shape: "Pillar_1", preset: "float_up", dur: 460, trigger: "with", delay: 140 },
          { shape: "Pillar_2", preset: "float_up", dur: 460, trigger: "with", delay: 280 },
          { shape: "Pillar_3", preset: "float_up", dur: 460, trigger: "with", delay: 420 },
          { shape: "Light_Mote", preset: "arc_by", dx: 10.85, dy: -0.05, arc_h: -1.15, dur: 950, trigger: "after", delay: 80 },
          { shape: "Final_Quote", preset: "float_up", dur: 500, trigger: "with", delay: 180 },
        ],
      ],
    },
  };

  fs.writeFileSync(MOTION_JSON, JSON.stringify(motionSpec, null, 2), "utf8");
  console.log("=== [3/4] Injecting native OOXML transitions & micro-interactions ===");
  execFileSync("python", [MOTION_KIT, OUT_PPTX, "--spec-file", MOTION_JSON], { stdio: "inherit" });
  console.log("=== [4/4] ALL DONE! ===");
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
