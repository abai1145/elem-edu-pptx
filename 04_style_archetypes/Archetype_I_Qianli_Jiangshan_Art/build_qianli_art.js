/**
 * Phase 2 Benchmark — Archetype I: Museum Art Aesthetics × Naked-Eye 3D Parallax Morph (v2 Polished)
 * Course: 人美版小学美术五年级《千里江山：中国画里的矿物色彩》
 * Builder: build_qianli_art.js -> Archetype_I_Qianli_Jiangshan_Art.pptx
 *
 * v2 Refinements:
 *   - Eliminated white mist rectangle in `!!Parallax_Near`; crafted authentic asymmetric Song peaks
 *     with pure alpha-fade bottom (zero rectangular clipping edges on S1/S2).
 *   - Trimmed dark upper silk border & crease (`topPct: 0.08~0.14`) across S1/S3/S4 crops and increased
 *     cosine melt margins (`0.24~0.46`) so paintings dissolve like ink on raw Xuan paper with zero box edges.
 *   - Re-calibrated S3 sampling target coordinates to exact peak crest / malachite waist / ochre foot.
 *   - Refined S6 dashed exhibit frame alignment cleanly behind `Ans_Badge`.
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const sharp = require(path.join(LAB_ROOT, "node_modules", "sharp"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const SVG_DIR = path.join(OUT_DIR, "svg_assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_I_Qianli_Jiangshan_Art.pptx");
const MOTION_JSON = path.join(OUT_DIR, "motion_art.json");

fs.mkdirSync(SVG_DIR, { recursive: true });

// ============================================================================
// 1. Song-Dynasty Mineral Pigment Palette (WCAG >= 4.5:1 verified) & Fonts
// ============================================================================
const C = {
  PAPER_BG: "F6F1E5",       // 温润古宣底
  CARD_PAPER: "FCF9F2",     // 玉版宣纸卡面
  BORDER_WARM: "DFD5C0",    // 浅暖宣纸边框
  INK_DARK: "1C2826",       // 深松烟主墨
  INK_MUTED: "465450",      // 苍烟辅墨
  AZURITE: "1E4E68",        // 石青
  MALACHITE: "2C6E58",      // 孔雀石绿
  OCHRE: "A84B31",          // 赤铁赭石
  GOLD: "C59341",           // 泥金点睛
  SEAL_RED: "A8382B",       // 朱砂印红
};

const FONT = {
  TITLE: "Noto Serif SC",
  CALLIGRAPHY: "STXingkai",
  KAITI: "STKaiti",
  BODY: "Noto Sans SC",
};

// ============================================================================
// 2. Custom Museum SVG & Sharp Asset Builders
// ============================================================================

/**
 * S1 & S2 Foreground Parallax Layer (!!Parallax_Near):
 * Authentic Song-style asymmetric mineral peaks with pure alpha gradient fade (zero white box edges!)
 * + two soaring white egrets.
 */
function buildParallaxNearPng() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1100" height="960" viewBox="0 0 1100 960">
    <defs>
      <linearGradient id="peakMainGrad" x1="0.15" y1="0" x2="0.65" y2="1">
        <stop offset="0%" stop-color="#1E4E68" stop-opacity="0.92"/>
        <stop offset="32%" stop-color="#2C6E58" stop-opacity="0.88"/>
        <stop offset="68%" stop-color="#3E7C66" stop-opacity="0.62"/>
        <stop offset="90%" stop-color="#8C9E8C" stop-opacity="0.15"/>
        <stop offset="100%" stop-color="#8C9E8C" stop-opacity="0"/>
      </linearGradient>
      <linearGradient id="peakFacetGrad" x1="0" y1="0" x2="0.4" y2="1">
        <stop offset="0%" stop-color="#4B9177" stop-opacity="0.72"/>
        <stop offset="55%" stop-color="#2C6E58" stop-opacity="0.48"/>
        <stop offset="92%" stop-color="#2C6E58" stop-opacity="0"/>
      </linearGradient>
      <linearGradient id="peakSubGrad" x1="0.3" y1="0" x2="0.5" y2="1">
        <stop offset="0%" stop-color="#1E4E68" stop-opacity="0.65"/>
        <stop offset="50%" stop-color="#2C6E58" stop-opacity="0.45"/>
        <stop offset="92%" stop-color="#2C6E58" stop-opacity="0"/>
      </linearGradient>
      <linearGradient id="peakOchreFoot" x1="0.5" y1="0" x2="0.5" y2="1">
        <stop offset="0%" stop-color="#A84B31" stop-opacity="0.38"/>
        <stop offset="100%" stop-color="#A84B31" stop-opacity="0"/>
      </linearGradient>
    </defs>

    <!-- Secondary flanking peak on lower right -->
    <path d="M 415 940 C 480 765, 565 565, 625 460 C 658 402, 686 382, 712 408 C 756 452, 795 495, 835 555 C 892 645, 955 785, 1045 940 Z"
          fill="url(#peakSubGrad)"/>
    <path d="M 692 396 C 722 435, 760 540, 815 720" fill="none" stroke="#1C2826" stroke-width="2.4" stroke-opacity="0.28" stroke-linecap="round"/>

    <!-- Primary Song-style asymmetric craggy peak overlapping right tip of hero title -->
    <path d="M 110 940 C 165 805, 205 645, 238 518 C 258 442, 272 418, 294 372 C 318 320, 336 248, 362 212 C 382 184, 404 196, 428 258 C 462 346, 510 475, 578 618 C 636 742, 695 842, 775 940 Z"
          fill="url(#peakMainGrad)"/>

    <!-- Sunlit malachite shoulder facet -->
    <path d="M 362 212 C 384 192, 404 202, 428 258 C 464 348, 512 478, 578 618 C 618 704, 658 790, 695 868 L 415 840 C 392 650, 372 415, 362 212 Z"
          fill="url(#peakFacetGrad)"/>

    <!-- Subtle warm ochre rock fold at lower waist -->
    <path d="M 165 875 C 215 745, 275 645, 345 618 C 425 588, 515 675, 625 880 Z"
          fill="url(#peakOchreFoot)"/>

    <!-- Craggy ink-and-gold contour lines -->
    <path d="M 244 495 C 276 415, 308 325, 338 256 C 354 218, 372 195, 392 204 C 412 214, 434 272, 464 345"
          fill="none" stroke="#C59341" stroke-width="3.2" stroke-opacity="0.72" stroke-linecap="round"/>
    <path d="M 372 212 C 365 365, 378 525, 395 675"
          fill="none" stroke="#1C2826" stroke-width="2.4" stroke-opacity="0.34" stroke-linecap="round"/>
    <path d="M 288 455 C 312 520, 318 605, 305 685"
          fill="none" stroke="#1C2826" stroke-width="2.0" stroke-opacity="0.25" stroke-linecap="round"/>

    <!-- Egret 1 (Soaring near upper peak & touching right tip of title '山') -->
    <g transform="translate(178, 134) rotate(-10)">
      <path d="M 0 38 C 28 24, 52 10, 74 0 C 58 22, 42 38, 22 48 Z" fill="#FCF9F2" stroke="#1C2826" stroke-width="2.2" stroke-linejoin="round"/>
      <path d="M 24 46 C 48 42, 74 36, 102 28 C 80 48, 52 56, 22 52 Z" fill="#FCF9F2" stroke="#1C2826" stroke-width="2"/>
      <path d="M 10 46 Q -8 52 -24 58" fill="none" stroke="#1C2826" stroke-width="2.6" stroke-linecap="round"/>
      <path d="M 22 46 Q 4 42 -10 42" fill="none" stroke="#C59341" stroke-width="2.2" stroke-linecap="round"/>
    </g>

    <!-- Egret 2 (Lower companion egret gliding past crest) -->
    <g transform="translate(465, 255) scale(0.84) rotate(-5)">
      <path d="M 0 36 C 24 22, 48 8, 68 0 C 52 22, 38 36, 18 44 Z" fill="#FCF9F2" stroke="#1C2826" stroke-width="2.2" stroke-linejoin="round"/>
      <path d="M 20 42 C 44 38, 70 32, 96 24 C 76 44, 48 52, 18 48 Z" fill="#FCF9F2" stroke="#1C2826" stroke-width="2"/>
      <path d="M 8 44 Q -10 50 -24 54" fill="none" stroke="#1C2826" stroke-width="2.6" stroke-linecap="round"/>
    </g>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s1_parallax_near.png"), 1100);
}

/**
 * Red cinnabar museum seal stamp
 */
function buildSealPng(text, filename, sizePx = 180) {
  const chars = text.split("");
  const textNodes = chars.length === 2
    ? `<text x="90" y="62" text-anchor="middle" dominant-baseline="central" font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="48" fill="#FCF9F2">${chars[0]}</text>
       <text x="90" y="118" text-anchor="middle" dominant-baseline="central" font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="48" fill="#FCF9F2">${chars[1]}</text>`
    : `<text x="90" y="90" text-anchor="middle" dominant-baseline="central" font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="56" fill="#FCF9F2">${text}</text>`;
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="180" height="180" viewBox="0 0 180 180">
    <rect x="14" y="14" width="152" height="152" rx="14" fill="#A8382B" fill-opacity="0.92"/>
    <rect x="22" y="22" width="136" height="136" rx="9" fill="none" stroke="#FCF9F2" stroke-width="2.5" stroke-opacity="0.55"/>
    ${textNodes}
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, filename), sizePx);
}

/**
 * Gold-ink divider brush line
 */
function buildGoldInkDivider() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1200" height="28" viewBox="0 0 1200 28">
    <defs>
      <linearGradient id="gLine" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#C59341" stop-opacity="0.95"/>
        <stop offset="55%" stop-color="#1E4E68" stop-opacity="0.55"/>
        <stop offset="100%" stop-color="#1E4E68" stop-opacity="0"/>
      </linearGradient>
    </defs>
    <rect x="0" y="12" width="1180" height="3.5" rx="1.75" fill="url(#gLine)"/>
    <circle cx="8" cy="13.75" r="5.5" fill="#C59341"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "gold_ink_divider.png"), 1200);
}

/**
 * S3: Gold double-ring museum sampling target marker
 */
function buildTargetRingSvg(colorHex, filename) {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="180" height="180" viewBox="0 0 180 180">
    <circle cx="90" cy="90" r="68" fill="none" stroke="#C59341" stroke-width="4.5" stroke-dasharray="12,8"/>
    <circle cx="90" cy="90" r="52" fill="${colorHex}" fill-opacity="0.28" stroke="#FCF9F2" stroke-width="3.5"/>
    <circle cx="90" cy="90" r="19" fill="${colorHex}" stroke="#C59341" stroke-width="4"/>
    <line x1="148" y1="90" x2="178" y2="90" stroke="#C59341" stroke-width="3.5" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, filename), 180);
}

/**
 * S3: Composite Torn Paper Mineral Swatch Card (vault.buildTornPaperCard + sharp overlay)
 */
async function buildMineralTornCard(outName, { swatchHex, pctText, titleText, originText, seed }) {
  const wPx = 760;
  const hPx = 220;
  const tornBase = path.join(SVG_DIR, `base_${outName}`);
  vault.buildTornPaperCard(tornBase, {
    wPx,
    hPx,
    fillHex: "#FCF9F2",
    borderHex: "#DFD5C0",
    roughness: 12,
    seed,
  });

  const overlaySvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <rect x="48" y="40" width="132" height="140" rx="14" fill="${swatchHex}"/>
    <rect x="56" y="48" width="116" height="124" rx="10" fill="none" stroke="#FCF9F2" stroke-width="2.2" stroke-opacity="0.48"/>
    <text x="114" y="110" text-anchor="middle" dominant-baseline="central"
          font-family="Noto Sans SC, Microsoft YaHei" font-weight="800" font-size="40" fill="#FCF9F2">${pctText}</text>

    <text x="208" y="86" font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="46" fill="#1C2826">${titleText}</text>
    <text x="208" y="150" font-family="Noto Sans SC, Microsoft YaHei" font-weight="600" font-size="35" fill="#465450">${originText}</text>

    <circle cx="696" cy="54" r="7.5" fill="#C59341" fill-opacity="0.86"/>
  </svg>`;

  const overlayPng = path.join(SVG_DIR, `ov_${outName}`);
  vault.renderSvgToPng(overlaySvg, overlayPng, wPx);

  const finalOut = path.join(SVG_DIR, outName);
  await sharp(tornBase)
    .composite([{ input: overlayPng, top: 0, left: 0 }])
    .png()
    .toFile(finalOut);

  return finalOut;
}

/**
 * S4: Winding 2.5pt Gold S-Curve Ridge Guide Line (`wipe_ltr` across peaks)
 */
function buildGoldRidgeLinePng() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1600" height="520" viewBox="0 0 1600 520">
    <defs>
      <filter id="goldGlow" x="-5%" y="-10%" width="110%" height="120%">
        <feGaussianBlur stdDeviation="4" result="blur"/>
        <feMerge>
          <feMergeNode in="blur"/>
          <feMergeNode in="SourceGraphic"/>
        </feMerge>
      </filter>
    </defs>
    <path d="M 65 375 C 165 335, 225 190, 325 208 C 430 226, 495 352, 610 315 C 735 276, 798 118, 922 146 C 1045 174, 1110 288, 1215 224 C 1300 172, 1365 72, 1455 112 C 1502 134, 1536 208, 1566 238"
          fill="none" stroke="#FCF9F2" stroke-width="12" stroke-opacity="0.78" stroke-linecap="round"/>
    <path d="M 65 375 C 165 335, 225 190, 325 208 C 430 226, 495 352, 610 315 C 735 276, 798 118, 922 146 C 1045 174, 1110 288, 1215 224 C 1300 172, 1365 72, 1455 112 C 1502 134, 1536 208, 1566 238"
          fill="none" stroke="#C59341" stroke-width="7" stroke-linecap="round" filter="url(#goldGlow)"/>
    <circle cx="65" cy="375" r="10.5" fill="#C59341" stroke="#FCF9F2" stroke-width="3"/>
    <circle cx="325" cy="208" r="9.5" fill="#1E4E68" stroke="#C59341" stroke-width="3.5"/>
    <circle cx="922" cy="146" r="9.5" fill="#2C6E58" stroke="#C59341" stroke-width="3.5"/>
    <circle cx="1455" cy="112" r="10.5" fill="#A84B31" stroke="#C59341" stroke-width="3.5"/>
    <polygon points="1558,224 1584,246 1552,252" fill="#C59341"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s4_gold_ridge_line.png"), 1600);
}

/**
 * S5: Scroll Length Miniature Diagram (11.9m handscroll visual proportion)
 */
function buildScrollScaleDiagram() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1280" height="120" viewBox="0 0 1280 120">
    <rect x="26" y="18" width="20" height="80" rx="6" fill="#6B4423"/>
    <rect x="46" y="28" width="1188" height="60" fill="#ECE4D0" stroke="#B5AA96" stroke-width="2"/>
    <path d="M 48 86 L 48 68 Q 140 42 230 62 T 420 56 T 610 38 T 800 50 T 990 62 T 1232 58 L 1232 86 Z"
          fill="#2C6E58" fill-opacity="0.34"/>
    <path d="M 48 70 Q 150 46 250 64 T 450 56 T 640 34 T 830 54 T 1232 60"
          fill="none" stroke="#1E4E68" stroke-width="3.2" stroke-opacity="0.68"/>
    <rect x="1234" y="18" width="20" height="80" rx="6" fill="#6B4423"/>
    <line x1="46" y1="104" x2="1234" y2="104" stroke="#C59341" stroke-width="2.5"/>
    <line x1="46" y1="96" x2="46" y2="112" stroke="#C59341" stroke-width="2.5"/>
    <line x1="1234" y1="96" x2="1234" y2="112" stroke="#C59341" stroke-width="2.5"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s5_scroll_scale.png"), 1280);
}

/**
 * S6: Visual Experiment Demonstration Badge (Shown on Opt_B correct answer)
 */
async function buildS6AnswerBadgePng() {
  const wPx = 680;
  const hPx = 560;
  const tornBase = path.join(SVG_DIR, "s6_badge_base.png");
  vault.buildTornPaperCard(tornBase, {
    wPx,
    hPx,
    fillHex: "#FCF9F2",
    borderHex: "#C59341",
    roughness: 11,
    seed: 42,
  });

  const ovSvg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <rect x="52" y="46" width="164" height="52" rx="10" fill="#2C6E58"/>
    <text x="134" y="72" text-anchor="middle" dominant-baseline="central"
          font-family="Noto Sans SC, Microsoft YaHei" font-weight="800" font-size="28" fill="#FCF9F2">设色妙手</text>
    <text x="236" y="72" dominant-baseline="central"
          font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="32" fill="#1C2826">冷暖叠染光学</text>

    <rect x="64" y="134" width="248" height="230" rx="18" fill="#F0EAE0" stroke="#DFD5C0" stroke-width="2"/>
    <circle cx="188" cy="232" r="56" fill="#2C6E58" fill-opacity="0.58"/>
    <text x="188" y="328" text-anchor="middle" font-family="Noto Sans SC" font-weight="700" font-size="26" fill="#465450">单涂青绿偏薄</text>

    <rect x="368" y="134" width="248" height="230" rx="18" fill="#FCF5EB" stroke="#C59341" stroke-width="3"/>
    <circle cx="492" cy="228" r="64" fill="#A84B31" fill-opacity="0.88"/>
    <circle cx="492" cy="228" r="54" fill="#2C6E58" fill-opacity="0.78"/>
    <circle cx="492" cy="228" r="36" fill="#1E4E68" fill-opacity="0.45"/>
    <text x="492" y="328" text-anchor="middle" font-family="Noto Sans SC" font-weight="800" font-size="26" fill="#A84B31">赭底托染更厚重</text>

    <path d="M 322 248 L 356 248 M 346 238 L 358 248 L 346 258" fill="none" stroke="#C59341" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/>

    <rect x="64" y="394" width="552" height="96" rx="14" fill="#2C6E58" fill-opacity="0.10" stroke="#2C6E58" stroke-width="2"/>
    <text x="340" y="442" text-anchor="middle" dominant-baseline="central"
          font-family="Noto Serif SC, STKaiti" font-weight="800" font-size="30" fill="#1C2826">暖赭托底 · 青绿苍翠不浮躁</text>
  </svg>`;

  const ovPng = path.join(SVG_DIR, "s6_badge_ov.png");
  vault.renderSvgToPng(ovSvg, ovPng, wPx);
  const outPng = path.join(SVG_DIR, "s6_answer_badge.png");
  await sharp(tornBase).composite([{ input: ovPng, top: 0, left: 0 }]).png().toFile(outPng);
  return outPng;
}

/**
 * S6: Circular Pill Letter Badge (A / B / C)
 */
function buildOptionLetterPng(letter, outName) {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 96 96">
    <circle cx="48" cy="48" r="40" fill="#1E4E68" stroke="#C59341" stroke-width="3.5"/>
    <text x="48" y="49" text-anchor="middle" dominant-baseline="central"
          font-family="Noto Serif SC, Georgia" font-weight="800" font-size="42" fill="#FCF9F2">${letter}</text>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, outName), 96);
}

/**
 * Soften scroll image alpha so gold guide lines & cards read crisply
 */
async function softenScrollImage(srcPng, outPng, opacityMul = 0.48) {
  const { data, info } = await sharp(srcPng).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
  for (let i = 3; i < data.length; i += 4) {
    data[i] = Math.round(data[i] * opacityMul);
  }
  await sharp(data, { raw: { width: info.width, height: info.height, channels: 4 } })
    .png({ compressionLevel: 9, palette: true, quality: 92, effort: 7 })
    .toFile(outPng);
  return outPng;
}

// ============================================================================
// 3. Shared Minimalist Header Helper (All text >= 20pt, Zero UI Clutter)
// ============================================================================
function addMuseumHeader(slide, titleText, dividerPng, sealPng) {
  slide.addImage({ path: sealPng, x: 0.56, y: 0.36, w: 0.52, h: 0.52 });
  slide.addText(titleText, {
    x: 1.20,
    y: 0.34,
    w: 9.80,
    h: 0.56,
    fontFace: FONT.TITLE,
    fontSize: 26,
    bold: true,
    color: C.INK_DARK,
    valign: "middle",
    margin: 0,
  });
  slide.addImage({ path: dividerPng, x: 0.56, y: 0.96, w: 7.40, h: 0.17 });
}

// ============================================================================
// 4. Main Build Pipeline
// ============================================================================
async function main() {
  console.log("Fetching public-domain masterpiece from Wikimedia Commons...");
  const rawScroll = await vault.fetchWikimediaImage("Wang Ximeng Rivers and Mountains", null, 2400);

  // S1/S2 Far Parallax: crop topPct: 0.08 to trim dark upper silk edge & crease; aspect 1613/754 = 2.139
  const s1FarMelted = path.join(SVG_DIR, "melted_s1_far.png");
  await vault.meltImageEdges(rawScroll, s1FarMelted, {
    crop: { leftPct: 0.28, topPct: 0.08, widthPct: 0.42, heightPct: 0.92 },
    targetWidth: 1600,
    left: 0.46,
    right: 0.0,
    top: 0.22,
    bottom: 0.02,
  });

  // S3 Main Peak Close-up: crop topPct: 0.13 to focus brightly on peak; aspect 883/713 = 1.238
  const s3PeakMelted = path.join(SVG_DIR, "melted_s3_peak.png");
  await vault.meltImageEdges(rawScroll, s3PeakMelted, {
    crop: { leftPct: 0.42, topPct: 0.13, widthPct: 0.23, heightPct: 0.87 },
    targetWidth: 1300,
    left: 0.24,
    right: 0.24,
    top: 0.26,
    bottom: 0.22,
  });

  // S4 Mountain Range Backdrop: deep cosine melt on all 4 sides -> zero rectangular frame halo
  const s4RangeMelted = path.join(SVG_DIR, "melted_s4_range.png");
  await vault.meltImageEdges(rawScroll, s4RangeMelted, {
    crop: { leftPct: 0.15, topPct: 0.14, widthPct: 0.52, heightPct: 0.84 },
    targetWidth: 1600,
    left: 0.24,
    right: 0.24,
    top: 0.28,
    bottom: 0.28,
  });
  const s4RangeSoft = path.join(SVG_DIR, "melted_s4_soft.png");
  await softenScrollImage(s4RangeMelted, s4RangeSoft, 0.48);

  // Vector & composite assets
  const xuanPaper = vault.texturePath("xuan_warm_paper");
  const nearPeakPng = buildParallaxNearPng();
  const dividerPng = buildGoldInkDivider();
  const sealSongPng = buildSealPng("宋画", "seal_song.png");
  const sealColorPng = buildSealPng("寻色", "seal_color.png");
  const sealCraftPng = buildSealPng("叠染", "seal_craft.png");
  const sealHistoryPng = buildSealPng("传世", "seal_history.png");
  const sealQuizPng = buildSealPng("问道", "seal_quiz.png");

  const ringBlue = buildTargetRingSvg("#1E4E68", "ring_blue.png");
  const ringGreen = buildTargetRingSvg("#2C6E58", "ring_green.png");
  const ringOchre = buildTargetRingSvg("#A84B31", "ring_ochre.png");

  const ansBluePng = await buildMineralTornCard("ans_blue.png", {
    swatchHex: "#1E4E68",
    pctText: "60%",
    titleText: "石青 · 蓝铜矿",
    originText: "主色基调 · 峰顶受光",
    seed: 17,
  });
  const ansGreenPng = await buildMineralTornCard("ans_green.png", {
    swatchHex: "#2C6E58",
    pctText: "30%",
    titleText: "石绿 · 孔雀石",
    originText: "辅色过渡 · 山腰叠翠",
    seed: 29,
  });
  const ansOchrePng = await buildMineralTornCard("ans_ochre.png", {
    swatchHex: "#A84B31",
    pctText: "10%",
    titleText: "赭石 · 赤铁矿",
    originText: "点睛托底 · 山根岩坡",
    seed: 43,
  });

  const goldRidgePng = buildGoldRidgeLinePng();
  const scrollScalePng = buildScrollScaleDiagram();

  const scratchMaskPng = path.join(SVG_DIR, "scratch_history.png");
  vault.buildScratchCoating(scratchMaskPng, {
    wPx: 760,
    hPx: 300,
    baseHex: "#D6CEBF",
    stripeHex: "#E8E1D3",
    borderHex: "#B5AA96",
    labelText: "千年题跋 · 刮开寻宝",
    labelColor: "#465450",
    fontSizePx: 42,
  });

  const s6BadgePng = await buildS6AnswerBadgePng();
  const optAPng = buildOptionLetterPng("A", "opt_a.png");
  const optBPng = buildOptionLetterPng("B", "opt_b.png");
  const optCPng = buildOptionLetterPng("C", "opt_c.png");

  // ==========================================================================
  // Create Presentation (16:9 Widescreen 13.333" x 7.5")
  // ==========================================================================
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "小学美术教研工作室";
  pres.title = "千里江山：中国画里的矿物色彩";

  // --------------------------------------------------------------------------
  // SLIDE 1: 3-Layer Z-Axis Spatial Interleaving Cover (Parallax Start)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: xuanPaper };

    // Z-1 Far Layer: Melted Wang Ximeng Scroll overflowing right & bottom >= 12%
    // Image aspect ratio: 1613 / 754 = 2.139 -> h=8.55 => w=18.29
    s.addImage({
      path: s1FarMelted,
      objectName: "!!Parallax_Far",
      x: 0.45,
      y: -0.15,
      w: 18.29,
      h: 8.55,
    });

    // Z-2 Mid Layer: Giant Serif Title `千里江山` (82pt) + Subtitle & Seal
    s.addImage({ path: sealSongPng, x: 0.86, y: 1.56, w: 0.56, h: 0.56 });
    s.addText("人美版五年级美术", {
      x: 1.54,
      y: 1.58,
      w: 4.50,
      h: 0.52,
      fontFace: FONT.BODY,
      fontSize: 22,
      bold: true,
      color: C.INK_MUTED,
      valign: "middle",
      margin: 0,
    });

    s.addText("千里江山", {
      objectName: "!!Hero_Title",
      x: 0.80,
      y: 2.30,
      w: 6.20,
      h: 1.75,
      fontFace: FONT.TITLE,
      fontSize: 82,
      bold: true,
      color: C.INK_DARK,
      valign: "middle",
      margin: 0,
    });

    s.addImage({ path: dividerPng, x: 0.84, y: 4.18, w: 4.60, h: 0.14 });
    s.addText("中国画里的矿物色彩", {
      x: 0.84,
      y: 4.52,
      w: 5.40,
      h: 0.65,
      fontFace: FONT.KAITI,
      fontSize: 28,
      bold: true,
      color: C.AZURITE,
      valign: "middle",
      margin: 0,
    });

    // Z-3 Near Layer: Foreground Song mineral peaks & egrets lightly overlapping right tip of '山'
    s.addImage({
      path: nearPeakPng,
      objectName: "!!Parallax_Near",
      x: 4.25,
      y: 2.22,
      w: 6.20,
      h: 5.41,
    });

    s.addNotes(
      "【博物馆开篇 · 裸眼3D三层空间入画】\n" +
      "1. 教师导语：同学们，今天老师带大家走进故宫博物院的殿堂级藏品——北宋《千里江山图》。\n" +
      "2. 视觉引导：请看画面，近处的石青峰尖与飞鹭仿佛就在我们眼前，远处的群峰层峦叠嶂，与“千里江山”四字交错相融。\n" +
      "3. 轻轻按下翻页键，感受“推轨入画”的立体瞬间，看看九百年前的色彩藏着什么秘密。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 2: Parallax Morph 1 : 2.2 : 4.0 Push-In + Core Aesthetic Question
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: xuanPaper };

    // Z-1 Far Layer: Shift left -0.38", scale 1.04x (ZERO entrance animation for Morph!)
    s.addImage({
      path: s1FarMelted,
      objectName: "!!Parallax_Far",
      x: 0.07,
      y: -0.32,
      w: 19.02,
      h: 8.89,
    });

    // Z-2 Mid Layer: Title morphs smoothly upward & shrinks (~0.84"+ shift)
    s.addText("千里江山", {
      objectName: "!!Hero_Title",
      x: 0.72,
      y: 1.05,
      w: 3.60,
      h: 0.90,
      fontFace: FONT.TITLE,
      fontSize: 38,
      bold: true,
      color: C.INK_DARK,
      valign: "middle",
      margin: 0,
    });

    // Z-3 Near Layer: Swoops down-right +1.55" & scales 1.22x past lens!
    s.addImage({
      path: nearPeakPng,
      objectName: "!!Parallax_Near",
      x: 5.80,
      y: 3.10,
      w: 7.56,
      h: 6.60,
    });

    // Left Core Question Card (`float_up` after Morph settles)
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "Core_Question_Bg",
      x: 0.72,
      y: 2.48,
      w: 5.45,
      h: 3.15,
      rectRadius: 0.08,
      fill: { color: C.CARD_PAPER, transparency: 5 },
      line: { color: C.BORDER_WARM, width: 1.8 },
    });

    s.addText([
      { text: "为什么九百年前的画，\n", options: { fontSize: 30, bold: true, color: C.INK_DARK } },
      { text: "今天依然翠绿如新？", options: { fontSize: 34, bold: true, color: C.MALACHITE } },
    ], {
      objectName: "Core_Question",
      x: 1.04,
      y: 2.66,
      w: 4.82,
      h: 2.75,
      fontFace: FONT.KAITI,
      align: "left",
      valign: "middle",
      lineSpacingMultiple: 1.55,
      margin: 0,
    });

    s.addNotes(
      "【问题悬念 · 植物颜料 vs 矿物颜料】\n" +
      "1. 视差推镜结束后，核心问题自动浮现：为什么九百年前的画，今天依然翠绿如新？\n" +
      "2. 引导学生思考对比：花瓣、树叶榨出的植物颜料放久了会褪色发黄，而中国古画使用的是从天然矿石中研磨出的“矿物石色”。\n" +
      "3. 设疑过渡：这些矿石究竟藏在山峰的哪里？让我们一起进入下一关，亲手从名画真迹上把颜色“抽”出来！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 3: 60 / 30 / 10 Mineral Color Extraction Interactive Gallery
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: xuanPaper };
    addMuseumHeader(s, "寻色入画 · 矿物密码", dividerPng, sealColorPng);

    // Left 54%: Melted Main Peak Close-up (aspect 883/713 = 1.238 -> w=7.02, h=5.67)
    s.addImage({
      path: s3PeakMelted,
      x: 0.38,
      y: 1.24,
      w: 7.02,
      h: 5.67,
    });

    // Recalibrated targets on crop(0.42..0.65, 0.13..1.00):
    // 1) Peak Top Azurite (orig 0.542, 0.21 -> rel 0.53, 0.092 -> slide 4.10, 1.76)
    s.addImage({ path: ringBlue, x: 3.78, y: 1.56, w: 0.64, h: 0.64 });
    s.addText("石青", {
      shape: pres.ShapeType.roundRect,
      objectName: "Btn_Blue",
      x: 4.48,
      y: 1.62,
      w: 1.32,
      h: 0.52,
      rectRadius: 0.26,
      fill: { color: C.AZURITE },
      line: { color: C.GOLD, width: 2.0 },
      fontFace: FONT.BODY,
      fontSize: 22,
      bold: true,
      color: C.CARD_PAPER,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    // 2) Mid-Slope Malachite (orig 0.535, 0.50 -> rel 0.50, 0.425 -> slide 3.89, 3.65)
    s.addImage({ path: ringGreen, x: 4.18, y: 3.42, w: 0.64, h: 0.64 });
    s.addText("石绿", {
      shape: pres.ShapeType.roundRect,
      objectName: "Btn_Green",
      x: 4.88,
      y: 3.48,
      w: 1.32,
      h: 0.52,
      rectRadius: 0.26,
      fill: { color: C.MALACHITE },
      line: { color: C.GOLD, width: 2.0 },
      fontFace: FONT.BODY,
      fontSize: 22,
      bold: true,
      color: C.CARD_PAPER,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    // 3) Foot Ochre (orig 0.49, 0.72 -> rel 0.304, 0.678 -> slide 2.51, 5.08)
    s.addImage({ path: ringOchre, x: 2.28, y: 4.82, w: 0.64, h: 0.64 });
    s.addText("赭石", {
      shape: pres.ShapeType.roundRect,
      objectName: "Btn_Ochre",
      x: 2.98,
      y: 4.88,
      w: 1.32,
      h: 0.52,
      rectRadius: 0.26,
      fill: { color: C.OCHRE },
      line: { color: C.GOLD, width: 2.0 },
      fontFace: FONT.BODY,
      fontSize: 22,
      bold: true,
      color: C.CARD_PAPER,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    // Right 42%: Subtle museum specimen placeholders + Torn-paper mineral cards (`Ans_Blue/Green/Ochre`)
    const cardSlots = [
      { y: 1.35, png: ansBluePng, name: "Ans_Blue" },
      { y: 3.22, png: ansGreenPng, name: "Ans_Green" },
      { y: 5.09, png: ansOchrePng, name: "Ans_Ochre" },
    ];
    cardSlots.forEach((slot) => {
      s.addShape(pres.ShapeType.roundRect, {
        x: 7.78,
        y: slot.y + 0.14,
        w: 4.90,
        h: 1.24,
        rectRadius: 0.06,
        fill: { color: "EFEAE0", transparency: 35 },
        line: { color: C.BORDER_WARM, width: 1.3, dashType: "dash" },
      });
      s.addImage({
        path: slot.png,
        objectName: slot.name,
        x: 7.62,
        y: slot.y,
        w: 5.22,
        h: 1.51,
      });
    });

    s.addNotes(
      "【60 / 30 / 10 矿物色彩解剖互动】\n" +
      "1. 本页已开启防误翻页锁，山峰上钉有三枚泥金取色靶标。\n" +
      "2. 邀请三位同学分别上台触摸点击“石青”“石绿”“赭石”靶标按钮（顺序自由）：\n" +
      "   - 点击峰顶【石青】：抽出蓝铜矿色卡（主色 60%，表现峰顶高远受光之苍翠蓝调）；\n" +
      "   - 点击山腰【石绿】：抽出孔雀石色卡（辅色 30%，山腰叠翠层次丰富）；\n" +
      "   - 点击山脚【赭石】：抽出赤铁矿色卡（点睛 10%，托住山体根基，令青绿不漂浮）。\n" +
      "3. 教师总结“石色”口诀：研磨越细色越浅，颗粒越粗色越深沉艳丽。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 4: Three-Layer Glazing Process + Gold S-Curve Sightline (`wipe_ltr`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: xuanPaper };
    addMuseumHeader(s, "青绿设色 · 三层叠染", dividerPng, sealCraftPng);

    // Soft-glow melted mountain range backdrop (aspect 1997/689 = 2.898 -> w=12.03, h=4.15)
    s.addImage({
      path: s4RangeSoft,
      x: 0.65,
      y: 1.22,
      w: 12.03,
      h: 4.15,
    });

    // Winding 2.5pt Gold S-Curve Ridge Guide Line (`wipe_ltr` on click 1)
    s.addImage({
      path: goldRidgePng,
      objectName: "Gold_Ridge_Line",
      x: 0.72,
      y: 1.28,
      w: 11.88,
      h: 3.86,
    });

    // Bottom 3-Step Craft Cards (`cascade` staggered `float_up` on click 2)
    const steps = [
      {
        name: "Step_1",
        x: 0.65,
        title: "一 · 勾墨骨",
        desc: "淡墨勾勒山石轮廓",
        accent: C.INK_DARK,
      },
      {
        name: "Step_2",
        x: 4.74,
        title: "二 · 托赭石",
        desc: "暖赭打底托出厚重",
        accent: C.OCHRE,
      },
      {
        name: "Step_3",
        x: 8.83,
        title: "三 · 罩青绿",
        desc: "石绿石青层层敷染",
        accent: C.MALACHITE,
      },
    ];

    steps.forEach((st) => {
      s.addText([
        { text: `${st.title}\n`, options: { fontSize: 26, bold: true, color: st.accent } },
        { text: st.desc, options: { fontSize: 22, bold: false, color: C.INK_MUTED } },
      ], {
        shape: pres.ShapeType.roundRect,
        objectName: st.name,
        x: st.x,
        y: 5.20,
        w: 3.85,
        h: 1.72,
        rectRadius: 0.08,
        fill: { color: C.CARD_PAPER },
        line: { color: st.accent, width: 2.0 },
        fontFace: FONT.BODY,
        align: "center",
        valign: "middle",
        lineSpacingMultiple: 1.45,
        margin: 0,
      });
    });

    s.addNotes(
      "【青绿设色三步心法 · 气脉与叠染示范】\n" +
      "1. 第 1 次点击鼠标：泥金 S 形山脉气脉引导线从左向右蜿蜒划过群峰，带学生用手指凌空随线描绘“高远—平远—深远”的起伏节奏。\n" +
      "2. 第 2 次点击鼠标：下方三步设色心法错峰浮现：\n" +
      "   - 一勾墨骨：先用中锋淡墨勾出山石轮廓与皴法（骨力）；\n" +
      "   - 二托赭石：用暖调赤铁赭石通染山体打底（托底）；\n" +
      "   - 三罩青绿：待底层干透，再层层分染孔雀石绿与石青峰顶（叠彩）。\n" +
      "3. 示范提醒：小画家们等会儿练习时，一定要等墨线和赭石干透再罩染青绿，才不会混成一团灰泥。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 5: Archaeological Scratch-off Reveal (`scratch_cards`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: xuanPaper };
    addMuseumHeader(s, "少年画师 · 千古绝唱", dividerPng, sealHistoryPng);

    // Visual scroll proportion ruler above card (no text clutter)
    s.addImage({
      path: scrollScalePng,
      x: 1.66,
      y: 1.52,
      w: 10.00,
      h: 0.94,
    });

    // Underlying Historical Reveal Card (centered museum vitrine)
    s.addShape(pres.ShapeType.roundRect, {
      x: 1.86,
      y: 2.86,
      w: 9.60,
      h: 3.68,
      rectRadius: 0.09,
      fill: { color: C.CARD_PAPER },
      line: { color: C.GOLD, width: 2.4 },
    });

    s.addText([
      { text: "北宋 18 岁少年王希孟\n", options: { fontSize: 34, bold: true, color: C.AZURITE } },
      { text: "半年绘就近 12 米巨卷\n", options: { fontSize: 32, bold: true, color: C.INK_DARK } },
      { text: "故宫博物院藏", options: { fontSize: 22, bold: false, color: C.INK_MUTED } },
    ], {
      x: 2.26,
      y: 3.04,
      w: 8.80,
      h: 3.30,
      fontFace: FONT.TITLE,
      align: "center",
      valign: "middle",
      lineSpacingMultiple: 1.52,
      margin: 0,
    });

    // Top Frosted Scratch Coating (`Scratch_History`) completely covering the secret text
    s.addImage({
      path: scratchMaskPng,
      objectName: "Scratch_History",
      x: 1.72,
      y: 2.74,
      w: 9.88,
      h: 3.92,
    });

    s.addNotes(
      "【考古刮刮卡揭秘 · 18岁少年的传奇】\n" +
      "1. 悬念提问：猜一猜，画下这样气吞山河巨作的大画家，创作时只有多大年纪？这幅画展开来究竟有多长？\n" +
      "2. 邀请学生上台，像考古擦拭文物铭牌一样，用手轻触点击屏幕中央“千年题跋 · 刮开寻宝”蒙层。\n" +
      "3. 刮开揭秘：北宋 18 岁少年宫廷画师王希孟，在宋徽宗亲授指点下，历时半年绘就纵 51.5 厘米、横近 12 米（1191.5 厘米）的传世巨卷！\n" +
      "4. 情感升华：18 岁，只比大家大七八岁，却能沉下心把矿石细细研磨，一笔一笔画出祖国大好河山的永恒翠绿。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 6: Little Colorist Quiz (`lock_click` + `quiz` Dual Feedback)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: xuanPaper };

    s.addImage({ path: sealQuizPng, x: 0.62, y: 0.44, w: 0.56, h: 0.56 });
    s.addText("画青绿山水时，为什么要先在底下涂一层暖暖的赭石色？", {
      x: 1.32,
      y: 0.38,
      w: 11.40,
      h: 0.72,
      fontFace: FONT.TITLE,
      fontSize: 27,
      bold: true,
      color: C.INK_DARK,
      valign: "middle",
      margin: 0,
    });
    s.addImage({ path: dividerPng, x: 0.62, y: 1.18, w: 9.20, h: 0.16 });

    const options = [
      { name: "Opt_A", badge: optAPng, y: 1.84, text: "为了把墨线盖住" },
      { name: "Opt_B", badge: optBPng, y: 3.48, text: "冷暖相衬，让青绿更厚重明亮" },
      { name: "Opt_C", badge: optCPng, y: 5.12, text: "因为绿色颜料不够" },
    ];

    options.forEach((opt) => {
      s.addImage({
        path: opt.badge,
        x: 0.68,
        y: opt.y + 0.25,
        w: 0.72,
        h: 0.72,
      });
      s.addText(opt.text, {
        shape: pres.ShapeType.roundRect,
        objectName: opt.name,
        x: 1.56,
        y: opt.y,
        w: 5.55,
        h: 1.22,
        rectRadius: 0.08,
        fill: { color: C.CARD_PAPER },
        line: { color: C.AZURITE, width: 2.0 },
        fontFace: FONT.BODY,
        fontSize: 24,
        bold: true,
        color: C.INK_DARK,
        align: "left",
        valign: "middle",
        margin: [24, 18, 6, 6],
      });
    });

    // Right Zone: Inset dashed placeholder neatly tucked INSIDE torn card footprint (zero outer ring bleed)
    s.addShape(pres.ShapeType.roundRect, {
      x: 7.70,
      y: 1.98,
      w: 4.84,
      h: 3.94,
      rectRadius: 0.08,
      fill: { color: "EFEAE0", transparency: 35 },
      line: { color: C.BORDER_WARM, width: 1.5, dashType: "dash" },
    });

    s.addImage({
      path: s6BadgePng,
      objectName: "Ans_Badge",
      x: 7.46,
      y: 1.76,
      w: 5.32,
      h: 4.38,
    });

    s.addNotes(
      "【小小青绿设色师 · 课堂终极闯关】\n" +
      "1. 本页已绑定正误双反馈问答器（quiz）与防误翻页锁，请学生上台作答：\n" +
      "   - 点选 A（为了把墨线盖住）或 C（因为绿色颜料不够）：按钮原地温柔左右摇晃，引导学生回忆刚才的三层叠染心法；\n" +
      "   - 点选 B（冷暖相衬，让青绿更厚重明亮）：按钮脉冲放大，右侧同时弹出“设色妙手 · 冷暖叠染光学”对比徽章图解！\n" +
      "2. 课堂实践任务布置：请同学们用今天学到的“一勾墨骨、二托赭石、三罩青绿”三层叠染法，为自己的小山峰试染一次宋代矿物色。"
    );
  }

  // Write PPTX & Inject Native OOXML Motion
  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT_OK -> " + OUT_PPTX);

  const motionKit = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");
  if (fs.existsSync(motionKit) && fs.existsSync(MOTION_JSON)) {
    execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", MOTION_JSON], { stdio: "inherit" });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
