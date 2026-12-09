/**
 * Phase 2 Benchmark — Archetype E: Natural History Field Journal & Spotlight Zoom (v2 Polished)
 * Course: 教科版小学科学四年级下册《植物茎叶里的运输网》
 * Builder: build_science_plant.js -> Archetype_E_Science_Map_Expedition.pptx
 *
 * v2 Refinements:
 *   - S1: Seamless left linen panel + richer deep-emerald leaf veins + larger 580px knockout "脉" window.
 *   - S2 & S5: Bound side Noto icons (`S2_Icon1..3`, `S5_IconLeft/Right`) to card entrance timing so zero orphaned icons appear before click.
 *   - S4: Fixed margin wrapping on `Truth_Card` so text sits in 2 crisp lines with zero orphan exclamation mark.
 *   - S5 & All Slides: Tightened visible character count to <= 52 chars per slide (`02..06` concise specimen numbering).
 *   - S6: Sharp archival field-label rectangles (`ShapeType.rect`) replacing rounded rects, zero plastic pills!
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const SVG_DIR = path.join(OUT_DIR, "svg_assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_E_Science_Map_Expedition.pptx");

fs.mkdirSync(SVG_DIR, { recursive: true });

// ============================================================================
// 1. Palette & Typography
// ============================================================================
const C = {
  LINEN_BG: "F6F2E7",      // 博物暖亚麻纸底
  CARD_PAPER: "FCF9F1",    // 手账便签浅米白
  INK_FOREST: "1B3B30",    // 深林墨绿主文字
  INK_MUTED: "3D5A4F",     // 植物苍绿正文
  FOREST_GREEN: "2D5A4C",  // 森林标本绿
  BRASS_GOLD: "C89643",    // 黄铜金
  KRAFT_BROWN: "6B4423",   // 牛皮纸胶带深棕字
  WATER_BLUE: "2563EB",    // 输水导管钴蓝
  WATER_LIGHT: "EAF3FF",   // 浅水蓝卡底
  SUGAR_ORANGE: "C85A17",  // 养分筛管陶土橙
  SUGAR_LIGHT: "FDF1E6",   // 浅橙卡底
  WARM_WHITE: "FFFDF7",    // 暗罩上高对比暖白字
  DARK_CYAN_GLOW: "8CE0FF",// 暗罩亮青字
  DARK_GOLD_GLOW: "FFD08A",// 暗罩亮橙金字
  BORDER_SAGE: "C5CDBF",   // 手账淡绿边线
  TRUTH_BG: "EDF6F0",      // 真相观察卡浅翠底
  GUESS_BG: "FBF2E9",      // 猜想疑问卡暖橙底
};

const FONT = {
  SERIF: "Noto Serif SC",
  SANS: "Noto Sans SC",
};

// ============================================================================
// 2. Custom Natural-History SVG Asset Generators
// ============================================================================

/**
 * Darwinian Field Journal Background (1920x1080) with subtle interior grid & clean outer 4% margins
 */
function buildFieldJournalBg() {
  const lines = [];
  for (let x = 140; x <= 1780; x += 64) {
    lines.push(`<line x1="${x}" y1="110" x2="${x}" y2="970" stroke="#DDD5C2" stroke-width="1" stroke-opacity="0.45"/>`);
  }
  for (let y = 110; y <= 970; y += 64) {
    lines.push(`<line x1="140" y1="${y}" x2="1780" y2="${y}" stroke="#DDD5C2" stroke-width="1" stroke-opacity="0.45"/>`);
  }
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="linenGlow" cx="50%" cy="46%" r="68%">
        <stop offset="0%" stop-color="#FAF7EE"/>
        <stop offset="100%" stop-color="#EFE9D8"/>
      </radialGradient>
    </defs>
    <rect width="1920" height="1080" fill="url(#linenGlow)"/>
    <g>${lines.join("")}</g>
    <rect x="86" y="72" width="1748" height="936" fill="none" stroke="#CBBFA5" stroke-width="1.5" stroke-opacity="0.65"/>
    <rect x="96" y="82" width="1728" height="916" fill="none" stroke="#D7CEB8" stroke-width="0.8" stroke-opacity="0.55"/>
    <path d="M 86 112 V 72 H 126 M 1794 72 H 1834 V 112 M 86 968 V 1008 H 126 M 1794 1008 H 1834 V 968"
          fill="none" stroke="#9F8E6E" stroke-width="2.2" stroke-opacity="0.72"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "bg_field_journal.png"), 1920);
}

/**
 * Kraft-paper hand-torn masking tape badge (replaces plastic rounded pills)
 */
function buildKraftTapeBadge() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="460" height="96" viewBox="0 0 460 96">
    <defs>
      <linearGradient id="kraftGrad" x1="0" y1="0" x2="1" y2="0.3">
        <stop offset="0%" stop-color="#E7D1A7"/>
        <stop offset="50%" stop-color="#DEC18E"/>
        <stop offset="100%" stop-color="#D7B67E"/>
      </linearGradient>
    </defs>
    <path d="M 14 14 L 444 10 L 434 26 L 448 44 L 436 62 L 446 82 L 12 86 L 22 66 L 10 48 L 22 30 Z"
          fill="url(#kraftGrad)" fill-opacity="0.93" stroke="#C09D64" stroke-width="1.5"/>
    <line x1="28" y1="22" x2="426" y2="19" stroke="#F7EAD0" stroke-width="1.2" stroke-opacity="0.55"/>
    <line x1="26" y1="75" x2="428" y2="73" stroke="#B69054" stroke-width="1" stroke-opacity="0.45"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "kraft_tape_badge.png"), 460);
}

/**
 * S1 Cover Artwork: High-Contrast Emerald Leaf Veins Network (right side x=1040..1920)
 * Transparent on left half so zero seam appears under knockout mask!
 */
function buildS1LeafVeinsArtwork() {
  const veins = [];
  const cx = 1460; // matches xPct: 76% of 1920
  const lateralPairs = [
    [cx, 880, 1120, 740, 1265, 790],
    [cx, 880, 1810, 730, 1650, 790],
    [cx, 740, 1080, 560, 1240, 630],
    [cx, 740, 1850, 560, 1680, 640],
    [cx, 600, 1070, 400, 1230, 480],
    [cx, 600, 1875, 390, 1690, 485],
    [cx, 455, 1100, 240, 1255, 340],
    [cx, 455, 1850, 235, 1670, 335],
    [cx, 320, 1180, 120, 1300, 210],
    [cx, 320, 1745, 125, 1620, 210],
  ];
  for (const [sx, sy, ex, ey, qx, qy] of lateralPairs) {
    veins.push(`<path d="M ${sx} ${sy} Q ${qx} ${qy} ${ex} ${ey}" fill="none" stroke="#BDF7CE" stroke-width="8" stroke-opacity="0.92" stroke-linecap="round"/>`);
    const mx = (sx + ex) / 2;
    const my = (sy + ey) / 2;
    const dx = ex > sx ? 92 : -92;
    veins.push(`<path d="M ${mx} ${my} Q ${mx + dx * 0.6} ${my - 45} ${mx + dx} ${my - 95}" fill="none" stroke="#8CE8AC" stroke-width="3.6" stroke-opacity="0.72" stroke-linecap="round"/>`);
    veins.push(`<path d="M ${(mx + ex) / 2} ${(my + ey) / 2} Q ${(mx + ex) / 2 + dx * 0.4} ${(my + ey) / 2 - 35} ${(mx + ex) / 2 + dx * 0.8} ${(my + ey) / 2 - 70}" fill="none" stroke="#7AD89A" stroke-width="2.6" stroke-opacity="0.60" stroke-linecap="round"/>`);
  }

  const mesh = [];
  for (let gx = 1090; gx <= 1870; gx += 62) {
    for (let gy = 100; gy <= 970; gy += 62) {
      mesh.push(`<path d="M ${gx} ${gy} L ${gx + 34} ${gy - 18} L ${gx + 62} ${gy + 10}" fill="none" stroke="#6BD492" stroke-width="1.6" stroke-opacity="0.42"/>`);
    }
  }

  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="leafBg" cx="76%" cy="50%" r="44%">
        <stop offset="0%" stop-color="#227A4E"/>
        <stop offset="55%" stop-color="#135235"/>
        <stop offset="100%" stop-color="#092E1E"/>
      </radialGradient>
      <radialGradient id="sunSpot" cx="72%" cy="38%" r="24%">
        <stop offset="0%" stop-color="#B8FF9E" stop-opacity="0.42"/>
        <stop offset="100%" stop-color="#135235" stop-opacity="0"/>
      </radialGradient>
      <clipPath id="rightLeafZone">
        <rect x="1040" y="60" width="820" height="960" rx="28"/>
      </clipPath>
    </defs>
    <g clip-path="url(#rightLeafZone)">
      <rect x="1040" y="60" width="820" height="960" fill="url(#leafBg)"/>
      <rect x="1040" y="60" width="820" height="960" fill="url(#sunSpot)"/>
      <g>${mesh.join("")}</g>
      <path d="M 1458 1020 Q 1446 560 1465 80" fill="none" stroke="#E8FFED" stroke-width="18" stroke-linecap="round" stroke-opacity="0.96"/>
      <g>${veins.join("")}</g>
    </g>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s1_leaf_veins.png"), 1920);
}

/**
 * S2 & S3 Shared Morph Hero: Complete Botanical Plant Specimen (`!!PlantHero`, 1200x1350)
 * Stem-leaf petiole junction sits precisely at (600, 520) in viewBox!
 */
function buildPlantHero() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1200" height="1350" viewBox="0 0 1200 1350">
    <defs>
      <linearGradient id="soilGrad" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#8B684C"/>
        <stop offset="100%" stop-color="#5E4330"/>
      </linearGradient>
      <linearGradient id="stemGrad" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#276348"/>
        <stop offset="48%" stop-color="#4AA074"/>
        <stop offset="100%" stop-color="#245B42"/>
      </linearGradient>
      <linearGradient id="leafLeft" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#5BB97E"/>
        <stop offset="100%" stop-color="#2B784E"/>
      </linearGradient>
      <linearGradient id="leafRight" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#64C487"/>
        <stop offset="100%" stop-color="#2F8054"/>
      </linearGradient>
    </defs>

    <!-- Soil mound -->
    <path d="M 220 1050 Q 600 985 980 1050 L 1010 1295 Q 600 1330 190 1295 Z" fill="url(#soilGrad)" fill-opacity="0.24"/>
    <path d="M 215 1045 Q 600 988 985 1045" fill="none" stroke="#8C6747" stroke-width="5" stroke-opacity="0.65" stroke-linecap="round"/>

    <!-- Roots -->
    <g fill="none" stroke="#D9C39E" stroke-linecap="round">
      <path d="M 600 1018 Q 595 1135 585 1275" stroke-width="14"/>
      <path d="M 596 1055 Q 485 1110 385 1205" stroke-width="9"/>
      <path d="M 602 1065 Q 725 1120 825 1210" stroke-width="9"/>
      <path d="M 594 1130 Q 490 1190 430 1265" stroke-width="6"/>
      <path d="M 600 1140 Q 705 1200 770 1265" stroke-width="6"/>
      <path d="M 480 1135 Q 425 1150 380 1145" stroke-width="4"/>
      <path d="M 720 1145 Q 785 1160 830 1150" stroke-width="4"/>
    </g>
    <circle cx="430" cy="1230" r="9" fill="#3B82F6" fill-opacity="0.65"/>
    <circle cx="760" cy="1220" r="10" fill="#3B82F6" fill-opacity="0.65"/>
    <circle cx="540" cy="1250" r="8" fill="#3B82F6" fill-opacity="0.55"/>

    <!-- Main stem (center x=600) -->
    <path d="M 578 1030 Q 574 750 578 480 Q 582 290 588 185 L 612 185 Q 618 290 622 480 Q 626 750 622 1030 Z"
          fill="url(#stemGrad)" stroke="#1D4B37" stroke-width="3"/>

    <!-- Translucent Vascular Channels inside Stem -->
    <path d="M 590 1010 Q 588 750 590 480 Q 592 310 595 215" fill="none" stroke="#60A5FA" stroke-width="5.5" stroke-opacity="0.82" stroke-dasharray="18,10"/>
    <path d="M 610 215 Q 613 310 612 480 Q 613 750 611 1010" fill="none" stroke="#FB923C" stroke-width="5.5" stroke-opacity="0.82" stroke-dasharray="18,10"/>

    <!-- Lower Leaves -->
    <path d="M 580 760 C 460 725 320 650 235 555 C 350 545 480 610 580 725 Z" fill="url(#leafLeft)" stroke="#1E553C" stroke-width="3"/>
    <path d="M 580 742 Q 420 650 250 562" fill="none" stroke="#B7F0C7" stroke-width="4" stroke-linecap="round"/>

    <path d="M 620 695 C 745 660 885 585 965 495 C 850 485 720 550 620 660 Z" fill="url(#leafRight)" stroke="#1E553C" stroke-width="3"/>
    <path d="M 620 676 Q 780 588 950 502" fill="none" stroke="#B7F0C7" stroke-width="4" stroke-linecap="round"/>

    <!-- HERO FOCUS JUNCTION AT (600, 520) -->
    <path d="M 582 528 Q 495 478 415 435" fill="none" stroke="#2D7B52" stroke-width="11" stroke-linecap="round"/>
    <path d="M 435 445 C 305 445 145 360 115 235 C 245 200 415 280 455 415 Z" fill="url(#leafLeft)" stroke="#1E553C" stroke-width="3.5"/>
    <path d="M 588 525 Q 375 395 135 248" fill="none" stroke="#D5FBE0" stroke-width="5" stroke-linecap="round"/>
    <path d="M 590 560 Q 588 522 505 472" fill="none" stroke="#60A5FA" stroke-width="4.5" stroke-opacity="0.90" stroke-linecap="round"/>
    <path d="M 510 490 Q 596 528 609 575" fill="none" stroke="#FB923C" stroke-width="4.5" stroke-opacity="0.90" stroke-linecap="round"/>
    <path d="M 380 398 L 285 395 M 335 370 L 295 305 M 265 328 L 195 322 M 230 306 L 205 250" fill="none" stroke="#B7F0C7" stroke-width="3" stroke-linecap="round"/>

    <path d="M 618 518 Q 705 462 790 415" fill="none" stroke="#2D7B52" stroke-width="11" stroke-linecap="round"/>
    <path d="M 770 426 C 905 426 1060 335 1085 215 C 955 185 785 265 748 400 Z" fill="url(#leafRight)" stroke="#1E553C" stroke-width="3.5"/>
    <path d="M 612 518 Q 825 385 1065 228" fill="none" stroke="#D5FBE0" stroke-width="5" stroke-linecap="round"/>
    <path d="M 610 560 Q 612 518 705 462" fill="none" stroke="#60A5FA" stroke-width="4.5" stroke-opacity="0.90" stroke-linecap="round"/>
    <path d="M 825 380 L 920 375 M 870 352 L 910 288 M 940 308 L 1010 302 M 975 285 L 1000 232" fill="none" stroke="#B7F0C7" stroke-width="3" stroke-linecap="round"/>

    <!-- Top Crown Bud -->
    <path d="M 598 220 Q 530 155 485 110 C 535 95 585 140 600 200 Z" fill="url(#leafLeft)" stroke="#1E553C" stroke-width="2.5"/>
    <path d="M 602 220 Q 670 155 715 110 C 665 95 615 140 600 200 Z" fill="url(#leafRight)" stroke="#1E553C" stroke-width="2.5"/>
    <ellipse cx="600" cy="145" rx="22" ry="34" fill="#F4D37E" stroke="#B58932" stroke-width="3"/>
    <path d="M 580 155 Q 600 185 620 155" fill="#3B875B"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "plant_hero.png"), 1200);
}

/**
 * Concentric Brass Microscope Lens (`!!BrassLens`, 1000x1000)
 */
function buildBrassLens() {
  const ticks = [];
  for (let deg = 0; deg < 360; deg += 15) {
    const rad = (deg * Math.PI) / 180;
    const r1 = 442;
    const r2 = deg % 45 === 0 ? 464 : 454;
    const x1 = (500 + r1 * Math.cos(rad)).toFixed(1);
    const y1 = (500 + r1 * Math.sin(rad)).toFixed(1);
    const x2 = (500 + r2 * Math.cos(rad)).toFixed(1);
    const y2 = (500 + r2 * Math.sin(rad)).toFixed(1);
    ticks.push(`<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="#FFF2C6" stroke-width="${deg % 45 === 0 ? 3.5 : 2}" stroke-opacity="0.88"/>`);
  }
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1000" height="1000" viewBox="0 0 1000 1000">
    <defs>
      <linearGradient id="brassRim" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#F2D48E"/>
        <stop offset="38%" stop-color="#C6913E"/>
        <stop offset="72%" stop-color="#8A5E1D"/>
        <stop offset="100%" stop-color="#E3BC6C"/>
      </linearGradient>
    </defs>
    <circle cx="500" cy="500" r="452" fill="#E9F9FF" fill-opacity="0.06"/>
    <path d="M 225 255 A 360 360 0 0 1 560 148" fill="none" stroke="#FFFFFF" stroke-width="14" stroke-opacity="0.22" stroke-linecap="round"/>
    <circle cx="500" cy="500" r="474" fill="none" stroke="url(#brassRim)" stroke-width="32"/>
    <circle cx="500" cy="500" r="490" fill="none" stroke="#5A3C10" stroke-width="3" stroke-opacity="0.72"/>
    <circle cx="500" cy="500" r="457" fill="none" stroke="#6E4A16" stroke-width="3" stroke-opacity="0.75"/>
    <g>${ticks.join("")}</g>
    <rect x="0" y="478" width="22" height="44" rx="6" fill="url(#brassRim)" stroke="#5A3C10" stroke-width="2"/>
    <rect x="978" y="478" width="22" height="44" rx="6" fill="url(#brassRim)" stroke="#5A3C10" stroke-width="2"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "brass_lens.png"), 1000);
}

/**
 * S3 Dual-Flow Motion Arrows (Water UP, Nutrients DOWN)
 */
function buildFlowArrow(direction, outName) {
  const isUp = direction === "up";
  const mainCol = isUp ? "#3B9EFF" : "#FB923C";
  const lightCol = isUp ? "#93D2FF" : "#FDE047";
  const strokeCol = isUp ? "#1D4ED8" : "#C2410C";
  const body = isUp
    ? `<path d="M 110 26 L 188 122 L 140 122 L 140 390 L 80 390 L 80 122 L 32 122 Z" fill="url(#arrGrad)" stroke="${strokeCol}" stroke-width="6" stroke-linejoin="round"/>
       <circle cx="110" cy="185" r="14" fill="#FFFFFF" fill-opacity="0.72"/>
       <circle cx="110" cy="258" r="11" fill="#FFFFFF" fill-opacity="0.60"/>
       <circle cx="110" cy="322" r="9" fill="#FFFFFF" fill-opacity="0.48"/>`
    : `<path d="M 110 394 L 188 298 L 140 298 L 140 30 L 80 30 L 80 298 L 32 298 Z" fill="url(#arrGrad)" stroke="${strokeCol}" stroke-width="6" stroke-linejoin="round"/>
       <circle cx="110" cy="235" r="14" fill="#FFF7ED" fill-opacity="0.76"/>
       <circle cx="110" cy="162" r="11" fill="#FFF7ED" fill-opacity="0.62"/>
       <circle cx="110" cy="96" r="9" fill="#FFF7ED" fill-opacity="0.50"/>`;

  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="220" height="420" viewBox="0 0 220 420">
    <defs>
      <linearGradient id="arrGrad" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="${isUp ? lightCol : mainCol}"/>
        <stop offset="100%" stop-color="${isUp ? mainCol : lightCol}"/>
      </linearGradient>
    </defs>
    ${body}
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, outName), 220);
}

/**
 * S4 Beaker with Red Ink & Celery Stalk (760x820)
 */
function buildCeleryBeaker() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="760" height="820" viewBox="0 0 760 820">
    <defs>
      <linearGradient id="redInk" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#E54D58" stop-opacity="0.78"/>
        <stop offset="100%" stop-color="#B1222E" stop-opacity="0.90"/>
      </linearGradient>
      <linearGradient id="celeryStalk" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#4A9B64"/>
        <stop offset="50%" stop-color="#76C48C"/>
        <stop offset="100%" stop-color="#3B8453"/>
      </linearGradient>
    </defs>

    <path d="M 175 290 L 195 735 Q 198 765 230 765 L 530 765 Q 562 765 565 735 L 585 290 Z"
          fill="#E4F2F5" fill-opacity="0.42" stroke="#70949E" stroke-width="5"/>

    <path d="M 340 690 Q 332 450 318 225 L 368 220 Q 380 450 385 690 Z" fill="url(#celeryStalk)" stroke="#285F3B" stroke-width="3"/>
    <path d="M 382 690 Q 395 470 428 245 L 474 252 Q 442 470 426 690 Z" fill="url(#celeryStalk)" stroke="#285F3B" stroke-width="3"/>
    <path d="M 350 695 Q 344 470 335 280" fill="none" stroke="#DC2626" stroke-width="5" stroke-linecap="round"/>
    <path d="M 366 695 Q 361 480 354 315" fill="none" stroke="#DC2626" stroke-width="4" stroke-linecap="round"/>
    <path d="M 402 695 Q 416 490 438 310" fill="none" stroke="#DC2626" stroke-width="5" stroke-linecap="round"/>
    <path d="M 416 695 Q 428 500 452 340" fill="none" stroke="#DC2626" stroke-width="4" stroke-linecap="round"/>
    <path d="M 318 228 C 255 215 215 165 235 120 C 280 125 320 165 335 218 Z" fill="#52AC70" stroke="#285F3B" stroke-width="2.5"/>
    <path d="M 345 222 C 330 150 365 95 405 105 C 418 145 395 195 365 222 Z" fill="#64BF82" stroke="#285F3B" stroke-width="2.5"/>
    <path d="M 450 250 C 495 195 555 180 572 215 C 555 260 500 280 460 262 Z" fill="#52AC70" stroke="#285F3B" stroke-width="2.5"/>

    <path d="M 188 495 Q 380 515 572 495 L 560 732 Q 557 756 528 756 L 232 756 Q 203 756 200 732 Z" fill="url(#redInk)"/>
    <ellipse cx="380" cy="495" rx="192" ry="20" fill="#F2727B" fill-opacity="0.58"/>

    <ellipse cx="380" cy="290" rx="206" ry="22" fill="none" stroke="#6B909B" stroke-width="5"/>
    <line x1="226" y1="365" x2="258" y2="365" stroke="#537680" stroke-width="4" stroke-linecap="round"/>
    <line x1="228" y1="435" x2="270" y2="435" stroke="#537680" stroke-width="4" stroke-linecap="round"/>
    <line x1="230" y1="505" x2="258" y2="505" stroke="#537680" stroke-width="4" stroke-linecap="round"/>
    <line x1="232" y1="575" x2="270" y2="575" stroke="#537680" stroke-width="4" stroke-linecap="round"/>
    <line x1="234" y1="645" x2="258" y2="645" stroke="#537680" stroke-width="4" stroke-linecap="round"/>
    <path d="M 225 335 L 238 710" fill="none" stroke="#FFFFFF" stroke-width="10" stroke-opacity="0.45" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s4_celery_beaker.png"), 760);
}

/**
 * S4 Crescent Celery Cross-Section under Microscope (520x520)
 */
function buildCeleryCrossSection() {
  const dots = [
    [130, 265], [165, 315], [215, 348], [275, 355], [335, 342], [385, 305], [412, 250],
  ];
  const dotXml = dots.map(([dx, dy]) => `
    <circle cx="${dx}" cy="${dy}" r="14" fill="#DC2626" stroke="#991B1B" stroke-width="3"/>
    <circle cx="${dx - 3}" cy="${dy - 3}" r="4.5" fill="#FCA5A5" fill-opacity="0.85"/>
  `).join("");

  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="520" height="520" viewBox="0 0 520 520">
    <circle cx="260" cy="260" r="238" fill="#FAFDF8" stroke="#C89643" stroke-width="12"/>
    <circle cx="260" cy="260" r="222" fill="none" stroke="#8FBC96" stroke-width="2" stroke-dasharray="8,6"/>
    <path d="M 96 225 C 125 355 215 395 278 392 C 365 388 430 330 442 212 C 415 170 365 205 322 230 C 265 262 200 245 142 190 C 118 175 94 195 96 225 Z"
          fill="#CFEAD2" stroke="#3F8351" stroke-width="7"/>
    ${dotXml}
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s4_cross_section.png"), 520);
}

/**
 * S5 Bidirectional Vascular Tubes (Water upward / Nutrients downward)
 */
function buildS5VerticalPipe(direction, outName) {
  const isUp = direction === "up";
  const fillCol = isUp ? "#3B82F6" : "#EA580C";
  const lightCol = isUp ? "#93C5FD" : "#FDBA74";
  const svg = isUp
    ? `<svg xmlns="http://www.w3.org/2000/svg" width="180" height="580" viewBox="0 0 180 580">
         <path d="M 90 20 L 155 105 L 115 105 L 115 555 L 65 555 L 65 105 L 25 105 Z" fill="${fillCol}" stroke="#1E40AF" stroke-width="5" stroke-linejoin="round"/>
         <circle cx="90" cy="175" r="11" fill="${lightCol}"/>
         <circle cx="90" cy="275" r="11" fill="${lightCol}"/>
         <circle cx="90" cy="375" r="11" fill="${lightCol}"/>
         <circle cx="90" cy="475" r="11" fill="${lightCol}"/>
       </svg>`
    : `<svg xmlns="http://www.w3.org/2000/svg" width="180" height="580" viewBox="0 0 180 580">
         <path d="M 90 560 L 155 475 L 115 475 L 115 25 L 65 25 L 65 475 L 25 475 Z" fill="${fillCol}" stroke="#9A3412" stroke-width="5" stroke-linejoin="round"/>
         <circle cx="90" cy="105" r="11" fill="${lightCol}"/>
         <circle cx="90" cy="205" r="11" fill="${lightCol}"/>
         <circle cx="90" cy="305" r="11" fill="${lightCol}"/>
         <circle cx="90" cy="405" r="11" fill="${lightCol}"/>
       </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, outName), 180);
}

/**
 * S6 White Flower in Blue Ink Beaker (640x720)
 */
function buildBlueFlowerBeaker() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="640" height="720" viewBox="0 0 640 720">
    <defs>
      <linearGradient id="blueInk" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#3B82F6" stop-opacity="0.78"/>
        <stop offset="100%" stop-color="#1D4ED8" stop-opacity="0.90"/>
      </linearGradient>
    </defs>
    <path d="M 155 340 L 175 655 Q 178 680 205 680 L 435 680 Q 462 680 465 655 L 485 340 Z"
          fill="#EBF5FF" fill-opacity="0.45" stroke="#6E95B2" stroke-width="5"/>
    <path d="M 312 620 Q 315 420 320 220 L 334 220 Q 330 420 328 620 Z" fill="#4E9E69" stroke="#255C38" stroke-width="3"/>
    <g transform="translate(325, 175)">
      <ellipse cx="0" cy="-65" rx="34" ry="58" fill="#FFFFFF" stroke="#B7C6D4" stroke-width="3"/>
      <ellipse cx="62" cy="-20" rx="34" ry="58" transform="rotate(72 62 -20)" fill="#FFFFFF" stroke="#B7C6D4" stroke-width="3"/>
      <ellipse cx="38" cy="52" rx="34" ry="58" transform="rotate(144 38 52)" fill="#FFFFFF" stroke="#B7C6D4" stroke-width="3"/>
      <ellipse cx="-38" cy="52" rx="34" ry="58" transform="rotate(-144 -38 52)" fill="#FFFFFF" stroke="#B7C6D4" stroke-width="3"/>
      <ellipse cx="-62" cy="-20" rx="34" ry="58" transform="rotate(-72 -62 -20)" fill="#FFFFFF" stroke="#B7C6D4" stroke-width="3"/>
      <circle cx="0" cy="0" r="24" fill="#FACC15" stroke="#CA8A04" stroke-width="3"/>
    </g>
    <path d="M 168 475 Q 320 492 472 475 L 461 652 Q 458 672 433 672 L 207 672 Q 182 672 179 652 Z" fill="url(#blueInk)"/>
    <ellipse cx="320" cy="475" rx="152" ry="16" fill="#60A5FA" fill-opacity="0.58"/>
    <ellipse cx="320" cy="340" rx="166" ry="18" fill="none" stroke="#6E95B2" stroke-width="5"/>
    <path d="M 196 375 L 208 632" fill="none" stroke="#FFFFFF" stroke-width="8" stroke-opacity="0.45" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s6_blue_beaker.png"), 640);
}

// ============================================================================
// 3. Shared Field-Journal Header & Footer Helpers (Zero micro-text, >=21pt!)
// ============================================================================
function addStationHeader(slide, tapePng, stationLabel, pageNumStr, isDark = false) {
  slide.addImage({
    path: tapePng,
    x: 0.72,
    y: 0.36,
    w: 2.95,
    h: 0.62,
  });
  slide.addText(stationLabel, {
    x: 0.78,
    y: 0.39,
    w: 2.83,
    h: 0.56,
    fontFace: FONT.SERIF,
    fontSize: 22,
    bold: true,
    color: C.KRAFT_BROWN,
    align: "center",
    valign: "middle",
    margin: 0,
  });
  slide.addText(pageNumStr, {
    x: 11.75,
    y: 0.42,
    w: 0.85,
    h: 0.46,
    fontFace: FONT.SERIF,
    fontSize: 21,
    bold: true,
    color: isDark ? C.WARM_WHITE : C.INK_MUTED,
    align: "right",
    valign: "middle",
    margin: 0,
  });
}

// ============================================================================
// 4. Main Build Routine
// ============================================================================
async function main() {
  console.log("Generating field-journal SVG & Noto assets (v2)...");
  const bgJournal = buildFieldJournalBg();
  const tapeBadge = buildKraftTapeBadge();
  const s1LeafVeins = buildS1LeafVeinsArtwork();
  const s1KnockoutMask = vault.buildKnockoutTextMask(
    path.join(SVG_DIR, "s1_knockout_mask.png"),
    {
      text: "脉",
      panelHex: "#F6F2E7",
      panelOpacity: 0.99,
      fontFamily: "Noto Serif SC",
      fontSizePx: 560,
      xPct: 76,
      yPct: 50,
    }
  );
  const plantHeroPng = buildPlantHero();
  const brassLensPng = buildBrassLens();
  const spotlightMaskPng = vault.buildSpotlightMask(
    path.join(SVG_DIR, "s3_spotlight_mask.png"),
    {
      cxIn: 8.4,
      cyIn: 3.85,
      rIn: 2.05,
      darkHex: "#152620",
      maskOpacity: 0.68,
      ringHex: "#D4A359",
    }
  );
  const waterArrowPng = buildFlowArrow("up", "water_arrow.png");
  const sugarArrowPng = buildFlowArrow("down", "sugar_arrow.png");
  const celeryBeakerPng = buildCeleryBeaker();
  const crossSectionPng = buildCeleryCrossSection();
  const pipeWaterPng = buildS5VerticalPipe("up", "s5_water_pipe.png");
  const pipeSugarPng = buildS5VerticalPipe("down", "s5_sugar_pipe.png");
  const blueFlowerBeakerPng = buildBlueFlowerBeaker();

  const notoSeedling = vault.renderNoto("seedling", 512);
  const notoHerb = vault.renderNoto("herb", 512);
  const notoMicroscope = vault.renderNoto("microscope", 512);
  const notoDroplet = vault.renderNoto("droplet", 512);
  const notoSun = vault.renderNoto("sun", 512);

  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "小学科学博物探险流派";
  pres.title = "植物茎叶里的运输网";

  // --------------------------------------------------------------------------
  // SLIDE 1: Giant Knockout Character Cover ("脉") — 0 Click Animations
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgJournal };

    // Right-side emerald leaf veins (transparent on left so zero color seam!)
    s.addImage({ path: s1LeafVeins, x: 0, y: 0, w: 13.333, h: 7.5 });

    // Top optical knockout mask revealing deep emerald leaf veins inside giant "脉"
    s.addImage({ path: s1KnockoutMask, x: 0, y: 0, w: 13.333, h: 7.5 });

    // Left-side kraft tape curriculum badge
    s.addImage({ path: tapeBadge, x: 0.85, y: 1.05, w: 4.55, h: 0.66 });
    s.addText("教科版四年级科学 · 植物单元", {
      x: 0.90,
      y: 1.08,
      w: 4.45,
      h: 0.60,
      fontFace: FONT.SERIF,
      fontSize: 22,
      bold: true,
      color: C.KRAFT_BROWN,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    s.addText("植物茎叶里的\n运输网", {
      x: 0.85,
      y: 2.05,
      w: 5.95,
      h: 2.25,
      fontFace: FONT.SERIF,
      fontSize: 54,
      bold: true,
      color: C.INK_FOREST,
      lineSpacingMultiple: 1.22,
      valign: "top",
      margin: 0,
    });

    s.addShape(pres.ShapeType.line, {
      x: 0.90,
      y: 4.48,
      w: 2.65,
      h: 0,
      line: { color: C.BRASS_GOLD, width: 2.5 },
    });

    s.addText("一滴水怎样从根部爬上枝头？", {
      x: 0.85,
      y: 4.75,
      w: 5.85,
      h: 0.65,
      fontFace: FONT.SANS,
      fontSize: 25,
      color: C.INK_MUTED,
      valign: "middle",
      margin: 0,
    });

    s.addImage({ path: notoSeedling, x: 0.88, y: 5.75, w: 0.76, h: 0.76 });
    s.addText("田野观察手账 · 显微探索篇", {
      x: 1.78,
      y: 5.82,
      w: 4.25,
      h: 0.62,
      fontFace: FONT.SERIF,
      fontSize: 22,
      bold: true,
      color: C.FOREST_GREEN,
      valign: "middle",
      margin: 0,
    });

    s.addNotes(
      "【封面导学话术】\n1. 同学们，观察屏幕右侧巨大的“脉”字窗口——你们在笔画里面看到了什么？（叶片上纵横交错的叶脉！）\n2. 树根埋在泥土里喝水，高高的树梢又是怎么喝到水的呢？今天我们打开达尔文式田野观察手账，一起潜入植物茎和叶的内部，寻找那张看不见的“运输网”。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 2: Global Plant Expedition Map (`!!PlantHero` + `!!BrassLens`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgJournal };
    addStationHeader(s, tapeBadge, "第一站 · 寻迹", "02");

    s.addText("植物的运输路线", {
      x: 0.88,
      y: 1.18,
      w: 5.20,
      h: 0.72,
      fontFace: FONT.SERIF,
      fontSize: 34,
      bold: true,
      color: C.INK_FOREST,
      margin: 0,
    });

    const stations = [
      {
        name: "S2_Step1",
        iconName: "S2_Icon1",
        y: 2.15,
        icon: notoDroplet,
        accent: C.WATER_BLUE,
        text: "① 根部：吸收土壤水分",
      },
      {
        name: "S2_Step2",
        iconName: "S2_Icon2",
        y: 3.55,
        icon: notoSeedling,
        accent: C.FOREST_GREEN,
        text: "② 茎干：向上输送水分",
      },
      {
        name: "S2_Step3",
        iconName: "S2_Icon3",
        y: 4.95,
        icon: notoSun,
        accent: C.SUGAR_ORANGE,
        text: "③ 叶片：阳光制造养分",
      },
    ];

    stations.forEach((st) => {
      s.addText("      " + st.text, {
        shape: pres.ShapeType.rect,
        objectName: st.name,
        x: 0.90,
        y: st.y,
        w: 5.35,
        h: 1.08,
        fill: { color: C.CARD_PAPER },
        line: { color: st.accent, width: 1.6 },
        fontFace: FONT.SANS,
        fontSize: 23,
        bold: true,
        color: C.INK_FOREST,
        align: "left",
        valign: "middle",
        margin: [14, 14, 6, 6],
      });
      s.addImage({
        path: st.icon,
        objectName: st.iconName,
        x: 1.08,
        y: st.y + 0.24,
        w: 0.58,
        h: 0.58,
      });
    });

    // Shared Morph Hero Plant (x=6.80, y=1.65, w=4.40, h=4.95)
    s.addImage({
      path: plantHeroPng,
      objectName: "!!PlantHero",
      x: 6.80,
      y: 1.65,
      w: 4.40,
      h: 4.95,
    });

    // Concentric Brass Lens hovering cleanly over stem-leaf junction (w=1.50, h=1.50)
    s.addImage({
      path: brassLensPng,
      objectName: "!!BrassLens",
      x: 8.25,
      y: 2.81,
      w: 1.50,
      h: 1.50,
    });

    s.addNotes(
      "【第一站 · 寻迹教学提示】\n1. 单击鼠标一次，左侧三张田野手账便签及图标会按①根部→②茎干→③叶片的顺序错峰浮现。\n2. 请学生指一指屏幕右侧植物身上的黄铜放大镜正停在哪里？（茎和叶柄交界的主脉处！）接下来我们将推近显微镜，把茎叶交界处放大 2.1 倍一探究竟！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 3: 2.1x Morph Spotlight Zoom (`!!PlantHero` + `Spotlight` + `!!BrassLens`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgJournal };

    // 1. Zoomed !!PlantHero (2.1x: w=9.24, h=10.395) -> ZERO entrance animations!
    s.addImage({
      path: plantHeroPng,
      objectName: "!!PlantHero",
      x: 3.78,
      y: -0.154,
      w: 9.24,
      h: 10.395,
    });

    // 2. Dual-Flow Motion Arrows inside spotlight hole (`move_by` on click)
    s.addImage({
      path: waterArrowPng,
      objectName: "Water_Arrow",
      x: 7.72,
      y: 4.10,
      w: 0.46,
      h: 0.88,
    });
    s.addImage({
      path: sugarArrowPng,
      objectName: "Sugar_Arrow",
      x: 8.64,
      y: 2.68,
      w: 0.46,
      h: 0.88,
    });

    // 3. v2.5 Spotlight Dark Mask (cx=8.4", cy=3.85", r=2.05")
    s.addImage({
      path: spotlightMaskPng,
      x: 0,
      y: 0,
      w: 13.333,
      h: 7.5,
    });

    // 4. Concentric !!BrassLens smoothly morphed to w=4.15", h=4.15" -> ZERO entrance animations!
    s.addImage({
      path: brassLensPng,
      objectName: "!!BrassLens",
      x: 6.325,
      y: 1.775,
      w: 4.15,
      h: 4.15,
    });

    // 5. Station Header ON TOP of spotlight mask
    addStationHeader(s, tapeBadge, "第二站 · 变焦", "03", true);

    // 6. Left-half high-contrast warm-white explanations ON TOP of dark mask (total <= 50 chars)
    s.addText("显微镜下的双行道", {
      objectName: "S3_Title",
      x: 0.85,
      y: 1.38,
      w: 5.10,
      h: 0.72,
      fontFace: FONT.SERIF,
      fontSize: 34,
      bold: true,
      color: C.WARM_WHITE,
      margin: 0,
    });

    s.addText(
      [
        {
          text: "导管（自下而上）\n",
          options: { fontFace: FONT.SERIF, fontSize: 24, bold: true, color: C.DARK_CYAN_GLOW },
        },
        {
          text: "送根部水分到全株",
          options: { fontFace: FONT.SANS, fontSize: 22, color: C.WARM_WHITE },
        },
      ],
      {
        shape: pres.ShapeType.rect,
        objectName: "S3_WaterCard",
        x: 0.85,
        y: 2.38,
        w: 5.05,
        h: 1.52,
        fill: { color: "13241E", transparency: 24 },
        line: { color: "60A5FA", width: 2.0 },
        lineSpacingMultiple: 1.35,
        valign: "middle",
        margin: [18, 16, 12, 12],
      }
    );

    s.addText(
      [
        {
          text: "筛管（自上而下）\n",
          options: { fontFace: FONT.SERIF, fontSize: 24, bold: true, color: C.DARK_GOLD_GLOW },
        },
        {
          text: "运叶片养分给根茎",
          options: { fontFace: FONT.SANS, fontSize: 22, color: C.WARM_WHITE },
        },
      ],
      {
        shape: pres.ShapeType.rect,
        objectName: "S3_SugarCard",
        x: 0.85,
        y: 4.28,
        w: 5.05,
        h: 1.52,
        fill: { color: "13241E", transparency: 24 },
        line: { color: "FB923C", width: 2.0 },
        lineSpacingMultiple: 1.35,
        valign: "middle",
        margin: [18, 16, 12, 12],
      }
    );

    s.addNotes(
      "【第二站 · 显微变焦教学话术】\n1. 翻页时触发 950ms Morph 空间变焦：整株植物自动放大 2.1 倍，黄铜镜头同步套准聚光圆孔，聚焦在茎叶交界主脉！\n2. 左侧深暗罩上的暖白文字依次柔和浮现，引导观察：植物体内其实是“双行道”。\n3. 教师单击 1 次鼠标：聚光孔内的蓝色导管箭头向上流动、暖橙筛管箭头向下流动，直观演示“水往上走、养往下运”。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 4: Red-Ink Celery Experiment (In-place `fade_out` -> `zoom_in`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgJournal };
    addStationHeader(s, tapeBadge, "第三站 · 实验", "04");

    s.addText("红墨水芹菜实验", {
      x: 0.88,
      y: 1.18,
      w: 5.20,
      h: 0.72,
      fontFace: FONT.SERIF,
      fontSize: 34,
      bold: true,
      color: C.INK_FOREST,
      margin: 0,
    });

    s.addImage({
      path: celeryBeakerPng,
      x: 1.10,
      y: 1.98,
      w: 3.70,
      h: 3.99,
    });

    s.addImage({
      path: notoMicroscope,
      objectName: "S4_ScopeIcon",
      x: 4.45,
      y: 2.12,
      w: 0.95,
      h: 0.95,
    });

    s.addText("横切茎截面", {
      x: 0.95,
      y: 6.08,
      w: 4.10,
      h: 0.55,
      fontFace: FONT.SANS,
      fontSize: 22,
      bold: true,
      color: C.INK_MUTED,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    const cardX = 5.85, cardY = 2.08, cardW = 6.55, cardH = 4.15;

    // Misconception Card (fades out on click 1)
    s.addText(
      [
        {
          text: "实验猜想\n",
          options: { fontFace: FONT.SERIF, fontSize: 28, bold: true, color: C.SUGAR_ORANGE },
        },
        {
          text: "整根茎里面都通红？",
          options: { fontFace: FONT.SANS, fontSize: 26, color: C.INK_FOREST },
        },
      ],
      {
        shape: pres.ShapeType.rect,
        objectName: "Guess_Card",
        x: cardX,
        y: cardY,
        w: cardW,
        h: cardH,
        fill: { color: C.GUESS_BG },
        line: { color: C.SUGAR_ORANGE, width: 2.0, dashType: "dash" },
        lineSpacingMultiple: 1.55,
        align: "center",
        valign: "middle",
        margin: [24, 24, 18, 18],
      }
    );

    // Truth Card (right margin 195pt leaves crisp space for S4_CrossSection, zero orphan chars!)
    s.addText(
      [
        {
          text: "观察真相\n",
          options: { fontFace: FONT.SERIF, fontSize: 28, bold: true, color: C.FOREST_GREEN },
        },
        {
          text: "一圈整齐小红点——\n那就是导管！",
          options: { fontFace: FONT.SANS, fontSize: 25, bold: true, color: C.INK_FOREST },
        },
      ],
      {
        shape: pres.ShapeType.rect,
        objectName: "Truth_Card",
        x: cardX,
        y: cardY,
        w: cardW,
        h: cardH,
        fill: { color: C.TRUTH_BG },
        line: { color: C.FOREST_GREEN, width: 2.2 },
        lineSpacingMultiple: 1.52,
        align: "left",
        valign: "middle",
        margin: [28, 195, 18, 18],
      }
    );

    s.addImage({
      path: crossSectionPng,
      objectName: "S4_CrossSection",
      x: cardX + 3.88,
      y: cardY + 0.85,
      w: 2.42,
      h: 2.42,
    });

    s.addNotes(
      "【第三站 · 芹菜浸泡实验演示话术】\n1. 教师先展示左侧红墨水中的芹菜，问学生：如果横切开芹菜茎，里面是不是全都变成通红一片？\n2. 让学生讨论后，单击 1 次鼠标：右侧“实验猜想”卡片原位淡出擦除，紧接着“观察真相”连同芹菜横切面显微圆盘一起放大弹出，显微镜图标同步脉冲提示——原来只有外围一圈排列整齐的小红点变红，这些红点就是输水的导管！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 5: Bidirectional Transport Comparison (`push_up` + `wipe_btt`/`wipe_ttb`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgJournal };
    addStationHeader(s, tapeBadge, "第四站 · 对比", "05");

    s.addText("茎里的两条运输线", {
      x: 0.88,
      y: 1.18,
      w: 6.50,
      h: 0.72,
      fontFace: FONT.SERIF,
      fontSize: 34,
      bold: true,
      color: C.INK_FOREST,
      margin: 0,
    });

    s.addShape(pres.ShapeType.line, {
      x: 6.666,
      y: 2.15,
      w: 0,
      h: 4.55,
      line: { color: C.BORDER_SAGE, width: 1.8, dashType: "dot" },
    });

    // Left column: Xylem (Water UP -> wipe_btt)
    s.addImage({
      path: pipeWaterPng,
      objectName: "Pipe_Water",
      x: 1.10,
      y: 2.30,
      w: 1.08,
      h: 3.48,
    });

    s.addText(
      [
        {
          text: "导管 · 向上\n",
          options: { fontFace: FONT.SERIF, fontSize: 27, bold: true, color: C.WATER_BLUE },
        },
        {
          text: "根 → 茎 → 叶\n",
          options: { fontFace: FONT.SANS, fontSize: 24, bold: true, color: C.INK_FOREST },
        },
        {
          text: "运送水分和无机盐",
          options: { fontFace: FONT.SANS, fontSize: 23, color: C.INK_MUTED },
        },
      ],
      {
        shape: pres.ShapeType.rect,
        objectName: "S5_LeftCard",
        x: 2.35,
        y: 2.32,
        w: 3.85,
        h: 3.45,
        fill: { color: C.WATER_LIGHT },
        line: { color: C.WATER_BLUE, width: 1.8 },
        lineSpacingMultiple: 1.48,
        valign: "middle",
        margin: [22, 16, 12, 12],
      }
    );
    s.addImage({
      path: notoDroplet,
      objectName: "S5_IconLeft",
      x: 5.38,
      y: 2.52,
      w: 0.58,
      h: 0.58,
    });

    // Right column: Phloem (Nutrients DOWN -> wipe_ttb)
    s.addImage({
      path: pipeSugarPng,
      objectName: "Pipe_Sugar",
      x: 11.15,
      y: 2.30,
      w: 1.08,
      h: 3.48,
    });

    s.addText(
      [
        {
          text: "筛管 · 向下\n",
          options: { fontFace: FONT.SERIF, fontSize: 27, bold: true, color: C.SUGAR_ORANGE },
        },
        {
          text: "叶 → 茎 → 根\n",
          options: { fontFace: FONT.SANS, fontSize: 24, bold: true, color: C.INK_FOREST },
        },
        {
          text: "运送叶制造的养分",
          options: { fontFace: FONT.SANS, fontSize: 23, color: C.INK_MUTED },
        },
      ],
      {
        shape: pres.ShapeType.rect,
        objectName: "S5_RightCard",
        x: 7.12,
        y: 2.32,
        w: 3.85,
        h: 3.45,
        fill: { color: C.SUGAR_LIGHT },
        line: { color: C.SUGAR_ORANGE, width: 1.8 },
        lineSpacingMultiple: 1.48,
        valign: "middle",
        margin: [22, 16, 12, 12],
      }
    );
    s.addImage({
      path: notoHerb,
      objectName: "S5_IconRight",
      x: 10.15,
      y: 2.52,
      w: 0.58,
      h: 0.58,
    });

    s.addNotes(
      "【第四站 · 对比总结教学提示】\n1. 页面采用向上推入（push_up）过渡，呼应水分由根向叶攀升的方向。\n2. 第 1 次单击鼠标：先揭示左侧蓝色导管卡片及水滴图标，紧接着水柱箭标自下而上（wipe_btt）生长。\n3. 第 2 次单击鼠标：再揭示右侧暖橙筛管卡片及绿叶图标，养分箭标自上而下（wipe_ttb）生长，帮助学生建立完整的“双向运输网”科学概念。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 6: Interactive Quiz (`wrong` shake / `right` scale_pop + `zoom_in`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgJournal };
    addStationHeader(s, tapeBadge, "第五站 闯关", "06");

    s.addImage({
      path: blueFlowerBeakerPng,
      x: 0.92,
      y: 1.65,
      w: 3.55,
      h: 4.00,
    });

    s.addText("把白花插进蓝墨水里，\n哪部分最先变蓝？", {
      x: 4.75,
      y: 1.25,
      w: 7.60,
      h: 1.28,
      fontFace: FONT.SERIF,
      fontSize: 30,
      bold: true,
      color: C.INK_FOREST,
      lineSpacingMultiple: 1.32,
      valign: "middle",
      margin: 0,
    });

    // 3 Single-object archival specimen-slip option buttons (sharp rect, >=24pt!)
    const options = [
      { name: "Opt_A", y: 2.72, label: "花瓣边缘" },
      { name: "Opt_B", y: 3.68, label: "茎和花瓣里的细脉" },
      { name: "Opt_C", y: 4.64, label: "整片叶子背面" },
    ];

    options.forEach((opt) => {
      s.addText(opt.label, {
        shape: pres.ShapeType.rect,
        objectName: opt.name,
        x: 4.82,
        y: opt.y,
        w: 6.95,
        h: 0.78,
        fill: { color: C.CARD_PAPER },
        line: { color: C.FOREST_GREEN, width: 1.6 },
        fontFace: FONT.SANS,
        fontSize: 24,
        bold: true,
        color: C.INK_FOREST,
        align: "left",
        valign: "middle",
        margin: [22, 16, 6, 6],
      });
    });

    s.addText("导管在细脉里输水！", {
      shape: pres.ShapeType.rect,
      objectName: "Sci_Explain",
      x: 4.82,
      y: 5.66,
      w: 6.95,
      h: 0.86,
      fill: { color: C.TRUTH_BG },
      line: { color: C.FOREST_GREEN, width: 2.0 },
      fontFace: FONT.SERIF,
      fontSize: 25,
      bold: true,
      color: C.FOREST_GREEN,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    s.addNotes(
      "【第五站 · 互动闯关使用说明】\n1. 三枚手账选项卡片均已绑定原生课堂测验触发器（quiz）。\n2. 教师根据学生举手回答，直接点按对应选项卡片：\n   - 若选“花瓣边缘”或“整片叶子背面”，卡片会原地震动（shake）提示再想想；\n   - 若选“茎和花瓣里的细脉”，卡片脉冲放大（scale_pop）并同步弹出下方科学结论卡“导管就在细脉里输水！”。\n3. 课后可布置家庭小实验：用蓝墨水或食用色素浸泡白色康乃馨，第二天拍照记录花瓣脉络变化。"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT_OK -> " + OUT_PPTX);

  const motionKit = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");
  const motionSpec = path.join(OUT_DIR, "motion_science.json");
  if (fs.existsSync(motionKit) && fs.existsSync(motionSpec)) {
    execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", motionSpec], { stdio: "inherit" });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
