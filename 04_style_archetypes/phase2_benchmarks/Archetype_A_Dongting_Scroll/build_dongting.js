/**
 * Phase 2 Benchmark — Archetype A: Ancient Poetry Ink-Wash Panoramic Scroll
 * Course: 统编版小学语文四年级上册古诗《望洞庭》（[唐] 刘禹锡）
 * Builder: build_dongting.js -> Archetype_A_Dongting_Scroll.pptx
 *
 * Design Principles:
 *   1. Zero top-left brown rounded capsule! Pure Song-Dynasty Oriental calligraphy & painting aesthetics:
 *      Cinnabar square seal stamps (诵诗/识字/入画/品喻/寻踪, >=21pt) + dry-brush flying-white ink stroke.
 *   2. Zero unconscious micro-text: ALL text >= 21pt! Zero English tags, zero "点我揭晓" click prompts,
 *      zero AI meta self-brag. 100% teacher guidance & interaction scripts in Speaker Notes.
 *   3. Continuous 3840x500 mathematical bezier blue-green ink landscape scroll across S3 -> S4,
 *      paired with `"push_left"` transition so S3's right mid-slope seamlessly meets S4's peak & Junshan island!
 *   4. S5 symmetrical Song woodblock double-page spread w/ `"page_curl"` 3D book transition.
 *   5. S6 single-object native interactive poetry slips (`Btn_1..3` -> `Ans_1..3` w/ `zoom_in`).
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const SVG_DIR = path.join(OUT_DIR, "svg_assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_A_Dongting_Scroll.pptx");

fs.mkdirSync(SVG_DIR, { recursive: true });

// ============================================================================
// 1. Palette & Authentic Chinese Typography
// ============================================================================
const C = {
  INK_DEEP: "1F2A28",     // 松烟深墨
  INK_SOFT: "3C4E4A",     // 苍山淡墨
  INK_MUTED: "5A6E69",    // 远烟灰墨
  JADE_TEAL: "2B5B53",    // 石青黛翠
  JADE_LIGHT: "4E8577",   // 青螺石绿
  CINNABAR: "B83B2A",     // 朱砂印红
  PAPER_WARM: "F6F1E5",   // 温润宣纸
  PAPER_IVORY: "FCF9F2",  // 玉版古籍笺
  SEAL_TEXT: "FAF6ED",    // 印章阴文暖白
  GOLD_LINE: "CBB78D",    // 泥金细边
  BORDER_OLD: "B5A68C",   // 宋刻古籍边线
};

const FONT = {
  CALLIGRAPHY: "STXingkai", // 华文行楷（大诗题）
  KAITI: "STKaiti",         // 华文楷体（古诗原句、米字格生字、古风诗笺）
  SERIF: "Noto Serif SC",   // 思源宋体（印文、页题跋、词条小标）
  SANS: "Noto Sans SC",     // 思源黑体（标准声调拼音、清朗释义）
};

// ============================================================================
// 2. Custom Song-Dynasty Ink & Blue-Green SVG Generators (`renderSvgToPng`)
// ============================================================================

/**
 * S1 Cover: Song-Dynasty Silk Round Fan (团扇) — Autumn Moon Over Dongting Lake
 */
function buildS1MoonRoundel() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 1000" width="1000" height="1000">
    <defs>
      <clipPath id="fanClip">
        <circle cx="500" cy="500" r="415"/>
      </clipPath>
      <linearGradient id="skyWash" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#D7E3DF" stop-opacity="0.72"/>
        <stop offset="52%" stop-color="#EFECE1" stop-opacity="0.55"/>
        <stop offset="100%" stop-color="#CDDCD7" stop-opacity="0.78"/>
      </linearGradient>
      <radialGradient id="moonHalo" cx="0.5" cy="0.5" r="0.5">
        <stop offset="0%" stop-color="#FFF9E6" stop-opacity="0.96"/>
        <stop offset="35%" stop-color="#F3DFB3" stop-opacity="0.65"/>
        <stop offset="70%" stop-color="#E7CE98" stop-opacity="0.22"/>
        <stop offset="100%" stop-color="#E7CE98" stop-opacity="0"/>
      </radialGradient>
      <linearGradient id="farMtn" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#5B827B" stop-opacity="0.52"/>
        <stop offset="100%" stop-color="#9BB5AE" stop-opacity="0.08"/>
      </linearGradient>
      <linearGradient id="junShan" x1="0.2" y1="0" x2="0.8" y2="1">
        <stop offset="0%" stop-color="#27564E" stop-opacity="0.92"/>
        <stop offset="55%" stop-color="#4A8173" stop-opacity="0.86"/>
        <stop offset="100%" stop-color="#84A99E" stop-opacity="0.25"/>
      </linearGradient>
      <linearGradient id="lakeMirror" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#E5ECE8" stop-opacity="0.35"/>
        <stop offset="50%" stop-color="#BDD0CA" stop-opacity="0.52"/>
        <stop offset="100%" stop-color="#9BB4AD" stop-opacity="0.68"/>
      </linearGradient>
      <linearGradient id="mistBand" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#F7F3E8" stop-opacity="0"/>
        <stop offset="30%" stop-color="#F7F3E8" stop-opacity="0.82"/>
        <stop offset="70%" stop-color="#F7F3E8" stop-opacity="0.82"/>
        <stop offset="100%" stop-color="#F7F3E8" stop-opacity="0"/>
      </linearGradient>
    </defs>

    <!-- Soft outer ink aura -->
    <circle cx="500" cy="500" r="432" fill="none" stroke="#6E827C" stroke-width="1.5" stroke-opacity="0.28"/>

    <g clip-path="url(#fanClip)">
      <!-- Silk base wash -->
      <rect x="80" y="80" width="840" height="840" fill="url(#skyWash)"/>

      <!-- Warm Autumn Moon & Halo -->
      <circle cx="640" cy="285" r="175" fill="url(#moonHalo)"/>
      <circle cx="640" cy="285" r="56" fill="#FDF5DF" opacity="0.96"/>
      <circle cx="640" cy="285" r="56" fill="none" stroke="#E5C98B" stroke-width="2" stroke-opacity="0.55"/>

      <!-- Distant misty mountains -->
      <path d="M 70 545 Q 195 430 330 485 T 590 465 T 840 420 L 930 560 L 70 560 Z" fill="url(#farMtn)"/>
      <path d="M 460 555 Q 610 455 745 490 T 940 465 L 940 575 L 460 575 Z" fill="#466D66" opacity="0.28"/>

      <!-- Calm mirror lake surface -->
      <rect x="80" y="545" width="840" height="380" fill="url(#lakeMirror)"/>
      <line x1="80" y1="548" x2="920" y2="548" stroke="#7A9790" stroke-width="1.5" stroke-opacity="0.35"/>

      <!-- Qingluo (Junshan Island) floating on silver lake -->
      <path d="M 215 612 C 255 602, 282 542, 325 522 C 355 508, 372 470, 405 468 C 438 466, 458 510, 492 528 C 530 548, 562 596, 602 612 Z" fill="url(#junShan)"/>
      <!-- Layered spiral ridge highlights on Junshan -->
      <path d="M 295 588 C 332 560, 368 515, 405 496 C 432 512, 455 552, 502 585 Z" fill="#649B8B" opacity="0.42"/>
      <path d="M 352 555 C 378 525, 396 485, 408 472 C 422 490, 438 525, 458 552 Z" fill="#1E463F" opacity="0.46"/>
      <!-- Subtle reflection under Junshan -->
      <ellipse cx="408" cy="624" rx="175" ry="18" fill="#3B6960" opacity="0.22"/>

      <!-- Waist mist around mountain & water -->
      <ellipse cx="420" cy="552" rx="340" ry="24" fill="url(#mistBand)"/>
      <ellipse cx="690" cy="522" rx="240" ry="18" fill="url(#mistBand)"/>

      <!-- Golden moon reflection ripples on calm lake -->
      <g fill="#F6E6BE" opacity="0.78">
        <ellipse cx="640" cy="602" rx="58" ry="4.5"/>
        <ellipse cx="640" cy="626" rx="74" ry="5"/>
        <ellipse cx="640" cy="652" rx="48" ry="4"/>
        <ellipse cx="640" cy="678" rx="62" ry="4.2"/>
        <ellipse cx="640" cy="706" rx="38" ry="3.5"/>
        <ellipse cx="640" cy="734" rx="24" ry="2.8"/>
      </g>

      <!-- Delicate silver-white water lines -->
      <g stroke="#FAF7EE" stroke-linecap="round" fill="none">
        <path d="M 165 655 Q 255 648 345 655" stroke-width="2.2" stroke-opacity="0.55"/>
        <path d="M 230 715 Q 360 707 490 715" stroke-width="2" stroke-opacity="0.48"/>
        <path d="M 480 778 Q 610 770 740 778" stroke-width="2.2" stroke-opacity="0.52"/>
        <path d="M 310 832 Q 445 825 580 832" stroke-width="1.8" stroke-opacity="0.42"/>
      </g>

      <!-- Minimalist lone skiff silhouette in distance -->
      <path d="M 235 748 Q 272 758 312 746 L 298 756 Q 270 763 246 755 Z" fill="#2A3E3A" opacity="0.65"/>
    </g>

    <!-- Song Silk Fan Double Rim -->
    <circle cx="500" cy="500" r="415" fill="none" stroke="#3B504B" stroke-width="3.2" stroke-opacity="0.52"/>
    <circle cx="500" cy="500" r="403" fill="none" stroke="#6E827C" stroke-width="1.2" stroke-opacity="0.38"/>

    <!-- Escaping ink cloud wisps breaking the circle -->
    <path d="M 760 205 C 820 195, 875 210, 930 198 C 885 222, 825 218, 772 222 Z" fill="#627B74" opacity="0.24"/>
    <path d="M 85 635 C 145 625, 205 640, 265 628 C 215 650, 150 648, 95 650 Z" fill="#627B74" opacity="0.22"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s1_moon_roundel.png"), 1100);
}

/**
 * Header & Poem Calligraphic Dry-Brush Flying-White Ink Stroke (飞白墨线)
 */
function buildInkBrushDivider() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1200 44" width="1200" height="44">
    <defs>
      <linearGradient id="brushGrad" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#223D38" stop-opacity="0.88"/>
        <stop offset="45%" stop-color="#2E5750" stop-opacity="0.68"/>
        <stop offset="82%" stop-color="#4A746C" stop-opacity="0.28"/>
        <stop offset="100%" stop-color="#4A746C" stop-opacity="0"/>
      </linearGradient>
    </defs>
    <!-- Brush entry press + tapering flying-white bristles -->
    <path d="M 18 22 C 12 15, 24 11, 46 14 C 310 12, 740 16, 1170 18 C 910 23, 380 25, 38 28 C 22 29, 14 26, 18 22 Z" fill="url(#brushGrad)"/>
    <path d="M 480 24 C 710 22, 960 24, 1185 23" stroke="url(#brushGrad)" stroke-width="2.4" stroke-linecap="round" fill="none"/>
    <path d="M 640 14 C 830 13, 1020 15, 1150 15" stroke="url(#brushGrad)" stroke-width="1.5" stroke-linecap="round" fill="none"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "ink_divider_brush.png"), 1200);
}

/**
 * Subtle Song-style Paper Slip Base for S2 Literacy Cards (古帖宣纸衬笺)
 */
function buildS2VocabSlip() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 900 780" width="900" height="780">
    <rect x="8" y="8" width="884" height="764" rx="14" fill="#FCF9F1" fill-opacity="0.92" stroke="#C7B9A1" stroke-width="2"/>
    <rect x="22" y="22" width="856" height="736" rx="8" fill="none" stroke="#DDD2BE" stroke-width="1"/>
    <!-- Delicate Song corner fret accents -->
    <path d="M 22 58 L 58 58 L 58 22" fill="none" stroke="#B7A68B" stroke-width="1.5"/>
    <path d="M 878 58 L 842 58 L 842 22" fill="none" stroke="#B7A68B" stroke-width="1.5"/>
    <path d="M 22 722 L 58 722 L 58 758" fill="none" stroke="#B7A68B" stroke-width="1.5"/>
    <path d="M 878 722 L 842 722 L 842 758" fill="none" stroke="#B7A68B" stroke-width="1.5"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s2_slip_bg.png"), 900);
}

/**
 * CORE INNOVATION: S3 -> S4 Continuous 3840x500 Song Blue-Green Ink Panoramic Scroll!
 * Uses ONE shared mathematical coordinate space (0..3840 x 0..500) sliced cleanly at x = 1920:
 *   - S3 (`viewBox="0 0 1920 500"`): Calm unpolished-mirror lake, moon reflection, distant mist,
 *     and at right edge (x = 1600..1920) a verdant mountain slope climbing smoothly to (1920, 228)!
 *   - S4 (`viewBox="1920 0 1920 500"`): Starts at EXACT (1920, 228) mid-slope with identical tangent,
 *     soaring to majestic emerald peaks (x = 2150, y = 122), then opening onto a luminous silver-plate
 *     bay cradling the spiral emerald Qingluo (Junshan Island) at x = 3200!
 */
function buildContinuousPanoramicScrolls() {
  const sharedInner = `
    <defs>
      <linearGradient id="distantMistMtn" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#6B928A" stop-opacity="0.42"/>
        <stop offset="75%" stop-color="#A6BEB7" stop-opacity="0.16"/>
        <stop offset="100%" stop-color="#F6F1E5" stop-opacity="0"/>
      </linearGradient>
      <linearGradient id="emeraldMainMtn" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#25544C" stop-opacity="0.90"/>
        <stop offset="48%" stop-color="#4A8173" stop-opacity="0.78"/>
        <stop offset="88%" stop-color="#8EB0A6" stop-opacity="0.32"/>
        <stop offset="100%" stop-color="#C8DAD4" stop-opacity="0.05"/>
      </linearGradient>
      <linearGradient id="sunlitSlope" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="#69A18E" stop-opacity="0.58"/>
        <stop offset="100%" stop-color="#2E5E55" stop-opacity="0.08"/>
      </linearGradient>
      <linearGradient id="lakeWash" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="#DCE6E2" stop-opacity="0.0"/>
        <stop offset="22%" stop-color="#CBDAD5" stop-opacity="0.44"/>
        <stop offset="65%" stop-color="#B1C7C0" stop-opacity="0.62"/>
        <stop offset="100%" stop-color="#96B1A9" stop-opacity="0.76"/>
      </linearGradient>
      <radialGradient id="s3MoonGlow" cx="0.5" cy="0.5" r="0.5">
        <stop offset="0%" stop-color="#FFF7DF" stop-opacity="0.92"/>
        <stop offset="45%" stop-color="#EED7A1" stop-opacity="0.42"/>
        <stop offset="100%" stop-color="#EED7A1" stop-opacity="0"/>
      </radialGradient>
      <radialGradient id="silverPlateSheen" cx="0.5" cy="0.5" r="0.5">
        <stop offset="0%" stop-color="#FFFFFF" stop-opacity="0.82"/>
        <stop offset="58%" stop-color="#F2F6F4" stop-opacity="0.48"/>
        <stop offset="88%" stop-color="#DCE8E4" stop-opacity="0.18"/>
        <stop offset="100%" stop-color="#DCE8E4" stop-opacity="0"/>
      </radialGradient>
      <linearGradient id="qingluoBody" x1="0.25" y1="0" x2="0.75" y2="1">
        <stop offset="0%" stop-color="#1E4B43" stop-opacity="0.96"/>
        <stop offset="52%" stop-color="#3E796B" stop-opacity="0.92"/>
        <stop offset="100%" stop-color="#76A396" stop-opacity="0.55"/>
      </linearGradient>
      <linearGradient id="cloudRibbon" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#F6F1E5" stop-opacity="0"/>
        <stop offset="25%" stop-color="#F8F4EA" stop-opacity="0.86"/>
        <stop offset="75%" stop-color="#F8F4EA" stop-opacity="0.86"/>
        <stop offset="100%" stop-color="#F6F1E5" stop-opacity="0"/>
      </linearGradient>
    </defs>

    <!-- 1. Continuous Distant Misty Horizon Range spanning 180 -> 3780 (crosses x=1920 at y=202) -->
    <path d="M 120 355
             C 340 305, 520 265, 760 295
             C 980 322, 1180 285, 1420 250
             C 1620 220, 1770 218, 1920 202
             C 2070 186, 2190 108, 2360 118
             C 2540 128, 2690 215, 2910 245
             C 3160 278, 3440 232, 3790 325
             L 3840 365 L 0 365 Z"
          fill="url(#distantMistMtn)"/>

    <!-- 2. Continuous Lake Surface spanning full 0..3840 (waterline seamlessly locked at y=310..500) -->
    <rect x="0" y="305" width="3840" height="195" fill="url(#lakeWash)"/>

    <!-- 3. S3 Left Section: Autumn Moon Glow & Unpolished Bronze-Mirror Reflection (x = 950..1360) -->
    <circle cx="1160" cy="165" r="128" fill="url(#s3MoonGlow)"/>
    <circle cx="1160" cy="165" r="42" fill="#FFF9E6" opacity="0.95"/>
    <circle cx="1160" cy="165" r="42" fill="none" stroke="#E5CA8F" stroke-width="1.6" stroke-opacity="0.5"/>
    <!-- Soft hazy mirror reflection on calm water -->
    <ellipse cx="1160" cy="392" rx="190" ry="48" fill="url(#s3MoonGlow)" opacity="0.72"/>
    <g fill="#FBF0CE" opacity="0.75">
      <ellipse cx="1160" cy="356" rx="52" ry="4"/>
      <ellipse cx="1160" cy="378" rx="68" ry="4.5"/>
      <ellipse cx="1160" cy="402" rx="45" ry="3.8"/>
      <ellipse cx="1160" cy="425" rx="56" ry="3.8"/>
      <ellipse cx="1160" cy="448" rx="32" ry="3"/>
    </g>

    <!-- S3 Left Foreground Shore Shoal, Reeds & Quiet Boat (x = 0..640) -->
    <path d="M 0 370 C 145 352, 310 362, 470 388 C 340 404, 155 415, 0 412 Z" fill="#5E7D76" opacity="0.46"/>
    <path d="M 0 432 C 190 418, 390 435, 585 468 L 0 500 Z" fill="#3B5C55" opacity="0.52"/>
    <!-- Minimalist moored skiff -->
    <path d="M 520 406 Q 575 420 634 403 L 614 417 Q 572 426 536 416 Z" fill="#243834" opacity="0.72"/>
    <path d="M 562 409 Q 576 393 594 408 Z" fill="#3C5650" opacity="0.65"/>

    <!-- 4. HERO SEAMLESS BRIDGE (v2 Upgraded): Broader Blue-Green Mountain Range rising smoothly from S3 right-center (x=1260..1920)
         crossing x=1920 at EXACT y=216 with continuous derivative (-0.45) into S4 left peak (x=2135, y=126)! -->
    <path d="M 1240 366
             C 1380 356, 1515 322, 1650 286
             C 1745 260, 1835 254, 1920 216
             C 2005 178, 2072 126, 2140 126
             C 2212 126, 2272 196, 2342 180
             C 2408 164, 2450 146, 2508 160
             C 2584 178, 2660 286, 2790 352
             L 2825 368 L 1240 368 Z"
          fill="url(#emeraldMainMtn)"/>

    <!-- Secondary misty foothills in S3 right (x=1310..1860) for richer Song composition balance -->
    <path d="M 1310 368 C 1435 342, 1545 312, 1645 318 C 1735 324, 1815 346, 1895 368 Z"
          fill="#2B5B53" opacity="0.38"/>

    <!-- Song Blue-Green Mineral Facets (石绿皴染受光面) ALSO crossing x=1920 seamlessly! -->
    <path d="M 1560 346
             C 1690 306, 1815 264, 1920 222
             C 2015 184, 2085 135, 2140 126
             C 2168 154, 2192 232, 2242 322
             L 1560 346 Z"
          fill="url(#sunlitSlope)"/>
    <path d="M 2338 182 C 2395 170, 2450 152, 2502 162 C 2535 205, 2575 278, 2645 338 L 2365 338 Z"
          fill="#6BA390" opacity="0.42"/>

    <!-- Continuous Waist Cloud Ribbon spanning across x=1920 (x = 1520..2740) -->
    <path d="M 1480 342
             C 1650 322, 1790 330, 1920 326
             C 2050 322, 2240 308, 2450 324
             C 2580 334, 2690 330, 2790 344
             C 2650 362, 2380 360, 1920 358
             C 1720 357, 1580 356, 1480 342 Z"
          fill="url(#cloudRibbon)"/>

    <!-- 5. S4 Right Section: Luminous "White Silver Plate" & Emerald "Qingluo" (Junshan Island) at x=3180 -->
    <ellipse cx="3190" cy="404" rx="485" ry="66" fill="url(#silverPlateSheen)"/>
    <ellipse cx="3190" cy="404" rx="410" ry="50" fill="none" stroke="#FFFFFF" stroke-width="2" stroke-opacity="0.62"/>
    <ellipse cx="3190" cy="404" rx="310" ry="36" fill="none" stroke="#FAF8F0" stroke-width="1.6" stroke-opacity="0.55"/>

    <!-- Spiral Qingluo Island (君山青螺) floating in the silver plate -->
    <g>
      <!-- Water reflection of Qingluo -->
      <ellipse cx="3190" cy="414" rx="185" ry="20" fill="#2F5E55" opacity="0.24"/>
      <!-- Base emerald island silhouette -->
      <path d="M 2975 398
               C 3022 390, 3058 342, 3098 322
               C 3132 305, 3154 252, 3192 248
               C 3230 244, 3254 296, 3290 318
               C 3332 344, 3366 386, 3412 398 Z"
            fill="url(#qingluoBody)"/>
      <!-- Spiral conch-like mineral green layers (螺髻青绿层叠) -->
      <path d="M 3048 384 C 3090 352, 3142 312, 3194 282 C 3225 304, 3260 346, 3315 382 Z"
            fill="#5B9886" opacity="0.52"/>
      <path d="M 3118 354 C 3152 318, 3174 274, 3192 252 C 3212 276, 3232 316, 3262 352 Z"
            fill="#194039" opacity="0.52"/>
      <path d="M 3080 355 Q 3190 330 3305 356" fill="none" stroke="#DCEBE5" stroke-width="3" stroke-opacity="0.55" stroke-linecap="round"/>
      <!-- Silver ripples embracing Qingluo -->
      <path d="M 2945 404 Q 3190 422 3435 404" fill="none" stroke="#FFFFFF" stroke-width="2.4" stroke-opacity="0.78" stroke-linecap="round"/>
      <path d="M 3015 426 Q 3190 440 3365 426" fill="none" stroke="#FFFFFF" stroke-width="1.8" stroke-opacity="0.62" stroke-linecap="round"/>
    </g>

    <!-- Continuous calm water lines across both S3 and S4 (including one crossing x=1920!) -->
    <g stroke="#FAF7EE" stroke-linecap="round" fill="none">
      <path d="M 680 382 Q 830 375 980 382" stroke-width="2" stroke-opacity="0.52"/>
      <path d="M 1340 428 Q 1510 420 1680 428" stroke-width="2.2" stroke-opacity="0.55"/>
      <path d="M 1760 402 Q 1920 394 2080 402" stroke-width="2.4" stroke-opacity="0.62"/>
      <path d="M 2240 442 Q 2460 433 2680 442" stroke-width="2.2" stroke-opacity="0.56"/>
      <path d="M 3470 446 Q 3620 439 3770 446" stroke-width="2" stroke-opacity="0.50"/>
    </g>
  `;

  const svgLeft = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 500" width="1920" height="500">${sharedInner}</svg>`;
  const svgRight = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="1920 0 1920 500" width="1920" height="500">${sharedInner}</svg>`;

  const pLeft = vault.renderSvgToPng(svgLeft, path.join(SVG_DIR, "s3_scroll_left.png"), 1920);
  const pRight = vault.renderSvgToPng(svgRight, path.join(SVG_DIR, "s4_scroll_right.png"), 1920);
  return { pLeft, pRight };
}

/**
 * S5 Symmetrical Song-Dynasty Thread-Bound Ancient Book Double Spread (严格左右对称古籍跨页)
 */
function buildS5AncientBookSpread() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 2000 900" width="2000" height="900">
    <defs>
      <linearGradient id="leftPageShade" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#FAF6EC"/>
        <stop offset="88%" stop-color="#FDFBF5"/>
        <stop offset="97%" stop-color="#EFE7D6"/>
        <stop offset="100%" stop-color="#D7CBB4"/>
      </linearGradient>
      <linearGradient id="rightPageShade" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0%" stop-color="#D7CBB4"/>
        <stop offset="3%" stop-color="#EFE7D6"/>
        <stop offset="12%" stop-color="#FDFBF5"/>
        <stop offset="100%" stop-color="#FAF6EC"/>
      </linearGradient>
    </defs>

    <!-- Stacked outer page edges (book thickness) -->
    <rect x="16" y="22" width="1968" height="862" rx="10" fill="#E3D8C3" opacity="0.65"/>
    <rect x="24" y="16" width="1952" height="860" rx="8" fill="#EDE4D2" stroke="#B7A68B" stroke-width="1.5"/>

    <!-- Strictly Symmetrical Left Page (34..1000) & Right Page (1000..1966) -->
    <path d="M 36 26 L 982 26 Q 996 26 1000 38 L 1000 854 Q 996 866 982 866 L 36 866 Z" fill="url(#leftPageShade)" stroke="#A69478" stroke-width="2"/>
    <path d="M 1964 26 L 1018 26 Q 1004 26 1000 38 L 1000 854 Q 1004 866 1018 866 L 1964 866 Z" fill="url(#rightPageShade)" stroke="#A69478" stroke-width="2"/>

    <!-- Song Woodblock Double Frame (外粗内细双边栏) — Left Page -->
    <rect x="68" y="58" width="896" height="776" fill="none" stroke="#8C7B63" stroke-width="3.2"/>
    <rect x="78" y="68" width="876" height="756" fill="none" stroke="#8C7B63" stroke-width="1.2"/>

    <!-- Song Woodblock Double Frame (外粗内细双边栏) — Right Page (Exact Mirror!) -->
    <rect x="1036" y="58" width="896" height="776" fill="none" stroke="#8C7B63" stroke-width="3.2"/>
    <rect x="1046" y="68" width="876" height="756" fill="none" stroke="#8C7B63" stroke-width="1.2"/>

    <!-- Center Spine Fold Line & Traditional Fishtail (鱼尾版心) -->
    <line x1="1000" y1="26" x2="1000" y2="866" stroke="#7D6C55" stroke-width="2.2"/>
    <path d="M 984 135 L 1016 135 L 1016 168 L 1000 155 L 984 168 Z" fill="#8C7B63" opacity="0.75"/>
    <path d="M 984 758 L 1000 745 L 1016 758 L 1016 770 L 984 770 Z" fill="#8C7B63" opacity="0.75"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s5_book_spread.png"), 2000);
}

/**
 * S5 Left Page Illustration: "White Silver Plate Cradling One Green Snail" (白银盘托青螺清雅水墨意象)
 */
function buildS5SilverPlateSnail() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 900 700" width="900" height="700">
    <defs>
      <radialGradient id="plateGlow" cx="0.48" cy="0.45" r="0.52">
        <stop offset="0%" stop-color="#FFFFFF"/>
        <stop offset="62%" stop-color="#EEF3F1"/>
        <stop offset="88%" stop-color="#D4E0DC"/>
        <stop offset="100%" stop-color="#BACBC5"/>
      </radialGradient>
      <linearGradient id="snailJade" x1="0.2" y1="0" x2="0.8" y2="1">
        <stop offset="0%" stop-color="#1C4B43"/>
        <stop offset="48%" stop-color="#387567"/>
        <stop offset="100%" stop-color="#699F8E"/>
      </linearGradient>
    </defs>

    <!-- Soft ink shadow beneath the silver plate -->
    <ellipse cx="458" cy="436" rx="335" ry="126" fill="#465A55" opacity="0.14"/>

    <!-- White Silver Plate (白银盘) in graceful 3/4 perspective w/ Song porcelain rim detail -->
    <ellipse cx="450" cy="418" rx="342" ry="128" fill="url(#plateGlow)" stroke="#7A928C" stroke-width="3.2"/>
    <ellipse cx="450" cy="414" rx="318" ry="114" fill="none" stroke="#9EB3AD" stroke-width="1.5" stroke-dasharray="18 8"/>
    <ellipse cx="450" cy="420" rx="252" ry="86" fill="#F9FCFB" stroke="#B4C6C1" stroke-width="1.6"/>

    <!-- Concentric silver water ripples inside plate -->
    <ellipse cx="450" cy="424" rx="196" ry="58" fill="none" stroke="#CAD9D5" stroke-width="1.8"/>
    <ellipse cx="450" cy="428" rx="142" ry="40" fill="none" stroke="#D8E5E1" stroke-width="2.2"/>

    <!-- Reflection of Qingluo on polished silver plate -->
    <ellipse cx="450" cy="438" rx="124" ry="28" fill="#2A5A51" opacity="0.24"/>

    <!-- Poetic Emerald Qingluo (v2 Sculpted Spiral Conch-Mountain): 3-tier spiral emerald peak -->
    <path d="M 318 420
             C 344 406, 362 368, 388 352
             C 408 338, 418 296, 438 282
             C 448 252, 456 226, 468 224
             C 482 222, 492 254, 504 284
             C 522 308, 538 342, 558 366
             C 576 388, 592 408, 606 420
             Q 462 442 318 420 Z"
          fill="url(#snailJade)"/>

    <!-- Layered mineral green facets & spiral conch whorl ridges (青螺旋纹叠翠) -->
    <path d="M 358 408 C 392 382, 422 346, 446 308 C 472 336, 504 372, 554 406 Q 456 422 358 408 Z"
          fill="#5C9B88" opacity="0.46"/>
    <path d="M 412 352 C 436 318, 454 268, 468 228 C 480 264, 494 312, 516 350 Z"
          fill="#173F38" opacity="0.48"/>
    <path d="M 466 232 C 488 254, 476 282, 442 294 C 406 306, 412 338, 472 346 C 526 352, 538 384, 456 404"
          fill="none" stroke="#D4EAE2" stroke-width="3.4" stroke-linecap="round" stroke-opacity="0.78"/>
    <path d="M 342 422 Q 462 444 584 422"
          fill="none" stroke="#FFFFFF" stroke-width="2.6" stroke-linecap="round" stroke-opacity="0.85"/>

    <!-- Delicate cloud wisp drifting past the tiny mountain-snail -->
    <path d="M 275 348 C 335 336, 398 346, 458 338 C 405 358, 338 358, 275 348 Z" fill="#FFFFFF" opacity="0.75"/>
    <path d="M 465 308 C 522 298, 578 306, 628 298 C 580 316, 525 316, 465 308 Z" fill="#FFFFFF" opacity="0.70"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s5_silver_plate_snail.png"), 900);
}

/**
 * S6 Subtle Bottom Ink Water Ripples & Reed Leaves (极淡远波底韵)
 */
function buildS6BottomWhisper() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 180" width="1920" height="180">
    <g fill="none" stroke="#5A7D75" stroke-linecap="round">
      <path d="M 140 118 Q 380 100 620 118 T 1100 118" stroke-width="2.2" stroke-opacity="0.22"/>
      <path d="M 780 146 Q 1060 128 1340 146 T 1780 142" stroke-width="2" stroke-opacity="0.18"/>
    </g>
    <!-- Graceful ink reed leaves at bottom right corner -->
    <path d="M 1760 180 Q 1715 110 1645 68 Q 1705 118 1738 180 Z" fill="#3B635B" opacity="0.22"/>
    <path d="M 1785 180 Q 1805 108 1858 72 Q 1815 122 1802 180 Z" fill="#3B635B" opacity="0.18"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s6_water_whisper.png"), 1920);
}

/**
 * S6 Hanging Silk Cord Bookmark Header Decoration (古风垂挂诗签丝绦挂轴，置于触发按钮外上方背景层)
 */
function buildS6HangingTasselTop() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 500 90" width="500" height="90">
    <!-- Thin bamboo scroll rod segment -->
    <line x1="65" y1="18" x2="435" y2="18" stroke="#8C7B63" stroke-width="3.5" stroke-linecap="round" stroke-opacity="0.65"/>
    <circle cx="65" cy="18" r="4.5" fill="#8C7B63" opacity="0.7"/>
    <circle cx="435" cy="18" r="4.5" fill="#8C7B63" opacity="0.7"/>
    <!-- Silk hanging cord & cinnabar jade bead -->
    <line x1="250" y1="18" x2="250" y2="78" stroke="#9B886C" stroke-width="2.5"/>
    <circle cx="250" cy="46" r="7.5" fill="#B83B2A" opacity="0.88"/>
    <circle cx="250" cy="46" r="3" fill="#FAF6ED" opacity="0.65"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "s6_tassel_top.png"), 500);
}

// ============================================================================
// 3. Shared Oriental Header Builder (Cinnabar Seal + Song Calligraphic Title)
//    NO top-left brown rounded capsule! Locked pixel-identically across S2..S6.
// ============================================================================
function addOrientalSealHeader(slide, sealTwoChars, titleFourChars, inkLinePath) {
  // Cinnabar Square Seal Stamp (`seal_stamp_red.png`, v2 enlarged to 0.94" for generous red margin around 21pt seal text!)
  slide.addImage({
    path: vault.eduVectorPath("seal_stamp_red"),
    x: 0.70,
    y: 0.44,
    w: 0.94,
    h: 0.94,
  });
  // Carved Seal Text (>= 21pt!)
  slide.addText(sealTwoChars, {
    x: 0.70,
    y: 0.44,
    w: 0.94,
    h: 0.94,
    fontFace: FONT.SERIF,
    fontSize: 21,
    bold: true,
    color: C.SEAL_TEXT,
    align: "center",
    valign: "middle",
    margin: 0,
    isTextBox: true,
  });
  // Page Main Title (32pt Noto Serif SC)
  slide.addText(titleFourChars, {
    x: 1.82,
    y: 0.52,
    w: 3.2,
    h: 0.78,
    fontFace: FONT.SERIF,
    fontSize: 32,
    bold: true,
    color: C.INK_DEEP,
    valign: "middle",
    charSpacing: 3,
    margin: 0,
    isTextBox: true,
  });
  // Subtle dry-brush flying-white ink wisp extending rightwards (v2 comfortably spaced at x=4.18)
  slide.addImage({
    path: inkLinePath,
    x: 4.18,
    y: 0.86,
    w: 2.65,
    h: 0.11,
  });
}

// ============================================================================
// 4. Main Presentation Assembly (6 Slides)
// ============================================================================
async function main() {
  const s1Roundel = buildS1MoonRoundel();
  const inkDivider = buildInkBrushDivider();
  const s2SlipBg = buildS2VocabSlip();
  const { pLeft: s3ScrollLeft, pRight: s4ScrollRight } = buildContinuousPanoramicScrolls();
  const s5BookSpread = buildS5AncientBookSpread();
  const s5PlateSnail = buildS5SilverPlateSnail();
  const s6Whisper = buildS6BottomWhisper();
  const s6TasselTop = buildS6HangingTasselTop();

  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE"; // 13.333" x 7.5"
  pres.author = "古诗水墨长卷流派建造师";
  pres.subject = "统编版小学语文四年级上册《望洞庭》";
  pres.title = "望洞庭（[唐] 刘禹锡）课堂互动课件";

  const BG_SHANSHUI = vault.texturePath("shanshui_mist_scroll");
  const BG_XUAN = vault.texturePath("xuan_warm_paper");
  const VEC_MIZIGE = vault.eduVectorPath("mizige_red");
  const VEC_PINYIN = vault.eduVectorPath("pinyin_four_lines");
  const VEC_SEAL = vault.eduVectorPath("seal_stamp_red");

  // --------------------------------------------------------------------------
  // SLIDE 1: 诗境封面（纤维宣纸山水底 + 定制秋月映湖水墨圆形意象 + 朱砂印 + 主标题，0 点击动画）
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: BG_SHANSHUI };

    // Right Golden-Ratio Hero: Song Silk Fan Roundel
    s.addImage({
      path: s1Roundel,
      x: 6.92,
      y: 0.68,
      w: 5.58,
      h: 5.58,
    });

    // Left Cinnabar Seal: 诵诗 (21pt w/ generous 0.96" stamp frame)
    s.addImage({
      path: VEC_SEAL,
      x: 1.13,
      y: 1.42,
      w: 0.96,
      h: 0.96,
    });
    s.addText("诵诗", {
      x: 1.13,
      y: 1.42,
      w: 0.96,
      h: 0.96,
      fontFace: FONT.SERIF,
      fontSize: 21,
      bold: true,
      color: C.SEAL_TEXT,
      align: "center",
      valign: "middle",
      margin: 0,
      isTextBox: true,
    });

    // Main Poem Title in STXingkai (华文行楷 88pt)
    s.addText("望洞庭", {
      x: 1.08,
      y: 2.55,
      w: 5.4,
      h: 1.42,
      fontFace: FONT.CALLIGRAPHY,
      fontSize: 88,
      color: C.INK_DEEP,
      charSpacing: 10,
      valign: "middle",
      margin: 0,
      isTextBox: true,
    });

    // Flying-white ink stroke under title
    s.addImage({
      path: inkDivider,
      x: 1.15,
      y: 4.10,
      w: 3.85,
      h: 0.13,
    });

    // Poet Attribution (32pt STKaiti)
    s.addText("[唐] 刘禹锡", {
      x: 1.15,
      y: 4.42,
      w: 4.2,
      h: 0.68,
      fontFace: FONT.KAITI,
      fontSize: 32,
      color: C.INK_SOFT,
      charSpacing: 2,
      margin: 0,
      isTextBox: true,
    });

    // Poetic Mood Subtitle (23pt Noto Serif SC)
    s.addText("秋月映平湖 · 山水入长卷", {
      x: 1.15,
      y: 5.34,
      w: 5.4,
      h: 0.56,
      fontFace: FONT.SERIF,
      fontSize: 23,
      color: C.JADE_TEAL,
      charSpacing: 2,
      margin: 0,
      isTextBox: true,
    });

    s.addNotes(
      "【导入教学引导】\n1. 情境导入：同学们，在一个秋高气爽、月色温柔的夜晚，唐代诗人刘禹锡乘舟经过八百里洞庭湖，被眼前的湖光山色深深陶醉，写下了一首流传千古的名篇——请大家齐读课题《望洞庭》。\n2. 观察右侧团扇水墨图：你在画面中看到了哪些景物？（秋月、平静的湖水、远山、湖心青翠的小岛君山）。让我们一起走进诗人的水墨画卷。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 2: 初读正音 + 标准米字格识字（切换: "ripple"，2 组生字卡 140ms 错峰 float_up）
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: BG_XUAN };
    addOrientalSealHeader(s, "识字", "初读识字", inkDivider);

    const cards = [
      {
        idx: 1,
        xBase: 0.85,
        pinyin: "tán",
        char: "潭",
        term: "潭面",
        desc: "深水池\n诗中指洞庭湖面",
      },
      {
        idx: 2,
        xBase: 6.93,
        pinyin: "luó",
        char: "螺",
        term: "青螺",
        desc: "青绿色的螺\n借指湖中君山",
      },
    ];

    cards.forEach((c) => {
      const pfx = `S2_C${c.idx}`;
      // Song calligraphy paper slip base
      s.addImage({
        path: s2SlipBg,
        objectName: `${pfx}_Bg`,
        x: c.xBase,
        y: 1.72,
        w: 5.55,
        h: 4.86,
      });

      // Standard Pinyin Four-Line Grid (2.24" x 0.84")
      const gridX = c.xBase + 0.42;
      s.addImage({
        path: VEC_PINYIN,
        objectName: `${pfx}_PyGrid`,
        x: gridX,
        y: 2.08,
        w: 2.24,
        h: 0.84,
      });
      // Pinyin Text (30pt Noto Sans SC, v2 baseline calibrated to sit cleanly inside middle band between line 2 & line 3!)
      s.addText(c.pinyin, {
        objectName: `${pfx}_PyTxt`,
        x: gridX,
        y: 2.19,
        w: 2.24,
        h: 0.64,
        fontFace: FONT.SANS,
        fontSize: 30,
        bold: true,
        color: C.INK_DEEP,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      });

      // Standard Red Mizige (`mizige_red.png`, 2.24" x 2.24")
      s.addImage({
        path: VEC_MIZIGE,
        objectName: `${pfx}_MzGrid`,
        x: gridX,
        y: 3.12,
        w: 2.24,
        h: 2.24,
      });
      // Single Character in STKaiti (92pt >= 64pt!)
      s.addText(c.char, {
        objectName: `${pfx}_Char`,
        x: gridX,
        y: 3.08,
        w: 2.24,
        h: 2.24,
        fontFace: FONT.KAITI,
        fontSize: 92,
        color: C.INK_DEEP,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
      });

      // Core Meaning & Etymology (>= 22pt, zero orphan wrap)
      s.addText(
        [
          {
            text: c.term + "\n",
            options: { fontFace: FONT.SERIF, fontSize: 28, bold: true, color: C.JADE_TEAL },
          },
          {
            text: c.desc,
            options: { fontFace: FONT.SANS, fontSize: 23, color: C.INK_SOFT },
          },
        ],
        {
          objectName: `${pfx}_Mean`,
          x: c.xBase + 2.92,
          y: 2.85,
          w: 2.38,
          h: 2.55,
          valign: "middle",
          lineSpacingMultiple: 1.38,
          paraSpaceAfter: 12,
          margin: 0,
          isTextBox: true,
        }
      );
    });

    s.addNotes(
      "【初读正音与写字指导】\n1. 页面切换采用水波涟漪（Ripple），呼应洞庭湖水荡漾。点击鼠标，两组生字卡按 140ms 错峰温和上浮。\n2. 正音点拨：“潭（tán）”注意读准前鼻音韵母 an；“螺（luó）”注意边音 l 与三拼音节 uó。\n3. 书写指导：\n   - “潭”左窄右宽，右部上方是“西”（两竖内收，非“覀”的变形要写端正），下方“早”字长横穿插舒展托住上部。\n   - “螺”左部“虫”字旁略偏上、提画有力；右部“累”上下结构紧凑，末笔点画稳住重心。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 3: 连绵画卷左半卷 · 前两句（底部青绿水墨长卷右缘山腰精准待接 S4！）
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: BG_XUAN };
    addOrientalSealHeader(s, "入画", "近观湖月", inkDivider);

    // Continuous Scroll Part 1 (0..1920 -> full slide width 13.333" x 3.472" flush bottom!)
    s.addImage({
      path: s3ScrollLeft,
      x: 0,
      y: 4.028,
      w: 13.333,
      h: 3.472,
    });

    // Poem Lines 1-2 (44pt STKaiti, key imagery highlighted)
    s.addText(
      [
        { text: "湖光秋月两相", options: { color: C.INK_DEEP } },
        { text: "和", options: { color: C.JADE_TEAL, bold: true } },
        { text: "，潭面无风", options: { color: C.INK_DEEP } },
        { text: "镜未磨", options: { color: C.CINNABAR, bold: true } },
        { text: "。", options: { color: C.INK_DEEP } },
      ],
      {
        objectName: "S3_Poem",
        x: 0.96,
        y: 1.66,
        w: 11.4,
        h: 0.95,
        fontFace: FONT.KAITI,
        fontSize: 44,
        valign: "middle",
        charSpacing: 2,
        margin: 0,
        isTextBox: true,
      }
    );

    // Ink Horizontal Brush Line (`wipe_ltr` grows Left -> Right)
    s.addImage({
      path: inkDivider,
      objectName: "S3_InkLine",
      x: 0.98,
      y: 2.74,
      w: 8.8,
      h: 0.14,
    });

    // Two clean borderless imagery notes (bullet baked into single rich text box!)
    s.addText(
      [
        { text: "● ", options: { fontFace: FONT.SANS, fontSize: 22, color: C.JADE_TEAL } },
        { text: "两相和：", options: { fontFace: FONT.SERIF, fontSize: 25, bold: true, color: C.JADE_TEAL } },
        { text: "水月交融，柔和宁静", options: { fontFace: FONT.SANS, fontSize: 24, color: C.INK_SOFT } },
      ],
      {
        objectName: "S3_Note1",
        x: 0.98,
        y: 3.12,
        w: 5.55,
        h: 0.64,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        { text: "● ", options: { fontFace: FONT.SANS, fontSize: 22, color: C.CINNABAR } },
        { text: "镜未磨：", options: { fontFace: FONT.SERIF, fontSize: 25, bold: true, color: C.CINNABAR } },
        { text: "无风朦胧，如古铜镜", options: { fontFace: FONT.SANS, fontSize: 24, color: C.INK_SOFT } },
      ],
      {
        objectName: "S3_Note2",
        x: 6.72,
        y: 3.12,
        w: 5.65,
        h: 0.64,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "【前两句品读与朗读指导】\n1. 朗读节奏：湖光/秋月//两相和（语调轻柔舒缓），潭面/无风//镜未磨（声音放轻，读出静谧感）。\n2. 意象追问：为什么诗人把夜晚的洞庭湖比作“未磨的铜镜”，而不是磨得锃亮的镜子？（点拨：古代用铜做镜子，尚未打磨时表面平而不刺眼，带着一层温润朦胧的光泽，恰如月光与轻雾笼罩下平静柔和的湖面！）。\n3. 准备翻下一页：请学生注意观察屏幕下方山水画卷向右侧缓缓推开的视觉变化。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 4: 连绵画卷右半卷 · 后两句（必设 "push_left" 横向长卷推入，山腰无缝接青螺岛！）
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: BG_XUAN };
    addOrientalSealHeader(s, "入画", "遥望山水", inkDivider);

    // Continuous Scroll Part 2 (1920..3840 -> exact mathematical continuation of S3!)
    s.addImage({
      path: s4ScrollRight,
      x: 0,
      y: 4.028,
      w: 13.333,
      h: 3.472,
    });

    // Poem Lines 3-4 (44pt STKaiti, v2 cinnabar highlight on 白银盘 matching S3 color rhythm)
    s.addText(
      [
        { text: "遥望洞庭山水", options: { color: C.INK_DEEP } },
        { text: "翠", options: { color: C.JADE_TEAL, bold: true } },
        { text: "，", options: { color: C.INK_DEEP } },
        { text: "白银盘", options: { color: C.CINNABAR, bold: true } },
        { text: "里", options: { color: C.INK_DEEP } },
        { text: "一青螺", options: { color: C.JADE_TEAL, bold: true } },
        { text: "。", options: { color: C.INK_DEEP } },
      ],
      {
        objectName: "S4_Poem",
        x: 0.96,
        y: 1.66,
        w: 11.4,
        h: 0.95,
        fontFace: FONT.KAITI,
        fontSize: 44,
        valign: "middle",
        charSpacing: 2,
        margin: 0,
        isTextBox: true,
      }
    );

    // Ink Horizontal Brush Line (`wipe_ltr` grows Left -> Right)
    s.addImage({
      path: inkDivider,
      objectName: "S4_InkLine",
      x: 0.98,
      y: 2.74,
      w: 8.8,
      h: 0.14,
    });

    // Two clean borderless imagery notes (v2 matched cinnabar dot for 白银盘)
    s.addText(
      [
        { text: "● ", options: { fontFace: FONT.SANS, fontSize: 22, color: C.CINNABAR } },
        { text: "白银盘：", options: { fontFace: FONT.SERIF, fontSize: 25, bold: true, color: C.CINNABAR } },
        { text: "月下澄澈银白湖面", options: { fontFace: FONT.SANS, fontSize: 24, color: C.INK_SOFT } },
      ],
      {
        objectName: "S4_Note1",
        x: 0.98,
        y: 3.12,
        w: 5.55,
        h: 0.64,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        { text: "● ", options: { fontFace: FONT.SANS, fontSize: 22, color: C.JADE_TEAL } },
        { text: "一青螺：", options: { fontFace: FONT.SERIF, fontSize: 25, bold: true, color: C.JADE_TEAL } },
        { text: "湖心苍翠秀美君山", options: { fontFace: FONT.SANS, fontSize: 24, color: C.INK_SOFT } },
      ],
      {
        objectName: "S4_Note2",
        x: 6.72,
        y: 3.12,
        w: 5.65,
        h: 0.64,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "【后两句远望长卷品读】\n1. 长卷推入（Push Left）：随着画卷向右展开，诗人的目光从脚下的湖面拉向远方——“遥望”二字点明视角拉远。\n2. 色彩之美：请学生找一找这两句诗中有哪两种鲜明又清雅的颜色？（银白色的湖面“白银盘”与青翠色的君山“一青螺”，白绿相映，宛如宋代青绿山水长卷）。\n3. 朗读指导：遥望/洞庭//山水翠（视野开阔，声音略扬），白银盘里//一青螺（语调充满惊喜与怜爱）。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 5: 对称古籍跨页赏奇喻（必设 "page_curl" 3D 双页翻书切换 + cascade 流式上浮）
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: BG_XUAN };
    addOrientalSealHeader(s, "品喻", "妙喻赏析", inkDivider);

    // Strictly Symmetrical Song Ancient Book Double Spread (center spine at x = 6.6665")
    s.addImage({
      path: s5BookSpread,
      x: 0.72,
      y: 1.54,
      w: 11.893,
      h: 5.38,
    });

    // LEFT PAGE (x: 0.72 .. 6.6665): "白银盘托青螺" Ink Vector Imagery + Calligraphy Caption
    s.addImage({
      path: s5PlateSnail,
      x: 1.44,
      y: 1.88,
      w: 4.52,
      h: 3.52,
    });
    s.addText("白银盘托青螺", {
      x: 1.24,
      y: 5.62,
      w: 4.92,
      h: 0.62,
      fontFace: FONT.KAITI,
      fontSize: 28,
      bold: true,
      color: C.JADE_TEAL,
      align: "center",
      valign: "middle",
      charSpacing: 3,
      margin: 0,
      isTextBox: true,
    });

    // RIGHT PAGE (x: 6.6665 .. 12.613): v2 optically centered inside right woodblock frame (x: 7.46)
    s.addText(
      [
        { text: "洞庭湖面", options: { color: C.INK_DEEP } },
        { text: "  →  ", options: { color: C.CINNABAR } },
        { text: "白银盘", options: { color: C.JADE_TEAL } },
      ],
      {
        objectName: "S5_Row1",
        x: 7.46,
        y: 2.18,
        w: 4.58,
        h: 0.82,
        fontFace: FONT.SERIF,
        fontSize: 27,
        bold: true,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        { text: "翠绿君山", options: { color: C.INK_DEEP } },
        { text: "  →  ", options: { color: C.CINNABAR } },
        { text: "一青螺", options: { color: C.JADE_TEAL } },
      ],
      {
        objectName: "S5_Row2",
        x: 7.46,
        y: 3.28,
        w: 4.58,
        h: 0.82,
        fontFace: FONT.SERIF,
        fontSize: 27,
        bold: true,
        valign: "middle",
        margin: 0,
        isTextBox: true,
      }
    );

    s.addText(
      [
        {
          text: "◆ 以小见大\n",
          options: { fontFace: FONT.SERIF, fontSize: 28, bold: true, color: C.CINNABAR },
        },
        {
          text: "八百里湖山化作案头珍玩",
          options: { fontFace: FONT.SANS, fontSize: 23, color: C.INK_SOFT },
        },
      ],
      {
        objectName: "S5_Row3",
        x: 7.46,
        y: 4.52,
        w: 4.62,
        h: 1.55,
        valign: "middle",
        lineSpacingMultiple: 1.4,
        paraSpaceAfter: 10,
        margin: 0,
        isTextBox: true,
      }
    );

    s.addNotes(
      "【古籍跨页赏奇喻】\n1. 3D 书卷翻页切换（Page Curl）翻开宋刻古籍双页：左页直观呈现“白银盘托青螺”意象，点击鼠标，右页三行赏析依次流式上浮。\n2. 深度思维启发：洞庭湖方圆八百里、浩瀚无边，君山也是一座庞大的岛屿；可是在诗人笔下，它们却变成了手边精致小巧的“白银盘”和一枚小小的“青螺”！这种把宏大自然景物比作小巧器物的写法叫“以小见大（化大为小）”，足见诗人俯瞰湖山的气魄与对洞庭山水由衷的怜爱之情。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 6: 课堂互动 · 诗眼寻踪（3 枚古风诗笺单对象触发按钮 Btn_1..3 -> Ans_1..3 zoom_in）
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: BG_XUAN };
    addOrientalSealHeader(s, "寻踪", "诗眼寻踪", inkDivider);

    // Subtle bottom ink water & reeds
    s.addImage({
      path: s6Whisper,
      x: 0,
      y: 6.18,
      w: 13.333,
      h: 1.32,
    });

    const slips = [
      {
        idx: 1,
        btnText: "品「和」",
        ansHead: "水月交融",
        ansBody: "宁静柔和",
        headColor: C.JADE_TEAL,
      },
      {
        idx: 2,
        btnText: "赏「镜」",
        ansHead: "无风如镜",
        ansBody: "朦胧轻柔",
        headColor: C.CINNABAR,
      },
      {
        idx: 3,
        btnText: "观「翠」",
        ansHead: "银盘青螺",
        ansBody: "山水皆翠",
        headColor: C.JADE_TEAL,
      },
    ];

    slips.forEach((item, i) => {
      const colX = 0.72 + i * 4.17; // 0.72, 4.89, 9.06 -> w=3.55 -> right margin 0.723 (symmetric!)

      // v2 Oriental Silk Cord Hanging Ornament strictly ABOVE button hit-box (y: 1.44..1.94, zero overlap w/ button text!)
      s.addImage({
        path: s6TasselTop,
        x: colX + 0.35,
        y: 1.44,
        w: 2.85,
        h: 0.51,
      });

      // SINGLE-OBJECT Trigger Button (`shape: roundRect`, NO "点我" prompt, NO overlay text box!)
      s.addText(item.btnText, {
        shape: pres.ShapeType.roundRect,
        objectName: `Btn_${item.idx}`,
        x: colX,
        y: 1.94,
        w: 3.55,
        h: 1.28,
        rectRadius: 0.10,
        fill: { color: C.JADE_TEAL },
        line: { color: C.GOLD_LINE, width: 1.75 },
        shadow: {
          type: "outer",
          color: "B8AF9E",
          blur: 12,
          offset: 3,
          angle: 45,
          opacity: 0.22,
        },
        fontFace: FONT.KAITI,
        fontSize: 36,
        bold: true,
        color: C.SEAL_TEXT,
        align: "center",
        valign: "middle",
        charSpacing: 3,
        margin: 0,
      });

      // Revealed Appreciation Poetry Slip (`Ans_1..3`, triggered by `Btn_1..3` in ANY order!)
      s.addText(
        [
          {
            text: item.ansHead + "\n",
            options: {
              fontFace: FONT.SERIF,
              fontSize: 28,
              bold: true,
              color: item.headColor,
            },
          },
          {
            text: item.ansBody,
            options: {
              fontFace: FONT.SANS,
              fontSize: 24,
              color: C.INK_SOFT,
            },
          },
        ],
        {
          shape: pres.ShapeType.roundRect,
          objectName: `Ans_${item.idx}`,
          x: colX,
          y: 3.55,
          w: 3.55,
          h: 2.52,
          rectRadius: 0.10,
          fill: { color: C.PAPER_IVORY },
          line: { color: C.BORDER_OLD, width: 1.25 },
          shadow: {
            type: "outer",
            color: "C6BDAC",
            blur: 10,
            offset: 2,
            angle: 45,
            opacity: 0.16,
          },
          align: "center",
          valign: "middle",
          lineSpacingMultiple: 1.45,
          paraSpaceAfter: 12,
          margin: 0,
        }
      );
    });

    s.addNotes(
      "【课堂互动 · 诗眼寻踪使用说明】\n1. 自由顺序点击触发：屏幕上方的三枚黛绿古风诗笺（品「和」、赏「镜」、观「翠」）均已绑定 PowerPoint 原生触发器。学生汇报先谈到哪个字，教师即可直接点击对应诗笺，下方赏析笺将以柔和缩放（zoom_in）即时揭晓，顺序完全自由！\n2. 课堂总结与背诵：三个诗眼全部揭晓后，引导学生闭目想象“月夜平湖—银盘青螺”的画面，配古琴曲全班熟读成诵。"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT_OK -> " + OUT_PPTX);

  const motionKit = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");
  const motionSpec = path.join(OUT_DIR, "motion_dongting.json");
  if (fs.existsSync(motionKit) && fs.existsSync(motionSpec)) {
    execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", motionSpec], { stdio: "inherit" });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
