/**
 * Phase 2 Benchmark — Archetype G: Elementary English Modern App UI & Micro-Interactions (v1)
 * Course: PEP 小学英语三年级《Animal Friends & Short Vowel "a"》
 * Builder: build_english_ui.js -> Archetype_G_English_UI_Phonics.pptx + motion_english.json
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const ASSET_DIR = path.join(OUT_DIR, "assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_G_English_UI_Phonics.pptx");
const MOTION_JSON = path.join(OUT_DIR, "motion_english.json");

fs.mkdirSync(ASSET_DIR, { recursive: true });

// ============================================================================
// 1. Modern Apple/App Educational UI Palette & Typography
// ============================================================================
const C = {
  BG: "F8FAFC",           // 暖白画布
  SEGMENT_BG: "E8EEF5",   // 7% 明度差灵动分段槽
  SEGMENT_LINE: "D8E2EE",
  CARD_BG: "FFFFFF",      // 纯白高亮胶囊/卡片
  CARD_BORDER: "E2E8F0",
  INK: "0F172A",          // 深石板墨
  MUTED: "64748B",        // 辅助灰
  BLUE: "2563EB",         // 辅音/交互海蓝
  BLUE_SOFT: "EFF6FF",
  BLUE_LINE: "93C5FD",
  BLUE_CARD: "4E86F2",    // 低刺眼度柔海蓝闪卡正面
  ORANGE: "EA580C",       // 核心短元音 a 暖珊瑚橙
  ORANGE_SOFT: "FFF7ED",
  ORANGE_LINE: "FDBA74",
  CORAL_CARD: "EE7C4B",   // 低刺眼度柔暖橙闪卡正面
  MINT: "0D9488",         // 成功青翠绿
  MINT_SOFT: "F0FDFA",
  MINT_LINE: "5EEAD4",
  MINT_CARD: "3B9E8A",    // 低刺眼度柔薄荷绿闪卡正面
  AMBER_BG: "FEF3C7",     // 动词 is 暖琥珀底
  AMBER_LINE: "F59E0B",
  AMBER_INK: "B45309",
  SHADOW: "94A3B8",
  TRACK_BG: "EDF2F8",
  DOT_IDLE: "CBD5E1",
};

const FONT = {
  EN: "Arial Rounded MT Bold",
  WRITE: "Calibri",
  CN: "Noto Sans SC",
};

// Load Noto SVG dictionary once for zero-loss vector card compositing
const NOTO_DATA = JSON.parse(
  fs.readFileSync(path.join(LAB_ROOT, "node_modules", "@iconify-json", "noto", "icons.json"), "utf8")
);

function getNotoInnerSvg(iconName, x, y, size) {
  let entry = NOTO_DATA.icons[iconName];
  if (!entry && NOTO_DATA.aliases && NOTO_DATA.aliases[iconName]) {
    entry = NOTO_DATA.icons[NOTO_DATA.aliases[iconName].parent];
  }
  if (!entry) throw new Error(`Noto icon not found: ${iconName}`);
  const w = entry.width || NOTO_DATA.width || 128;
  const h = entry.height || NOTO_DATA.height || 128;
  return `<svg x="${x}" y="${y}" width="${size}" height="${size}" viewBox="0 0 ${w} ${h}">${entry.body}</svg>`;
}

// ============================================================================
// 2. Custom High-DPI Vector UI Assets (`vault.renderSvgToPng`)
// ============================================================================

/**
 * S1: Round-window peeking animal card PNG (clean vector circle frame + Noto animal)
 */
function buildPeekWindowAsset(iconName, ringHex, bgHex, outName) {
  const inner = getNotoInnerSvg(iconName, 44, 48, 212);
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="300" height="300" viewBox="0 0 300 300">
    <defs>
      <clipPath id="winClip">
        <circle cx="150" cy="150" r="118"/>
      </clipPath>
    </defs>
    <circle cx="150" cy="154" r="126" fill="#0F172A" fill-opacity="0.06"/>
    <circle cx="150" cy="150" r="124" fill="#FFFFFF"/>
    <circle cx="150" cy="150" r="118" fill="${bgHex}"/>
    <g clip-path="url(#winClip)">
      ${inner}
    </g>
    <circle cx="150" cy="150" r="118" fill="none" stroke="${ringHex}" stroke-width="8"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, outName), 600);
}

/**
 * S1: Minimalist Phonics 3-Dot Decorative Emblem (0 chars)
 */
function buildPhonicsEmblem() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="360" height="64" viewBox="0 0 360 64">
    <rect x="4" y="14" width="84" height="36" rx="18" fill="#EFF6FF" stroke="#93C5FD" stroke-width="2.5"/>
    <circle cx="46" cy="32" r="8" fill="#2563EB"/>
    <rect x="108" y="10" width="104" height="44" rx="22" fill="#FFF7ED" stroke="#FDBA74" stroke-width="2.5"/>
    <circle cx="160" cy="32" r="10" fill="#EA580C"/>
    <rect x="232" y="14" width="84" height="36" rx="18" fill="#EFF6FF" stroke="#93C5FD" stroke-width="2.5"/>
    <circle cx="274" cy="32" r="8" fill="#2563EB"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, "s1_emblem.png"), 720);
}

/**
 * S2: Single-object Cat Reveal Card PNG (`560x404` -> matches 4.10" x 2.95" card height cleanly!)
 */
function buildS2CatRevealCard() {
  const catSvg = getNotoInnerSvg("cat", 145, 36, 270);
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="560" height="404" viewBox="0 0 560 404">
    <rect x="14" y="16" width="532" height="374" rx="32" fill="#0F172A" fill-opacity="0.06"/>
    <rect x="10" y="10" width="540" height="378" rx="32" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="3"/>
    <circle cx="280" cy="172" r="134" fill="#FFF7ED"/>
    ${catSvg}
    <text x="280" y="352" text-anchor="middle" font-family="Arial Rounded MT Bold, Calibri, sans-serif"
          font-size="54" font-weight="bold">
      <tspan fill="#2563EB">c</tspan><tspan fill="#EA580C">a</tspan><tspan fill="#2563EB">t</tspan>
    </text>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, "s2_cat_card.png"), 920);
}

/**
 * S3: Single-object 180-deg Flip Card BACK PNG (`cat` / `fat` / `hat`)
 * Rendering the entire back card into 1 crisp PNG ensures 180-deg barn_in_vert flips art + word together seamlessly!
 */
function buildFlashBackCard({ iconName, word, accentHex, softBgHex, outName }) {
  const artSvg = getNotoInnerSvg(iconName, 175, 118, 310);
  const [c1, c2, c3] = word.split("");
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="660" height="800" viewBox="0 0 660 800">
    <rect x="16" y="20" width="628" height="760" rx="44" fill="#0F172A" fill-opacity="0.07"/>
    <rect x="12" y="12" width="636" height="764" rx="44" fill="#FFFFFF" stroke="${accentHex}" stroke-width="5"/>
    <rect x="44" y="42" width="572" height="18" rx="9" fill="${accentHex}" fill-opacity="0.18"/>
    <circle cx="330" cy="284" r="176" fill="${softBgHex}"/>
    ${artSvg}
    <line x1="120" y1="534" x2="540" y2="534" stroke="#E2E8F0" stroke-width="3" stroke-linecap="round"/>
    <text x="330" y="666" text-anchor="middle" font-family="Arial Rounded MT Bold, Calibri, sans-serif"
          font-size="112" font-weight="bold">
      <tspan fill="#2563EB">${c1}</tspan><tspan fill="#EA580C">${c2}</tspan><tspan fill="#2563EB">${c3}</tspan>
    </text>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, outName), 990);
}

/**
 * S4 & S5: Chubby Orange Cat Illustration inside a clean Apple Card (`!!FatCatArt`)
 */
function buildFatCatCard() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="640" height="440" viewBox="0 0 640 440">
    <rect x="16" y="18" width="608" height="404" rx="38" fill="#0F172A" fill-opacity="0.06"/>
    <rect x="12" y="10" width="616" height="408" rx="38" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="3"/>
    <ellipse cx="320" cy="368" rx="190" ry="22" fill="#E2E8F0" fill-opacity="0.65"/>
    <!-- Tail curling right -->
    <path d="M 442 292 C 520 294, 548 232, 514 198 C 494 178, 466 196, 480 218 C 494 240, 476 266, 440 264 Z"
          fill="#F59E0B" stroke="#D97706" stroke-width="4" stroke-linejoin="round"/>
    <!-- Super chubby round cat body -->
    <ellipse cx="320" cy="252" rx="148" ry="122" fill="#FBBF24" stroke="#D97706" stroke-width="4"/>
    <ellipse cx="320" cy="272" rx="96" ry="82" fill="#FEF3C7"/>
    <!-- Tiger stripes on chubby cheeks/sides -->
    <path d="M 186 232 Q 214 236 226 246" fill="none" stroke="#D97706" stroke-width="6" stroke-linecap="round"/>
    <path d="M 182 262 Q 212 264 224 272" fill="none" stroke="#D97706" stroke-width="6" stroke-linecap="round"/>
    <path d="M 454 232 Q 426 236 414 246" fill="none" stroke="#D97706" stroke-width="6" stroke-linecap="round"/>
    <path d="M 458 262 Q 428 264 416 272" fill="none" stroke="#D97706" stroke-width="6" stroke-linecap="round"/>
    <!-- Cat ears -->
    <polygon points="222,126 242,54 292,102" fill="#FBBF24" stroke="#D97706" stroke-width="4" stroke-linejoin="round"/>
    <polygon points="236,114 248,72 276,100" fill="#FDBA74"/>
    <polygon points="418,126 398,54 348,102" fill="#FBBF24" stroke="#D97706" stroke-width="4" stroke-linejoin="round"/>
    <polygon points="404,114 392,72 364,100" fill="#FDBA74"/>
    <!-- Round chubby head -->
    <ellipse cx="320" cy="144" rx="108" ry="82" fill="#FCD34D" stroke="#D97706" stroke-width="4"/>
    <!-- Forehead stripes -->
    <path d="M 320 68 L 320 92 M 300 72 L 304 94 M 340 72 L 336 94" stroke="#D97706" stroke-width="5" stroke-linecap="round"/>
    <!-- Big sparkling eyes -->
    <circle cx="276" cy="138" r="14" fill="#0F172A"/>
    <circle cx="271" cy="133" r="5" fill="#FFFFFF"/>
    <circle cx="364" cy="138" r="14" fill="#0F172A"/>
    <circle cx="359" cy="133" r="5" fill="#FFFFFF"/>
    <!-- Rosy cheeks -->
    <ellipse cx="242" cy="160" rx="16" ry="9" fill="#FB7185" fill-opacity="0.45"/>
    <ellipse cx="398" cy="160" rx="16" ry="9" fill="#FB7185" fill-opacity="0.45"/>
    <!-- Cute nose & :3 mouth -->
    <polygon points="312,150 328,150 320,160" fill="#EA580C"/>
    <path d="M 304 166 Q 312 176 320 164 Q 328 176 336 166" fill="none" stroke="#92400E" stroke-width="4" stroke-linecap="round"/>
    <!-- Whiskers -->
    <g stroke="#92400E" stroke-width="3" stroke-linecap="round" stroke-opacity="0.7">
      <line x1="226" y1="146" x2="178" y2="140"/>
      <line x1="226" y1="158" x2="176" y2="164"/>
      <line x1="414" y1="146" x2="462" y2="140"/>
      <line x1="414" y1="158" x2="464" y2="164"/>
    </g>
    <!-- Cute little paws -->
    <ellipse cx="256" cy="360" rx="28" ry="18" fill="#FEF3C7" stroke="#D97706" stroke-width="3.5"/>
    <ellipse cx="384" cy="360" rx="28" ry="18" fill="#FEF3C7" stroke="#D97706" stroke-width="3.5"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, "s4_fat_cat.png"), 900);
}

/**
 * S5: iMessage Voice-Wave Question Bubble (`Msg_Ask`) — 0 text chars, clean Apple grey bubble w/ waveform
 */
function buildIMessageVoiceBubble() {
  const bars = [18, 34, 48, 28, 54, 40, 24, 46, 36, 20, 42, 30, 16];
  const barXml = bars
    .map((bh, idx) => {
      const bx = 136 + idx * 24;
      const by = 60 - bh / 2;
      return `<rect x="${bx}" y="${by}" width="10" height="${bh}" rx="5" fill="#64748B"/>`;
    })
    .join("");
  const kidAvatar = getNotoInnerSvg("raising-hands", 22, 22, 68);
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="560" height="120" viewBox="0 0 560 120">
    <!-- iMessage Left Grey Bubble + Tail -->
    <path d="M 102 18 H 488 A 28 28 0 0 1 516 46 V 74 A 28 28 0 0 1 488 102 H 102 A 28 28 0 0 1 74 74 V 54 L 58 98 C 72 98 84 92 88 80 V 46 A 28 28 0 0 1 102 18 Z"
          fill="#E8EEF5" stroke="#D8E2EE" stroke-width="2"/>
    <circle cx="48" cy="60" r="38" fill="#DBEAFE" stroke="#93C5FD" stroke-width="3"/>
    ${kidAvatar}
    ${barXml}
    <text x="476" y="70" text-anchor="middle" font-family="Arial Rounded MT Bold, sans-serif"
          font-size="40" font-weight="bold" fill="#2563EB">?</text>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, "s5_msg_ask.png"), 840);
}

/**
 * S6: Minimalist Mystery Paw Header Emblem above Scratch Card (0 text chars)
 */
function buildMysteryHeaderIcon() {
  const paw = getNotoInnerSvg("paw-prints", 18, 8, 52);
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="320" height="68" viewBox="0 0 320 68">
    <rect x="4" y="6" width="312" height="56" rx="28" fill="#F1F5F9" stroke="#E2E8F0" stroke-width="2"/>
    ${paw}
    <circle cx="112" cy="34" r="6" fill="#94A3B8"/>
    <circle cx="144" cy="34" r="6" fill="#94A3B8"/>
    <circle cx="176" cy="34" r="6" fill="#94A3B8"/>
    <rect x="206" y="26" width="82" height="16" rx="8" fill="#CBD5E1"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, "s6_mystery_bar.png"), 640);
}

/**
 * S6: Victory Check Badge (`Ans_Card`) — crisp Emerald check + happy Noto cat (0 extra text chars!)
 */
function buildVictoryBadgeCard() {
  const happyCat = getNotoInnerSvg("grinning-cat-with-smiling-eyes", 32, 22, 92);
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="520" height="136" viewBox="0 0 520 136">
    <rect x="8" y="8" width="504" height="120" rx="26" fill="#F0FDFA" stroke="#0D9488" stroke-width="4"/>
    ${happyCat}
    <circle cx="192" cy="68" r="32" fill="#0D9488"/>
    <path d="M 176 68 L 188 80 L 210 56" fill="none" stroke="#FFFFFF" stroke-width="7" stroke-linecap="round" stroke-linejoin="round"/>
    <text x="352" y="80" text-anchor="middle" font-family="Arial Rounded MT Bold, Calibri, sans-serif"
          font-size="44" font-weight="bold" fill="#0F766E">Yes! ✓</text>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(ASSET_DIR, "s6_ans_badge.png"), 840);
}

// ============================================================================
// 3. Shared Apple Dynamic Island Segmented Nav & Morph Step Dots (Zero Entrance!)
// ============================================================================

const TABS = ["1 Phonics", "2 Words", "3 Grammar", "4 Talk"];
const TAB_X = [2.43, 4.56, 6.69, 8.82];
const TAB_W = 2.08;

/**
 * Top Apple Dynamic Island segmented control with `!!ActiveTabPill` morph slider.
 * @param {object} slide
 * @param {number} activeTabIdx 0..3
 * @param {number} slideStepIdx 0..4 (for S2..S6 bottom dot-to-pill indicator)
 */
function addDynamicIslandNav(slide, activeTabIdx, slideStepIdx) {
  // Outer rounded capsule groove (7% luminance contrast vs #F8FAFC)
  slide.addShape(pres.ShapeType.roundRect, {
    x: 2.367, y: 0.32, w: 8.60, h: 0.64,
    rectRadius: 0.5,
    fill: { color: C.SEGMENT_BG },
    line: { color: C.SEGMENT_LINE, width: 1.0 },
  });

  // White active capsule pill (`!!ActiveTabPill`) — glides smoothly across Morph slides!
  slide.addShape(pres.ShapeType.roundRect, {
    objectName: "!!ActiveTabPill",
    x: TAB_X[activeTabIdx], y: 0.39, w: TAB_W, h: 0.50,
    rectRadius: 0.5,
    fill: { color: C.CARD_BG },
    line: { color: "DCE4EE", width: 0.75 },
    shadow: { type: "outer", color: C.SHADOW, blur: 7, offset: 2, angle: 90, opacity: 0.16 },
  });

  TABS.forEach((label, idx) => {
    const isActive = idx === activeTabIdx;
    slide.addText(label, {
      x: TAB_X[idx], y: 0.39, w: TAB_W, h: 0.50,
      fontFace: FONT.EN, fontSize: 20, bold: true,
      color: isActive ? C.BLUE : C.MUTED,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
    });
  });

  // Bottom dot-to-pill step indicator (5 pure geometry shapes, 0 chars, morph-capable!)
  const dotW = 0.14;
  const pillW = 0.48;
  const gap = 0.14;
  const totalW = pillW + 4 * dotW + 4 * gap; // 1.60"
  let curX = (13.333 - totalW) / 2;
  for (let i = 0; i < 5; i++) {
    const isCur = i === slideStepIdx;
    const w = isCur ? pillW : dotW;
    slide.addShape(pres.ShapeType.roundRect, {
      objectName: `!!StepDot_${i + 1}`,
      x: curX, y: 7.04, w, h: 0.14,
      rectRadius: 0.5,
      fill: { color: isCur ? C.BLUE : C.DOT_IDLE },
      line: { color: isCur ? C.BLUE : C.DOT_IDLE, width: 0 },
    });
    curX += w + gap;
  }
}

// ============================================================================
// 4. Build All 6 Slides
// ============================================================================

const pres = new PptxGenJS();
pres.layout = "LAYOUT_WIDE"; // 13.333" x 7.5"
pres.title = 'PEP Grade 3 English — Animal Friends & Short Vowel "a"';
pres.author = "elem-edu-pptx-lab";

async function main() {
  // Pre-build assets via vault_helper + SVG compositing
  const winCatPng = buildPeekWindowAsset("cat-face", "#60A5FA", "#EFF6FF", "s1_win_cat.png");
  const winRabbitPng = buildPeekWindowAsset("rabbit-face", "#34D399", "#F0FDFA", "s1_win_rabbit.png");
  const winDogPng = buildPeekWindowAsset("dog-face", "#FB923C", "#FFF7ED", "s1_win_dog.png");
  const s1EmblemPng = buildPhonicsEmblem();

  const fourLinesPng = vault.eduVectorPath("english_four_lines");
  const s2CatCardPng = buildS2CatRevealCard();

  const s3Back1Png = buildFlashBackCard({
    iconName: "cat", word: "cat", accentHex: "#2563EB", softBgHex: "#EFF6FF", outName: "s3_back_cat.png",
  });
  const s3Back2Png = buildFlashBackCard({
    iconName: "panda", word: "fat", accentHex: "#EA580C", softBgHex: "#FFF7ED", outName: "s3_back_fat.png",
  });
  const s3Back3Png = buildFlashBackCard({
    iconName: "top-hat", word: "hat", accentHex: "#0D9488", softBgHex: "#F0FDFA", outName: "s3_back_hat.png",
  });

  const fatCatPng = buildFatCatCard();
  const msgAskPng = buildIMessageVoiceBubble();

  const notoCatFacePng = vault.renderNoto("cat-face", 512);
  const scratchPng = path.join(ASSET_DIR, "s6_scratch_coating.png");
  vault.buildScratchCoating(scratchPng, {
    wPx: 520,
    hPx: 320,
    baseHex: "#CBD5E1",
    stripeHex: "#E2E8F0",
    labelText: "?",
    fontSizePx: 84,
  });
  const ansBadgePng = buildVictoryBadgeCard();
  const s6MysteryBarPng = buildMysteryHeaderIcon();

  // --------------------------------------------------------------------------
  // SLIDE 1: Modern App Bento Card Storybook Cover (0 Click Animations)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };

    // Left Hero White Bento Card
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.72, y: 0.88, w: 6.75, h: 5.74,
      rectRadius: 0.08,
      fill: { color: C.CARD_BG },
      line: { color: C.CARD_BORDER, width: 1.25 },
      shadow: { type: "outer", color: C.SHADOW, blur: 16, offset: 5, angle: 90, opacity: 0.14 },
    });

    s.addText("PEP Grade 3 · Unit 3", {
      shape: pres.ShapeType.roundRect,
      x: 1.22, y: 1.62, w: 3.45, h: 0.56,
      rectRadius: 0.5,
      fill: { color: C.BLUE_SOFT },
      line: { color: C.BLUE_LINE, width: 1.0 },
      fontFace: FONT.EN, fontSize: 20, bold: true, color: C.BLUE,
      align: "center", valign: "middle", margin: 0,
    });

    s.addText("Animal Friends", {
      x: 1.22, y: 2.52, w: 5.85, h: 1.18,
      fontFace: FONT.EN, fontSize: 54, bold: true, color: C.INK,
      align: "left", valign: "middle", margin: 0, isTextBox: true,
    });

    s.addText('Phonics: Short "a"', {
      shape: pres.ShapeType.roundRect,
      x: 1.22, y: 3.96, w: 4.30, h: 0.78,
      rectRadius: 0.25,
      fill: { color: C.ORANGE_SOFT },
      line: { color: C.ORANGE_LINE, width: 1.5 },
      fontFace: FONT.EN, fontSize: 28, bold: true, color: C.ORANGE,
      align: "center", valign: "middle", margin: 0,
    });

    s.addImage({ path: s1EmblemPng, x: 1.22, y: 5.30, w: 3.60, h: 0.64 });

    // Right Bento Animal Round-Window Cards (3 peeking Noto animal portraits)
    s.addShape(pres.ShapeType.roundRect, {
      x: 7.78, y: 0.88, w: 4.83, h: 2.86,
      rectRadius: 0.10,
      fill: { color: C.BLUE_SOFT },
      line: { color: "DBEAFE", width: 1.25 },
      shadow: { type: "outer", color: C.SHADOW, blur: 12, offset: 4, angle: 90, opacity: 0.12 },
    });
    s.addImage({ path: winCatPng, x: 9.04, y: 1.15, w: 2.32, h: 2.32 });

    s.addShape(pres.ShapeType.roundRect, {
      x: 7.78, y: 3.98, w: 2.30, h: 2.64,
      rectRadius: 0.12,
      fill: { color: C.MINT_SOFT },
      line: { color: "CCFBF1", width: 1.25 },
      shadow: { type: "outer", color: C.SHADOW, blur: 12, offset: 4, angle: 90, opacity: 0.12 },
    });
    s.addImage({ path: winRabbitPng, x: 8.03, y: 4.38, w: 1.80, h: 1.80 });

    s.addShape(pres.ShapeType.roundRect, {
      x: 10.31, y: 3.98, w: 2.30, h: 2.64,
      rectRadius: 0.12,
      fill: { color: C.ORANGE_SOFT },
      line: { color: "FFEDD5", width: 1.25 },
      shadow: { type: "outer", color: C.SHADOW, blur: 12, offset: 4, angle: 90, opacity: 0.12 },
    });
    s.addImage({ path: winDogPng, x: 10.56, y: 4.38, w: 1.80, h: 1.80 });

    s.addNotes(
      "[S1 Warm-up & Lead-in]\n" +
      "1. Greeting & TPR Chant: 'Good morning, boys and girls! Look at our cute animal friends peeking through the round windows! Who are they? Cat, rabbit, and dog!'\n" +
      "2. Phonics Lead-in: 'Today we will meet our animal friends and play a super fun sound game with Short a (/æ/)! Everybody show me your hands: /æ/, /æ/, apple; /æ/, /æ/, cat!'"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 2: UI Move 1 — Phonics Magnetic Tile Blending (move_by) + Four Lines
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addDynamicIslandNav(s, 0, 0);

    // Subtle section label
    s.addText('Short "a"', {
      shape: pres.ShapeType.roundRect,
      x: 1.15, y: 1.18, w: 2.05, h: 0.48,
      rectRadius: 0.5,
      fill: { color: C.ORANGE_SOFT },
      line: { color: C.ORANGE_LINE, width: 1.0 },
      fontFace: FONT.EN, fontSize: 22, bold: true, color: C.ORANGE,
      align: "center", valign: "middle", margin: 0,
    });

    // Sliding magnetic track rail behind the three blocks
    s.addShape(pres.ShapeType.roundRect, {
      x: 1.65, y: 1.78, w: 10.03, h: 1.66,
      rectRadius: 0.25,
      fill: { color: C.TRACK_BG },
      line: { color: C.SEGMENT_LINE, width: 1.0 },
    });

    // Three Magnetic Phoneme Blocks (`Block_C` x=2.10, `Block_A` x=5.88, `Block_T` x=9.66; w=1.35)
    // After click: Block_C +2.35 -> 4.45 (gap 0.08 to 5.88), Block_T -2.35 -> 7.31 (gap 0.08 from 7.23)!
    const blocks = [
      { id: "Block_C", txt: "c", x: 2.10, fill: C.BLUE,   line: "1D4ED8" },
      { id: "Block_A", txt: "a", x: 5.88, fill: C.ORANGE, line: "C2410C" },
      { id: "Block_T", txt: "t", x: 9.66, fill: C.BLUE,   line: "1D4ED8" },
    ];
    blocks.forEach((b) => {
      s.addText(b.txt, {
        objectName: b.id,
        shape: pres.ShapeType.roundRect,
        x: b.x, y: 1.93, w: 1.35, h: 1.35,
        rectRadius: 0.22,
        fill: { color: b.fill },
        line: { color: b.line, width: 2.0 },
        shadow: { type: "outer", color: C.SHADOW, blur: 10, offset: 3, angle: 90, opacity: 0.22 },
        fontFace: FONT.EN, fontSize: 56, bold: true, color: "FFFFFF",
        align: "center", valign: "middle", margin: 0,
      });
    });

    // Bottom Left: Standard English Four-Line Card
    s.addShape(pres.ShapeType.roundRect, {
      x: 1.15, y: 3.75, w: 6.55, h: 2.95,
      rectRadius: 0.08,
      fill: { color: C.CARD_BG },
      line: { color: C.CARD_BORDER, width: 1.25 },
      shadow: { type: "outer", color: C.SHADOW, blur: 14, offset: 4, angle: 90, opacity: 0.14 },
    });

    // Standard 4:1 ratio Four Lines (w=5.60, h=1.40)
    // Line 1 (top) = y + 0.1925", Line 2 = y + 0.5285", Line 3 (RED BASELINE) = y + 0.9205", Line 4 = y + 1.2285"
    // With y = 4.52": Line 2 = 5.048", Line 3 (RED) = 5.440", x-height gap = 0.392" (28.2pt)
    s.addImage({
      path: fourLinesPng,
      x: 1.62, y: 4.52, w: 5.60, h: 1.40,
    });

    // `cat` precisely seated on Line 3 (Red Baseline) with x-height filling Line 2-3 and 't' ascending into Line 1-2!
    s.addText(
      [
        { text: "c", options: { color: C.BLUE } },
        { text: "a", options: { color: C.ORANGE } },
        { text: "t", options: { color: C.BLUE } },
      ],
      {
        objectName: "FourLine_Cat",
        x: 1.62, y: 4.37, w: 5.60, h: 1.24,
        fontFace: FONT.WRITE, fontSize: 64, bold: true,
        align: "center", valign: "middle", margin: 0, isTextBox: true,
      }
    );

    // Bottom Right: Single-object Cat Reveal Card (`Cat_Reveal_Card`), top & bottom aligned w/ four-line card!
    s.addImage({
      objectName: "Cat_Reveal_Card",
      path: s2CatCardPng,
      x: 8.08, y: 3.75, w: 4.10, h: 2.95,
    });

    s.addNotes(
      "[S2 Phonics Magnetic Blending & Handwriting Guide]\n" +
      "1. Sound Isolation: Point to each colorful tile on screen and guide the class to chant: '/k/ - /æ/ - /t/'.\n" +
      "2. Single Click Blending: Click once! Watch blue 'c' and 't' magnetically slide toward the glowing orange 'a' to snap into 'c-a-t'! Immediately after, 'cat' zooms onto the red-baseline four-line grid and the cute cat card pops up!\n" +
      "3. TPR & Writing Check: 'Raise your magic finger! Write c, a in the middle house (between line 2 and line 3), and stretch t up to the top room!'"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 3: UI Move 2 — 3x 180-deg Flip Flashcards (`flip_cards` + `lock_click`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addDynamicIslandNav(s, 1, 1);

    s.addText("Word Cards", {
      x: 1.07, y: 1.12, w: 4.20, h: 0.48,
      fontFace: FONT.EN, fontSize: 24, bold: true, color: C.INK,
      align: "left", valign: "middle", margin: 0, isTextBox: true,
    });

    const cards = [
      {
        x: 1.07,
        frontId: "Card1_Front", backId: "Card1_Back",
        backPng: s3Back1Png,
        fill: C.BLUE_CARD, line: "3B72DF",
        clue: "Meow!",
      },
      {
        x: 5.02,
        frontId: "Card2_Front", backId: "Card2_Back",
        backPng: s3Back2Png,
        fill: C.CORAL_CARD, line: "D96534",
        clue: "Big!",
      },
      {
        x: 8.97,
        frontId: "Card3_Front", backId: "Card3_Back",
        backPng: s3Back3Png,
        fill: C.MINT_CARD, line: "2E8573",
        clue: "Wear!",
      },
    ];

    const cardY = 1.84, cardW = 3.30, cardH = 4.00;
    cards.forEach((cd) => {
      // Back card placed FIRST at identical (x, y, w, h)
      s.addImage({
        objectName: cd.backId,
        path: cd.backPng,
        x: cd.x, y: cardY, w: cardW, h: cardH,
      });

      // Single-object Front card stacked right on top!
      s.addText(
        [
          { text: "?\n", options: { fontSize: 72, bold: true, color: "FFFFFF" } },
          { text: cd.clue, options: { fontSize: 32, bold: true, color: "FFFFFF" } },
        ],
        {
          objectName: cd.frontId,
          shape: pres.ShapeType.roundRect,
          x: cd.x, y: cardY, w: cardW, h: cardH,
          rectRadius: 0.12,
          fill: { color: cd.fill },
          line: { color: cd.line, width: 2.0 },
          shadow: { type: "outer", color: C.SHADOW, blur: 14, offset: 4, angle: 90, opacity: 0.18 },
          fontFace: FONT.EN,
          align: "center", valign: "middle", lineSpacingMultiple: 1.25, margin: 0.10,
        }
      );
    });

    s.addNotes(
      "[S3 180-deg Flip Memory Flashcards — Free-Order Interactive]\n" +
      "1. Classroom Rule (Seewo Touch-Safe Lock Enabled): 'lock_click: true' prevents accidental slide advances if students tap slightly outside a card.\n" +
      "2. How to Play: Invite three students to pick ANY card in any order! Read the clue first ('Meow!' / 'Big!' / 'Wear!'), guess the '-at' word, then tap the card for a crisp 180-degree physical flip to reveal the picture and word (cat / fat / hat)!\n" +
      "3. TPR Action: Pretend to be a cat ('Meow'), stretch arms wide ('Big -> fat'), and pat your head ('Wear -> hat')."
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 4: UI Move 3 (Start) — Statement Word Pill Blocks (`It is a fat cat .`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addDynamicIslandNav(s, 1, 2); // `2 Words` -> Morphs cleanly to `3 Grammar` on S5!

    s.addText("Statement", {
      shape: pres.ShapeType.roundRect,
      x: 1.15, y: 1.18, w: 2.15, h: 0.48,
      rectRadius: 0.5,
      fill: { color: C.BLUE_SOFT },
      line: { color: C.BLUE_LINE, width: 1.0 },
      fontFace: FONT.EN, fontSize: 20, bold: true, color: C.BLUE,
      align: "center", valign: "middle", margin: 0,
    });

    // Centered Chubby Cat Card (`!!FatCatArt`) -> Morphs smoothly left to S5
    s.addImage({
      objectName: "!!FatCatArt",
      path: fatCatPng,
      x: 4.46, y: 1.24, w: 4.41, h: 3.03,
    });

    // 6 Morphable Word Pill Capsules centered horizontally (`x = 2.09 .. 11.25`)
    const pillsS4 = [
      { id: "!!W_It",   txt: "It",  x: 2.09, w: 1.38, fill: C.CARD_BG,  line: C.BLUE,       lineW: 2.2, col: C.BLUE },
      { id: "!!W_is",   txt: "is",  x: 3.65, w: 1.38, fill: C.AMBER_BG, line: C.AMBER_LINE, lineW: 2.2, col: C.AMBER_INK },
      { id: "!!W_a",    txt: "a",   x: 5.21, w: 1.18, fill: C.CARD_BG,  line: C.CARD_BORDER,lineW: 1.5, col: C.INK },
      { id: "!!W_fat",  txt: "fat", x: 6.57, w: 1.68, fill: C.CARD_BG,  line: C.CARD_BORDER,lineW: 1.5, col: C.INK },
      { id: "!!W_cat",  txt: "cat", x: 8.43, w: 1.68, fill: C.CARD_BG,  line: C.CARD_BORDER,lineW: 1.5, col: C.INK },
      { id: "!!W_Punc", txt: ".",   x: 10.29,w: 0.96, fill: C.SEGMENT_BG,line: C.SEGMENT_LINE,lineW: 1.5, col: C.MUTED },
    ];

    pillsS4.forEach((p) => {
      s.addText(p.txt, {
        objectName: p.id,
        shape: pres.ShapeType.roundRect,
        x: p.x, y: 4.92, w: p.w, h: 1.02,
        rectRadius: 0.24,
        fill: { color: p.fill },
        line: { color: p.line, width: p.lineW },
        shadow: { type: "outer", color: C.SHADOW, blur: 10, offset: 3, angle: 90, opacity: 0.16 },
        fontFace: FONT.EN, fontSize: 36, bold: true, color: p.col,
        align: "center", valign: "middle", margin: 0,
      });
    });

    s.addNotes(
      "[S4 Grammar Morph Setup — Statement]\n" +
      "1. Read Together: Point to the chubby orange cat and guide students to read the word blocks aloud: 'It — is — a — fat — cat.'\n" +
      "2. Spot the Magic Blocks: 'Look closely at the first two glowing blocks: blue It and warm amber is! Watch what happens when we turn this statement into a question on the next slide!'"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 5: UI Move 3 (End) — Cross-Swap Grammar Morph (`Is it a fat cat ?`) + iMessage
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addDynamicIslandNav(s, 2, 3); // `!!ActiveTabPill` glides smoothly from `2 Words` to `3 Grammar`!

    s.addText("Question", {
      shape: pres.ShapeType.roundRect,
      x: 1.15, y: 1.18, w: 2.15, h: 0.48,
      rectRadius: 0.5,
      fill: { color: C.ORANGE_SOFT },
      line: { color: C.ORANGE_LINE, width: 1.0 },
      fontFace: FONT.EN, fontSize: 20, bold: true, color: C.ORANGE,
      align: "center", valign: "middle", margin: 0,
    });

    // Morph Target: Chubby Cat glides left (`!!FatCatArt`, zero entrance animation!)
    s.addImage({
      objectName: "!!FatCatArt",
      path: fatCatPng,
      x: 1.15, y: 1.84, w: 3.72, h: 2.55,
    });

    // Right side iMessage Bubble Cascade (`Msg_Ask` + `Msg_Reply`)
    s.addImage({
      objectName: "Msg_Ask",
      path: msgAskPng,
      x: 5.45, y: 1.82, w: 5.60, h: 1.20,
    });

    s.addText("Yes, it is!", {
      objectName: "Msg_Reply",
      shape: pres.ShapeType.roundRect,
      x: 7.45, y: 3.22, w: 4.55, h: 1.04,
      rectRadius: 0.36,
      fill: { color: C.BLUE_CARD },
      line: { color: C.BLUE, width: 1.5 },
      shadow: { type: "outer", color: C.SHADOW, blur: 12, offset: 4, angle: 90, opacity: 0.18 },
      fontFace: FONT.EN, fontSize: 28, bold: true, color: "FFFFFF",
      align: "center", valign: "middle", margin: 0,
    });

    // Cross-swapped Word Pill Capsules (`!!W_is` moves to x=2.09 as "Is", `!!W_It` moves to x=3.65 as "it"!)
    const pillsS5 = [
      { id: "!!W_is",   txt: "Is",  x: 2.09, w: 1.38, fill: C.AMBER_BG,   line: C.AMBER_LINE,  lineW: 2.4, col: C.AMBER_INK },
      { id: "!!W_It",   txt: "it",  x: 3.65, w: 1.38, fill: C.CARD_BG,    line: C.BLUE,        lineW: 2.2, col: C.BLUE },
      { id: "!!W_a",    txt: "a",   x: 5.21, w: 1.18, fill: C.CARD_BG,    line: C.CARD_BORDER, lineW: 1.5, col: C.INK },
      { id: "!!W_fat",  txt: "fat", x: 6.57, w: 1.68, fill: C.CARD_BG,    line: C.CARD_BORDER, lineW: 1.5, col: C.INK },
      { id: "!!W_cat",  txt: "cat", x: 8.43, w: 1.68, fill: C.CARD_BG,    line: C.CARD_BORDER, lineW: 1.5, col: C.INK },
      { id: "!!W_Punc", txt: "?",   x: 10.29,w: 0.96, fill: C.ORANGE_SOFT,line: C.ORANGE_LINE, lineW: 2.2, col: C.ORANGE },
    ];

    pillsS5.forEach((p) => {
      s.addText(p.txt, {
        objectName: p.id,
        shape: pres.ShapeType.roundRect,
        x: p.x, y: 4.92, w: p.w, h: 1.02,
        rectRadius: 0.24,
        fill: { color: p.fill },
        line: { color: p.line, width: p.lineW },
        shadow: { type: "outer", color: C.SHADOW, blur: 10, offset: 3, angle: 90, opacity: 0.16 },
        fontFace: FONT.EN, fontSize: 36, bold: true, color: p.col,
        align: "center", valign: "middle", margin: 0,
      });
    });

    s.addNotes(
      "[S5 Grammar Morph — Cross-Swap Inversion & iMessage Dialogue]\n" +
      "1. Visual Morph Moment: As the slide morphs, the top Dynamic Island pill glides to '3 Grammar' while 'is' jumps to the front (capital 'Is') and 'It' hops into seat #2 (lowercase 'it'), and '.' turns into '?'!\n" +
      "2. Chant the Rule: 'Is jumps first, question mark last! Is it a fat cat?'\n" +
      "3. Click Once for iMessage Reply: Voice bubble floats up, followed 140ms later by the bright blue reply bubble 'Yes, it is!' Pair-work dialogue drill!"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 6: UI Move 4 — Scratch-off Card (`scratch_cards`) + Dual-Feedback Quiz
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: C.BG };
    addDynamicIslandNav(s, 3, 4);

    // Left Panel: Scratch-off Treasure Card Container
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.85, y: 1.38, w: 5.45, h: 5.10,
      rectRadius: 0.08,
      fill: { color: C.CARD_BG },
      line: { color: C.CARD_BORDER, width: 1.25 },
      shadow: { type: "outer", color: C.SHADOW, blur: 14, offset: 4, angle: 90, opacity: 0.14 },
    });

    s.addImage({
      path: s6MysteryBarPng,
      x: 1.98, y: 1.66, w: 3.20, h: 0.68,
    });

    // Hidden Treasure Underneath (100% covered by Scratch_1 bounds x:1.15..6.00, y:2.62..5.60)
    s.addImage({
      path: notoCatFacePng,
      x: 2.68, y: 2.72, w: 1.80, h: 1.80,
    });
    s.addText(
      [
        { text: "dad's ", options: { color: C.BLUE } },
        { text: "cat", options: { color: C.ORANGE } },
      ],
      {
        x: 1.35, y: 4.62, w: 4.45, h: 0.82,
        fontFace: FONT.EN, fontSize: 40, bold: true,
        align: "center", valign: "middle", margin: 0, isTextBox: true,
      }
    );

    // Top Frosted Scratch Coating (520x320 ratio = 1.625 -> w:4.85, h:2.984, covers y=2.62..5.60)
    s.addImage({
      objectName: "Scratch_1",
      path: scratchPng,
      x: 1.15, y: 2.62, w: 4.85, h: 2.98,
    });

    // Right Panel: Dual-Feedback Classroom Quiz
    s.addShape(pres.ShapeType.roundRect, {
      x: 6.72, y: 1.38, w: 5.76, h: 5.10,
      rectRadius: 0.08,
      fill: { color: C.CARD_BG },
      line: { color: C.CARD_BORDER, width: 1.25 },
      shadow: { type: "outer", color: C.SHADOW, blur: 14, offset: 4, angle: 90, opacity: 0.14 },
    });

    s.addText("Guess:", {
      x: 7.22, y: 1.72, w: 4.75, h: 0.62,
      fontFace: FONT.EN, fontSize: 32, bold: true, color: C.INK,
      align: "left", valign: "middle", margin: 0, isTextBox: true,
    });

    s.addText("A. Dad's", {
      objectName: "Opt_A",
      shape: pres.ShapeType.roundRect,
      x: 7.22, y: 2.52, w: 4.75, h: 1.02,
      rectRadius: 0.22,
      fill: { color: C.BLUE_SOFT },
      line: { color: C.BLUE, width: 2.0 },
      shadow: { type: "outer", color: C.SHADOW, blur: 8, offset: 2, angle: 90, opacity: 0.14 },
      fontFace: FONT.EN, fontSize: 30, bold: true, color: C.INK,
      align: "center", valign: "middle", margin: 0,
    });

    s.addText("B. Mom's", {
      objectName: "Opt_B",
      shape: pres.ShapeType.roundRect,
      x: 7.22, y: 3.74, w: 4.75, h: 1.02,
      rectRadius: 0.22,
      fill: { color: C.ORANGE_SOFT },
      line: { color: C.ORANGE_LINE, width: 2.0 },
      shadow: { type: "outer", color: C.SHADOW, blur: 8, offset: 2, angle: 90, opacity: 0.14 },
      fontFace: FONT.EN, fontSize: 30, bold: true, color: C.INK,
      align: "center", valign: "middle", margin: 0,
    });

    // Revealed Answer Badge (`Ans_Card` — pops in when clicking Opt_A!)
    s.addImage({
      objectName: "Ans_Card",
      path: ansBadgePng,
      x: 7.22, y: 4.96, w: 4.75, h: 1.24,
    });

    s.addNotes(
      "[S6 Scratch-off Treasure & Dual-Feedback Quiz — Touch-Safe Lock Enabled]\n" +
      "1. Quiz First or Scratch to Verify: Have students guess 'Whose cat is it? A. Dad's or B. Mom's?' on the right.\n" +
      "   - Tapping B (Mom's) triggers a gentle horizontal shake ('Try again!').\n" +
      "   - Tapping A (Dad's) triggers a cheerful scale-pop pulse + reveals the green check badge!\n" +
      "2. Scratch-off Reveal: Invite a student up to the Seewo board to touch and wipe away the frosted '?' coating (Scratch_1), uncovering the cute cat and 'dad's cat' underneath!\n" +
      "3. Wrap-up Chant: 'It is dad's cat! Short a, /æ/, dad, cat, fat, hat — great job today!'"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT_OK ->", OUT_PPTX);

  const motionKit = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");
  if (fs.existsSync(motionKit) && fs.existsSync(MOTION_JSON)) {
    execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", MOTION_JSON], { stdio: "inherit" });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
