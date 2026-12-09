/**
 * Phase 2 Benchmark — Archetype H: Apple Keynote Bento × Moral & Class Meeting (v2 Polished)
 * Course: 统编版小学道德与法治四年级上册 / 主题班会《白色污染瘦身记：一只塑料袋的漂流》
 * Builder: build_moral_bento.js -> Archetype_H_Moral_Bento_ClassMeeting.pptx
 *
 * v2 Refinements:
 *   - S1: Crisp emerald eco-pill contrast + refined cover divider + 66pt hero suspense number.
 *   - S2 & S5: Split background card shapes (`Bill_Card_Bg`, `Light_Green_Bg`) from transparent text layers
 *     so chained `scale_pop` never leaks premature border/fill frames in PowerPoint COM 24fps playback!
 *   - S2: Enlarged chat avatar glyphs & balanced bubble spacing.
 *   - S3: Warm soil cross-section substrate (`#EDE6D6`) around scratch zones + higher-contrast tissue & bag SVGs.
 *   - S4: Snug tray shelf alignment & calibrated `dy: -0.90` bin mouth landing depth.
 *   - S5: Native circular traffic-light bulbs (`Dot_Red`, `Dot_Yellow`, `Dot_Green`) replacing character bullets.
 */

const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const LAB_ROOT = path.resolve(__dirname, "../../..");
const PptxGenJS = require(path.join(LAB_ROOT, "node_modules", "pptxgenjs"));
const vault = require(path.join(LAB_ROOT, "02_engine_and_tools", "vault_helper.js"));

const OUT_DIR = __dirname;
const SVG_DIR = path.join(OUT_DIR, "svg_assets");
const OUT_PPTX = path.join(OUT_DIR, "Archetype_H_Moral_Bento_ClassMeeting.pptx");

fs.mkdirSync(SVG_DIR, { recursive: true });

// ============================================================================
// 1. Morandi Eco-Bento Palette & Typography
// ============================================================================
const C = {
  OAT_BG: "F6F5F0",         // 温暖燕麦白画布
  CARD_WHITE: "FFFFFF",     // 纯白浮层 Bento 卡
  CARD_BORDER: "E3E0D6",    // 极轻浅暖灰卡边
  PINE_GREEN: "235C4B",     // 生态松林绿
  PINE_SOFT: "EBF3F0",      // 淡松林绿衬底
  PINE_MINT: "CFE5DC",      // 淡绿细框
  INK_DARK: "1E2923",       // 主文字深炭墨
  INK_MUTED: "52665D",      // 次级柔和灰绿
  AMBER_WARN: "D96B38",     // 琥珀警示橙
  AMBER_DEEP: "C2410C",     // 深琥珀强调字
  AMBER_SOFT: "FDF1EB",     // 浅琥珀衬底
  YELLOW_THINK: "EAB308",   // 思辨柔黄
  YELLOW_TEXT: "A16207",    // 深柔黄文字
  YELLOW_SOFT: "FEF9E7",    // 浅黄灯衬底
  RED_ALERT: "B91C1C",      // 深警示红
  RED_SOFT: "FDECEB",       // 浅红灯衬底
  BLUE_BIN: "2563EB",       // 可回收蓝桶
  GREEN_BIN: "15803D",      // 厨余绿桶
  GREEN_SOFT: "ECFDF5",     // 浅绿衬底
  SOIL_SUBSTRATE: "ECE4D4", // 土壤剖面温润大地底
  WECHAT_BG: "EDEDEA",      // 群聊面板底色
  WECHAT_BUBBLE_G: "DDF5CE", // 微信浅绿气泡
  PILL_IDLE: "D5D9D4",      // 药丸未激活浅灰绿
  GOLD_LIGHT: "FDE68A",     // 暖金高光
  WARM_CREAM: "F2F8F5",     // 深卡内柔白文字
};

const FONT = {
  HEAD: "Noto Sans SC",
  BODY: "Noto Sans SC",
};

// ============================================================================
// 2. Custom SVG Storybook & UI Asset Generators (Zero-white-bg transparent PNG)
// ============================================================================

function buildBentoCanvasBg() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">
    <defs>
      <radialGradient id="topGlow" cx="18%" cy="12%" r="55%">
        <stop offset="0%" stop-color="#FCFBF7" stop-opacity="0.95"/>
        <stop offset="100%" stop-color="#F6F5F0" stop-opacity="0"/>
      </radialGradient>
      <radialGradient id="botGlow" cx="88%" cy="88%" r="50%">
        <stop offset="0%" stop-color="#EAF1EC" stop-opacity="0.55"/>
        <stop offset="100%" stop-color="#F6F5F0" stop-opacity="0"/>
      </radialGradient>
    </defs>
    <rect width="1920" height="1080" fill="#F6F5F0"/>
    <rect width="1920" height="1080" fill="url(#topGlow)"/>
    <rect width="1920" height="1080" fill="url(#botGlow)"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "bg_oat_bento.png"), 1920);
}

function buildAppleCoreSvg() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="420" height="420" viewBox="0 0 420 420">
    <path d="M 210 105 C 210 72, 224 54, 240 46" fill="none" stroke="#6B4423" stroke-width="14" stroke-linecap="round"/>
    <path d="M 214 84 C 245 48, 294 52, 304 82 C 276 106, 234 102, 214 84 Z" fill="#4D9E6A"/>
    <path d="M 224 82 Q 258 78 286 78" fill="none" stroke="#2D6A4F" stroke-width="4" stroke-linecap="round"/>
    <path d="M 118 135 C 122 92, 178 86, 210 104 C 242 86, 298 92, 302 135 C 272 152, 148 152, 118 135 Z" fill="#E05252"/>
    <path d="M 134 134 C 165 144, 255 144, 286 134 C 278 158, 244 166, 210 164 C 176 166, 142 158, 134 134 Z" fill="#FDE6BA"/>
    <path d="M 188 160 C 194 205, 194 245, 184 282 L 236 282 C 226 245, 226 205, 232 160 Z" fill="#F6D696"/>
    <ellipse cx="198" cy="218" rx="7" ry="12" transform="rotate(-14 198 218)" fill="#5C3A21"/>
    <ellipse cx="222" cy="224" rx="7" ry="12" transform="rotate(14 222 224)" fill="#5C3A21"/>
    <path d="M 122 308 C 148 284, 272 284, 298 308 C 288 352, 248 368, 210 356 C 172 368, 132 352, 122 308 Z" fill="#D94343"/>
    <path d="M 138 304 C 168 292, 252 292, 282 304 C 266 280, 154 280, 138 304 Z" fill="#FDE6BA"/>
    <path d="M 142 118 Q 160 106 180 110" fill="none" stroke="#FFFFFF" stroke-width="6" stroke-opacity="0.55" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "item_apple_core.png"), 420);
}

function buildCrumpledTissueSvg() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="420" height="420" viewBox="0 0 420 420">
    <ellipse cx="210" cy="346" rx="112" ry="20" fill="#94A3B8" fill-opacity="0.35"/>
    <path d="M 106 218 C 88 160, 134 102, 198 98 C 256 86, 322 126, 330 196 C 348 254, 306 320, 240 330 C 172 342, 110 296, 106 218 Z"
          fill="#FFFFFF" stroke="#64748B" stroke-width="7"/>
    <path d="M 122 246 C 144 300, 224 328, 294 294 C 254 322, 168 326, 122 246 Z" fill="#E2E8F0"/>
    <path d="M 146 164 Q 204 202 262 146" fill="none" stroke="#64748B" stroke-width="7" stroke-linecap="round"/>
    <path d="M 138 248 Q 198 212 252 268" fill="none" stroke="#475569" stroke-width="6" stroke-linecap="round"/>
    <path d="M 218 190 Q 258 228 288 202" fill="none" stroke="#94A3B8" stroke-width="6" stroke-linecap="round"/>
    <path d="M 166 132 Q 186 164 158 198" fill="none" stroke="#94A3B8" stroke-width="6" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "item_tissue.png"), 420);
}

function buildPlasticBagSvg() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="420" height="420" viewBox="0 0 420 420">
    <ellipse cx="210" cy="364" rx="104" ry="16" fill="#94A3B8" fill-opacity="0.32"/>
    <path d="M 134 156 L 138 82 C 138 68, 168 68, 170 84 L 176 154 Z" fill="#BAE6FD" stroke="#0284C7" stroke-width="6"/>
    <path d="M 244 154 L 250 84 C 252 68, 282 68, 282 82 L 286 156 Z" fill="#BAE6FD" stroke="#0284C7" stroke-width="6"/>
    <path d="M 134 150 Q 210 176 286 150 L 318 320 C 320 340, 296 354, 210 354 C 124 354, 100 340, 102 320 Z"
          fill="#E0F2FE" fill-opacity="0.95" stroke="#0284C7" stroke-width="6" stroke-linejoin="round"/>
    <path d="M 160 192 Q 178 258 156 324" fill="none" stroke="#38BDF8" stroke-width="5.5" stroke-linecap="round"/>
    <path d="M 258 190 Q 242 254 264 324" fill="none" stroke="#38BDF8" stroke-width="5.5" stroke-linecap="round"/>
    <path d="M 190 222 Q 212 246 234 218" fill="none" stroke="#0284C7" stroke-width="5" stroke-linecap="round"/>
    <path d="M 130 278 Q 210 296 290 278" fill="none" stroke="#EF4444" stroke-width="6" stroke-opacity="0.72" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "item_plastic_bag.png"), 420);
}

function buildWaterBottleSvg() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="360" height="360" viewBox="0 0 360 360">
    <rect x="150" y="34" width="60" height="34" rx="8" fill="#2563EB"/>
    <rect x="144" y="64" width="72" height="14" rx="6" fill="#1D4ED8"/>
    <path d="M 152 78 L 122 126 C 114 138, 114 150, 114 166 L 114 298 C 114 318, 130 330, 180 330 C 230 330, 246 318, 246 298 L 246 166 C 246 150, 246 138, 238 126 L 208 78 Z"
          fill="#DBEAFE" stroke="#3B82F6" stroke-width="6" stroke-linejoin="round"/>
    <path d="M 118 196 Q 180 212 242 196 L 242 296 C 242 314, 226 324, 180 324 C 134 324, 118 314, 118 296 Z"
          fill="#93C5FD" fill-opacity="0.72"/>
    <rect x="114" y="176" width="132" height="62" rx="6" fill="#235C4B" fill-opacity="0.94"/>
    <circle cx="180" cy="207" r="16" fill="#FFFFFF" fill-opacity="0.22"/>
    <path d="M 173 207 Q 180 194 190 202 Q 186 216 173 207 Z" fill="#A7F3D0"/>
    <line x1="136" y1="136" x2="136" y2="294" stroke="#FFFFFF" stroke-width="7" stroke-opacity="0.78" stroke-linecap="round"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "item_water_bottle.png"), 360);
}

function buildBananaPeelSvg() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="360" height="360" viewBox="0 0 360 360">
    <rect x="166" y="44" width="28" height="46" rx="10" fill="#854D0E"/>
    <path d="M 172 86 C 122 108, 72 172, 52 246 C 48 264, 72 272, 86 254 C 110 210, 140 160, 176 124 Z"
          fill="#FACC15" stroke="#CA8A04" stroke-width="5"/>
    <path d="M 188 86 C 238 108, 288 172, 308 246 C 312 264, 288 272, 274 254 C 250 210, 220 160, 184 124 Z"
          fill="#EAB308" stroke="#CA8A04" stroke-width="5"/>
    <path d="M 164 110 C 148 164, 152 230, 160 278 C 172 288, 188 288, 200 278 C 208 230, 212 164, 196 110 Z"
          fill="#FEF9C3"/>
    <path d="M 172 94 C 154 158, 120 226, 102 282 C 98 298, 126 306, 138 288 C 156 244, 170 182, 182 118 Z"
          fill="#FDE047" stroke="#CA8A04" stroke-width="5"/>
    <path d="M 186 94 C 204 158, 238 226, 256 282 C 260 298, 232 306, 220 288 C 202 244, 188 182, 178 118 Z"
          fill="#FDE047" stroke="#CA8A04" stroke-width="5"/>
    <circle cx="118" cy="236" r="6" fill="#A16207" fill-opacity="0.55"/>
    <circle cx="242" cy="240" r="5" fill="#A16207" fill-opacity="0.55"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "item_banana_peel.png"), 360);
}

function buildSortingBinSvg(kind) {
  const isBlue = kind === "recycle";
  const bodyTop = isBlue ? "#3B82F6" : "#22C55E";
  const bodyBot = isBlue ? "#1D4ED8" : "#15803D";
  const rimCol = isBlue ? "#60A5FA" : "#4ADE80";
  const holeCol = isBlue ? "#1E3A8A" : "#14532D";
  const sym = isBlue
    ? `<g transform="translate(210, 270) scale(1.15)">
         <path d="M 0 -42 L 36 22 L -36 22 Z" fill="none" stroke="#FFFFFF" stroke-width="10" stroke-linejoin="round" stroke-dasharray="38 14"/>
         <circle cx="0" cy="-42" r="5" fill="#FFFFFF"/>
       </g>`
    : `<g transform="translate(210, 270)">
         <path d="M -28 24 C -28 -18, 22 -34, 34 -18 C 36 16, 4 36, -28 24 Z" fill="#FFFFFF" fill-opacity="0.92"/>
         <path d="M -26 22 Q 4 2 28 -14" fill="none" stroke="${bodyBot}" stroke-width="5" stroke-linecap="round"/>
       </g>`;

  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="420" height="460" viewBox="0 0 420 460">
    <defs>
      <linearGradient id="binGrad_${kind}" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="${bodyTop}"/>
        <stop offset="100%" stop-color="${bodyBot}"/>
      </linearGradient>
    </defs>
    <ellipse cx="210" cy="434" rx="134" ry="16" fill="#0F172A" fill-opacity="0.12"/>
    <path d="M 68 94 C 68 62, 352 62, 352 94 L 364 134 C 364 150, 56 150, 56 134 Z" fill="${rimCol}"/>
    <ellipse cx="210" cy="112" rx="126" ry="28" fill="${holeCol}"/>
    <path d="M 68 128 L 352 128 L 326 410 C 324 426, 308 434, 210 434 C 112 434, 96 426, 94 410 Z"
          fill="url(#binGrad_${kind})"/>
    <path d="M 60 124 Q 210 156 360 124" fill="none" stroke="#FFFFFF" stroke-width="6" stroke-opacity="0.55" stroke-linecap="round"/>
    <circle cx="210" cy="270" r="64" fill="#FFFFFF" fill-opacity="0.16"/>
    ${sym}
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, `bin_${kind}.png`), 420);
}

function buildCanvasToteSvg() {
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="380" height="380" viewBox="0 0 380 380">
    <path d="M 132 134 C 132 52, 248 52, 248 134" fill="none" stroke="#8C6D46" stroke-width="14" stroke-linecap="round"/>
    <rect x="86" y="130" width="208" height="202" rx="18" fill="#FAF6EB" stroke="#D2C6AA" stroke-width="6"/>
    <line x1="88" y1="158" x2="292" y2="158" stroke="#E2D9C3" stroke-width="4" stroke-dasharray="8,6"/>
    <circle cx="190" cy="238" r="48" fill="#EBF3F0"/>
    <path d="M 190 264 L 190 226" fill="none" stroke="#235C4B" stroke-width="7" stroke-linecap="round"/>
    <path d="M 190 232 C 164 230, 152 206, 168 194 C 186 196, 192 214, 190 232 Z" fill="#34D399"/>
    <path d="M 190 224 C 216 222, 228 198, 212 186 C 194 188, 188 206, 190 224 Z" fill="#235C4B"/>
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, "item_canvas_tote.png"), 380);
}

function buildChatAvatarSvg(bgHex, iconType) {
  let glyph = "";
  if (iconType === "basket") {
    glyph = `<path d="M 24 52 H 96 L 84 92 H 36 Z" fill="#235C4B"/>
             <path d="M 40 52 L 56 26 M 80 52 L 64 26" stroke="#235C4B" stroke-width="8" stroke-linecap="round"/>`;
  } else if (iconType === "takeout") {
    glyph = `<rect x="26" y="52" width="68" height="38" rx="8" fill="#C2410C"/>
             <path d="M 22 52 L 42 30 H 78 L 98 52 Z" fill="#FB923C"/>`;
  } else {
    glyph = `<rect x="26" y="30" width="68" height="60" rx="8" fill="#B45309"/>
             <line x1="26" y1="50" x2="94" y2="50" stroke="#FEF3C7" stroke-width="6"/>
             <rect x="48" y="30" width="24" height="20" fill="#FEF3C7"/>`;
  }
  const svg = `
  <svg xmlns="http://www.w3.org/2000/svg" width="120" height="120" viewBox="0 0 120 120">
    <rect width="120" height="120" rx="28" fill="${bgHex}"/>
    ${glyph}
  </svg>`;
  return vault.renderSvgToPng(svg, path.join(SVG_DIR, `avatar_${iconType}.png`), 120);
}

// ============================================================================
// 3. Shared Top Morph Pill Stepper (`!!Pill_1..5`) + Chapter Tag (Zero Entrance)
// ============================================================================
function addTopBentoStepper(slide, activeIdx, chapterTag) {
  let curX = 0.68;
  const y = 0.44;
  const h = 0.14;
  for (let i = 0; i < 5; i++) {
    const isActive = i === activeIdx;
    const w = isActive ? 0.48 : 0.14;
    slide.addShape("roundRect", {
      objectName: `!!Pill_${i + 1}`,
      x: curX,
      y,
      w,
      h,
      rectRadius: 0.5,
      fill: { color: isActive ? C.PINE_GREEN : C.PILL_IDLE },
      line: { type: "none" },
    });
    curX += w + 0.10;
  }

  slide.addText(chapterTag, {
    x: curX + 0.14,
    y: 0.30,
    w: 2.80,
    h: 0.42,
    fontFace: FONT.HEAD,
    fontSize: 20,
    bold: true,
    color: C.PINE_GREEN,
    valign: "middle",
    margin: 0,
  });
}

// ============================================================================
// 4. Main Deck Builder
// ============================================================================
async function main() {
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE"; // 13.333" x 7.5"
  pres.author = "小学道德与法治教研室";
  pres.title = "白色污染瘦身记：一只塑料袋的漂流";

  const bgOat = buildBentoCanvasBg();
  const notoGlobe = vault.renderNoto("globe-showing-asia-australia", 512);
  const notoSeedling = vault.renderNoto("seedling", 512);
  const notoBags = vault.renderNoto("shopping-bags", 512);

  const avBasket = buildChatAvatarSvg("#DCFCE7", "basket");
  const avTakeout = buildChatAvatarSvg("#FFEDD5", "takeout");
  const avBox = buildChatAvatarSvg("#FEF3C7", "package");

  const appleCorePng = buildAppleCoreSvg();
  const tissuePng = buildCrumpledTissueSvg();
  const plasticBagPng = buildPlasticBagSvg();

  const scratch1 = vault.buildScratchCoating(path.join(SVG_DIR, "scratch_1.png"), {
    wPx: 540,
    hPx: 230,
    baseHex: "#CBD5E1",
    stripeHex: "#E2E8F0",
    borderHex: "#94A3B8",
    labelText: "?",
    labelColor: "#475569",
    fontSizePx: 76,
  });
  const scratch2 = vault.buildScratchCoating(path.join(SVG_DIR, "scratch_2.png"), {
    wPx: 540,
    hPx: 230,
    baseHex: "#CBD5E1",
    stripeHex: "#E2E8F0",
    borderHex: "#94A3B8",
    labelText: "?",
    labelColor: "#475569",
    fontSizePx: 76,
  });
  const scratch3 = vault.buildScratchCoating(path.join(SVG_DIR, "scratch_3.png"), {
    wPx: 540,
    hPx: 230,
    baseHex: "#CBD5E1",
    stripeHex: "#E2E8F0",
    borderHex: "#94A3B8",
    labelText: "?",
    labelColor: "#475569",
    fontSizePx: 76,
  });

  const bottlePng = buildWaterBottleSvg();
  const peelPng = buildBananaPeelSvg();
  const binRecyclePng = buildSortingBinSvg("recycle");
  const binKitchenPng = buildSortingBinSvg("kitchen");
  const totePng = buildCanvasToteSvg();

  // --------------------------------------------------------------------------
  // SLIDE 1: Apple Keynote Asymmetric 3-Tile Bento Cover (0 click animation)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgOat };

    // Left Major Bento Tile
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.68,
      y: 0.68,
      w: 7.52,
      h: 6.14,
      rectRadius: 0.08,
      fill: { color: C.CARD_WHITE },
      line: { color: C.CARD_BORDER, width: 1.2 },
    });

    // Subtle pine accent stripe on left interior
    s.addShape(pres.ShapeType.roundRect, {
      x: 1.15,
      y: 2.15,
      w: 0.09,
      h: 2.18,
      rectRadius: 0.5,
      fill: { color: C.PINE_GREEN },
      line: { type: "none" },
    });

    // Eco Grade Tag Pill (>=20pt, crisp contrast)
    s.addText("四年级道法 · 主题班会", {
      shape: pres.ShapeType.roundRect,
      x: 1.15,
      y: 1.18,
      w: 3.55,
      h: 0.56,
      rectRadius: 0.5,
      fill: { color: C.PINE_SOFT },
      line: { color: C.PINE_MINT, width: 1.4 },
      fontFace: FONT.BODY,
      fontSize: 20,
      bold: true,
      color: C.PINE_GREEN,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    // Cover Main Title
    s.addText("白色污染\n瘦身记", {
      x: 1.44,
      y: 2.02,
      w: 6.10,
      h: 2.42,
      fontFace: FONT.HEAD,
      fontSize: 54,
      bold: true,
      color: C.INK_DARK,
      lineSpacingMultiple: 1.18,
      valign: "middle",
      margin: 0,
    });

    // Cover Subtitle
    s.addText("一只塑料袋的漂流", {
      x: 1.44,
      y: 4.58,
      w: 4.65,
      h: 0.72,
      fontFace: FONT.BODY,
      fontSize: 28,
      bold: true,
      color: C.PINE_GREEN,
      valign: "middle",
      margin: 0,
    });

    s.addImage({
      path: notoBags,
      x: 6.18,
      y: 4.78,
      w: 1.56,
      h: 1.56,
    });

    // Top-Right Tile: Pine Green Suspense Number Card
    s.addShape(pres.ShapeType.roundRect, {
      x: 8.48,
      y: 0.68,
      w: 4.17,
      h: 2.94,
      rectRadius: 0.09,
      fill: { color: C.PINE_GREEN },
      line: { type: "none" },
    });
    s.addText([
      { text: "200年\n", options: { fontSize: 66, bold: true, color: C.GOLD_LIGHT } },
      { text: "自然界难降解", options: { fontSize: 22, bold: true, color: C.WARM_CREAM } },
    ], {
      x: 8.70,
      y: 0.92,
      w: 3.73,
      h: 2.46,
      fontFace: FONT.HEAD,
      align: "center",
      valign: "middle",
      lineSpacingMultiple: 1.22,
      margin: 0,
    });

    // Bottom-Right Tile: Earth & Seedling Bento Tile
    s.addShape(pres.ShapeType.roundRect, {
      x: 8.48,
      y: 3.88,
      w: 4.17,
      h: 2.94,
      rectRadius: 0.09,
      fill: { color: C.CARD_WHITE },
      line: { color: C.CARD_BORDER, width: 1.2 },
    });
    s.addImage({
      path: notoGlobe,
      x: 9.25,
      y: 4.14,
      w: 1.48,
      h: 1.48,
    });
    s.addImage({
      path: notoSeedling,
      x: 10.62,
      y: 4.28,
      w: 1.22,
      h: 1.22,
    });
    s.addText("守护绿色星球", {
      x: 8.78,
      y: 5.84,
      w: 3.57,
      h: 0.56,
      fontFace: FONT.BODY,
      fontSize: 22,
      bold: true,
      color: C.INK_MUTED,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    s.addNotes(
      "【封面导入话术】\n同学们好！今天我们班会课的主角是一位大家天天见、却很少留意它去向的“老朋友”——一只普通塑料袋。\n大家看右上角这个数字：200年。当它被我们随手扔掉后，要历经整整两百年才可能慢慢消失。今天，让我们一起开启《白色污染瘦身记》，跟着它去漂流吧！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 2: Family WeChat Group Bubble Stream × Shocking Weekly Bill Card
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgOat };
    addTopBentoStepper(s, 0, "生活追问");

    s.addText("家里一天用掉多少塑料？", {
      x: 0.68,
      y: 0.90,
      w: 10.80,
      h: 0.68,
      fontFace: FONT.HEAD,
      fontSize: 32,
      bold: true,
      color: C.INK_DARK,
      valign: "middle",
      margin: 0,
    });

    // Left Panel: Clean Family WeChat Group Shell
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.68,
      y: 1.76,
      w: 6.85,
      h: 5.06,
      rectRadius: 0.07,
      fill: { color: C.WECHAT_BG },
      line: { color: C.CARD_BORDER, width: 1.4 },
    });
    s.addText("家庭群", {
      shape: pres.ShapeType.roundRect,
      x: 0.68,
      y: 1.76,
      w: 6.85,
      h: 0.64,
      rectRadius: 0.05,
      fill: { color: C.CARD_WHITE },
      line: { color: C.CARD_BORDER, width: 1.0 },
      fontFace: FONT.HEAD,
      fontSize: 22,
      bold: true,
      color: C.INK_DARK,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    const chats = [
      { avName: "Av_1", chatName: "Chat_1", av: avBasket, y: 2.66, text: "买菜：3个袋", bg: C.CARD_WHITE },
      { avName: "Av_2", chatName: "Chat_2", av: avTakeout, y: 3.94, text: "外卖：2个袋", bg: C.WECHAT_BUBBLE_G },
      { avName: "Av_3", chatName: "Chat_3", av: avBox, y: 5.22, text: "快递：3层膜", bg: C.CARD_WHITE },
    ];
    chats.forEach((c) => {
      s.addImage({
        path: c.av,
        objectName: c.avName,
        x: 1.05,
        y: c.y + 0.05,
        w: 0.84,
        h: 0.84,
      });
      s.addText(c.text, {
        shape: pres.ShapeType.roundRect,
        objectName: c.chatName,
        x: 2.12,
        y: c.y,
        w: 4.95,
        h: 0.94,
        rectRadius: 0.14,
        fill: { color: c.bg },
        line: { color: "DCDFD8", width: 1.0 },
        fontFace: FONT.BODY,
        fontSize: 25,
        bold: true,
        color: C.INK_DARK,
        align: "left",
        valign: "middle",
        margin: [24, 16, 4, 4],
      });
    });

    // Right Panel: Subtle Empty White Bento Slot
    s.addShape(pres.ShapeType.roundRect, {
      x: 7.85,
      y: 1.76,
      w: 4.80,
      h: 5.06,
      rectRadius: 0.08,
      fill: { color: C.CARD_WHITE },
      line: { color: C.CARD_BORDER, width: 1.2 },
    });

    // Split `Bill_Card_Bg` (shape fill & line, zoom_in) and `Bill_Card` (transparent text, zoom_in + scale_pop)
    // This completely eliminates PowerPoint's premature border/fill leak on chained `animScale` shapes!
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "Bill_Card_Bg",
      x: 8.15,
      y: 2.12,
      w: 4.20,
      h: 4.34,
      rectRadius: 0.08,
      fill: { color: C.AMBER_SOFT },
      line: { color: C.AMBER_WARN, width: 2.2 },
    });

    s.addText([
      { text: "一周\n", options: { fontSize: 28, bold: true, color: C.INK_MUTED } },
      { text: "42 只！\n", options: { fontSize: 66, bold: true, color: C.AMBER_DEEP } },
      { text: "全班一天近千只", options: { fontSize: 24, bold: true, color: C.INK_DARK } },
    ], {
      objectName: "Bill_Card",
      x: 8.15,
      y: 2.12,
      w: 4.20,
      h: 4.34,
      fontFace: FONT.HEAD,
      align: "center",
      valign: "middle",
      lineSpacingMultiple: 1.32,
      margin: 0,
    });

    s.addNotes(
      "【生活追问 · 家庭群账单】\n1. 先请三位同学扮演爸爸、妈妈和自己。单击一次鼠标，左侧“家庭群”的三条消息会错峰依次弹出：早市买菜3个袋、中午外卖2个袋、晚上拆快递3层膜。\n2. 停顿追问：一天看似才六七个，算一算一家一周要多少个？如果算上我们全班四十多个家庭呢？\n3. 紧接着右侧焦点卡震撼弹出“一周42只，全班一天近千只”，引导孩子直观感受身边惊人的塑料消耗量。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 3: Soil Cross-Section Scratch-Off Reveal (`scratch_cards`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgOat };
    addTopBentoStepper(s, 1, "土壤揭秘");

    s.addText("埋进土里，多久才能消失？", {
      x: 0.68,
      y: 0.90,
      w: 11.20,
      h: 0.68,
      fontFace: FONT.HEAD,
      fontSize: 32,
      bold: true,
      color: C.INK_DARK,
      valign: "middle",
      margin: 0,
    });

    const soilCards = [
      {
        x: 0.68,
        img: appleCorePng,
        title: "苹果核",
        ans: "约 1 个月",
        ansColor: C.GREEN_BIN,
        ansBg: C.GREEN_SOFT,
        mask: scratch1,
        maskName: "Soil_Mask_1",
      },
      {
        x: 4.77,
        img: tissuePng,
        title: "废纸巾",
        ans: "约 3 个月",
        ansColor: C.YELLOW_TEXT,
        ansBg: C.YELLOW_SOFT,
        mask: scratch2,
        maskName: "Soil_Mask_2",
      },
      {
        x: 8.86,
        img: plasticBagPng,
        title: "塑料袋",
        ans: "200～400年",
        ansColor: C.RED_ALERT,
        ansBg: C.RED_SOFT,
        mask: scratch3,
        maskName: "Soil_Mask_3",
      },
    ];

    soilCards.forEach((card) => {
      // Card Base
      s.addShape(pres.ShapeType.roundRect, {
        x: card.x,
        y: 1.82,
        w: 3.78,
        h: 4.98,
        rectRadius: 0.08,
        fill: { color: C.CARD_WHITE },
        line: { color: C.CARD_BORDER, width: 1.4 },
      });

      // Upper Surface Zone
      s.addShape(pres.ShapeType.roundRect, {
        x: card.x + 0.22,
        y: 2.02,
        w: 3.34,
        h: 2.46,
        rectRadius: 0.06,
        fill: { color: "F4F5EF" },
        line: { type: "none" },
      });

      s.addImage({
        path: card.img,
        x: card.x + 1.02,
        y: 2.12,
        w: 1.74,
        h: 1.74,
      });

      s.addText(card.title, {
        x: card.x + 0.22,
        y: 3.92,
        w: 3.34,
        h: 0.50,
        fontFace: FONT.HEAD,
        fontSize: 25,
        bold: true,
        color: C.INK_DARK,
        align: "center",
        valign: "middle",
        margin: 0,
      });

      // Lower Warm Soil Cross-Section Frame
      s.addShape(pres.ShapeType.roundRect, {
        x: card.x + 0.14,
        y: 4.64,
        w: 3.50,
        h: 1.94,
        rectRadius: 0.08,
        fill: { color: C.SOIL_SUBSTRATE },
        line: { type: "none" },
      });

      // Underlying Answer Layer
      s.addText(card.ans, {
        shape: pres.ShapeType.roundRect,
        x: card.x + 0.26,
        y: 4.80,
        w: 3.26,
        h: 1.62,
        rectRadius: 0.08,
        fill: { color: card.ansBg },
        line: { color: card.ansColor, width: 1.8 },
        fontFace: FONT.HEAD,
        fontSize: 30,
        bold: true,
        color: card.ansColor,
        align: "center",
        valign: "middle",
        margin: 0,
      });

      // Frosted Silver-Grey Scratch-Off Coating
      s.addImage({
        path: card.mask,
        objectName: card.maskName,
        x: card.x + 0.18,
        y: 4.74,
        w: 3.42,
        h: 1.74,
      });
    });

    s.addNotes(
      "【土壤揭秘 · 刮刮乐互动指南】\n1. 先请学生猜猜这三样物品埋在土里分别多久能被大自然消化掉？\n2. 请学生代表上台，在白板上直接用手轻点任意一张带有问号的银灰土壤刮刮乐涂层（支持任意顺序触发，已开启防误翻页锁）。\n3. 先刮开苹果核（约1个月）、废纸巾（约3个月），最后揭晓塑料袋（200～400年）——用巨大时间反差冲击学生心灵：塑料袋很难被微生物分解！"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 4: Twinkl-style Parabolic Trash Sorting (`arc_by` -> `scale_pop`)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgOat };
    addTopBentoStepper(s, 2, "分类行动");

    s.addText("送它们回到正确的家", {
      x: 0.68,
      y: 0.90,
      w: 10.80,
      h: 0.68,
      fontFace: FONT.HEAD,
      fontSize: 32,
      bold: true,
      color: C.INK_DARK,
      valign: "middle",
      margin: 0,
    });

    // Left Waiting Tray Bento Card
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.68,
      y: 1.82,
      w: 4.42,
      h: 4.98,
      rectRadius: 0.08,
      fill: { color: C.CARD_WHITE },
      line: { color: C.CARD_BORDER, width: 1.4 },
    });

    // Desk shelf right beneath items
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.94,
      y: 4.82,
      w: 3.90,
      h: 0.14,
      rectRadius: 0.5,
      fill: { color: "E4DFD2" },
      line: { type: "none" },
    });

    s.addText("塑料水瓶", {
      x: 0.88,
      y: 5.18,
      w: 1.80,
      h: 0.55,
      fontFace: FONT.BODY,
      fontSize: 22,
      bold: true,
      color: C.BLUE_BIN,
      align: "center",
      valign: "middle",
      margin: 0,
    });
    s.addText("香蕉果皮", {
      x: 2.90,
      y: 5.18,
      w: 1.80,
      h: 0.55,
      fontFace: FONT.BODY,
      fontSize: 22,
      bold: true,
      color: C.GREEN_BIN,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    // Right Sorting Bins Bento Container
    s.addShape(pres.ShapeType.roundRect, {
      x: 5.40,
      y: 1.82,
      w: 7.25,
      h: 4.98,
      rectRadius: 0.08,
      fill: { color: C.CARD_WHITE },
      line: { color: C.CARD_BORDER, width: 1.4 },
    });

    s.addImage({
      path: binRecyclePng,
      objectName: "Bin_Recycle",
      x: 5.90,
      y: 3.02,
      w: 2.70,
      h: 2.96,
    });
    s.addText("可回收物", {
      x: 5.90,
      y: 6.02,
      w: 2.70,
      h: 0.52,
      fontFace: FONT.HEAD,
      fontSize: 24,
      bold: true,
      color: C.BLUE_BIN,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    s.addImage({
      path: binKitchenPng,
      objectName: "Bin_Kitchen",
      x: 9.30,
      y: 3.02,
      w: 2.70,
      h: 2.96,
    });
    s.addText("厨余垃圾", {
      x: 9.30,
      y: 6.02,
      w: 2.70,
      h: 0.52,
      fontFace: FONT.HEAD,
      fontSize: 24,
      bold: true,
      color: C.GREEN_BIN,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    // Flying Items LAST in Z-order; rest right on the shelf at y=3.65..4.85
    // Center: Bottle (1.75, 4.25) -> Bin_Recycle mouth (7.25, 3.35): dx=+5.50, dy=-0.90
    s.addImage({
      path: bottlePng,
      objectName: "Item_Bottle",
      x: 1.15,
      y: 3.65,
      w: 1.20,
      h: 1.20,
    });
    // Center: Peel (3.55, 4.25) -> Bin_Kitchen mouth (10.65, 3.35): dx=+7.10, dy=-0.90
    s.addImage({
      path: peelPng,
      objectName: "Item_Peel",
      x: 2.95,
      y: 3.65,
      w: 1.20,
      h: 1.20,
    });

    s.addNotes(
      "【分类行动 · 抛物线投递互动】\n1. 既然塑料不易降解，我们该如何正确送它离开？\n2. 单击第 1 下：矿泉水塑料瓶将沿高抛物线跃入右侧“可回收物”蓝色投递箱，随后蓝箱欢快回弹确认（塑料瓶清洗压扁后可以再生造福生活）。\n3. 单击第 2 下：香蕉果皮沿抛物线飞入“厨余垃圾”绿桶，绿桶脉冲确认（提示学生把盛水果的塑料袋和果皮分开投放，实现干湿分离）。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 5: Red/Yellow/Green Traffic-Light Dialectical Dilemma Accordion
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgOat };
    addTopBentoStepper(s, 3, "思辨红绿灯");

    // Left Dilemma Prompt Bento Card
    s.addShape(pres.ShapeType.roundRect, {
      x: 0.68,
      y: 1.22,
      w: 3.72,
      h: 5.58,
      rectRadius: 0.08,
      fill: { color: C.CARD_WHITE },
      line: { color: C.CARD_BORDER, width: 1.4 },
    });
    s.addImage({
      path: totePng,
      x: 1.62,
      y: 1.64,
      w: 1.84,
      h: 1.84,
    });
    s.addText("去超市忘带帆布袋\n怎么办？", {
      x: 0.94,
      y: 3.82,
      w: 3.20,
      h: 1.95,
      fontFace: FONT.HEAD,
      fontSize: 28,
      bold: true,
      color: C.INK_DARK,
      align: "center",
      valign: "middle",
      lineSpacingMultiple: 1.35,
      margin: 0,
    });

    // Red & Yellow cards (no chained scale_pop, so single roundRect stays 100% hidden until float_up)
    const simpleLights = [
      {
        cardName: "Light_Red",
        dotName: "Dot_Red",
        y: 1.22,
        bg: C.RED_SOFT,
        border: "EF4444",
        textCol: C.RED_ALERT,
        dotCol: "DC2626",
        label: "红灯 · 多扯袋子随手扔",
      },
      {
        cardName: "Light_Yellow",
        dotName: "Dot_Yellow",
        y: 3.16,
        bg: C.YELLOW_SOFT,
        border: C.YELLOW_THINK,
        textCol: C.YELLOW_TEXT,
        dotCol: "EAB308",
        label: "黄灯 · 买袋回家二次装垃圾",
      },
    ];

    simpleLights.forEach((lt) => {
      s.addText(lt.label, {
        shape: pres.ShapeType.roundRect,
        objectName: lt.cardName,
        x: 4.72,
        y: lt.y,
        w: 7.93,
        h: 1.70,
        rectRadius: 0.08,
        fill: { color: lt.bg },
        line: { color: lt.border, width: 2.0 },
        fontFace: FONT.HEAD,
        fontSize: 26,
        bold: true,
        color: lt.textCol,
        align: "left",
        valign: "middle",
        margin: [82, 20, 6, 6],
      });
      s.addShape(pres.ShapeType.ellipse, {
        objectName: lt.dotName,
        x: 5.14,
        y: lt.y + 0.61,
        w: 0.48,
        h: 0.48,
        fill: { color: lt.dotCol },
        line: { color: C.CARD_WHITE, width: 2.0 },
      });
    });

    // Green Light: Split `Light_Green_Bg` (float_up) + transparent `Light_Green` (float_up + scale_pop) + `Dot_Green`
    s.addShape(pres.ShapeType.roundRect, {
      objectName: "Light_Green_Bg",
      x: 4.72,
      y: 5.10,
      w: 7.93,
      h: 1.70,
      rectRadius: 0.08,
      fill: { color: C.PINE_SOFT },
      line: { color: C.PINE_GREEN, width: 2.2 },
    });
    s.addText("绿灯 · 书包常备折叠布袋", {
      objectName: "Light_Green",
      x: 4.72,
      y: 5.10,
      w: 7.93,
      h: 1.70,
      fontFace: FONT.HEAD,
      fontSize: 26,
      bold: true,
      color: C.PINE_GREEN,
      align: "left",
      valign: "middle",
      margin: [82, 20, 6, 6],
    });
    s.addShape(pres.ShapeType.ellipse, {
      objectName: "Dot_Green",
      x: 5.14,
      y: 5.10 + 0.61,
      w: 0.48,
      h: 0.48,
      fill: { color: "16A34A" },
      line: { color: C.CARD_WHITE, width: 2.0 },
    });

    s.addNotes(
      "【思辨红绿灯 · 拒绝说教式两难讨论】\n1. 先呈现真实生活困境：去超市突然发现忘带帆布袋怎么办？让学生自由发言。\n2. 单击一次鼠标，三态信号灯错峰亮起：\n   - 红灯警示：在称重区顺手多扯免费塑料袋，用完即弃，最不可取；\n   - 黄灯思辨缓冲带：实在需要买了超市塑料袋，绝不一次丢弃，而是洗净折叠留作家庭垃圾袋二次复用（保护孩子的真实生活弹性，不搞一刀切惩罚）；\n   - 绿灯最优解：脉冲点亮，倡导书包常备轻便折叠布袋，从源头给塑料“瘦身”。"
    );
  }

  // --------------------------------------------------------------------------
  // SLIDE 6: Class Action Quiz (`lock_click` + `quiz` -> Pledge Medal Card)
  // --------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { path: bgOat };
    addTopBentoStepper(s, 4, "微光契约");

    s.addText("哪项能帮塑料瘦身？", {
      x: 0.68,
      y: 0.94,
      w: 11.20,
      h: 0.72,
      fontFace: FONT.HEAD,
      fontSize: 34,
      bold: true,
      color: C.INK_DARK,
      valign: "middle",
      margin: 0,
    });

    const opts = [
      { name: "Opt_A", y: 2.06, text: "A. 购物多拿两只袋" },
      { name: "Opt_B", y: 3.62, text: "B. 常备可折帆布袋" },
      { name: "Opt_C", y: 5.18, text: "C. 用完随手扔草丛" },
    ];
    opts.forEach((o) => {
      s.addText(o.text, {
        shape: pres.ShapeType.roundRect,
        objectName: o.name,
        x: 0.72,
        y: o.y,
        w: 6.35,
        h: 1.24,
        rectRadius: 0.08,
        fill: { color: C.CARD_WHITE },
        line: { color: C.PINE_GREEN, width: 1.8 },
        fontFace: FONT.HEAD,
        fontSize: 26,
        bold: true,
        color: C.INK_DARK,
        align: "left",
        valign: "middle",
        margin: [30, 18, 6, 6],
      });
    });

    // Right Zone: Empty outline frame before reveal + Pledge_Card (zoom_in on Opt_B)
    s.addShape(pres.ShapeType.roundRect, {
      x: 7.45,
      y: 2.06,
      w: 5.20,
      h: 4.36,
      rectRadius: 0.08,
      fill: { color: "EFECE3" },
      line: { color: C.CARD_BORDER, width: 1.5, dashType: "dash" },
    });

    s.addImage({
      path: notoSeedling,
      x: 9.52,
      y: 3.68,
      w: 1.06,
      h: 1.06,
    });

    s.addText([
      { text: "★ 减塑微光勋章\n", options: { fontSize: 30, bold: true, color: C.GOLD_LIGHT } },
      { text: "少用一袋！", options: { fontSize: 36, bold: true, color: C.WARM_CREAM } },
    ], {
      shape: pres.ShapeType.roundRect,
      objectName: "Pledge_Card",
      x: 7.45,
      y: 2.06,
      w: 5.20,
      h: 4.36,
      rectRadius: 0.09,
      fill: { color: C.PINE_GREEN },
      line: { color: C.GOLD_LIGHT, width: 2.6 },
      fontFace: FONT.HEAD,
      align: "center",
      valign: "middle",
      lineSpacingMultiple: 1.45,
      margin: 0,
    });

    s.addNotes(
      "【微光契约 · 班级行动闯关】\n1. 三枚选项大卡片均已绑定课堂原生正误双反馈（quiz），并开启防误翻页锁。\n2. 邀请学生上台做出行动抉择：\n   - 若点选 A 或 C，卡片原地温柔左右摇晃提示再思考；\n   - 若点选 B（常备可折帆布袋），按钮脉冲放大并同步弹出右侧“减塑微光勋章：少用一袋！”班级契约卡。\n3. 课后延展活动：发起一周“家庭减塑打卡”，记录每天少用了几只塑料袋，下周班会评选班级减塑微光使者。"
    );
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("PPTX_BUILT_OK -> " + OUT_PPTX);

  const motionKit = path.join(LAB_ROOT, "02_engine_and_tools", "ppt_motion_kit.py");
  const motionSpec = path.join(OUT_DIR, "motion_moral.json");
  if (fs.existsSync(motionKit) && fs.existsSync(motionSpec)) {
    execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", motionSpec], { stdio: "inherit" });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
