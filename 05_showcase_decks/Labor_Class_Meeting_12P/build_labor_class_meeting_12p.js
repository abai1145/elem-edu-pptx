/**
 * 《双手种出的光》—— 小学四年级「劳动」主题班会 12 页全栈新锐标杆课件 (v2 毒舌挑刺精修零瑕疵版)
 * 核心特性：
 *   1. 正宗 Android 12+ Material You ("Monet") 动态主题取色 (`extractAndroidMonetPalette`)：
 *      从金秋麦穗衍生 5 轨感知均匀同源色阶（暖麦 surface、杏粉 primaryContainer、新芽清绿 tertiaryContainer、深沃土 inverseSurface）。
 *   2. 特殊亮点位置高颜值字体 (`renderArtDisplayType`)：
 *      封面采用马善政毛笔书法单字高低错落咬合 + 朱砂印章；章节与金句灵活搭配站酷小薇体（有粗有细撞色）、霞鹜文楷、龙藏手写行书、站酷快乐体 + 华文楷体 & Georgia 大数字。
 *   3. 零 AI 八股造词、零角落猎奇小字、零老套圆角框拼盘、一页一景（8 幅完全不同高清实景/名画 + 纯字负空间呼吸页 + 瑞士细丝十字坐标网 + 真 5 片独立百叶跨页 Morph 合拢 + 笔画嵌景 + 撕纸高对比刮刮卡）。
 */
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const PptxGenJS = require("pptxgenjs");
const sharp = require("sharp");

const LAB_ROOT = path.resolve(__dirname, "../..");
const vh = require(path.join(LAB_ROOT, "skills/elem-edu-pptx/scripts/vault_helper.js"));

const DECK_DIR = __dirname;
const ASSETS_DIR = path.join(DECK_DIR, "assets");
const GEN_DIR = path.join(DECK_DIR, "svg_assets");
const OUT_PPTX = path.join(DECK_DIR, "Labor_Class_Meeting_12P.pptx");

fs.mkdirSync(ASSETS_DIR, { recursive: true });
fs.mkdirSync(GEN_DIR, { recursive: true });

function placeArtType(slide, art, { x, y, h, maxW = 11.5, objectName = undefined }) {
  let finalH = h;
  let finalW = +(finalH * art.aspect).toFixed(3);
  if (finalW > maxW) {
    finalW = maxW;
    finalH = +(finalW / art.aspect).toFixed(3);
  }
  const opts = { path: art.path, x, y, w: finalW, h: finalH };
  if (objectName) opts.objectName = objectName;
  slide.addImage(opts);
  return { w: finalW, h: finalH };
}

async function ensurePhoto(filename, queries, minW = 800) {
  const dst = path.join(ASSETS_DIR, filename);
  if (fs.existsSync(dst)) {
    const m = await sharp(dst).metadata();
    if ((m.width || 0) >= minW) return dst;
    fs.unlinkSync(dst);
  }
  for (const q of queries) {
    try {
      await vh.fetchWikimediaImage(q, dst, 1500);
      const m = await sharp(dst).metadata();
      if ((m.width || 0) >= minW) return dst;
      fs.unlinkSync(dst);
    } catch (_) {}
  }
  throw new Error(`Could not fetch photo for ${filename}`);
}

async function cropToAspect(srcPath, outPath, targetW, targetH, focus = "attention") {
  const wPx = Math.round(targetW * 170);
  const hPx = Math.round(targetH * 170);
  await sharp(srcPath)
    .resize(wPx, hPx, { fit: "cover", position: focus })
    .jpeg({ quality: 90 })
    .toFile(outPath);
  return outPath;
}

// Slice one artwork into N crisp vertical panels so S04 (staggered) -> S05 (seamless merged) Morphs authentically!
async function buildRealMorphSlices(srcPath, count = 5, totalWpx = 1050, totalHpx = 1050) {
  const baseBuf = await sharp(srcPath).resize(totalWpx, totalHpx, { fit: "cover", position: "center" }).png().toBuffer();
  const sliceW = Math.floor(totalWpx / count);
  const paths = [];
  for (let i = 0; i < count; i++) {
    const left = i * sliceW;
    const w = i === count - 1 ? totalWpx - left : sliceW;
    const out = path.join(GEN_DIR, `millet_strip_${i}.jpg`);
    await sharp(baseBuf).extract({ left, top: 0, width: w, height: totalHpx }).jpeg({ quality: 91 }).toFile(out);
    paths.push(out);
  }
  return paths;
}

// High-contrast classroom scratch-off card coating (crisp dark text on soft Monet pastel plaque, readable from 10m!)
async function buildCrispScratchPlaque(labelText, outPngPath, {
  wPx = 600, hPx = 760, bgHex = "#FAD7BD", borderHex = "#8A4900", textHex = "#2B1400",
} = {}) {
  const [line1, line2] = labelText.includes("·") ? labelText.split("·").map((s) => s.trim()) : [labelText, ""];
  const { fontPath, family } = await vh.ensureDisplayFont("kuaile");
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${wPx}" height="${hPx}" viewBox="0 0 ${wPx} ${hPx}">
    <rect x="6" y="6" width="${wPx - 12}" height="${hPx - 12}" rx="20" fill="${bgHex}" stroke="${borderHex}" stroke-width="4" stroke-dasharray="14 9"/>
    <rect x="36" y="36" width="${wPx - 72}" height="${hPx - 72}" rx="12" fill="#FFFFFF" fill-opacity="0.34"/>
    <circle cx="${wPx / 2}" cy="215" r="56" fill="${borderHex}" fill-opacity="0.14"/>
    <text x="${wPx / 2}" y="235" text-anchor="middle" font-family="Georgia, Arial" font-weight="700" font-size="68" fill="${borderHex}">?</text>
    <text x="${wPx / 2}" y="420" text-anchor="middle" font-family="${family}" font-size="64" fill="${textHex}">${line1}</text>
    ${line2 ? `<text x="${wPx / 2}" y="515" text-anchor="middle" font-family="${family}" font-size="56" fill="${borderHex}">${line2}</text>` : ""}
  </svg>`;
  const { Resvg } = require("@resvg/resvg-js");
  const png = new Resvg(svg, {
    fitTo: { mode: "width", value: wPx },
    font: fontPath ? { fontFiles: [fontPath], loadSystemFonts: false, defaultFontFamily: family } : { loadSystemFonts: true },
  }).render().asPng();
  fs.writeFileSync(outPngPath, png);
  return outPngPath;
}

async function build() {
  console.log("=== [1/4] Preparing 8 distinct scene photos & Android Monet Dynamic Theme Palette ===");
  const wheatSrc = await ensurePhoto("golden_wheat.jpg", ["Barley field", "Wheat field harvest", "Golden wheat ears"], 900);
  const milletSrc = path.join(ASSETS_DIR, "millet_gleaners.jpg");
  const riceSrc = path.join(ASSETS_DIR, "rice_planting.jpg");
  const woodSrc = path.join(ASSETS_DIR, "woodcraft_hands.jpg");
  const cookSrc = path.join(ASSETS_DIR, "cooking_steam.jpg");
  const gardenSrc = path.join(ASSETS_DIR, "garden_hands.jpg");
  const sproutSrc = path.join(ASSETS_DIR, "spring_sprout.jpg");
  const sweepSrc = await ensurePhoto("sweeping_broom.jpg", ["Street sweeper broom", "Sweeping fallen leaves broom", "Straw broom sweeping"], 700);

  // Authentic Android 12+ Material You ("Monet") dynamic tonal extraction
  const M = await vh.extractAndroidMonetPalette("#C27632", { tertiaryShiftDeg: 68 });

  console.log("=== [2/4] Rendering high-aesthetic display typography & refined visual components ===");
  // S01 Cover: push wheat slightly right with wider left cosine feather so red seal rests cleanly on warm cream!
  const wheatCrop = await cropToAspect(wheatSrc, path.join(GEN_DIR, "s1_wheat_crop.jpg"), 7.2, 7.5);
  const s1HeroImg = await vh.meltImageEdges(wheatCrop, path.join(GEN_DIR, "s1_wheat_melt.png"), {
    wPx: 1320, left: 0.56, bottom: 0.14, top: 0.06, right: 0.0,
  });
  const tCover = await vh.renderArtDisplayType("双手种出的光", path.join(GEN_DIR, "t_cover.png"), {
    preset: "shufa", mode: "staggered", fontSizePx: 172, colorHex: M.onSurface, sealText: "耕耘", sealBgHex: "#B83B28",
  });

  // S02 Bleed '晨' in subtle warm surfaceContainerHigh so it never clashes with timestamps
  const tBleedChen = await vh.renderArtDisplayType("晨", path.join(GEN_DIR, "t_bleed_chen.png"), {
    preset: "shufa", mode: "clean", fontSizePx: 380, colorHex: M.surfaceContainerHigh,
  });
  const tS2Title = await vh.renderArtDisplayType("七点半进校门前|谁替我们忙了两小时？", path.join(GEN_DIR, "t_s2_title.png"), {
    preset: "xiaowei", mode: "contrast", fontSizePx: 126, colorHex: M.onSurface, accentHex: M.primary,
  });

  // S03 Chapter 01 brightened texture-in-stroke '01' with warm rim highlight
  const s3Num01 = await vh.buildTextTextureFill(riceSrc, path.join(GEN_DIR, "s3_num01.png"), {
    text: "01", wPx: 920, hPx: 680, fontSizePx: 500, fontFamily: "Georgia", shadowHex: "#120B06",
  });
  const tS3L1 = await vh.renderArtDisplayType("一碗白米饭背后", path.join(GEN_DIR, "t_s3_l1.png"), {
    preset: "wenkai", mode: "clean", fontSizePx: 132, colorHex: M.inverseOnSurface,
  });
  const tS3L2 = await vh.renderArtDisplayType("藏着多少双沾泥的手", path.join(GEN_DIR, "t_s3_l2.png"), {
    preset: "wenkai", mode: "clean", fontSizePx: 138, colorHex: M.inversePrimary,
  });

  // S04 -> S05 Real 5-strip Morph slices + larger S04 2-line display title for strong scale hierarchy!
  const milletStrips = await buildRealMorphSlices(milletSrc, 5, 1080, 1020);
  const tS4L1 = await vh.renderArtDisplayType("弯下腰去", path.join(GEN_DIR, "t_s4_l1.png"), {
    preset: "xiaowei", mode: "clean", fontSizePx: 140, colorHex: M.primary,
  });
  const tS4L2 = await vh.renderArtDisplayType("泥土才肯长出粮食", path.join(GEN_DIR, "t_s4_l2.png"), {
    preset: "xiaowei", mode: "clean", fontSizePx: 132, colorHex: M.onSurface,
  });

  // S06 Swiss Crosshair Grid & 3 real campus worker photos (100% consistent photography style!)
  const s6Grid = vh.buildSwissCrosshairGrid(path.join(GEN_DIR, "s6_swiss_grid.png"), {
    xSplitsPct: [50], ySplitsPct: [50], marginPx: 102,
    lineHex: "#" + M.outlineVariant, crossHex: "#" + M.primary,
  });
  const tS6Title = await vh.renderArtDisplayType("校园里不穿披风的人", path.join(GEN_DIR, "t_s6_title.png"), {
    preset: "wenkai", mode: "clean", fontSizePx: 124, colorHex: M.onSurface,
  });
  const s6CookImg = await cropToAspect(cookSrc, path.join(GEN_DIR, "s6_cook.jpg"), 2.05, 1.82);
  const s6GardenImg = await cropToAspect(gardenSrc, path.join(GEN_DIR, "s6_garden.jpg"), 2.05, 1.82);
  const s6SweepImg = await cropToAspect(sweepSrc, path.join(GEN_DIR, "s6_sweep.jpg"), 2.05, 1.82);

  // S07 Chapter 02 Planetary Wheel
  const wheelSvg = `<svg xmlns="http://www.w3.org/2000/svg" width="800" height="800" viewBox="0 0 800 800">
    <circle cx="400" cy="400" r="360" fill="none" stroke="#${M.primary}" stroke-width="3" stroke-opacity="0.28" stroke-dasharray="14 10"/>
    <circle cx="400" cy="400" r="275" fill="none" stroke="#${M.primary}" stroke-width="2.5" stroke-opacity="0.45"/>
    <circle cx="400" cy="400" r="190" fill="#${M.surface}" fill-opacity="0.82"/>
    <circle cx="675" cy="400" r="14" fill="#${M.primary}"/>
    <circle cx="580" cy="189" r="9" fill="#${M.tertiary}"/>
    <circle cx="580" cy="611" r="9" fill="#${M.secondary}"/>
  </svg>`;
  const s7Wheel = vh.renderSvgToPng(wheelSvg, path.join(GEN_DIR, "s7_wheel.png"), 800);
  const tS7L1 = await vh.renderArtDisplayType("劳动不是吃苦受累", path.join(GEN_DIR, "t_s7_l1.png"), {
    preset: "xiaowei", mode: "clean", fontSizePx: 124, colorHex: M.onPrimaryContainer,
  });
  const tS7L2 = await vh.renderArtDisplayType("是把日子 | 过出热乎气的本事", path.join(GEN_DIR, "t_s7_l2.png"), {
    preset: "xiaowei", mode: "contrast", fontSizePx: 138, colorHex: M.onPrimaryContainer, accentHex: M.primary,
  });

  // S08 Duotone Halftone woodcraft hands
  const woodCrop = await cropToAspect(woodSrc, path.join(GEN_DIR, "s8_wood_crop.jpg"), 5.05, 5.8);
  const s8Duotone = await vh.buildDuotoneHalftone(woodCrop, path.join(GEN_DIR, "s8_wood_duotone.png"), {
    wPx: 1050, darkHex: "#" + M.onPrimaryContainer, lightHex: "#" + M.surfaceContainerLow,
  });
  const tS8Title = await vh.renderArtDisplayType("机器越来越聪明，还要亲手干活吗？", path.join(GEN_DIR, "t_s8_title.png"), {
    preset: "xiaowei", mode: "clean", fontSizePx: 112, colorHex: M.onSurface,
  });

  // S09 High-contrast Torn-Paper Scratch Cards
  const tS9Title = await vh.renderArtDisplayType("听声猜物：谁手里的老伙计？", path.join(GEN_DIR, "t_s9_title.png"), {
    preset: "kuaile", mode: "clean", fontSizePx: 124, colorHex: M.onSurface,
  });
  const s9Torn1 = vh.buildTornPaperCard(path.join(GEN_DIR, "s9_torn1.png"), { wPx: 680, hPx: 880, fillHex: "#FFFDF9", borderHex: "#" + M.outlineVariant, seed: 11 });
  const s9Torn2 = vh.buildTornPaperCard(path.join(GEN_DIR, "s9_torn2.png"), { wPx: 680, hPx: 880, fillHex: "#FFFDF9", borderHex: "#" + M.outlineVariant, seed: 23 });
  const s9Torn3 = vh.buildTornPaperCard(path.join(GEN_DIR, "s9_torn3.png"), { wPx: 680, hPx: 880, fillHex: "#FFFDF9", borderHex: "#" + M.outlineVariant, seed: 37 });
  const icoBroom = vh.renderNoto("broom", 320, path.join(GEN_DIR, "ico_broom.png"));
  const icoPan = vh.renderNoto("cooking", 320, path.join(GEN_DIR, "ico_pan.png"));
  const icoPlant = vh.renderNoto("potted-plant", 320, path.join(GEN_DIR, "ico_plant.png"));
  const coat1 = await buildCrispScratchPlaque("沙沙响 · 清晨校门", path.join(GEN_DIR, "s9_coat1.png"), {
    bgHex: "#" + M.primaryContainer, borderHex: "#" + M.primary, textHex: "#" + M.onPrimaryContainer,
  });
  const coat2 = await buildCrispScratchPlaque("铛铛响 · 正午热气", path.join(GEN_DIR, "s9_coat2.png"), {
    bgHex: "#" + M.tertiaryContainer, borderHex: "#" + M.tertiary, textHex: "#" + M.onTertiaryContainer,
  });
  const coat3 = await buildCrispScratchPlaque("咔嚓响 · 春日花坛", path.join(GEN_DIR, "s9_coat3.png"), {
    bgHex: "#" + M.secondaryContainer, borderHex: "#" + M.secondary, textHex: "#" + M.onSecondaryContainer,
  });

  // S10 Waffle Grid Data Story
  const tS10Title = await vh.renderArtDisplayType("先管好一张书桌，再照顾更大的世界", path.join(GEN_DIR, "t_s10_title.png"), {
    preset: "wenkai", mode: "clean", fontSizePx: 116, colorHex: M.onSurface,
  });
  const s10Waffle = vh.buildWaffleGrid(path.join(GEN_DIR, "s10_waffle.png"), {
    cols: 10, rows: 10, activeCount: 76, highlightCount: 0, activeHex: "#" + M.primary, inactiveHex: "#" + M.surfaceContainerHigh, cellPx: 38, gapPx: 10,
  });

  // S11 Handwritten Action Board (Long Cang calligraphy)
  const tS11Title = await vh.renderArtDisplayType("本周我的“一平米”小岗位", path.join(GEN_DIR, "t_s11_title.png"), {
    preset: "hand", mode: "clean", fontSizePx: 148, colorHex: M.onSurface,
  });

  // S12 Finale Sprout pushed right with wide left feather so WenKai seal sits 100% on clean cream background!
  const sproutCrop = await cropToAspect(sproutSrc, path.join(GEN_DIR, "s12_sprout_crop.jpg"), 6.45, 7.5);
  const s12SproutMelt = await vh.meltImageEdges(sproutCrop, path.join(GEN_DIR, "s12_sprout_melt.png"), {
    wPx: 1260, left: 0.60, top: 0.14, bottom: 0.12, right: 0.0,
  });
  const tS12L1 = await vh.renderArtDisplayType("愿你有一双会写字的手", path.join(GEN_DIR, "t_s12_l1.png"), {
    preset: "wenkai", mode: "clean", fontSizePx: 122, colorHex: M.onSurface,
  });
  const tS12L2 = await vh.renderArtDisplayType("也有一双把日子收拾亮堂的手", path.join(GEN_DIR, "t_s12_l2.png"), {
    preset: "wenkai", mode: "staggered", fontSizePx: 112, colorHex: M.primary, sealText: "成长", sealBgHex: "#4F691F",
  });

  console.log("=== [3/4] Composing refined 12-slide PptxGenJS deck ===");
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "elem-edu-pptx v6.1";
  pres.title = "双手种出的光 —— 四年级劳动主题班会";

  const F_BODY = "Microsoft YaHei";
  const F_KAI = "STKaiti";
  const F_SERIF = "STZhongsong";
  const F_NUM = "Georgia";

  // -------------------------------------------------------------------------
  // SLIDE 1: Cover (Melted Harvest Field + Staggered Calligraphy + Seal)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surface };
    s.addImage({ path: s1HeroImg, x: 6.133, y: 0, w: 7.2, h: 7.5 });
    placeArtType(s, tCover, { x: 0.85, y: 2.1, h: 1.28, maxW: 5.75 });
    s.addText("四年级主题班会 · 看见每一份出汗的认真", {
      x: 0.9, y: 3.78, w: 6.5, h: 0.55, fontFace: F_KAI, fontSize: 22, color: M.onSurfaceVariant, margin: 0,
    });
    s.addText("四（2）中队 · 春日劳动周", {
      x: 0.9, y: 6.38, w: 4.5, h: 0.45, fontFace: F_BODY, fontSize: 20, color: M.outline, margin: 0,
    });
    s.addNotes("同学们好！今天我们的班会不背口号，先一起看看那些让我们的早晨变得热腾腾、亮堂堂的双手。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 2: Zero-Image Negative Space Breathing Question (Clean Separation!)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surface };
    // Push '晨' cleanly to far-left margin so right-side timestamps sit on 100% pure surface!
    placeArtType(s, tBleedChen, { x: -0.62, y: 2.05, h: 3.9, maxW: 3.6 });
    placeArtType(s, tS2Title, { x: 1.35, y: 1.08, h: 0.88, maxW: 11.1 });

    const rows = [
      { t: "05:30", desc: "街角早餐铺掀开第一笼热气", name: "S2_Row1" },
      { t: "06:15", desc: "大竹帚扫净校门口一地落叶", name: "S2_Row2" },
      { t: "07:00", desc: "值日生擦亮黑板、摆齐粉笔", name: "S2_Row3" },
    ];
    rows.forEach((r, idx) => {
      const yy = 2.82 + idx * 1.25;
      s.addText([
        { text: r.t + "    ", options: { fontFace: F_NUM, fontSize: 30, bold: true, color: M.primary } },
        { text: r.desc, options: { fontFace: F_BODY, fontSize: 24, color: M.onSurface } },
      ], {
        x: 3.45, y: yy, w: 8.6, h: 0.72, valign: "middle", margin: 0, objectName: r.name,
      });
      s.addShape(pres.ShapeType.line, {
        x: 3.45, y: yy + 0.82, w: 7.6, h: 0, line: { color: M.outlineVariant, width: 0.75 },
      });
    });
    s.addNotes("先问大家一个小问题：早上七点半你踏进校门前，有哪些人已经替我们忙活了整整两个小时？请三位同学说说你上学路上看见的画面。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 3: Chapter 01 Strong Contrast (`inverseSurface` + Brightened '01')
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.inverseSurface };
    s.addImage({ path: s3Num01, x: 0.75, y: 1.45, w: 5.0, h: 3.7 });
    s.addShape(pres.ShapeType.rect, {
      x: 6.15, y: 2.45, w: 0.85, h: 0.06, fill: { color: M.inversePrimary }, line: { color: M.inversePrimary, transparency: 100 },
    });
    placeArtType(s, tS3L1, { x: 6.1, y: 2.78, h: 0.78, maxW: 6.4 });
    placeArtType(s, tS3L2, { x: 6.1, y: 3.72, h: 0.82, maxW: 6.6 });
    s.addNotes("第一幕，我们先从每天中午餐盘里的那碗白米饭说起。放大看左边这两个数字里的水田——每一株秧苗都是人弯着腰插进泥里的。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 4: Real 5-Strip Staggered Louver Artwork -> Morphs to S05!
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surface };
    const staggerY = [0.0, 0.34, -0.22, 0.28, -0.16];
    const stripW = 1.06;
    const gap = 0.14;
    milletStrips.forEach((sp, i) => {
      s.addImage({
        path: sp,
        x: +(0.78 + i * (stripW + gap)).toFixed(3),
        y: +(1.05 + staggerY[i]).toFixed(3),
        w: stripW,
        h: 5.25,
        shadow: { type: "outer", color: M.secondary, blur: 10, offset: 4, angle: 45, opacity: 0.18 },
        objectName: `!!MilletStrip_${i}`,
      });
    });

    placeArtType(s, tS4L1, { x: 7.25, y: 1.45, h: 0.74, maxW: 4.5 });
    placeArtType(s, tS4L2, { x: 7.25, y: 2.28, h: 0.72, maxW: 5.3 });
    s.addShape(pres.ShapeType.rect, {
      x: 7.3, y: 3.25, w: 0.9, h: 0.05, fill: { color: M.tertiary }, line: { color: M.tertiary, transparency: 100 },
    });
    s.addText("看画里三位农妇深深弯下的脊背：\n收割后的麦田里，散落的零星麦穗，\n都要靠手指一根根拾进围裙。", {
      x: 7.3, y: 3.58, w: 5.3, h: 2.3, fontFace: F_KAI, fontSize: 22, color: M.onSurfaceVariant,
      valign: "top", margin: 0, lineSpacingMultiple: 1.4, objectName: "S4_Copy",
    });
    s.addNotes("这是画家米勒画下的《拾穗者》。不用讲大道理，大家盯着她们的腰和手看三秒钟——想象一下这样弯腰一整个下午是什么感觉。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 5: Seamless 5-Strip Morph Re-Assembly + Baseline-Aligned Giant Numbers
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surfaceContainerLow };
    const mergedStripW = 1.10;
    milletStrips.forEach((sp, i) => {
      s.addImage({
        path: sp,
        x: +(0.75 + i * mergedStripW).toFixed(3),
        y: 0.88,
        w: mergedStripW,
        h: 5.74,
        objectName: `!!MilletStrip_${i}`,
      });
    });

    // Top metric (separate bottom-aligned boxes for razor-sharp baseline alignment!)
    s.addText("130", {
      x: 6.85, y: 1.30, w: 2.25, h: 1.15, fontFace: F_NUM, fontSize: 66, bold: true, color: M.primary,
      valign: "bottom", margin: 0,
    });
    s.addText("天", {
      x: 9.05, y: 1.52, w: 1.0, h: 0.85, fontFace: F_SERIF, fontSize: 26, bold: true, color: M.onSurface,
      valign: "bottom", margin: 0,
    });
    s.addText("从春泥插秧到秋日晒干归仓", {
      x: 6.88, y: 2.58, w: 5.4, h: 0.55, fontFace: F_BODY, fontSize: 22, color: M.onSurfaceVariant, margin: 0,
    });

    s.addShape(pres.ShapeType.line, {
      x: 6.88, y: 3.68, w: 5.3, h: 0, line: { color: M.outlineVariant, width: 1.0 },
    });

    // Bottom metric
    s.addText("3600", {
      x: 6.85, y: 4.05, w: 2.95, h: 1.15, fontFace: F_NUM, fontSize: 66, bold: true, color: M.tertiary,
      valign: "bottom", margin: 0,
    });
    s.addText("次", {
      x: 9.78, y: 4.27, w: 1.0, h: 0.85, fontFace: F_SERIF, fontSize: 26, bold: true, color: M.onSurface,
      valign: "bottom", margin: 0,
    });
    s.addText("农人弯腰挥镰才能收满一亩稻谷", {
      x: 6.88, y: 5.33, w: 5.4, h: 0.55, fontFace: F_BODY, fontSize: 22, color: M.onSurfaceVariant, margin: 0,
    });
    s.addNotes("5 道百叶画幅在翻页时自动滑行合拢成完整油画：一粒米走到我们碗里要熬过 130 天日晒雨淋；收一亩稻子要弯腰三千六百多次。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 6: Swiss Crosshair 4-Quadrant Tribute (100% Real Photos + <=52 Chars!)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surface };
    s.addImage({ path: s6Grid, x: 0, y: 0, w: 13.333, h: 7.5 });

    // Q1 Top-Left
    placeArtType(s, tS6Title, { x: 1.0, y: 1.25, h: 0.74, maxW: 5.1 });
    s.addText("接住我们的三餐与四季", {
      x: 1.05, y: 2.22, w: 4.8, h: 0.55, fontFace: F_KAI, fontSize: 24, color: M.onSurfaceVariant, margin: 0,
    });

    // Q2 Top-Right (Canteen)
    s.addImage({ path: s6CookImg, x: 7.1, y: 1.08, w: 2.05, h: 1.82, objectName: "S6_Q2_Img" });
    s.addText([
      { text: "食堂阿姨\n", options: { fontFace: F_SERIF, fontSize: 23, bold: true, color: M.primary } },
      { text: "三百碗热面\n勺柄磨得发亮", options: { fontFace: F_BODY, fontSize: 20, color: M.onSurface } },
    ], { x: 9.38, y: 1.1, w: 3.1, h: 1.8, valign: "middle", margin: 0, lineSpacingMultiple: 1.22, objectName: "S6_Q2_Txt" });

    // Q3 Bottom-Left (Gardener)
    s.addImage({ path: s6GardenImg, x: 1.02, y: 4.35, w: 2.05, h: 1.82, objectName: "S6_Q3_Img" });
    s.addText([
      { text: "绿植师傅\n", options: { fontFace: F_SERIF, fontSize: 23, bold: true, color: M.tertiary } },
      { text: "修齐整排冬青\n指缝常沾青泥", options: { fontFace: F_BODY, fontSize: 20, color: M.onSurface } },
    ], { x: 3.3, y: 4.37, w: 3.0, h: 1.8, valign: "middle", margin: 0, lineSpacingMultiple: 1.22, objectName: "S6_Q3_Txt" });

    // Q4 Bottom-Right (Custodian — Real Sweeping Photo!)
    s.addImage({ path: s6SweepImg, x: 7.1, y: 4.35, w: 2.05, h: 1.82, objectName: "S6_Q4_Img" });
    s.addText([
      { text: "保洁大叔\n", options: { fontFace: F_SERIF, fontSize: 23, bold: true, color: M.secondary } },
      { text: "铃前扫净走廊\n鞋边总沾晨露", options: { fontFace: F_BODY, fontSize: 20, color: M.onSurface } },
    ], { x: 9.38, y: 4.37, w: 3.1, h: 1.8, valign: "middle", margin: 0, lineSpacingMultiple: 1.22, objectName: "S6_Q4_Txt" });

    s.addNotes("走出农田回到学校，超人就在走廊和食堂里。下次打饭或者路过花坛时，别忘了看着他们的眼睛道一声谢。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 7: Chapter 02 Planetary Wheel (Centered '02' inside White Core!)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.primaryContainer };
    // Wheel center at x = -1.35 + 2.6 = 1.25, y = 1.15 + 2.6 = 3.75
    s.addImage({ path: s7Wheel, x: -1.35, y: 1.15, w: 5.2, h: 5.2 });
    s.addText("02", {
      x: 0.45, y: 3.15, w: 1.6, h: 1.2, fontFace: F_NUM, fontSize: 58, bold: true, color: M.primary,
      align: "center", valign: "middle", margin: 0,
    });
    placeArtType(s, tS7L1, { x: 4.15, y: 2.45, h: 0.78, maxW: 8.3 });
    placeArtType(s, tS7L2, { x: 4.15, y: 3.55, h: 0.9, maxW: 8.6 });
    s.addNotes("第二幕，我们来聊一个很多同学心里犯嘀咕的问题：劳动是不是就是吃苦受累？不，它是把平淡日子过出热乎气的真本事。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 8: Duotone Zine Editorial Reflection (Generous Inner Padding)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surface };
    s.addImage({ path: s8Duotone, x: 0.72, y: 0.85, w: 5.05, h: 5.8 });
    placeArtType(s, tS8Title, { x: 6.25, y: 1.15, h: 0.68, maxW: 6.5 });

    s.addShape(pres.ShapeType.rect, {
      x: 6.3, y: 2.45, w: 0.08, h: 1.05, fill: { color: M.outline }, line: { color: M.outline, transparency: 100 },
    });
    s.addText("扫地机器人能替你吸走地板上的灰尘", {
      x: 6.72, y: 2.45, w: 5.75, h: 1.05, fontFace: F_BODY, fontSize: 22, color: M.onSurfaceVariant,
      valign: "middle", margin: 0, objectName: "S8_Machine",
    });

    s.addShape(pres.ShapeType.rect, {
      x: 6.3, y: 3.98, w: 6.25, h: 2.05, fill: { color: M.tertiaryContainer }, line: { color: M.tertiaryContainer, transparency: 100 },
      objectName: "S8_HumanBg",
    });
    s.addShape(pres.ShapeType.rect, {
      x: 6.3, y: 3.98, w: 0.1, h: 2.05, fill: { color: M.tertiary }, line: { color: M.tertiary, transparency: 100 },
    });
    s.addText("却替不了你亲手种活一盆绿萝、\n端出第一盘西红柿炒蛋时的骄傲。", {
      x: 6.78, y: 4.08, w: 5.5, h: 1.85, fontFace: F_KAI, fontSize: 24, bold: true, color: M.onTertiaryContainer,
      valign: "middle", margin: 0, lineSpacingMultiple: 1.32, objectName: "S8_HumanTxt",
    });
    s.addNotes("现在家里有扫地机、洗碗机，为什么我们还要学做家务、做手工？因为机器只能给你结果，只有亲手做，才能给你‘我能搞定生活’的底气和快乐。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 9: High-Contrast Torn-Paper Scratch Cards (`push_left` zero ghosting!)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surfaceContainerLow };
    placeArtType(s, tS9Title, { x: 0.85, y: 0.65, h: 0.78, maxW: 9.5 });

    const cards = [
      { torn: s9Torn1, ico: icoBroom, ans: "校门大竹帚", coat: coat1, id: "Scratch_1" },
      { torn: s9Torn2, ico: icoPan,   ans: "食堂大铁锅", coat: coat2, id: "Scratch_2" },
      { torn: s9Torn3, ico: icoPlant, ans: "花坛绿植盆", coat: coat3, id: "Scratch_3" },
    ];
    cards.forEach((c, i) => {
      const cx = 0.95 + i * 3.95;
      const cy = 1.75;
      s.addImage({ path: c.torn, x: cx, y: cy, w: 3.5, h: 5.0 });
      s.addImage({ path: c.ico, x: cx + 0.95, y: cy + 0.95, w: 1.6, h: 1.6 });
      s.addText(c.ans, {
        x: cx + 0.35, y: cy + 3.05, w: 2.8, h: 0.8, fontFace: F_SERIF, fontSize: 25, bold: true,
        color: M.onSurface, align: "center", valign: "middle", margin: 0,
      });
      s.addImage({ path: c.coat, x: cx + 0.16, y: cy + 0.22, w: 3.18, h: 4.52, objectName: c.id });
    });
    s.addNotes("互动环节（已开启防误翻锁）：请三位同学上台，听声音线索选一张手账卡点按揭开，并说说你在学校哪里见过它！");
  }

  // -------------------------------------------------------------------------
  // SLIDE 10: Waffle Grid + Equal-Width Monet Tonal Action Cards (No false bar-chart!)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surface };
    placeArtType(s, tS10Title, { x: 0.85, y: 0.72, h: 0.74, maxW: 11.2 });

    s.addImage({ path: s10Waffle, x: 0.95, y: 1.95, w: 3.55, h: 3.55 });
    s.addText([
      { text: "76%", options: { fontFace: F_NUM, fontSize: 44, bold: true, color: M.primary } },
      { text: "  同学已独立整理书包", options: { fontFace: F_BODY, fontSize: 21, color: M.onSurface } },
    ], { x: 0.95, y: 5.72, w: 5.0, h: 0.7, valign: "middle", margin: 0 });

    const steps = [
      { num: "01", title: "晨起叠被 · 收拾书桌", bg: M.surfaceContainerHigh, fg: M.onSurface, id: "S10_Bar1" },
      { num: "02", title: "周末下厨 · 学做一菜", bg: M.tertiaryContainer, fg: M.onTertiaryContainer, id: "S10_Bar2" },
      { num: "03", title: "班级值日 · 守好一角", bg: M.primaryContainer, fg: M.onPrimaryContainer, id: "S10_Bar3" },
    ];
    steps.forEach((st, i) => {
      const yy = 2.02 + i * 1.44;
      s.addText([
        { text: st.num + "    ", options: { fontFace: F_NUM, fontSize: 26, bold: true } },
        { text: st.title, options: { fontFace: F_BODY, fontSize: 23, bold: true } },
      ], {
        shape: pres.ShapeType.rect,
        x: 6.1, y: yy, w: 6.25, h: 1.06,
        fill: { color: st.bg }, line: { color: st.bg, transparency: 100 },
        color: st.fg, valign: "middle", margin: [26, 12, 0, 0],
        objectName: st.id,
      });
    });
    s.addNotes("劳动从来不用等长大：先把每天早上的被子和书包收拾利索，周末试着给家人做一道拿手小菜，在班里守好自己那一小块卫生角。");
  }

  // -------------------------------------------------------------------------
  // SLIDE 11: Handwritten Action Claim Board (48 Chars, Zero Orphan Wrapping!)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surfaceContainerLow };
    placeArtType(s, tS11Title, { x: 0.85, y: 0.72, h: 0.88, maxW: 9.8 });

    const notes = [
      { tag: "认领一餐饭", body: "周末替爸妈洗碗\n学炒一道家常菜", bg: M.primaryContainer, fg: M.onPrimaryContainer, tape: M.primary, dy: 0.0, id: "S11_N1" },
      { tag: "认领一扇窗", body: "把窗台与图书角\n擦得干干净净", bg: M.tertiaryContainer, fg: M.onTertiaryContainer, tape: M.tertiary, dy: 0.10, id: "S11_N2" },
      { tag: "认领一盆绿", body: "按时给绿植浇水\n陪它晒晒太阳", bg: M.secondaryContainer, fg: M.onSecondaryContainer, tape: M.secondary, dy: -0.04, id: "S11_N3" },
    ];
    notes.forEach((n, i) => {
      const nx = 0.92 + i * 3.98;
      const ny = 2.22 + n.dy;
      s.addShape(pres.ShapeType.rect, {
        x: nx, y: ny, w: 3.55, h: 4.1,
        fill: { color: n.bg }, line: { color: n.bg, transparency: 100 },
        shadow: { type: "outer", color: M.secondary, blur: 12, offset: 4, angle: 45, opacity: 0.14 },
        objectName: n.id,
      });
      s.addShape(pres.ShapeType.rect, {
        x: nx + 1.15, y: ny - 0.16, w: 1.25, h: 0.34,
        fill: { color: n.tape, transparency: 42 }, line: { color: n.tape, transparency: 100 },
      });
      s.addText(n.tag, {
        x: nx + 0.2, y: ny + 0.68, w: 3.15, h: 0.7, fontFace: F_SERIF, fontSize: 26, bold: true,
        color: n.fg, align: "center", margin: 0,
      });
      s.addText(n.body, {
        x: nx + 0.2, y: ny + 1.68, w: 3.15, h: 1.7, fontFace: F_KAI, fontSize: 23,
        color: n.fg, align: "center", valign: "top", lineSpacingMultiple: 1.4, margin: 0,
      });
    });
    s.addNotes("现在请大家在心里挑一张便签认领你这周的‘一平米小岗位’！想选第一张‘认领一餐饭’的同学请举手！");
  }

  // -------------------------------------------------------------------------
  // SLIDE 12: Finale Sprout & WenKai Warm Blessing (Clean Seal + Single-Line Subtitle!)
  // -------------------------------------------------------------------------
  {
    const s = pres.addSlide();
    s.background = { color: M.surface };
    s.addImage({ path: s12SproutMelt, x: 6.883, y: 0, w: 6.45, h: 7.5 });
    placeArtType(s, tS12L1, { x: 0.85, y: 2.25, h: 0.70, maxW: 5.8 });
    placeArtType(s, tS12L2, { x: 0.85, y: 3.22, h: 0.76, maxW: 6.05 });
    s.addText("这周末，带一张亲手干活的照片回班里碰面吧。", {
      x: 0.9, y: 4.68, w: 6.6, h: 0.55, fontFace: F_KAI, fontSize: 21, color: M.onSurfaceVariant, margin: 0,
    });
    s.addNotes("班会最后送大家一句话：愿你有一双会写字的手，也有一双把日子收拾亮堂的手。下周班会墙见！");
  }

  await pres.writeFile({ fileName: OUT_PPTX });
  console.log("Saved raw PPTX:", OUT_PPTX);

  console.log("=== [4/4] Injecting native OOXML transitions, authentic 5-strip Morph & interactive scratch triggers ===");
  const motionKit = path.join(LAB_ROOT, "skills/elem-edu-pptx/scripts/ppt_motion_kit.py");
  const motionSpec = {
    1: { transition: "fade" },
    2: {
      transition: "curtains",
      cascade: [{ shapes: ["S2_Row1", "S2_Row2", "S2_Row3"], preset: "float_up", stagger_ms: 140, dur: 500 }],
    },
    3: { transition: "push_left" },
    4: {
      transition: "fade",
      steps: [[{ shape: "S4_Copy", preset: "float_up", dur: 500, trigger: "click" }]],
    },
    5: {
      // Pure 5-strip Morph re-assembly with right-hand numbers immediately legible (no empty half-screen gap!)
      transition: "morph",
    },
    6: {
      transition: "blinds_vert",
      cascade: [{ shapes: ["S6_Q2_Img", "S6_Q2_Txt", "S6_Q3_Img", "S6_Q3_Txt", "S6_Q4_Img", "S6_Q4_Txt"], preset: "float_up", stagger_ms: 95, dur: 440 }],
    },
    7: { transition: "push_up" },
    8: {
      transition: "pull_left",
      steps: [
        [{ shape: "S8_Machine", preset: "float_up", dur: 450, trigger: "click" }],
        [
          { shape: "S8_HumanBg", preset: "wipe_ltr", dur: 480, trigger: "click" },
          { shape: "S8_HumanTxt", preset: "fade", dur: 400, trigger: "with", delay: 130 },
        ],
      ],
    },
    9: {
      // Crisp directional push prevents cross-dissolve ghosting over S08!
      transition: "push_left",
      lock_click: true,
      scratch_cards: ["Scratch_1", "Scratch_2", "Scratch_3"],
    },
    10: {
      transition: "fade",
      cascade: [{ shapes: ["S10_Bar1", "S10_Bar2", "S10_Bar3"], preset: "wipe_ltr", stagger_ms: 140, dur: 500 }],
    },
    11: {
      transition: "wipe_right",
      cascade: [{ shapes: ["S11_N1", "S11_N2", "S11_N3"], preset: "float_up", stagger_ms: 130, dur: 460 }],
    },
    12: { transition: "fade" },
  };
  const specFile = path.join(GEN_DIR, "motion_plan.json");
  fs.writeFileSync(specFile, JSON.stringify(motionSpec, null, 2));
  execFileSync("python", [motionKit, OUT_PPTX, "--spec-file", specFile, "--out", OUT_PPTX], { stdio: "inherit" });
  console.log("=== ALL DONE (v2 Refined): Labor_Class_Meeting_12P.pptx ===");
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
