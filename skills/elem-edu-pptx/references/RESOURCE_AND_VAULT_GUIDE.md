# 小教常驻资产金库与外部零白底素材生态手册 (`RESOURCE_AND_VAULT_GUIDE.md`)

> **告别单一“临场 AI 画图硬抠白底”**！本体系拥有**本地常驻 1080p 肌理、小教标准矢量与 5 款开源高颜值展示字体金库 (`03_asset_vault`)** + **离线 `15,486` 个矢量 4ms 染色引擎** + **云端 `20万+` 免 Key 彩绘、师生插画与 4 大世界博物馆/NASA 公版直拉管线** + **108 个本机实测零死链全品类外部资源大户**。
> 完整 **108 站全品类网址清单（成品 `.pptx` 库/背景/免抠实物/3D图标/教科书人物/标准中国地图/甲骨文字源/免费商用字体/传统色/Bento灵感/课堂音效）** 详见仓库总图谱：`03_asset_vault/RESOURCE_ATLAS.md`。

---

## 一、素材选型黄金决策树（什么东西用什么工具最快最好看？）

1. **页面背景肌理（宣纸/山水卷轴/水彩纸/护眼黑板/点阵手账/晨光弥散）**：
   - 首选直接调用常驻金库 `vault.texturePath("<name>")`（零耗时、1080p 零噪点脏斑），或用 `vault.renderSvgToPng()` 编写定制色调 `<feTurbulence>` / `<radialGradient>` 程序化生成（`~500ms`）。
   - 需要真实摄影风光/文物古画作封面或暗纹底图时，从 **故宫名画记 / 台北故宫 Open Data / Wikimedia Commons API / Unsplash (`材质词 + copy space`)** 拉取高清公版原图。
2. **小学学科专属格线与东方装饰（田字格/米字格/拼音格/英语四线格/印章/水墨笔触）**：
   - 100% 直接调用金库现成透明矢量 `vault.eduVectorPath("<name>")`，比例精准符合统编教材规范。
3. **课堂实物、动植物、水果、天气、文具、科学器材小插图**：
   - 首选 `vault.renderNoto("<name>", 512)`（本地离线 **3,819 个** Google Noto 全彩绘本级矢量，`4ms` 出零白底超清透明 PNG，画风高度温和统一）或在线 `await vault.fetchOnlineIconify("fluent-emoji-flat:<name>", 512)`（微软扁平彩绘库）。
4. **说课、教研汇报、高段课件的逻辑图标与人物教学场景**：
   - 图标首选 `vault.renderPhosphor("<name>", primaryHex, accentHex, 256)`（**主墨色线条 + 暖点缀色半透明衬底**的双色异色 `duotone` 教学图标）或 `vault.renderLucide("<name>", hex, 256)`。
   - 师生阅读/讨论/探究全身场景插画：一行调用 `await vault.fetchUndrawScene("reading", "#B85A3A", 900)`，免 Key 秒拉并自动将插画主色替换为当前 PPT 主题色！
5. **全幅特定课文剧情主视觉（如特定古诗意境大图、特殊绘本故事情境）**：
   - 仅当矢量库无法表达特定剧情时，才调用 `image-generator` 定制无文字、同底色低饱和插画，并用 `sharp` 做柔焦透明羽化融底。

---

## 二、`vault_helper.js` 即拷即用 API 速查

```javascript
const path = require("path");
const os = require("os");
const vault = require(path.join(os.homedir(), ".gemini/config/plugins/elem-edu-pptx/skills/elem-edu-pptx/scripts/vault_helper.js"));

// 1. 常驻 1080p 设计师级底材 (03_asset_vault/textures/)
// 可选: "xuan_warm_paper" | "shanshui_mist_scroll" | "watercolor_storybook"
//       "chalkboard_eye_care" | "dotgrid_notebook" | "editorial_sunlight_mesh"
slide.background = { path: vault.texturePath("xuan_warm_paper") };

// 2. 小学教育标准格线与印章组件 (03_asset_vault/edu_vectors/)
// 可选: "tianzige_red" | "tianzige_ink" | "mizige_red" | "pinyin_four_lines"
//       "english_four_lines" | "seal_stamp_red" | "ink_brush_pill"
slide.addImage({ path: vault.eduVectorPath("tianzige_red"), x: 1.2, y: 2.2, w: 1.8, h: 1.8 });

// 3. 本地离线 3,819 个全彩绘本矢量 (可先用 vault.searchNoto("leaf") 检索名称)
const frogPng = vault.renderNoto("frog", 512);

// 4. 本地离线双色异色精染 Phosphor Duotone 教学图标 (主色线条 + 点缀色 26% 柔光层)
const iconPng = vault.renderPhosphor("book-open-text", "#1E3A5F", "#C0563B", 256);

// 5. 本地离线极简线性 Lucide 图标
const compassPng = vault.renderLucide("compass", "#1E3A5F", 256, 1.75);

// 6. 云端免 Key 20万+ Iconify 彩绘 & unDraw 师生场景自动换色直拉 (自动持久化缓存至 icons/)
const leafPng = await vault.fetchOnlineIconify("fluent-emoji-flat:maple-leaf", 512);
const scenePng = await vault.fetchUndrawScene("education", "#1E3A5F", 900);

// 7. 任意自定义创意 SVG（连绵山水卷轴、荷叶关卡标、精确几何扇形）秒转 300DPI 透明 PNG
vault.renderSvgToPng(customSvgString, outPngPath, 1200);

// 8. 光学聚光灯圆形镂空暗罩（配 Morph 放大镜变焦巡航）
vault.buildSpotlightMask(spotPngPath, { cxIn: 8.4, cyIn: 3.85, rIn: 2.05, darkHex: "#152620", maskOpacity: 0.64, ringHex: "#D4A359" });

// 9. 书法巨字镂空画窗蒙版（透过笔画露出底层山水/叶脉纹理）
vault.buildKnockoutTextMask(koPngPath, { text: "脉", panelHex: "#F7F4EB", panelOpacity: 0.99, fontFamily: "Noto Serif SC", fontSizePx: 520, xPct: 76, yPct: 50 });

// 10. 磨砂斜纹刮刮卡涂层 PNG（配合 ppt_motion_kit `"scratch_cards": ["Mask_1"]` 手摸擦除）
vault.buildScratchCoating(maskPngPath, { wPx: 640, hPx: 360, labelText: "?" });

// 11. 免 Key 直拉四大世界级公版真迹与太空图像库 + 余弦平滑 Alpha 无痕融底
const rawScroll = await vault.fetchWikimediaImage("Wang Ximeng Rivers and Mountains", null, 2400);
const monetArt = await vault.fetchArticArtwork("Claude Monet Water Lilies", null, 1686); // 芝加哥艺术馆 CC0
const songBird = await vault.fetchClevelandArtwork("Song dynasty bird", null, false);    // 克利夫兰艺术馆 CC0
const earthImg = await vault.fetchNasaImage("earth blue marble");                        // NASA 1920px 太空实景
await vault.meltImageEdges(rawScroll, meltedPngPath, { crop: { leftPct: 0.2, topPct: 0, widthPct: 0.38, heightPct: 1 }, left: 0.38, bottom: 0.16 });

// 12. 真实纤维手工撕纸卡片 + 发布会环形仪表盘 + 经济学人前后测哑铃图 + 45人班级华夫饼温度阵
vault.buildTornPaperCard(tornPngPath, { wPx: 800, hPx: 360, fillHex: "#FCF9F2", roughness: 12 });
vault.buildRadialGauge(gaugePngPath, { pct: 93.3, subLabel: "喜爱阅读率", primaryHex: "#1E3A5F", accentHex: "#C0563B" });
vault.buildWaffleGrid(wafflePngPath, { cols: 9, rows: 5, activeCount: 42, highlightCount: 6 });
vault.buildDumbbellChart(dumbbellPngPath, { beforeLabel: "前测", afterLabel: "后测", items: [{ label: "整书阅读", before: 12, after: 38, unit: "分" }] });

// 13. [v6.0~v6.2 破套路视觉、可选安卓莫奈动态色阶 & 5 款开源高颜值特殊展示字体]
const monetTokens = await vault.extractAndroidMonetPalette("#C27632"); // 可选支线：Android Material You 5轨动态主题色阶
const heroTitle = await vault.renderArtDisplayType("双手种出的光", artTitlePngPath, {
  preset: "shufa", // "xiaowei"(站酷小薇) | "wenkai"(霞鹜文楷) | "shufa"(马善政书法) | "hand"(龙藏手写) | "kuaile"(站酷快乐体)
  mode: "staggered", // "clean" | "staggered"(单字高低错落+朱砂印) | "contrast"("轻前缀|重高亮词") | "fadeBottom"
  fontSizePx: 172, colorHex: "#182232", sealText: "耕耘",
});
await vault.buildMonetCanvasFromImage(monetArt, pleinAirBgPath);
await vault.buildSplitSliceArtwork(monetArt, splitSlicePngPath, { slices: 5, staggerPx: 44 });
await vault.buildTextTextureFill(monetArt, clipTextPngPath, { text: "01", fontSizePx: 480 });
await vault.buildDuotoneHalftone(webPhotoPath, duotonePngPath, { darkHex: "#24305E", lightHex: "#FAF6EE" });
vault.buildSwissCrosshairGrid(crosshairPngPath, { xSplitsPct: [50], ySplitsPct: [50] });
const cam = vault.computeInfiniteCanvasCamera({ focusXPct: 0.28, focusYPct: 0.42, zoom: 2.2 });
```

---

## 三、人工与子代理外部寻宝 108 站 TOP 精选速查（完整分类见 `03_asset_vault/RESOURCE_ATLAS.md`）

- **日系教科书插画 & 免抠透明实物/3D**：`Soco-st` (`https://soco-st.com/`) ｜ `Loose Drawing` (`https://loosedrawing.com/`) ｜ `Irasutoya` (`https://www.irasutoya.com/`) ｜ `PNGimg` (`https://pngimg.com/`) ｜ `3dicons` (`https://3dicons.co/`)
- **纸张微肌理、噪点流体渐变与 Bento 版式灵感**：`Transparent Textures` (`https://www.transparenttextures.com/`) ｜ `FFFuel` (`https://fffuel.co/`) ｜ `BentoGrids` (`https://bentogrids.com/`)
- **学科刚需红线（官方标准中国地图 / 甲骨文字源 / 免费商用字体 / 故宫国宝）**：**自然资源部标准地图 (`http://bzdt.ch.mnr.gov.cn/`)** ｜ `汉典字源` (`https://www.zdic.net/`) ｜ `猫啃网免费商用字体` (`https://www.maoken.com/`) ｜ `中国传统色` (`https://zhongguose.com/`) ｜ `故宫名画记` (`https://minghuaji.dpm.org.cn/`) ｜ `PhET 互动实验` (`https://phet.colorado.edu/zh_CN/`)
