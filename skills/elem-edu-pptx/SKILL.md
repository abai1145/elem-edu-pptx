---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or converting PowerPoint (.pptx / .potx / .mp4) decks for Elementary Education (小学各科课堂课件、古诗美育、绘本闯关、竞赛说课、教研与毕业答辩) or any high-aesthetic, creative Chinese presentation with native animations, rich visual assets, and authentic PowerPoint verification.
---

# 高审美与小学教育 PPT 灵动创作体系 (`elem-edu-pptx` v6.1 · 安卓莫奈取色、高颜值字体与非套路破局版)

> **核心精神**：**法则兜底，灵气优先；人话松弛，一页一景；特殊焦点上美字，拒绝老套圆角框炒冷饭。**

## 一、创作弹性光谱与“去 AI 味”核心直觉

- **松弛人话与观点型标题（零 AI 造词与猎奇小字）**：标题直接亮观点（不写干瘪名词标签），内容按“砍·抽·转”紧咬核心点。禁生造“XX法/破冰诊断/课眼锚点/赋能/抓手”等八股词；封面、章节、大图页、提问页**直接删掉顶栏横线与流水账眉标**；绝不在框角乱贴“待改造原句 01 / 注：统计自文本编码”等膏药小字，口语讲稿归入 `slide.addNotes()`。
- **特殊亮点位置高颜值字体 & 封面章节破局**：拒绝全篇单一微软雅黑到底！在**封面主标题、章节大字、金句题签、手写批注**等特殊位置调用 `renderArtDisplayType`（5 款开源高颜值字体：`xiaowei` 站酷小薇体、`wenkai` 霞鹜文楷、`shufa` 马善政书法单字错落+朱砂印章、`hand` 龙藏手写、`kuaile` 站酷快乐体，支持 `staggered / contrast / fadeBottom` 第六卷大字技法且 100% 跨电脑不掉字体）；引文与大数字混搭 `STKaiti`（华文楷体）、`STZhongsong`（华文中宋）、`Georgia`、`Bahnschrift`。
- **破除“顶线+左字右图+圆角框”惯性**：非交互按钮页大多保持“零 `roundRect` 塑料框”——灵活运用瑞士细丝十字准星坐标网（`buildSwissCrosshairGrid`）、巨字出血豁口排文、错位百叶竖条切片（`buildSplitSliceArtwork`）、笔画嵌景雕塑大字（`buildTextTextureFill`）、双色调报刊网点（`buildDuotoneHalftone`）、4000px 无限画布一镜到底漫游（`computeInfiniteCanvasCamera` + `Morph`）、半藏行星旋转轮盘或时间滑块演化。
- **Android 莫奈动态主题取色与一页一景**：“莫奈取色”首选调用 `extractAndroidMonetPalette(heroImgOrSeedHex)` 生成 **Android Material You (Monet) 五轨同源色阶**（微染主题色温的 `surface` 底、柔和粉彩 `primaryContainer / tertiaryContainer` 配同系深字、`inverseSurface` 强区隔过渡底；美育写景可兼用 `buildImpressionistMeshBg` 外光弥散）。严格执行**“一页一景”**（单幅主图全套复用 `≤ 2` 次，穿插 0 图负空间纯大字呼吸页）。
- **配图与动画无教条**：装饰图顺眼和谐即可，动画克制或炫技皆可，丝滑好看、投影清晰（课堂 `≥20pt`、汇报 `≥14pt`）即王道。

## 二、百宝箱按需取用（日常挑 1–2 张卡片，绝不死套单一模板）

- `references/WORKFLOW_AND_INSERTION_MATRIX.md`：6 步端到端流程、高/中/低密度变形与 **16 类组件/动画情境插入速查表**。
- `references/ARCHETYPES_AND_DENSE.md`：10 大风格流派参考 & 单页 `110–180 字` 重内容 4 种稳态构图。
- `references/STUDIO_MASTERY_AND_CHARTS.md`：封面章节大字破局、瑞士 12 栏网格、莫奈/矿物色盘、裸眼 3D 视差与高阶图表。
- `references/UI_MICROINTERACTIONS_AND_FILTER.md`：跨界 UI 微交互（灵动胶囊、词块换位、翻转闪卡、刮刮卡、抛物线归类）。
- `references/MOTION_AND_TRANSITIONS.md`：`scripts/ppt_motion_kit.py`（23 种切换 + 27 种阻尼/路径预设 + `quiz` / `lock_click`）。
- `references/RESOURCE_AND_VAULT_GUIDE.md`：`scripts/vault_helper.js`（离线 1.5 万矢量、4 大免 Key 博物馆/NASA API、余弦融边、撕纸卡、智能取色）及仓库 `03_asset_vault/RESOURCE_ATLAS.md`（**108 站零死链资源与创意 PPT 大户**）。
- *深水区与个人习惯*：工作区 `01_knowledge_base/INDEX.md`（**七大百科专卷**，含第七卷《真莫奈外光色彩学、去 AI 味人话文案与 12 大新一代非套路创新招式》）及独立侧挂本 `USER_HABITS_AND_SANDBOX.md`。

## 三、标准构建与单图隔离审阅（主对话零散图堆积）

1. **构建与赋魂**：用 `pptxgenjs` + `scripts/vault_helper.js` 生成原生 `.pptx` → 调 `scripts/ppt_motion_kit.py` 注入切换与动画（若需转化为 1080p 动态大片视频，一行调用 `scripts/ppt_to_video.py`）。
2. **校验与子代理单图审阅**：运行 `validate.py` 校验 XML；派独立轻快子代理运行 `scripts/render_and_audit.py`（可选 `--check-motion`），**仅在子代理内读取合成好的单张 4K `contact_sheet.jpg` / `motion_filmstrip.jpg`** 检查折行、对位与美观度，打磨干净后清理临时散帧。

## 四、底层工程关键常数速记

- **坐标与字体**：`pptxgenjs` 四元组 `margin: [left, right, bottom, top]`；透明单元格显式写 `transparency: 100`；算式/表格/滚轮数字用等高齐线 `Calibri` Bold（里程表 92pt 遮罩公式 `y(d) = 3.135 - d * 1.555`）；拼音格顶下移 `+0.10"`，英文 64pt 踩红第三线。
- **OOXML 动画细节**：元素 `wipe(left)` 实际是从左向右生长（已封装为 `wipe_ltr`，柱图拔高用 `wipe_btt`）；跨页 `!!id` Morph 对象在下页不叠入场动画；触发按钮须用 `addText(..., { shape, objectName })` 单对象合一；同一形状勿混绑 `entr` 与 `scale_pop`。
- **融图与体积**：古画先 `crop` 裁除 `8%–12%` 暗边再 `meltImageEdges` 余弦消融（内置 8-bit Alpha 视觉无损量化，单套 PPT 保持在 `0.5–5 MB`）。
