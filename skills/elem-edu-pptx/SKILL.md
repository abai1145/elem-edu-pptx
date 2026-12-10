---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or converting PowerPoint (.pptx / .potx / .mp4) decks for Elementary Education (小学各科课堂课件、古诗美育、绘本闯关、竞赛说课、教研与毕业答辩) or any high-aesthetic, creative Chinese presentation with native animations, rich visual assets, and authentic PowerPoint verification.
---

# `elem-edu-pptx` v8.0 · 高密度渐进式路由树（Human-DNA-First × 震撼连续动效）

> **三大灵魂优先级**：**① 图片内容与非方框空间表现形式** ＞ **② 震撼级 60fps 空间连续 `Morph` 动画** ＞ **③ 凝练好中文与画面留白共生**。
> **渐进加载铁律**：**切勿一次性通读所有参考卡！** 仅按当前步骤打开下方对应的 **1–2 张高密度微胶囊（每张仅 `3–4 KB`）**。

## 一、四步精准按需路由表（需要哪块，才浮现哪块）

| 创作阶段 | 按需读取的高密度微胶囊 | 一行调用的核心代码武器 (`scripts/`) |
| :--- | :--- | :--- |
| **1. 定世界观与克隆人类母版**<br>*(拒绝空白页手搓同质化预制菜)* | 先查插件 `CATALOG.md`（或工作区 `06_human_template_bank/CATALOG.md`）+ `references/HUMAN_CAPSULE_SURGERY_GUIDE.md` | `human_deck_surgeon.py clone`（跨胶囊预烘焙防串底无损克隆）<br>`blueprint_extractor.py`（有参考截图时 `0.2s` 逆向测算坐标） |
| **2. 第一支柱：图片获取与高阶表现**<br>*(拒绝死板直角框硬塞糊图)* | **`references/PILLAR1_IMAGE_STAGING.md`**<br>*(免 Key 博物馆/百科选图 + 8 大非方框构图遮罩与影调统一)* | `HumanDeckSurgeon.replace_image(..., mode=..., shared_key=...)`<br>`visual_and_motion_arsenal.py` (`render_masked_artwork_png` 拱门/团扇/卵石窗)<br>`vault_helper.js`（1.5万离线矢量 + 4大免Key API + 5款展示字体） |
| **3. 第二支柱：震撼级动画与微交互**<br>*(拒绝杂耍切换乱炖与散件打地鼠)* | **`references/PILLAR2_AWE_MOTION.md`**<br>*(6 大 60fps 硬件级连续 `Morph` 镜头几何公式 + 同源 3 铁律)* | `visual_and_motion_arsenal.py`（巨字 `14×` 穿行 / 五切片合拢 / 4000px 漫游 / 三层 `1:2.2:4.0` 视差 / 聚光灯游走）<br>`ppt_motion_kit.py`（阻尼级联 / `flip_cards` / `scratch_cards` / `quiz`） |
| **4. 第三支柱：凝练文案与排版咬合**<br>*(拒绝营销号冒号标题与假洋鬼子小字)* | **`references/PILLAR3_COPY_TYPOGRAPHY.md`**<br>*(正反文案处刑表、双轨字数红线、视线落字与避头点零孤字)* | 小学课堂 `≥20pt / ≤55字`；高校展示/说课 `≥14.5pt / ≤115字`（讲词入 `Notes`）；统计数字锁齐线 `Calibri Bold`，中文衬线用 `STZhongsong` / `STKaiti` |

*(注：需查阅 6 大高校教育科研逻辑图精确坐标读 `references/RAPID_REPRODUCTION_AND_UNI_GUIDE.md`；转 `1080p` 视频调 `scripts/ppt_to_video.py`；深层溯源查工作区 `01_knowledge_base/INDEX.md` 九大百科卷与 `MASTER_ROADMAP.md`。)*

## 二、出厂双审铁律（主对话 0 散图污染）

1. 运行 `validate.py` 确保 OOXML XSD 校验 `PASSED`。
2. 运行 `scripts/render_and_audit.py <deck.pptx> --mode classroom|defense --check-motion` 输出单张 4K `contact_sheet.jpg` 与 24fps 高动态抽帧 `motion_filmstrip.jpg`。
3. 派 `ppt-taste-critic` 子代理**仅读取上述两张合成拼图**，严查四边零水印、插画零镜像反字、零行首标点/末行孤字，并确认跨页 `Morph` 中间过渡帧真实丝滑生效。
