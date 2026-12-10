---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or converting PowerPoint (.pptx / .potx / .mp4) decks for Elementary Education (小学各科课堂课件、古诗美育、绘本闯关、竞赛说课、教研与毕业答辩) or any high-aesthetic, creative Chinese presentation with native animations, rich visual assets, and authentic PowerPoint verification.
---

# `elem-edu-pptx` v8.5 · 高密度渐进式路由树（零造轮子总装 × 省 90% 上下文）

> **三大灵魂优先级**：**① 图片内容与非方框空间表现形式** ＞ **② 震撼级 60fps 空间连续 `Morph` 动画与原装动态轮子** ＞ **③ 凝练好中文与画面留白共生**。
> **省上下文与渐进铁律**：**切勿一次性通读所有参考卡，也切勿手写上千行 Python 硬画坐标！** 默认优先用 **`scripts/deck_composer.py`（查 15 行 `schema` → 写 40 行 JSON Blueprint → 1.4s 零 COM 出片）**，仅按当前步骤打开下方 **1–2 张 `<4 KB` 高密度微卡**。

## 一、四步省流总装路由表（哪里需要，哪里才浮现）

| 创作阶段 | 按需读取的高密度微胶囊 | 现成轮子与一行调用武器 (`scripts/`) |
| :--- | :--- | :--- |
| **1. 选轮子与 40 行 JSON 零代码总装**<br>*(省 90% 上下文，拒绝空白页手搓)* | 查插件 `CATALOG.md`（19 套静态胶囊 + 5 套原装动态/交互轮子）+ `references/HUMAN_CAPSULE_SURGERY_GUIDE.md` | **`deck_composer.py list` / `schema <id> --slides 1,2` / `build <bp.json>`**（底层 `pptx-automizer` `1.4s` 无 COM 跨模板合体并 100% 保留原装动画）<br>`human_deck_surgeon.py`（深度几何定制时使用）· `blueprint_extractor.py`（`0.2s` 逆向测算参考图） |
| **2. 第一支柱：免 Key 亿级拉图与高阶表现**<br>*(拒绝死板直角框硬塞糊图)* | **`references/PILLAR1_IMAGE_STAGING.md`**<br>*(7 大免 Key 图源 + 8 大非方框构图遮罩与影调统一)* | JSON / Python 直接填 URI：**`cleveland:<q>`**（3400px CC0 名画）、**`openverse:<q>`**（亿级摄影）、**`iconify:<q>`**（20万+ 32-bit 透明彩色绘本贴纸，`mode="sticker_png"`）、**`artic:<q>`**（芝加哥艺术馆）<br>`visual_and_motion_arsenal.py` (`render_masked_artwork_png` 拱门/团扇/卵石窗) |
| **3. 第二支柱：震撼级镜头与原装交互轮子**<br>*(拒绝杂耍切换乱炖与散件打地鼠)* | **`references/PILLAR2_AWE_MOTION.md`**<br>*(6 大 60fps 硬件级连续 `Morph` 镜头公式 + 同源 3 铁律)* | JSON 内联 `awe_move`（`portal_dive` 巨字穿行 / `venetian_5slice` 五切片消缝归拢 / `spotlight_glide` 聚光灯游走 / `infinite_roam` 4000px 漫游）<br>`motion_wheels/*.pptx`（原装 `Morph` 轮播议程、路径视差、点击旋转抽题大转盘、双向翻牌） |
| **4. 第三支柱：凝练文案与原装字号继承**<br>*(拒绝营销号冒号标题与假洋鬼子小字)* | **`references/PILLAR3_COPY_TYPOGRAPHY.md`**<br>*(正反文案处刑表、双轨字数红线、视线落字与避头点零孤字)* | `deck_composer.py` 填纯字符串自动保留人类原设计师字号/字色/对齐并绑定中文 `a:ea`；小学课堂 `≥20pt / ≤55字`，高校展示/说课 `≥14.5pt / ≤115字`（讲词入 `Notes`），数字锁 `Calibri Bold` |

*(注：需查阅 6 大高校教育科研逻辑图精确坐标读 `references/RAPID_REPRODUCTION_AND_UNI_GUIDE.md`；转 `1080p` 视频调 `scripts/ppt_to_video.py`；深层溯源查工作区 `01_knowledge_base/INDEX.md` 九大百科卷与 `MASTER_ROADMAP.md`。)*

## 二、出厂双审铁律（主对话 0 散图污染）

1. 运行 `validate.py` 确保 OOXML XSD 校验 `PASSED`。
2. 运行 `scripts/render_and_audit.py <deck.pptx> --mode classroom|defense --check-motion` 输出单张 4K `contact_sheet.jpg` 与 24fps 高动态抽帧 `motion_filmstrip.jpg`。
3. 派 `ppt-taste-critic` 子代理**仅读取上述两张合成拼图**，严查四边零水印、插画零镜像反字、零行首标点/末行孤字，并确认跨页 `Morph` 中间过渡帧真实丝滑生效。
