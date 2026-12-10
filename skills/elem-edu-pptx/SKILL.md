---
name: elem-edu-pptx
description: "Use when creating, redesigning, auditing, or converting PowerPoint (.pptx / .potx / .mp4) decks for Elementary Education (小学各科课堂课件、古诗美育、绘本闯关、竞赛说课、教研与毕业答辩) or any clean, high-aesthetic Chinese presentation with native animations, rich visual assets, and authentic PowerPoint verification."
---

# `elem-edu-pptx` v8.5 渐进式路由指南（复用现成模板组件，节省 90% 上下文）

> **三项核心设计重点（按优先级排序）**：第一是图片内容与非方框空间构图，第二是 60fps 空间连续 `Morph` 平滑过渡与原装动态交互组件，第三是简练平实的中文文案与画面留白配合。
> **按需渐进读取原则**：切勿一次性通读所有参考文档，也切勿从空白页手写上千行 Python 坐标代码。默认优先使用 `scripts/deck_composer.py`（先查约 15 行 `schema`，再写约 40 行 JSON 配置文件，约 1.4s 无 COM 生成成品），仅按当前步骤打开下方 1 至 2 份精简参考文档。

## 一、六步按需组装路由表

| 创作阶段 | 按需读取的参考文档 | 现成组件与脚本调用入口 (`scripts/`) |
| :--- | :--- | :--- |
| **1. 选定母版与 40 行 JSON 配置组装**<br>（节省 90% 上下文，避免空白页手写绘制） | 查阅 `CATALOG.md`（19 套静态模板与 5 套原装动态交互模板）及 `references/HUMAN_CAPSULE_SURGERY_GUIDE.md` | 运行 `deck_composer.py list`、`schema <id> --slides 1,2`、`build <bp.json>`（底层 `pptx-automizer` 约 1.4s 无 COM 跨模板合成并保留原装动画）；深度几何定制调 `human_deck_surgeon.py`；参考图版式测算调 `blueprint_extractor.py` |
| **2. 第一重点：免密钥高清拉图与空间构图**<br>（避免生硬直角框堆砌低清图片） | `references/PILLAR1_IMAGE_STAGING.md`<br>（7 类免密钥图源、8 种非方框构图遮罩与色调统一规范） | JSON 或 Python 直接填写 URI：`cleveland:<q>`（3400px 馆藏名画）、`openverse:<q>`（高清摄影）、`iconify:<q>`（32-bit 透明彩色绘本贴纸，`mode="sticker_png"`）、`artic:<q>`（芝加哥艺术馆）；遮罩处理调 `visual_and_motion_arsenal.py` |
| **3. 第二重点：连续过渡镜头与原装交互组件**<br>（避免混用繁杂切换与零碎入场动画） | `references/PILLAR2_AWE_MOTION.md`<br>（6 种 60fps 空间连续 `Morph` 过渡公式与同源三项规范） | JSON 内联 `awe_move`（`pentagon_invert` 五边形反选推移、`portal_dive` 大字镂空穿行、`venetian_5slice` 五切片归拢、`spotlight_glide` 聚光灯平移、`infinite_roam` 4000px 画布漫游）；或复用 `motion_wheels/*.pptx`（轮播议程、路径视差、点击旋转抽题转盘、双向翻牌） |
| **4. 第三重点：简练中文文案与原装样式继承**<br>（禁用圆点前缀、表情符号与外文装饰小字） | `references/PILLAR3_COPY_TYPOGRAPHY.md`<br>（正反文案写法对照、双赛道字数标准、视线落字与避头点规范） | `deck_composer.py` 填入纯字符串自动继承原母版字号、字色、对齐方式并绑定中文 `a:ea`；小学课堂字号不少于 20pt 且单页不超过 55 字，高校展示与说课字号不少于 14.5pt 且单页不超过 115 字（讲稿入 `Notes`），数字统一用 `Calibri Bold` |
| **5. 极简几何写意技法与教学视频参考**<br>（低元素高留白构图与实操视频借鉴） | `references/EFFORTLESS_ONE_STROKE_MOVES.md`（极简几何反选写意技法）及工作区 `03_asset_vault/EFFORTLESS_BLOGGER_VIDEOS.md`（博主教学视频参考） | 调用 `"awe_move": "pentagon_invert"` 或以少量几何布尔反选、单色块分割与大字定锚构建干净封面与过渡页，避免复杂图形堆砌 |
| **6. 专业书籍与多媒体学习理论创新**<br>（课堂认知减负排版与说课答辩理论支撑） | `references/BOOK_THEORY_INNOVATIONS.md`<br>（国内外演示专著与剑桥《多媒体学习》八项创新做法） | 用图内就近细引线标注替代左图右文分栏、新知转练习采用完整示范到半留白渐隐三阶页、句内词级降权对比、数据图采用全灰打底单点高亮与去图例贴线标注 |

（补充说明：查阅 6 类高校教育科研逻辑图精确坐标可读 `references/RAPID_REPRODUCTION_AND_UNI_GUIDE.md`；导出 1080p 视频可调 `scripts/ppt_to_video.py`；深度工程规范查阅工作区 `01_knowledge_base/INDEX.md` 与 `MASTER_ROADMAP.md`。）

## 二、成品双重质检流程（主对话零散图隔离）

1. 运行 `validate.py` 确保 OOXML XSD 结构校验通过（`PASSED`）。
2. 运行 `scripts/render_and_audit.py <deck.pptx> --mode classroom|defense --check-motion` 输出单张 4K `contact_sheet.jpg` 与 24fps 动态抽帧拼图 `motion_filmstrip.jpg`。
3. 指派 `ppt-taste-critic` 子代理仅读取上述两张合成拼图，核查四边无水印、插画无镜像反字、正文无圆点前缀或 emoji 符号、无行首孤立标点与末行孤字，并确认跨页 `Morph` 中间过渡帧正常生效。
