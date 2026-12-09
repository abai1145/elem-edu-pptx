---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or converting PowerPoint (.pptx / .potx / .mp4) decks for Elementary Education (小学各科课堂课件、古诗美育、绘本闯关、竞赛说课、教研与毕业答辩) or any high-aesthetic, creative Chinese presentation with native animations, rich visual assets, and authentic PowerPoint verification.
---

# 高审美与小学教育 PPT 灵动创作体系 (`elem-edu-pptx` v5.2)

> **核心精神**：**法则兜底，灵气优先；主线极简，支线自由；废话少说，留足临场主观能动性。**

## 一、创作弹性光谱（不走极端，按场景自然拿捏分寸）

- **境界随需而定**：`展示清楚 → 讲透逻辑 → 启发思考 → 刷新认知`。日常课件清爽讲透、好记好用即佳作，不必每页强凹宏大概念；部分创意型/情绪型 PPT 亦可跳出常规叙事自由破格。
- **标题与大字气场**：**封面与章节过渡页**把大字当“图形”设计（拉开 4–5 倍字号跳跃率、句内核心 2–3 字提色加粗、主动语义断行、巨型浅印序号或图文穿插），做到 **3 米外一眼锁住主题**；内页标题尽量直给观点或留半步思考钩子。
- **信息紧密钉在“点”上**：拒绝资料堆砌与 AI 外行空话；像一线好老师讲课一样，上屏字词紧咬“课眼 / 算理拐点 / 核心论据”，口语串场放入 `slide.addNotes()`。
- **配色（极简主线 + 名画支线）**：**主线**素净底 + 单主色深浅两阶即可稳撑全场；**支线**可随时调取莫奈印象派、宋画矿物或用 `vault.extractPaletteFromImage()` 从任意主题图提取 `70/20/10` 配色。
- **配图与动画（好看顺滑即王道）**：图片能辅助理解极佳，顺眼和谐的装饰图同样成立；动画既可克制服务逻辑，也可适度炫技抓人注意力（裸眼 3D 视差、巨字穿行、里程表滚轮、3D 翻书）——无死板好坏之分，流畅不乱即可。
- **物理底线**：保证后排投影清晰（课堂建议 `≥20pt`、汇报 `≥14pt`），杜绝 AI 无意识乱塞微字碎屑、假样本脚注或满屏“点我揭晓”提示词。

## 二、百宝箱按需取用（日常挑 1–2 张卡片，绝不死套单一模板）

- `references/WORKFLOW_AND_INSERTION_MATRIX.md`：6 步端到端流程、高/中/低密度变形与 **16 类组件/动画情境插入速查表**。
- `references/ARCHETYPES_AND_DENSE.md`：10 大风格流派参考 & 单页 `110–180 字` 重内容 4 种稳态构图。
- `references/STUDIO_MASTERY_AND_CHARTS.md`：封面章节大字破局、瑞士 12 栏网格、莫奈/矿物色盘、裸眼 3D 视差与高阶图表。
- `references/UI_MICROINTERACTIONS_AND_FILTER.md`：跨界 UI 微交互（灵动胶囊、词块换位、翻转闪卡、刮刮卡、抛物线归类）。
- `references/MOTION_AND_TRANSITIONS.md`：`scripts/ppt_motion_kit.py`（23 种切换 + 27 种阻尼/路径预设 + `quiz` / `lock_click`）。
- `references/RESOURCE_AND_VAULT_GUIDE.md`：`scripts/vault_helper.js`（离线 1.5 万矢量、4 大免 Key 博物馆/NASA API、余弦融边、撕纸卡、智能取色）及仓库 `03_asset_vault/RESOURCE_ATLAS.md`（**108 站零死链资源与创意 PPT 大户**）。
- *深水区与个人习惯*：工作区 `01_knowledge_base/INDEX.md`（六大百科专卷，含创意脑洞原型与有声名师课精粹）及独立侧挂本 `USER_HABITS_AND_SANDBOX.md`。

## 三、标准构建与单图隔离审阅（主对话零散图堆积）

1. **构建与赋魂**：用 `pptxgenjs` + `scripts/vault_helper.js` 生成原生 `.pptx` → 调 `scripts/ppt_motion_kit.py` 注入切换与动画（若需转化为 1080p 动态大片视频，一行调用 `scripts/ppt_to_video.py`）。
2. **校验与子代理单图审阅**：运行 `validate.py` 校验 XML；派独立轻快子代理运行 `scripts/render_and_audit.py`（可选 `--check-motion`），**仅在子代理内读取合成好的单张 4K `contact_sheet.jpg` / `motion_filmstrip.jpg`** 检查折行、对位与美观度，打磨干净后清理临时散帧。

## 四、底层工程关键常数速记

- **坐标与字体**：`pptxgenjs` 四元组 `margin: [left, right, bottom, top]`；透明单元格显式写 `transparency: 100`；算式/表格/滚轮数字用等高齐线 `Calibri` Bold（里程表 92pt 遮罩公式 `y(d) = 3.135 - d * 1.555`）；拼音格顶下移 `+0.10"`，英文 64pt 踩红第三线。
- **OOXML 动画细节**：元素 `wipe(left)` 实际是从左向右生长（已封装为 `wipe_ltr`，柱图拔高用 `wipe_btt`）；跨页 `!!id` Morph 对象在下页不叠入场动画；触发按钮须用 `addText(..., { shape, objectName })` 单对象合一；同一形状勿混绑 `entr` 与 `scale_pop`。
- **融图与体积**：古画先 `crop` 裁除 `8%–12%` 暗边再 `meltImageEdges` 余弦消融（内置 8-bit Alpha 视觉无损量化，单套 PPT 保持在 `0.5–5 MB`）。
