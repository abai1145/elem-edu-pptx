---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or converting PowerPoint (.pptx / .potx / .mp4) decks for Elementary Education (小学各科课堂课件、古诗美育、绘本闯关、竞赛说课、教研与毕业答辩) or any high-aesthetic, creative Chinese presentation with native animations, rich visual assets, and authentic PowerPoint verification.
---

# 高审美与小学教育双轨 PPT 灵动创作体系 (`elem-edu-pptx` v6.2 · 极简主线优先、双赛道分治与快速逆向复现版)

> **核心精神**：**极简素底为主线，特色取色为支线；双轨受众严分治，看到好页秒复现；人话松弛零八股，拒绝圆角框炒冷饭。**

## 一、主支线定锚、双赛道分治与“去 AI 味”核心直觉

- **极简素底主线优先（特色取色仅为可选支线）**：默认 90% 场景（尤其专业汇报、说课与常规课件）走**极简素净底**（纯白 `#FFFFFF` 或微冷暖素灰 `#F8FAFC` / `#FAF9F6` + 单一克制主色占屏 `3%–8%` + 强字号级差 + `0.5pt` 细丝线），绝不无故强染彩色底；**Android 莫奈动态主题色阶**（`extractAndroidMonetPalette`）、外光水彩弥散或矿物色均为**按需选用的特色支线**。
- **双赛道精准分治**：① **轨道 A（小学全科课堂与班会课件）**：`≥20pt`、`≤55字`、一页一景（单图复用 `≤2` 次）与刮刮卡/翻牌/闯关微交互；② **轨道 B（五年制小教高校专业课汇报 / 见习调研 / 匿名说课竞赛 / 课题开题答辩）**：`≥14pt`、走极简学术编辑部主线，核心靠**结论型标题 + 原生矢量教学/科研逻辑图 + 去竖线三线表/降噪图表**（详见 `references/RAPID_REPRODUCTION_AND_UNI_GUIDE.md`）。
- **松弛人话与规范字体分工**：标题直接亮观点，内容按“砍·抽·转”紧咬核心点；严禁生造“XX法/破冰诊断/赋能/抓手”及顶栏流水账/角落猎奇小字。**一切统计数值、表格、KPI、算式与滚轮强制锁定等高齐线 `Calibri Bold`（或 `Bahnschrift`，严禁用下沉不等高的 `Georgia` 排数据）**；封面、章节、金句特殊焦点按需调用 `renderArtDisplayType`（`xiaowei`/`wenkai`/`shufa`/`hand`/`kuaile`），可编辑中文衬线优先用 `STZhongsong` / `STKaiti`（避开 Windows `NotoSerifSC-VF` 默认 `ExtraLight` 发虚）。
- **优秀 PPT 逆向快速复现 & 静态去框边界**：复刻参考图或学习视频神仙页时，先调 `scripts/blueprint_extractor.py` `0.2s` 测算真实 60-30-10 色盘、边距与 `13.333"×7.5"` 分区坐标再精准换血迁移；**可点击 UI 交互控件（胶囊滑块、闪卡、答题按钮）合理保留圆角，静态图文与论点排版拒绝“顶线+左字右图+粗边 `roundRect` 大框”死板拼盘**。
- **配图与动画无教条**：装饰图顺眼和谐即可，动画克制或炫技皆可，丝滑好看、投影清晰（课堂 `≥20pt`、汇报 `≥14pt`）即王道。

## 二、百宝箱按需取用（日常挑 1–2 张卡片，绝不死套单一模板）

- `references/WORKFLOW_AND_INSERTION_MATRIX.md`：6 步端到端流程、高/中/低密度变形与 **16 类组件/动画情境插入速查表**。
- `references/RAPID_REPRODUCTION_AND_UNI_GUIDE.md`：**看到优秀 PPT 3 分钟逆向快速复现 SOP (`blueprint_extractor.py`)** + **五年制小教高校专业汇报/见习调研/说课竞赛/课题答辩 6 大原生学术逻辑图精确坐标**。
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
