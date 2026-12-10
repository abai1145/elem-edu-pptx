# 小学教育与高审美双轨 PPT 持久战工作区总账 (`WORKSPACE_STATE.md` · v8.5 现成轮子总装、40行JSON省流引擎与渐进浮现定版)

> **置顶防失忆必读**：每逢上下文压缩或新对话接棒，先读 [`MASTER_ROADMAP.md`](./MASTER_ROADMAP.md) + `skills/elem-edu-pptx/SKILL.md`（仅 28 行高密度决策树），默认优先用 **`deck_composer.py`（15 行 `schema` → 40 行 JSON Blueprint → 1.4s 零 COM 出片，节省 90% 上下文）**，按需渐进加载 `PILLAR1/2/3` 微卡与 [`06_human_template_bank/CATALOG.md`](./06_human_template_bank/CATALOG.md)！

> **工作区定位**：跨平台公开云端插件仓库 `https://github.com/abai1145/elem-edu-pptx` 与本地持久战基地。
> **核心战略（主支线分明 × 双赛道分治）**：
> - **默认主线（90% 场景）**：**极简素净底**（纯白 `#FFFFFF` 或微冷暖素灰 `#F8FAFC` / `#FAF9F6` + 单一克制主色占屏 `3%–8%` + 强字号级差 + `0.5pt` 细丝与逻辑图解）；**莫奈动态色阶（`extractAndroidMonetPalette`）、印象派外光弥散、宋画矿物色均为按需选配的特色支线**。
> - **轨道 A（小学全科课堂与班会线）**：`≥ 20pt`、`≤ 55 字`、一页一景（单图复用 `≤ 2` 次）、撕纸刮刮卡/闪卡/闯关微交互。
> - **轨道 B（五年制小教高校专业课汇报 / 教育见习调研 / 匿名说课竞赛 / 大创与毕业开题答辩线）**：`≥ 14pt`、极简素底学术编辑部主线、结论型标题 + 6 大原生教育学术矢量逻辑图 + 零竖线三线表/降噪图表。
> **联动全局插件**：`~/.gemini/config/plugins/elem-edu-pptx` (`v8.5.0`，内置 19 套静态胶囊 `capsules/` + 5 套原装动态交互轮子 `motion_wheels/` + `deck_composer.py` + `image_wheel_fetcher.py` + `hooks.json` 渐进提示词注入 + `agents/ppt-taste-critic.md`，全仓 `0` 个人用户名硬编码）。
> **5 秒接棒铁律**：新对话接手只需先读本文件 + `skills/elem-edu-pptx/SKILL.md`，按赛道挑 `references/` 下 1–2 张轻量速查卡即可开工；**严禁在主对话直接读取大批历史散图**（看视频与真机审图一律派独立轻快子代理仅读合成的单张 4K 拼图 `atlas_4k.jpg` / `contact_sheet.jpg` / `motion_filmstrip.jpg`）。

---

## 一、五层标准目录与单一真源规范

1. **`skills/` —— AI 极速实战技能包（核心脚本唯一真源 Single Source of Truth）**
   - `elem-edu-pptx/SKILL.md`：精炼主路由 + 主支线与双赛道分治准则 + 字体分工规范。
   - `elem-edu-pptx/references/`（**7 张轻量实战速查卡**）：
     - `WORKFLOW_AND_INSERTION_MATRIX.md`（端到端 6 步流程 + 高低密度变形 + 16 类组件/资源/动画情境插入总表）
     - `RAPID_REPRODUCTION_AND_UNI_GUIDE.md`（**看到优秀 PPT 3 分钟逆向快速复现 SOP (`blueprint_extractor.py`)** + **五年制小教高校 4 大硬骨头场景 & 6 大原生教育学术逻辑图精确坐标**）
     - `ARCHETYPES_AND_DENSE.md`（10 大殿堂流派选型矩阵 + 单页 `110–180 字` 四大稳态构图）
     - `STUDIO_MASTERY_AND_CHARTS.md`（瑞士 12 栏母网格 + Z 轴穿插 + `1:2.2:4.0` 裸眼 3D 视差 + 里程表滚轮 + 极简主线及可选 WCAG 色盘 + 高阶图表降噪）
     - `UI_MICROINTERACTIONS_AND_FILTER.md`（“7 丢 8 拿”跨界 UI 微交互宪章 + 交互圆角控件 vs 静态去框边界）
     - `MOTION_AND_TRANSITIONS.md`（`ppt_motion_kit.py` 23 种切换 + 27 种阻尼/路径预设 + `quiz` / `scratch_cards` / `flip_cards` / `lock_click`）
     - `RESOURCE_AND_VAULT_GUIDE.md`（`vault_helper.js` 离线 15,486 矢量、4 大免 Key 博物馆/NASA API、5 款开源高颜值展示字体渲染 `renderArtDisplayType`、可选安卓莫奈色阶与 108 站导航）
   - `elem-edu-pptx/scripts/` & `video-deep-learner/scripts/`：**所有自动化脚本的唯一真源**（`ppt_motion_kit.py`、`vault_helper.js`、`render_and_audit.py`、`blueprint_extractor.py`、`ppt_to_video.py`、`watch_video.py`）。

2. **`01_knowledge_base/` —— 深度教研与底层工程溯源百科库（八大专题卷）**
   - `INDEX.md`：两级阅读协议与八卷全景索引。
   - `01_LAYOUT_GRIDS_AND_PALETTES.md`：双轨硬指标、五把物理断头台、齐线数字 `Calibri Bold` 铁律、写意破格比例、12 栏精确坐标与 WCAG 色盘。
   - `02_CINEMATIC_VISUALS_AND_DATA_STORY.md`：裸眼 3D 视差、里程表滚动数字公式、古画裁暗边余弦融图、非土味时间轴与《经济学人》数据叙事。
   - `03_OOXML_MOTION_AND_ENGINE_SPEC.md`：PowerPoint 16.0 原生切换、阻尼缓动、贝塞尔路径与触发器 70 项 OOXML XSD 权威标定手册。
   - `04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md`：“7 丢 8 拿”跨界 UI 宪章与小学全学科互动教学法 Playbook。
   - `05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md`：端到端制作总流程、高低密度变形与 16 类情境插入全景指南。
   - `06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md`：封面与章节大字破局 6 技法、“砍·抽·转”信息提炼、10 大创意原型与 PPT 转高清视频。
   - `07_TRUE_MONET_HUMAN_COPY_AND_NEXTGEN_MOVES.md`：去 AI 味人话五律、一页一景配额、双轨莫奈可选支线（安卓 Material You & 印象派外光）与 12 大破圆角框新招式。
   - `08_DUAL_TRACK_REFLECTION_AND_RAPID_REPRODUCTION.md`：主支线体系反思、极简素底黄金公式、五年制小教（大三～大五）学术说课硬骨头 6 大逻辑图与 `blueprint_extractor.py` 快速逆向复现全书。

3. **`02_engine_and_tools/` —— 金库初始化器与向后兼容轻量转发层**
   - `build_asset_vault.js` + 指向 `skills/*/scripts/` 真源的 10 行轻量转发壳（含 `blueprint_extractor.py`）。

4. **`03_asset_vault/` —— 常驻资产金库与 108 站零死链创意资源大户**
   - `RESOURCE_ATLAS.md`：本机实测零死链的 **108 个全品类国内外资源与创意成品 `.pptx` 站点地图**。
   - `textures/`（6 套底材）、`edu_vectors/`（7 套标准格线与印章）、`fonts/`（按需自动拉取缓存 5 款开源高颜值展示字体，`.gitignore` 免入库）、`icons/`（按需矢量缓存）。

5. **`04_style_archetypes/`、`05_showcase_decks/` & `06_human_template_bank/` —— 十大流派基准、十九大人类净版母版胶囊库与旗舰代表作**
   - `06_human_template_bank/`：**19 套多源优胜（SlidesCarnival / SlidesMania / Showeet / GitHub）并经 3 路 4K 挑刺官铁面淘汰水货后保留的 S/A 级人类净版 `.pptx` 胶囊军火库**（`capsules/*.pptx` 共 `445 页`、`9,200+` 条贝塞尔矢量，总大小仅 `~19 MB` 直接随 Git 与全局插件内置分发！配 `CATALOG.md`、`CAPSULE_INDEX.json`、`distill_clean_capsules.py` 与 `human_deck_surgeon.py`）。
   - `05_showcase_decks/Awe_Visual_And_Motion_Reel_6P/`：**[v8.0 高阶图片表现 × 震撼 60fps 连续 `Morph` 镜头实证集]** 演示笔画内切核锁定的巨字画窗穿行、连续像素防白丝五切片归拢 + 32-bit 古典拱门微距窗、32-bit 余弦聚光灯透镜精确游走（`6/6 CLEAN`）。
   - `05_showcase_decks/Tom_Sawyer_Human_DNA_10P/`：**[人类原生母版换血旗舰]** 五年制小教大三《儿童文学》《汤姆·索亚历险记》10 页（`10/10 CLEAN`，`4.7 MB`）。
   - `04_style_archetypes/`：`Archetype_A` 至 `Archetype_J` 十大流派 60 页全 `CLEAN` 基准（详见 `BENCHMARK_CATALOG.md`）。
   - `05_showcase_decks/Uni_Pedagogy_Minimal_Repro_4P/`：**[轨道 B · 极简素底主线 & 快速复现旗舰]** 五年制小教大三硬骨头 4 大母版（全出血无框双栏+零竖线三线表、`4+8` 圆环数据阵、匿名说课五环双轨师生泳道图、大创开题 `1pt` 虚线容器技术路线图，`4/4 CLEAN`）。
   - `05_showcase_decks/Labor_Class_Meeting_12P/`：**[轨道 A · 小学班会 & 特殊高颜值字体/安卓莫奈支线旗舰]** 四年级劳动班会《双手种出的光》12 页全栈课件（8 幅不重样实景/名画、马善政书法单字错落+印章、真 5 条独立百叶跨页 `Morph` 合拢、瑞士细丝十字四象限、高对比撕纸刮刮卡，`12/12 CLEAN`）。
   - *历史审美演进对照样本*：`05_showcase_decks/Monet_Light_And_Writing_12P/`（早期试做稿，保留作为第七卷“假莫奈扁平块、AI 造词与单图复用”反面病理切片对照，切勿作为模仿模板）。

6. **`USER_HABITS_AND_SANDBOX.md` —— 创作者个人创作哲学与双视角战前沙盘侧挂本**

---

## 二、持续进化维护纪律

1. **改代码只改真源**：只编辑 `skills/*/scripts/` 下的唯一真源，修改后运行 `setup.ps1`（或 `setup.sh`）同步至全局插件目录 `~/.gemini/config/plugins/elem-edu-pptx`。
2. **新知识入卷不建杂乱 `batch`**：提纯后直接增补进 `skills/elem-edu-pptx/references/` 与 `01_knowledge_base/` 对应专卷，保持前后术语、路径与字号规则一致。
3. **上云前必跑三检**：① `validate.py` 校验 OOXML 零错误；② `render_and_audit.py` 五把断头台 + `ppt-taste-critic` 4K 单图核验全 `CLEAN`；③ 全仓扫描本地个人用户名泄露数为 `0`。
