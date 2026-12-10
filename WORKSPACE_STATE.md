# 小学教育与高审美双轨 PPT 工作区目录与状态说明 (`WORKSPACE_STATE.md` v8.5)

> **会话交接阅读指引**：每逢上下文压缩或新会话接手时，先读 [`MASTER_ROADMAP.md`](./MASTER_ROADMAP.md) 与 `skills/elem-edu-pptx/SKILL.md`（精简五步路由表）。默认优先采用 `deck_composer.py`（先查约 15 行 `schema`，再写约 40 行 JSON 配置文件，约 `1.4s` 无 COM 生成成品，节省约 90% 上下文），并按当前步骤按需读取 `PILLAR1/2/3`、`EFFORTLESS_ONE_STROKE_MOVES.md` 与 [`06_human_template_bank/CATALOG.md`](./06_human_template_bank/CATALOG.md)。

## 一、工作区定位与双赛道设计标准

1. **仓库地址与联动插件**：对应公开插件仓库 `https://github.com/abai1145/elem-edu-pptx`，同步安装至本地全局插件目录 `~/.gemini/config/plugins/elem-edu-pptx`（`v8.5.0`，内置 19 套静态母版 `capsules/`、5 套原装动态交互模板 `motion_wheels/`、`deck_composer.py`、`image_wheel_fetcher.py`、`hooks.json` 按需提示词注入与 `agents/ppt-taste-critic.md`，全仓库无本地个人用户名硬编码）。
2. **默认简约主线与可选特色风格**：常规学术与教学展示优先采用简约素净底色（纯白 `#FFFFFF` 或浅素灰 `#F8FAFC` / `#FAF9F6`，配合占屏 `3%` 至 `8%` 的单一克制主色、清晰字号对比、`0.5pt` 细引导线与矢量逻辑图）；柔和多色渐变（`extractAndroidMonetPalette` / `buildImpressionistMeshBg`）、水彩绘本与宣纸水墨等作为按课题匹配的特色风格使用；页面正文与卡片中禁止习惯性添加小圆点前缀、emoji 表情与奇怪装饰符号。
3. **轨道 A（小学各科课堂与主题班会）**：正文字号不少于 `20pt`，单页不超过 `55` 字，保持“一页一景”（同一配图复用不超过 `2` 次），按需结合刮刮卡、翻转闪卡、点击旋转抽题转盘与闯关问答微交互。
4. **轨道 B（五年制小学教育高校专业课汇报、教育见习调研、匿名说课竞赛与开题答辩）**：正文字号不少于 `14.5pt`，单页不超过 `115` 字，以简约素底配合结论型标题、6 类原生教育学术矢量逻辑图以及无竖线三线表呈现。
5. **主对话多图隔离规范**：视频学习与动态渲染质检一律指派独立子代理仅读取合成后的单张 4K 拼图（`atlas_4k.jpg` / `contact_sheet.jpg` / `motion_filmstrip.jpg`），禁止在主对话中直接读取大量历史单页散图。

---

## 二、目录结构与单一真源规范

| 目录路径 | 定位与职责 | 核心文件与模块说明 |
| :--- | :--- | :--- |
| **`skills/`** | 核心实战技能包（所有自动化脚本唯一真源） | (1) `elem-edu-pptx/SKILL.md`：五步按需组装主路由表。<br>(2) `elem-edu-pptx/capsules/` 与 `motion_wheels/`：内置 19 套静态净版母版与 5 套原装动态交互模板。<br>(3) `elem-edu-pptx/references/`：精简参考文档，包含 `PILLAR1_IMAGE_STAGING.md`、`PILLAR2_AWE_MOTION.md`、`PILLAR3_COPY_TYPOGRAPHY.md`、`HUMAN_CAPSULE_SURGERY_GUIDE.md`、`EFFORTLESS_ONE_STROKE_MOVES.md`、`RAPID_REPRODUCTION_AND_UNI_GUIDE.md`、`WORKFLOW_AND_INSERTION_MATRIX.md`、`ARCHETYPES_AND_DENSE.md`（10 类常见设计风格对照与中等密度构图）、`STUDIO_MASTERY_AND_CHARTS.md`、`UI_MICROINTERACTIONS_AND_FILTER.md`、`MOTION_AND_TRANSITIONS.md`、`RESOURCE_AND_VAULT_GUIDE.md`。<br>(4) `elem-edu-pptx/scripts/` 与 `video-deep-learner/scripts/`：脚本唯一真源（`deck_composer.py`、`image_wheel_fetcher.py`、`human_deck_surgeon.py`、`visual_and_motion_arsenal.py`、`ppt_motion_kit.py`、`vault_helper.js`、`render_and_audit.py`、`blueprint_extractor.py`、`ppt_to_video.py`、`watch_video.py`）。 |
| **`01_knowledge_base/`** | 深度教研与底层工程参考文档库 | 包含 `INDEX.md` 阅读说明及八册专题文档：(1) `01_LAYOUT_GRIDS_AND_PALETTES.md`（双轨指标、五项自动排版检查、齐线数字 `Calibri Bold` 规范、12 栏网格与 WCAG 色盘）；(2) `02_CINEMATIC_VISUALS_AND_DATA_STORY.md`（多层景深视差、数字滚轮公式、古画余弦融底与图表降噪）；(3) `03_OOXML_MOTION_AND_ENGINE_SPEC.md`（PowerPoint 16.0 切换、阻尼路径与触发器 OOXML XSD 规范）；(4) `04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md`（界面微交互筛选与小学各科互动设计）；(5) `05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md`（端到端流程与组件插入表）；(6) `06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md`（封面章节大字构图、删减提炼转移三步法与转视频）；(7) `07_TRUE_MONET_HUMAN_COPY_AND_NEXTGEN_MOVES.md`（自然平实文案准则、一页一景配额、柔和渐变支线与去圆角框版式）；(8) `08_DUAL_TRACK_REFLECTION_AND_RAPID_REPRODUCTION.md`（简约素底主线、高校小学教育 6 类学术逻辑图与 `blueprint_extractor.py` 逆向测算说明）。 |
| **`02_engine_and_tools/`** | 素材初始化器与向后兼容转发层 | 包含 `build_asset_vault.js` 以及指向 `skills/*/scripts/` 真源的轻量转发脚本。 |
| **`03_asset_vault/`** | 本地素材库与 108 站实测资源目录 | 包含 `RESOURCE_ATLAS.md`（本机实测无死链的 108 个设计资源与 `.pptx` 模板站点目录）、`EFFORTLESS_BLOGGER_VIDEOS.md`（博主教学视频参考）、`textures/`（6 套底材）、`edu_vectors/`（7 套标准教学格线）以及按需自动缓存的 `fonts/` 与 `icons/`。 |
| **`04_style_archetypes/`** | 十类设计风格真机验证基准 | 包含 `Archetype_A` 至 `Archetype_J` 共 10 类风格、60 页全 `CLEAN` 验证基准（详见 `BENCHMARK_CATALOG.md`）。 |
| **`05_showcase_decks/`** | 双赛道与连续过渡动画验证样例集 | (1) `Awe_Visual_And_Motion_Reel_6P/`：v8.0 空间构图与 60fps 连续 `Morph` 过渡验证样例（大字画窗穿行、五切片无缝归拢、拱门画窗与聚光灯平移，`6/6 CLEAN`）。<br>(2) `Tom_Sawyer_Human_DNA_10P/`：设计师原生母版图文替换样例，五年制小教大三《儿童文学》《汤姆索亚历险记》10 页展示（`10/10 CLEAN`）。<br>(3) `Uni_Pedagogy_Minimal_Repro_4P/`：轨道 B 简约学术与版式复现样例（无竖线三线表、圆环数据图、说课五环双轨师生泳道图、`1pt` 虚线分组容器技术路线图，`4/4 CLEAN`）。<br>(4) `Labor_Class_Meeting_12P/`：轨道 A 小学主题班会样例，四年级《双手种出的光》12 页互动课件（`12/12 CLEAN`）。<br>(5) `Monet_Light_And_Writing_12P/`：早期试做反面对照样本，仅保留供第七卷分析扁平深色块、生造概念词与单图重复问题使用，不作为制作模板。 |
| **`06_human_template_bank/`** | 设计师原生净版母版与动态模板库 | 存放经筛选与清理校验的 19 套静态净版 `.pptx` 母版与 5 套动态交互模板，附带 `CATALOG.md`、`CAPSULE_INDEX.json`、`distill_clean_capsules.py` 与 `human_deck_surgeon.py`。 |
| **`USER_HABITS_AND_SANDBOX.md`** | 个人偏好与构思记录 | 记录创作者版面偏好、习惯约定与课题构思草稿。 |

---

## 三、日常维护规范

1. **脚本修改遵循单一真源**：仅编辑 `skills/*/scripts/` 下的脚本真源，修改完成后运行 `setup.ps1`（或 `setup.sh`）同步更新至全局插件目录 `~/.gemini/config/plugins/elem-edu-pptx`。
2. **新增总结按专题归档**：提炼后的设计规范或代码用法直接补充进 `skills/elem-edu-pptx/references/` 与 `01_knowledge_base/` 对应专题文档，不新建零散临时目录，保持术语、路径与字号标准前后一致。
3. **提交前执行三项例行检查**：(1) 运行 `validate.py` 确认 OOXML XSD 校验无错误；(2) 运行 `render_and_audit.py` 五项自动排版检查并配合 `ppt-taste-critic` 4K 单图核验确认全页 `CLEAN`；(3) 全仓库扫描确认本地个人用户名硬编码数量为 `0`。
