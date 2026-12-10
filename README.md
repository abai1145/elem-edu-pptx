# `elem-edu-pptx` 配置化 PPT 组装插件：19 套静态母版、5 套原装动态交互模板、7 类免密钥图源与 40 行 JSON 组装引擎 (v8.5)

> **标准 Antigravity 插件构成**：包含 `plugin.json`、按需提示词注入钩子 `hooks.json`、常驻准则 `rules/AGENTS.md`、版面质检子代理 `agents/ppt-taste-critic.md`，以及内置 19 套静态净版母版 `capsules/*.pptx` 与 5 套原装动态交互模板 `motion_wheels/*.pptx`，输出 100% 原生可编辑 `.pptx` 文件。
> **核心定位（渐进式提示词路由与现成模板组件组装台）**：结合 `pptx-automizer`、`PPTAgent` 样式继承思路、克利夫兰艺术馆与 Openverse 及 Iconify 免密钥图源，以及设计师原装动态 `.pptx` 模板，通过 `deck_composer.py`（先查约 15 行 `schema`，再写约 40 行 JSON 配置文件，约 `1.4s` 无 COM 生成成品）将单次制作 PPT 的 AI 上下文开销降低 85% 至 92%。

---

## 一、五项核心技术特点

1. **简约素底主线与小学、高校双赛道分级标准**
   (1) 轨道 A（小学各科课堂与主题班会，字号不少于 `20pt`，单页不超过 `55` 字）：坚持“一页一景”配图原则与自然亲切的教师口吻，支持刮刮卡、180 度翻转闪卡、点击旋转抽题转盘与正反双向翻牌互动。
   (2) 轨道 B（五年制小学教育高校学术汇报、说课竞赛与开题答辩，字号不少于 `14.5pt`，单页不超过 `115` 字）：以简约素净底色配合结论型标题（Action Title）及 6 类原生可编辑教育学术矢量逻辑图（五环双轨师生泳道图、核心素养目标映射图、`1pt` 虚线分组容器研究技术路线图、行动研究三轮螺旋图、十字教材地位图、定量三线表与定性访谈组合面板）替代大段文字堆砌。
2. **参考页面 0.2s 版式测算与快速复现 (`blueprint_extractor.py`)**
   针对结构清晰的参考 PPT 截图或教学视频关键帧，运行 `blueprint_extractor.py` 可在约 `0.2s` 内测算 60-30-10 主辅色值、四周边距留白率、版面分区与 `13.333" x 7.500"` 英寸坐标，并输出 `PptxGenJS` 基础布局骨架，便于保留版式结构替换实际教学内容。
3. **分层知识架构与单张 4K 拼图子代理隔离质检**
   日常创作仅按需加载精简 `SKILL.md` 与 1 至 2 份参考文档；深度底层规范整理于 [`01_knowledge_base/`](./01_knowledge_base/INDEX.md) 专题文档库。视频学习（`watch_video.py`）与动态渲染质检（`render_and_audit.py`）统一合成为单张 4K 拼图（`atlas_4k.jpg` / `contact_sheet.jpg` / `motion_filmstrip.jpg`），交由 `ppt-taste-critic` 独立子代理审阅，保持主对话上下文干净精简。
4. **规范字体分工与五项自动排版检查 (`vault_helper.js` 与 `render_and_audit.py`)**
   (1) 规范字体分工：统计数字、表格、算式与滚轮统一使用等高齐线字体 `Calibri Bold`；封面主标题、章节大字等重点位置支持通过 `renderArtDisplayType` 按需调用站酷小薇体、霞鹜文楷、马善政楷书、龙藏手写体、站酷快乐体 5 款开源字体渲染，跨设备打开不丢失字体样式；正文与卡片排版禁止在每段前习惯性添加圆点项目符号或 emoji 表情。
   (2) 五项自动排版检查：脚本自动检测过小字号文本、无意义全大写外文装饰标签、多余交互提示废话、生造空洞概念词（`AI_META_OR_JARGON`）以及同一配图跨 3 页及以上重复裁剪复用（`IMAGE_LAZY_REUSE` 64-bin 色彩直方图聚类检测）。
5. **原生 OOXML 连续过渡动效 (`ppt_motion_kit.py`) 与 108 站实测资源导航**
   支持通过 JSON 配置注入空间连续 `Morph` 过渡、阻尼缓动路径、`cascade` 单击错峰出现、`lock_click` 课堂防误触翻页锁，以及调用 `ppt_to_video.py` 导出 `1080p 30fps` 视频；同时提供离线矢量图标、免密钥博物馆与摄影接口及 108 个实测可用设计资源站点目录。

---

## 二、跨平台快速安装与启用

### Windows (PowerShell)
```powershell
git clone https://github.com/abai1145/elem-edu-pptx.git
cd elem-edu-pptx
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

### macOS / Linux / Git Bash
```bash
git clone https://github.com/abai1145/elem-edu-pptx.git
cd elem-edu-pptx
bash ./setup.sh
```

运行脚本后将自动安装依赖、生成本地底材与标准教学格线素材，并将整套 `elem-edu-pptx` v8.5 插件（含 19 套静态母版与 5 套原装动态转盘模板）同步安装至 `~/.gemini/config/plugins/elem-edu-pptx`（同时兼容同步 `.agents/skills` 与 `.claude/skills`）。

---

## 三、仓库目录结构总览（v8.5）

```text
elem-edu-pptx/
├── plugin.json                            # Antigravity 标准插件清单 (v8.5.0)
├── hooks.json & hooks/inject_ppt_craft.py # 按需提示词注入钩子：首轮按意图动态注入对应领域精简规范
├── rules/AGENTS.md                        # 常驻创作准则：优先复用现成组件、简练中文、无圆点无表情与统一动效
├── agents/ppt-taste-critic.md             # 版面审美与文案质检子代理：仅读单张 4K 拼图排查折行、生造词与排版瑕疵
├── assets/logo.svg                        # 插件矢量图标
├── skills/                                # 第一级：核心实战技能包（自动化脚本唯一真源）
│   ├── elem-edu-pptx/
│   │   ├── SKILL.md                       # 精简五步组装主路由表
│   │   ├── capsules/ & motion_wheels/     # 内置 19 套静态净版母版与 5 套原装动态及课堂交互模板
│   │   ├── references/                    # 按需参考文档（含 PILLAR1~3、HUMAN_CAPSULE_SURGERY_GUIDE、EFFORTLESS_ONE_STROKE_MOVES 等）
│   │   └── scripts/                       # 脚本真源：deck_composer.py / image_wheel_fetcher.py / human_deck_surgeon.py / render_and_audit.py 等
│   └── video-deep-learner/                # 教学视频在线字幕读取、本地 GPU 语音转写与单张 4K 拼图学习技能
├── 01_knowledge_base/                     # 第二级：深度教研与底层工程参考文档库
│   ├── INDEX.md                           # 两级阅读说明与分卷目录索引
│   ├── 01_LAYOUT_GRIDS_AND_PALETTES.md    # 第一卷：双轨指标、五项自动检查、瑞士 12 栏网格与 WCAG 配色标准
│   ├── 02_CINEMATIC_VISUALS_AND_DATA_STORY.md # 第二卷：多层景深视差、数字滚轮、古画渐变融底与统计图表规范
│   ├── 03_OOXML_MOTION_AND_ENGINE_SPEC.md # 第三卷：PowerPoint 16.0 切换、阻尼路径与触发器 OOXML XSD 规范说明
│   ├── 04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md   # 第四卷：界面微交互筛选原则与小学各学科课堂互动设计指南
│   ├── 05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md # 第五卷：端到端制作流程、版式密度调节与组件插入对照表
│   ├── 06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md     # 第六卷：封面章节大字构图、删减提炼转移三步法、创意原型与视频导出
│   ├── 07_TRUE_MONET_HUMAN_COPY_AND_NEXTGEN_MOVES.md # 第七卷：柔和多色渐变可选风格、自然平实文案准则与去圆角框排版方式
│   └── 08_DUAL_TRACK_REFLECTION_AND_RAPID_REPRODUCTION.md # 第八卷：简约素底主线、高校小学教育专业 6 类逻辑图与参考图逆向测算说明
├── 02_engine_and_tools/                   # 本地素材初始化器 build_asset_vault.js 与指向 skills/ 真源的兼容转发脚本
├── 03_asset_vault/                        # 108 站实测可用资源目录 RESOURCE_ATLAS.md、博主教学视频参考与本地底材字体缓存
├── 04_style_archetypes/                   # 十类设计风格共 60 页真机验证基准（BENCHMARK_CATALOG.md 与 Archetype_A..J）
├── 05_showcase_decks/                     # 双赛道与连续过渡动画验证样例集
│   ├── Awe_Visual_And_Motion_Reel_6P/     # [v8.0 空间构图与连续过渡样例] 大字画窗穿行、五切片归拢、拱门画窗与聚光灯平移 (6/6 CLEAN)
│   ├── Tom_Sawyer_Human_DNA_10P/          # [设计师母版图文替换样例] 小教大三《儿童文学》《汤姆索亚历险记》10 页展示 (10/10 CLEAN)
│   ├── Uni_Pedagogy_Minimal_Repro_4P/     # [轨道 B 简约学术与版式复现样例] 见习三线表、问卷圆环、说课泳道与开题路线图 (4/4 CLEAN)
│   ├── Labor_Class_Meeting_12P/           # [轨道 A 小学班会与展示字体样例] 四年级《双手种出的光》12 页互动班会课件 (12/12 CLEAN)
│   └── Monet_Light_And_Writing_12P/       # [早期反面对照样本] 保留供第七卷排版问题对照分析参考
├── 06_human_template_bank/                # 19 套净版静态母版与 5 套动态模板目录（含 CATALOG.md 与 CAPSULE_INDEX.json）
├── MASTER_ROADMAP.md                      # 项目总体架构路线、分层按需读取机制与里程碑记录
├── setup.ps1 / setup.sh                   # 跨平台初始化与全局插件自动同步安装脚本
├── USER_HABITS_AND_SANDBOX.md             # 创作者偏好记录与构思草稿文档
└── WORKSPACE_STATE.md                     # 工作区目录结构与会话交接状态记录
```
