# `elem-edu-pptx` — 零造轮子总装台：19 套静态胶囊 + 5 套原装动态交互轮子 + 7 大免 Key 图源 + 40 行 JSON 省流引擎 (v8.5)

> **标准 Antigravity 插件 (`plugin.json` + 意图感知渐进浮现 `hooks.json` + 常驻规则 `rules/AGENTS.md` + 毒舌审图官 `agents/ppt-taste-critic.md` + 内置 19 套静态胶囊 `capsules/*.pptx` & 5 套原装动态/转盘轮子 `motion_wheels/*.pptx`) · 100% 原生可编辑 `.pptx`**
> **核心定位（超薄渐进式提示词路由器 × 现成顶级开源/人类轮子总装调度台）**：借力 `pptx-automizer`、`PPTAgent` 样式继承思想、克利夫兰艺术馆/Openverse/Iconify 免 Key 图源与人类原装动态 `.pptx` 轮子，用 **`deck_composer.py`（查 15 行 `schema` → 写 40 行 JSON Blueprint → 1.4s 零 COM 出片）** 将单次制作 PPT 的 AI 上下文开支暴降 **85%–92%**！

---

## ✨ 五大核心竞争力（为什么它既不落俗套、又不会越练越蠢？）

1. **极简素底主线正统 + 双赛道精准分治（告别老套圆角框与 AI 八股腔）**
   - **轨道 A（小学全科课堂与班会，`≥20pt` / `≤55字`）**：坚持“一页一景”五源配额、松弛真老师口吻，融合撕纸高对比刮刮卡、180° 翻转闪卡、词块交叉换位 `Morph` 与正误微震闯关。
   - **轨道 B（五年制小教高校学术汇报 / 说课竞赛 / 开题答辩，`≥14pt`）**：95% 严守极简素底主线，以**结论型标题 (Action Title) + 6 大原生可编辑教育学术矢量逻辑图**（五环双轨师生泳道图、核心素养目标映射图、`1pt` 虚线分组容器研究技术路线图、行动研究三轮螺旋图、十字教材地位图、定量三线表×定性访谈面板）取代 Word 堆字与呆板 Visio 截图。
2. **优秀 PPT 0.2s 视觉逆向测算与快速复现闭环 (`blueprint_extractor.py`)**
   - 看到任何惊艳的参考 PPT 截图或教学视频关键帧，一行运行 `blueprint_extractor.py` 即可在 `0.2s` 内自动测算零误差 60-30-10 色盘、四周边距留白率、版式拓扑与 `13.333"×7.500"` 精确分区英寸坐标，并直出 `PptxGenJS` 起步骨架，实现“换皮不换骨”同神韵快速复现。
3. **两级分层知识架构 + 单张 4K 拼图子代理隔离审阅（主脑永不变蠢）**
   - 日常创作仅按需加载精炼 `SKILL.md` 与 1–2 张轻量速查卡；深度规范沉淀于 [`01_knowledge_base/`](./01_knowledge_base/INDEX.md) **八大专题百科卷**。
   - 视频学习（`watch_video.py`）与真机质检（`render_and_audit.py`）一律合成为**单张 4K 大图（`atlas_4k.jpg` / `contact_sheet.jpg` / `motion_filmstrip.jpg`）**交由 `ppt-taste-critic` 独立子代理毒舌挑刺，主对话 `0` 散图污染。
4. **特殊焦点高颜值展示字体 + 五把物理断头台 (`vault_helper.js` & `render_and_audit.py`)**
   - **规范字体分工**：一切统计数字、表格、算式与滚轮强制锁定等高齐线 **`Calibri Bold`**（禁下沉不等高的 `Georgia` 排数据）；封面主标题、章节大字、金句手记等特殊亮点位支持 `renderArtDisplayType` 自动调用 **站酷小薇体、霞鹜文楷、马善政书法（单字高低错落+朱砂印）、龙藏手写、站酷快乐体** 5 款开源高颜值字体，跨电脑 **100% 不掉字体**。
   - **五把自动断头台**：代码级拦截微字碎屑、伪洋气全大写英文 Tag、上屏“点我”废话、**AI 八股造词/伪科研注脚 (`AI_META_OR_JARGON`)** 与 **单图跨 `≥3` 页裁剪偷懒复用 (`IMAGE_LAZY_REUSE` 64-bin 色彩直方图聚类)**。
5. **丝滑原生 OOXML 动效 (`ppt_motion_kit.py`) & 108 站零死链创意资源图谱**
   - 一行 JSON 注入 23 种版式物理绑定切换 + 27 种阻尼缓动/抛物线路径预设 + `cascade` 单击错峰级联 + `lock_click` 希沃防误翻锁 + `ppt_to_video.py` 一键转 `1080p 30fps` 视频；本地秒调 `15,486` 个离线矢量、4 大免 Key 世界博物馆/NASA 接口及 **108 站零死链全品类资源图谱**。

---

## 🚀 在任何电脑上 15 秒一键启用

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

运行后自动安装依赖、构建本地高清底材与标准教学格线金库，并将整套 **`elem-edu-pptx` v8.5 标准插件**（含 19 套静态胶囊 + 5 套原装动态/转盘轮子）安装激活至 `~/.gemini/config/plugins/elem-edu-pptx`（同时兼容同步 `.agents/skills` 与 `.claude/skills`）。

---

## 📂 仓库架构全景图（v6.2 八卷七卡双赛道定版）

```text
elem-edu-pptx/
├── plugin.json                            # 【Antigravity 标准插件清单 v6.2.0】
├── hooks.json & hooks/inject_ppt_craft.py # 【智能提示词注入钩子】PPT 任务首轮自动注入极简主线、双轨分治与反 AI 味胶囊
├── rules/AGENTS.md                        # 【常驻轻量美学准则】主支线定锚、双赛道分治、齐线数字与静态去框纪律
├── agents/ppt-taste-critic.md             # 【专属毒舌审美挑刺子代理】只读单张 4K 拼图，专杀孤字折行、AI 腔与单图偷懒
├── assets/logo.svg                        # 插件矢量徽标
├── skills/                                # 【第一级：AI 极速实战技能包（核心脚本唯一真源）】
│   ├── elem-edu-pptx/
│   │   ├── SKILL.md                       # 精炼双轨主路由提示词
│   │   ├── references/                    # 7 张按需速查卡（含 RAPID_REPRODUCTION_AND_UNI_GUIDE.md 快速复现与高校硬骨头卡）
│   │   └── scripts/                       # 唯一真源：ppt_motion_kit.py / vault_helper.js / render_and_audit.py / blueprint_extractor.py / ppt_to_video.py
│   └── video-deep-learner/                # 教学视频在线字幕 + RTX GPU 听写 + 单张 4K 拼图音画精读技能
├── 01_knowledge_base/                     # 【第二级：深度教研与底层工程溯源百科库（八大专题卷）】
│   ├── INDEX.md                           # 两级阅读协议与八卷全景导航
│   ├── 01_LAYOUT_GRIDS_AND_PALETTES.md    # 第一卷：双轨红线、五把断头台、瑞士 12 栏母网格与 WCAG 色盘
│   ├── 02_CINEMATIC_VISUALS_AND_DATA_STORY.md # 第二卷：裸眼 3D 视差、里程表滚轮、古画余弦融底与经济学人图表
│   ├── 03_OOXML_MOTION_AND_ENGINE_SPEC.md # 第三卷：PowerPoint 16.0 切换、阻尼路径与触发器 OOXML XSD 标定手册
│   ├── 04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md   # 第四卷：“7丢8拿”跨界 UI 宪章与小学全学科课堂互动 Playbook
│   ├── 05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md # 第五卷：端到端 6 步总流程、高低密度变形与 16 类情境插入总表
│   ├── 06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md     # 第六卷：封面章节大字 6 技法、“砍·抽·转”提炼、10 大创意原型与转视频
│   ├── 07_TRUE_MONET_HUMAN_COPY_AND_NEXTGEN_MOVES.md # 第七卷：双轨莫奈可选支线、去 AI 味人话五律与 12 大破圆角框新招式
│   └── 08_DUAL_TRACK_REFLECTION_AND_RAPID_REPRODUCTION.md # 第八卷：极简素底主线、五年制小教高校硬骨头 6 大逻辑图与快速逆向复现全书
├── 02_engine_and_tools/                   # 本地金库构建器 build_asset_vault.js + 指向 skills/ 真源的轻量兼容转发壳
├── 03_asset_vault/                        # 108 站零死链全品类资源图谱 RESOURCE_ATLAS.md + 本地底材/格线/按需开源字体缓存
├── 04_style_archetypes/                   # 十大流派 60 页全 CLEAN 真机基准（BENCHMARK_CATALOG.md + Archetype_A..J）
├── 05_showcase_decks/                     # 【双赛道与震撼镜头实战代表作】
│   ├── Awe_Visual_And_Motion_Reel_6P/     # ⭐ [v8.0 图片表现 × 震撼镜头实证集] 巨字画窗穿行 + 五切片丝滑归拢 + 拱门微距窗 + 32-bit余弦聚光灯游走 (6/6 CLEAN)
│   ├── Tom_Sawyer_Human_DNA_10P/          # ⭐ [人类原生母版换血旗舰] 五年制小教大三《儿童文学》<汤姆·索亚历险记> 10P (复古画报+胡桃木拍立得+暗场岩洞三幕与双Morph, 10/10 CLEAN)
│   ├── Uni_Pedagogy_Minimal_Repro_4P/     # ⭐ [轨道 B 极简主线 & 快速复现标杆] 小教大三见习三线表/问卷圆环/匿名说课泳道/开题路线图 (4/4 CLEAN)
│   ├── Labor_Class_Meeting_12P/           # ⭐ [轨道 A 小学班会 & 高颜值字体标杆] 四年级《双手种出的光》12 页全栈互动班会 (12/12 CLEAN)
│   └── Monet_Light_And_Writing_12P/       # [早期审美演进反面对照样本] 保留供第七卷病理切片对照参考
├── 06_human_template_bank/                # 【19 套多源优胜人类原生 PPTX 净版胶囊军火库】含 capsules/*.pptx (随 Git 离线秒用) / CATALOG.md / CAPSULE_INDEX.json
├── MASTER_ROADMAP.md                      # 【置顶防失忆战略锚点】三大支柱优先级、L0-L2 渐进浮现架构与长线状态机
├── setup.ps1 / setup.sh                   # 跨平台一键初始化与插件（含内置 19 套 capsules）自动安装脚本
├── USER_HABITS_AND_SANDBOX.md             # 创作者个人哲学与战前沙盘独立侧挂本
└── WORKSPACE_STATE.md                     # AI 代理 5 秒无缝接棒总账本
```
