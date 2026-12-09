# `elem-edu-pptx` — 高审美与小学教育 PPT 原生创作插件、去 AI 味提示词注入与 108 站创新引擎 (v6.0)

> **标准 Antigravity 插件 (`plugin.json` + 智能提示词注入 `hooks.json` + 常驻美学规则 `rules/AGENTS.md` + 毒舌审图官 `agents/ppt-taste-critic.md` + 双核心技能) · 100% 原生可编辑 `.pptx`**
> 彻底告别“假莫奈商务深绿块、AI 生造八股造词、顶栏/角落猎奇小字、一张图嚼六遍、顶线+左字右图+圆角框炒冷饭”！内置**真·莫奈外光派多色空气弥散光学、人类松弛感文案五律、12 大新一代非套路视觉与交互招式、108 站零死链全品类资源图谱**。兼容 **Google Antigravity（原生插件）、Claude Code、Codex、Cursor、Gemini CLI**。

---

## ✨ 四大核心竞争力（为什么它不会越练越蠢？）

1. **两级分层知识架构 + 单张 4K 拼图子代理隔离审阅（主脑永不变蠢）**
   - **实战轻量化**：日常做 PPT 只按需加载 `skills/elem-edu-pptx/` 下百行 `SKILL.md` 与 5 张高浓缩模块卡（总计 `< 40 KB`）；底层 OOXML 规范、12 栏精确坐标与全科教学法沉淀于 [`01_knowledge_base/`](./01_knowledge_base/INDEX.md) 四大专题百科卷按需溯源。
   - **零视觉污染**：看视频学课（`watch_video.py`）与真机渲染质检（`render_and_audit.py`）一律将多页静态画面与 24fps 动态过程合成为**单张 4K 大图（`atlas_4k.jpg` / `contact_sheet.jpg` / `motion_filmstrip.jpg`）**，交由独立子代理阅片即焚，主对话始终 `0` 散图堆积。
2. **十大差异化殿堂流派 & 单页 `110–180 字` 重内容稳态排版**
   - 彻底告别千篇一律的“浅米底 + 左上角棕色胶囊”与廉价塑料卡片：涵盖**低段水彩绘本与护眼粉笔黑板**、**古诗青绿连绵推卷与 3D 翻书**、**数学阻尼路径与正误摇晃闯关**、**科学巨字镂空与聚光放大镜变焦**、**英语灵动胶囊与磁吸拼读/180° 翻转闪卡/词块交叉换位**、**道法班会微信冲突气泡与手摸刮刮卡/抛物线投递**、**博物馆真迹余弦无痕融图与裸眼 3D 视差**、**发布会里程表滚动数字与哑铃图/华夫饼育人叙事**、**国赛随课赋色画中画双轨说课**、**高密度学术教研与毕业答辩**。
3. **一句话丝滑原生动效与免插件微交互引擎 (`ppt_motion_kit.py` v5.0)**
   - 100% 微软原厂 OOXML（零第三方插件依赖），一行 JSON 注入 **23 种版式物理绑定切换**（`morph`、`push_left`、`page_curl` 3D 双页翻书、`curtains` 拉幕、`blinds_vert`、`ripple` 等）+ **27 种带 `65%–70%` 阻尼缓动的动效预设**（`float_up`、`wipe_ltr/btt`、`move_by`、三次贝塞尔抛物线 `arc_by`、`spin`、`scale_pop`、原位退场纠错）+ **`cascade` 单击错峰级联** + **`quiz` / `scratch_cards` / `flip_cards` / `lock_click` 希沃防误翻锁**。
4. **反无意识废小字四把物理断头台 & 万级零白底矢量资产金库 (`vault_helper.js` v5.0)**
   - 代码级自动猎杀微字碎屑（课堂 `< 20pt` / 说课答辩 `< 14pt`）、伪洋气全大写英文装饰 Tag、上屏“点我”提示词与 AI 自嗨假样本脚注。
   - 本地秒调 **6 套 1080p 设计师底材**、**7 套标准教学格线**（田字格/米字格/拼音格/红基准英语四线格/朱砂印）、**`15,486` 个离线绘本彩绘与异色双染 `Phosphor duotone` 图标**；免 Key 直拉 **`Iconify` 20万+ 彩绘**、**`unDraw` 自动换色师生插画**与 **维基共享 / 芝加哥艺术馆 / 克利夫兰博物馆 / NASA 四大公版真迹库**；内置 **`extractPaletteFromImage` 任意莫奈名画/主题图 30ms 智能抽色** 与 **`ppt_to_video.py` 高级 PPT 一键转 1080p/4K 视频引擎**，并配套 **本机实测零死链的 108 站全品类资源与创意 PPT 总图谱**。

---

## 🗺️ 第一次接触怎么干？（端到端制作、找资源、插组件与选动画总导航）

不知道拿到一段文字从哪下手、什么情况该插入什么组件或去哪找资源？直接按这份 **6 步作战总图** 走（完整手册见 [`01_knowledge_base/05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md`](./01_knowledge_base/05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md)）：

1. **前 45 秒立两把尺子**：选定流派（见 [`ARCHETYPES_AND_DENSE.md`](./skills/elem-edu-pptx/references/ARCHETYPES_AND_DENSE.md)），锁定 **1 主色 + 明度深浅 2 阶** 与 12 栏统一安全版心。
2. **文案手术与高低密度波浪**：口语串场沉入 `Notes`；低密度页（`<25字`）走**余弦融边大图 + 极化大字/镂空窗**；中密度页（`30–95字`）走**语义转 5 大母版式（拦腰/环绕/纵切分割/去线对比表/去色图墙）**；高密度页（`110–180字`）走**4–6 字有色扫视锚点 + 四大无粗框稳态武器**，全篇松紧交替起伏。
3. **什么情境插入什么东西？**：查 **16 类组件精准触发矩阵**（[`WORKFLOW_AND_INSERTION_MATRIX.md`](./skills/elem-edu-pptx/references/WORKFLOW_AND_INSERTION_MATRIX.md)）——生字拼音插标准格线、全景讲细节插聚光放大镜、儿童手迹/矿物取色插手工撕纸卡、前后测插《经济学人》哑铃图、个体覆盖插华夫饼阵、课堂重难点插手摸刮刮卡/180°翻转闪卡/正误微震答题器。
4. **缺什么资源或创意灵感去哪找？**：优先调 `vault_helper.js` 离线万级矢量、4 大公版免 Key API 与 30ms 名画智能抽色；外部寻宝直查 **108 站零死链图谱**（[`03_asset_vault/RESOURCE_ATLAS.md`](./03_asset_vault/RESOURCE_ATLAS.md)）与 **10 大创意 PPT 原型集**（[`06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md`](./01_knowledge_base/06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md)）。
5. **有哪些动画可用、何时不加？**：封面/导航/金句页 `0` 点击动画；同源推演用 `Morph`；1 带 N 并列必用 `cascade` 单击重叠级联；课堂互动页必开 `lock_click: true`（详见 [`MOTION_AND_TRANSITIONS.md`](./skills/elem-edu-pptx/references/MOTION_AND_TRANSITIONS.md)）。
6. **原厂校验与 4K 单图双审**：跑 `validate.py` + `render_and_audit.py --check-motion`，四把反废小字断头台全 `CLEAN` 出片。

---

## 🚀 在任何电脑上 15 秒一键启用

### 前置环境
- **Node.js** `18+`（推荐 `20+`）与 **Python** `3.10+`
- *可选增强*：Windows 安装 Microsoft PowerPoint 可解锁原厂 COM 1:1 渲染与 24fps 视频胶片导出（macOS / Linux 自动无头降级至 LibreOffice 或纯 OOXML 断头台体检）；安装 `ffmpeg` + `yt-dlp` 可解锁教学视频 4K 单图精读引擎。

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

运行 `setup` 后会自动安装依赖、生成高清底材与教学格线金库，并将整套 **`elem-edu-pptx` v6.0 标准插件**（含 `PreInvocation` 智能破局提示词注入钩子、常驻美学规则、毒舌审图子代理与双技能包）自动安装到 `~/.gemini/config/plugins/elem-edu-pptx`（同时兼容同步 `.agents/skills` 与 `.claude/skills`）。打开 AI 对话一旦提及 PPT/课件/说课/答辩，插件即自动注入去 AI 味与非套路破局提示词胶囊！

---

## 📂 仓库架构全景图（v6.0 标准插件化 & 七卷百科定版）

```text
elem-edu-pptx/
├── plugin.json                            # 【Antigravity 标准插件清单】名称、徽标与 3 条启发式启动提示词
├── hooks.json & hooks/inject_ppt_craft.py # 【智能提示词注入钩子】检测到 PPT 任务时毫秒级注入去 AI 味与破套路创意胶囊（日常对话 0 Token）
├── rules/AGENTS.md                        # 【常驻轻量美学灵魂】反八股造词、反猎奇角落小字、真色彩学与一页一景准则
├── agents/ppt-taste-critic.md             # 【专属毒舌审美子代理】只读 4K 拼图，专杀 AI 造词腔、单图偷懒复用与圆角框炒冷饭
├── assets/logo.svg                        # 插件高清矢量徽标
├── skills/                                # 【第一级：AI 极速实战技能包（代码唯一真源）】
│   ├── elem-edu-pptx/
│   │   ├── SKILL.md                       # 56 行极简弹性主提示词（主线极简 + 支线自由 + 留足主观能动性）
│   │   ├── references/                    # 6 张按需轻量卡（端到端流程与插入矩阵/流派/视差栅格/跨界UI/动效/金库）
│   │   └── scripts/                       # 唯一真源：ppt_motion_kit.py / vault_helper.js / render_and_audit.py / ppt_to_video.py
│   └── video-deep-learner/                # 教学视频在线字幕 + RTX GPU 听写 + 4K 单图合成精读技能包
├── 01_knowledge_base/                     # 【第二级：深度教研与底层工程溯源百科库（七大专题卷）】
│   ├── INDEX.md                           # 两级阅读协议与知识全景导航
│   ├── 01_LAYOUT_GRIDS_AND_PALETTES.md    # 第一卷：写意少字美学、瑞士 12 栏母网格、重内容构图与 8 套 WCAG 色盘
│   ├── 02_CINEMATIC_VISUALS_AND_DATA_STORY.md # 第二卷：裸眼 3D 视差、里程表滚动数字、名画余弦融图与经济学人图表
│   ├── 03_OOXML_MOTION_AND_ENGINE_SPEC.md # 第三卷：PowerPoint 16.0 切换、阻尼路径与触发器 OOXML 底层标定手册
│   ├── 04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md   # 第四卷：“7丢8拿”跨界 UI 宪章与小学全学科课堂互动 Playbook
│   ├── 05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md # 第五卷：端到端制作总流程、高低密度变形与 16 类情境插入全景指南
│   ├── 06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md     # 第六卷：封面章节大字气场、紧密信息提炼、10大创意原型与PPT转视频
│   └── 07_TRUE_MONET_HUMAN_COPY_AND_NEXTGEN_MOVES.md # 第七卷：真莫奈外光色彩光学、去AI味人话解剖与12大新一代非套路创新招式
├── 02_engine_and_tools/                   # 本地金库构建器 build_asset_vault.js + 指向 skills/ 真源的轻量兼容转发壳
├── 03_asset_vault/                        # 108 站全品类零死链“资源与创意 PPT 大户”地图 RESOURCE_ATLAS.md + 本地底材/格线
├── 04_style_archetypes/                   # 【十大殿堂流派 60 页全 CLEAN 真机标杆（源码 + 动效 JSON + .pptx + 4K/24fps 总览）】
│   ├── BENCHMARK_CATALOG.md               # 十套标杆特技定位与代码复用速查表
│   ├── Archetype_A_Dongting_Scroll/              # [语文古诗流] 四年级《望洞庭》3840px 青绿山水无缝推卷 + 3D 古籍翻书
│   ├── Archetype_B_FrogPoetry_Storybook/         # [低段绘本流] 一年级《青蛙写诗》剧场拉幕 + 象形标点 Morph + 护眼粉笔黑板
│   ├── Archetype_C_Dense_Academic_Defense/       # [重内容答辩流] 五年制小教毕业答辩（单页 165 字稳态排版 + 百叶窗 + 破框柱图）
│   ├── Archetype_D_Math_Motion_Encounter/        # [数学动态流] 五年级《相遇问题》双车阻尼路径相向汇合 + 原位纠错 + 正误摇晃题
│   ├── Archetype_E_Science_Map_Expedition/       # [科学博物流] 四年级《植物茎叶运输网》巨字镂空画窗 + 聚光灯放大镜 2.1x 变焦
│   ├── Archetype_F_Championship_Shuoke_DualLink/ # [国赛说课流] 特等奖《望洞庭》随课赋色 + 32:9 真课件画中画微投影双轨说课
│   ├── Archetype_G_English_UI_Phonics/           # [英语灵动UI流] 三年级《Animal Friends》灵动胶囊 + 磁吸拼读 + 180°闪卡 + 词块交叉换位
│   ├── Archetype_H_Moral_Bento_ClassMeeting/     # [道法班会UI流] 四年级《白色污染瘦身记》微信冲突气泡 + 手摸刮刮卡 + 抛物线分类箱
│   ├── Archetype_I_Qianli_Jiangshan_Art/         # [博物馆美育流] 五年级《千里江山》北宋真迹余弦无痕融图 + 三层裸眼 3D 视差 + 撕纸色卡
│   └── Archetype_J_Keynote_Data_Storytelling/    # [发布会育人流] 班主任成长图谱（018->486 里程表滚轮 + 经济学人哑铃图 + 45人华夫饼阵）
├── 05_showcase_decks/                     # 【12 页全栈技术力旗舰示范大作】
│   └── Monet_Light_And_Writing_12P/       # 五年级写景×美育《留住那一秒的光影流动》（莫奈真迹取色融底 + 4大封面章节巨字范式 + 全栈交互）
├── setup.ps1 / setup.sh                   # Windows / macOS / Linux 一键初始化与技能自动挂载脚本
├── USER_HABITS_AND_SANDBOX.md             # 独立侧挂本：双视角战前沙盘协议与创作者个人习惯养成槽（正式实战按需启用）
└── WORKSPACE_STATE.md                     # AI 代理 5 秒无缝接棒总账本
```
