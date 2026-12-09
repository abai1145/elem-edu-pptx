# `elem-edu-pptx` — 小学教育殿堂级 PPT 原生构建、跨界 UI 微交互与自我进化体系 (v5.0)

> **随处拉取 · 15 秒一键挂载 · 100% 原生可编辑 `.pptx` · 零 AI 废小字 · 十大殿堂流派 60 页全 `CLEAN` 真机验证**
> 秉持**“超过的就丢弃，创新点就拿走”**与**“70% 稳态骨架 + 30% 因题赋形独创留白”**设计哲学：博采 **电影级裸眼 3D 视差、Apple 发布会里程表滚动数字 & Dynamic Island 灵动胶囊、Slidev 词块换位、瑞士 12 栏编辑部网格、8 套 WCAG 矿物色盘、《经济学人》哑铃图降噪** 以及 **国家中小学智慧教育平台、希沃 EN5、Wordwall、Twinkl Go!** 课堂交互精髓，覆盖小学教育全学科与师范说课/毕业答辩全场景。兼容 **Google Antigravity、Claude Code、Codex、Cursor、Gemini CLI**。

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
   - 本地秒调 **6 套 1080p 设计师底材**、**7 套标准教学格线**（田字格/米字格/拼音格/红基准英语四线格/朱砂印）、**`15,486` 个离线绘本彩绘与异色双染 `Phosphor duotone` 图标**；免 Key 直拉 **`Iconify` 20万+ 彩绘**、**`unDraw` 自动换色师生插画**与 **`Wikimedia` 博物馆公版真迹**，内置余弦无痕融边、手工撕纸卡与三大数据叙事图表生成器。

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

运行 `setup` 后会自动安装依赖、生成高清底材与教学格线金库，并将 `elem-edu-pptx` 与 `video-deep-learner` 挂载到 `~/.gemini/config/skills`、`~/.agents/skills`（及 `~/.claude/skills`）。打开 AI 对话直接输入课题即可自动触发。

---

## 📂 仓库架构全景图（v5.0 单一真源提纯版）

```text
elem-edu-pptx/
├── skills/                                # 【第一级：AI 极速实战技能包（代码唯一真源）】
│   ├── elem-edu-pptx/
│   │   ├── SKILL.md                       # 百行主路由决策卡 + 四把断头台 + 真机避坑错题本
│   │   ├── references/                    # 5 张按需加载轻量模块卡（流派/视差栅格/跨界UI/动效/金库）
│   │   └── scripts/                       # 唯一真源引擎：ppt_motion_kit.py / vault_helper.js / render_and_audit.py
│   └── video-deep-learner/                # 教学视频在线字幕 + RTX GPU 听写 + 4K 单图合成精读技能包
├── 01_knowledge_base/                     # 【第二级：深度教研与底层工程溯源百科库】
│   ├── INDEX.md                           # 两级阅读协议与知识全景导航
│   ├── 01_LAYOUT_GRIDS_AND_PALETTES.md    # 第一卷：写意少字美学、瑞士 12 栏母网格、重内容构图与 8 套 WCAG 色盘
│   ├── 02_CINEMATIC_VISUALS_AND_DATA_STORY.md # 第二卷：裸眼 3D 视差、里程表滚动数字、名画余弦融图与经济学人图表
│   ├── 03_OOXML_MOTION_AND_ENGINE_SPEC.md # 第三卷：PowerPoint 16.0 切换、阻尼路径与触发器 OOXML 底层标定手册
│   └── 04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md   # 第四卷：“7丢8拿”跨界 UI 宪章与小学全学科课堂互动 Playbook
├── 02_engine_and_tools/                   # 本地金库构建器 build_asset_vault.js + 指向 skills/ 真源的轻量兼容转发壳
├── 03_asset_vault/                        # 33 站零死链外部素材地图 RESOURCE_ATLAS.md + 本地生成的 1080p 底材与教学格线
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
├── setup.ps1 / setup.sh                   # Windows / macOS / Linux 一键初始化与技能自动挂载脚本
└── WORKSPACE_STATE.md                     # AI 代理 5 秒无缝接棒总账本
```
