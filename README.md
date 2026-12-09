# `elem-edu-pptx` — 小学教育殿堂级 PPT 原生构建、裸眼 3D 视差、跨界 UI 微交互与自我进化工作流 (v4.5)

> **随处拉取 · 一键挂载 · 100% 原生可编辑 `.pptx` · 零 AI 废小字 · 十大殿堂流派 60 页全 `CLEAN` 真机验证**
> 博采 **242 万播放电影级裸眼 3D 视差、Apple 发布会里程表滚动数字 & Dynamic Island 灵动胶囊、瑞士 12 栏编辑部网格、8 套 WCAG 矿物色盘、《经济学人》哑铃图降噪** 以及 **国家中小学智慧教育平台、希沃 EN5、Wordwall、Twinkl Go!** 精髓（严守**“超过的就丢弃，创新点就拿走”**准则），覆盖小学教育全学科与高阶汇报全场景。兼容 **Google Antigravity、Claude Code、Codex、Cursor、Gemini CLI**。

---

## ✨ 为什么需要这套工作流？

传统 AI 生成 PPT 常有四大顽疾：**满页堆字或廉价塑料卡片味**、**无意识偷塞 `10pt` 假英文标签与“点我揭晓”废话小字**、**只会生硬淡入或手搓几百行易报错的动画 XML**、**读几十张参考图后上下文膨胀变傻**。

本仓库通过 **23 节高收藏比 B 站实战课蒸馏 + 70 项 OOXML XSD 与 24fps 真机视频标定**，把经验直接沉淀为**模块化路由决策卡 + 三大自动化代码引擎**：

1. **6 大差异化流派 & 重内容稳态排版（70% 骨架 + 30% 因题赋形独创留白）**
   - 彻底告别千篇一律的“米黄底 + 左上角棕色胶囊”：内置**童趣绘本与护眼粉笔黑板流**、**东方水墨连绵长卷与宋刻古籍流**、**数学理性几何推演流**、**科学博物探究闯关流**、**师范竞赛双导航说课流**、**单页 `115–180 字` 高密度学术教研与毕业答辩稳态流**。
2. **一句话丝滑原生动画与页面切换引擎 (`ppt_motion_kit.py` v3.0)**
   - 无需任何第三方 PPT 插件，一行 JSON 注入 **23 种版式物理绑定切换**（`morph` 平滑变形、`push_left/up` 连绵画卷推入、`page_curl` 3D 双页立体翻书、`curtains` 剧场拉幕、`blinds_vert/horz` 百叶窗、`ripple` 湖面涟漪等）+ **14 种带 `65%–70%` 阻尼减速缓动（SmoothEnd）的进场动画**（`float_up` 温和上浮、`wipe_ltr/btt` 擦除生长、`zoom_in`、`fly_bottom`）+ **单击流式错峰级联 (`cascade`)** + **任意顺序课堂点击触发器 (`triggers`)**。
3. **零白底万级矢量染色 & 常驻小教资产金库 (`vault_helper.js` v2.0)**
   - 本地离线秒调 **6 套 1080p 设计师级底材**（纤维宣纸、青黛水墨长卷、绘本水彩纸、护眼墨绿粉尘黑板、点阵手账纸、晨光弥散底）、**7 套标准教学格线**（红/墨田字格、红米字格、汉语拼音四线三格、英语四线格、朱砂方印、飞白笔触）、**`15,486` 个离线绘本彩绘与异色双染 `Phosphor duotone` 教学图标（`4ms` 渲染 300DPI 透明 PNG）**；联网免 Key 秒拉 **`Iconify` 20万+ 彩绘**与 **`unDraw` 师生教学场景自动换色插画**，并附 **33 个实测零死链外部素材源地图**。
4. **反无意识小字四把物理断头台 & 单张 4K 拼图 / 24fps 动画胶片隔离质检 (`render_and_audit.py` v3.0)**
   - 自动猎杀微字碎屑（课堂 `<20pt` / 汇报 `<14pt`）、伪洋气全大写英文 Tag、上屏“点我”提示词与 AI 自嗨假脚注；将整套静态页与 24fps 动态过程分别合成为**单张 4K 大图 (`contact_sheet.jpg` & `motion_filmstrip.jpg`)** 交由子代理隔离审阅，主模型永远零图片堆积。

---

## 🚀 在任何新电脑上 15 秒一键启用

### 前置环境
- **Node.js** `18+`（推荐 `20+`）与 **Python** `3.10+`
- *可选增强*：Windows 安装 Microsoft PowerPoint 可解锁原厂 COM 1:1 渲染与 24fps 视频胶片导出（macOS / Linux 自动无头降级至 LibreOffice 或纯 OOXML 断头台体检）；安装 `ffmpeg` + `yt-dlp` 可解锁 B 站教程 4K 单图精读引擎。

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

运行 `setup` 后会自动装好依赖、生成全套高清底材与田字格金库，并将 `elem-edu-pptx` 与 `video-deep-learner` 技能自动挂载到 `~/.gemini/config/skills`、`~/.agents/skills`（及 `~/.claude/skills`），打开 AI 对话直接说**“帮我做一份三年级《荷花》公开课互动课件”**或**“做一份小学教育毕业答辩 PPT”**即可自动触发！

---

## 📂 仓库架构导航

```text
elem-edu-pptx/
├── skills/
│   ├── elem-edu-pptx/                 # 核心 PPT 技能包（SKILL.md 主脑路由 + references 三张模块卡 + scripts）
│   └── video-deep-learner/            # B站/教学视频 4K 单图合成精读技能包
├── 01_bili_digest/                    # 23 节高赞 PPT/公开课实战教程蒸馏知识库（版式、动效 OOXML、重内容排版）
├── 02_engine_and_tools/               # 核心引擎源码（ppt_motion_kit.py / render_and_audit.py / vault_helper.js）
├── 03_asset_vault/                    # 33 站外部零死链素材地图 RESOURCE_ATLAS.md 及本地生成的高清底材/格线仓
├── 04_style_archetypes/
│   └── phase2_benchmarks/             # 10 大殿堂流派全满贯真机标杆（60页全 CLEAN，含完整源码、动画 JSON、成品 .pptx 与 4K/24fps 预览）
│       ├── Archetype_A_Dongting_Scroll/              # [语文古诗流] 四年级《望洞庭》青绿山水连绵推入长卷 + 3D古籍翻书课
│       ├── Archetype_B_FrogPoetry_Storybook/         # [低段绘本流] 一年级《青蛙写诗》剧场拉幕 + 象形标点Morph + 护眼粉笔黑板课
│       ├── Archetype_C_Dense_Academic_Defense/       # [重内容答辩流] 五年制小教毕业答辩（单页165字稳态排版 + 百叶窗 + 破框柱图）
│       ├── Archetype_D_Math_Motion_Encounter/        # [数学动态流] 五年级《相遇问题》双车单页阻尼路径相遇 + 原位纠错 + 正误摇晃闯关题
│       ├── Archetype_E_Science_Map_Expedition/       # [科学博物流] 四年级《植物茎叶运输网》巨字镂空窗 + 聚光灯放大镜 2.1x 变焦巡航
│       ├── Archetype_F_Championship_Shuoke_DualLink/ # [国赛说课流] 特等奖级《望洞庭》10分钟随课赋色 + 32:9真课件画中画双轨联动说课
│       ├── Archetype_G_English_UI_Phonics/           # [英语灵动UI流] 三年级《Animal Friends》灵动胶囊 + 磁吸拼读 + 180°翻转闪卡 + 词块交叉换位语法
│       ├── Archetype_H_Moral_Bento_ClassMeeting/     # [道法班会UI流] 四年级《白色污染瘦身记》家庭微信冲突气泡 + 手摸刮刮卡 + 抛物线分类投递箱
│       ├── Archetype_I_Qianli_Jiangshan_Art/         # [博物馆美育流] 五年级《千里江山》故宫真迹无痕融图 + 三层裸眼3D视差推镜 + 手工撕纸取色卡
│       └── Archetype_J_Keynote_Data_Storytelling/    # [发布会数据叙事流] 班主任成长图谱（里程表滚动数字 018->486 + 经济学人哑铃图 + 45人华夫饼阵 + 手迹微批注）
├── setup.ps1 / setup.sh               # 跨平台一键初始化与 AI 技能自动挂载脚本
└── WORKSPACE_STATE.md                 # AI 代理 5 秒无缝接棒总账本
```
