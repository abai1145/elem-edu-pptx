# 小学教育与高审美 PPT 持久战工作区总账 (`WORKSPACE_STATE.md` · v6.0 标准插件化与非套路破局版)

> **工作区定位**：跨平台公开云端插件仓库 `https://github.com/abai1145/elem-edu-pptx` 与本地持久战基地。
> **联动全局插件**：`~/.gemini/config/plugins/elem-edu-pptx` (`v6.0`，含 `plugin.json`、`rules/AGENTS.md` 常驻美学规则、`hooks.json` 智能破局提示词注入钩子、`agents/ppt-taste-critic.md` 毒舌审图官及 `elem-edu-pptx` / `video-deep-learner` 双技能包，全仓 `0` 个人用户名硬编码）。
> **5 秒接棒铁律**：任何新对话接手本工程时，**只需先读本文件 + `skills/elem-edu-pptx/SKILL.md`**，按需挑选 `references/` 下 1–2 张轻量模块卡即可开工；**严禁在主对话直接读取大批历史散图或一次性吞入全部百科长文**（一切看视频与真机审图一律派独立轻快子代理仅读合成好的单张 4K 拼图 `atlas_4k.jpg` / `contact_sheet.jpg` / `motion_filmstrip.jpg`）。

---

## 一、五层标准目录与单一真源规范

1. **`skills/` —— AI 极速实战技能包（核心脚本唯一真源 Single Source of Truth）**
   - `elem-edu-pptx/SKILL.md`：百行主脑路由 + 反无意识小字四把断头台 + 14 条真机避坑铁律。
   - `elem-edu-pptx/references/`（6 张轻量模块卡）：
     - `WORKFLOW_AND_INSERTION_MATRIX.md`（端到端 6 步制作总流 + 高低密度变形 + 16 类组件/资源/动画情境触发总表）
     - `ARCHETYPES_AND_DENSE.md`（10 大殿堂流派选型矩阵 + 单页 `110–180 字` 四大稳态构图）
     - `STUDIO_MASTERY_AND_CHARTS.md`（瑞士 12 栏母网格 + Z 轴穿插 + `1:2.2:4.0` 裸眼 3D 视差 + 里程表滚动数字 + 8 套 WCAG 色盘 + 高阶图表降噪）
     - `UI_MICROINTERACTIONS_AND_FILTER.md`（“超过必丢” 7 条红线 + “创新必拿” 8 套跨界 UI 微交互）
     - `MOTION_AND_TRANSITIONS.md`（`ppt_motion_kit.py` v5.0 23 种切换 + 27 种阻尼/路径预设 + `quiz` / `scratch_cards` / `flip_cards` / `lock_click`）
     - `RESOURCE_AND_VAULT_GUIDE.md`（`vault_helper.js` v5.0 离线 15,486 矢量、在线免 Key 插画/公版名画、余弦融边、撕纸卡与数据图表 API）
   - `elem-edu-pptx/scripts/` & `video-deep-learner/scripts/`：**所有自动化脚本的唯一真源**（禁止在别处复制维护第二份实体代码）。

2. **`01_knowledge_base/` —— 深度教研与底层工程溯源百科库（替代原杂乱批次 `01_bili_digest`）**
   - `INDEX.md`：两级阅读协议与全景索引。
   - `01_LAYOUT_GRIDS_AND_PALETTES.md`：写意少字美学、12 栏精确英寸坐标表、重内容构图与 8 套 WCAG 实算色盘大全。
   - `02_CINEMATIC_VISUALS_AND_DATA_STORY.md`：电影级裸眼 3D 视差、里程表滚动数字公式、博物馆古画裁边余弦融图与《经济学人》数据叙事。
   - `03_OOXML_MOTION_AND_ENGINE_SPEC.md`：PowerPoint 16.0 原生切换、阻尼缓动、三次贝塞尔路径与多分支触发器 70 项 OOXML XSD 权威标定手册。
   - `04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md`：“7 丢 8 拿”跨界 UI 宪章与国内外一线平台小学全学科互动教学法 Playbook。
   - `05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md`：端到端制作总流程、博主亲授改稿 5 步思考链与 16 类情境插入全景指南。
   - `06_COVER_TYPOGRAPHY_CREATIVE_AND_VIDEO.md`：封面与章节大字破局 6 技法、紧密信息提炼、10 大创意 PPT 原型、精选有声大课直达清单与高级 PPT 转高清视频全书。
   - `07_TRUE_MONET_HUMAN_COPY_AND_NEXTGEN_MOVES.md`：真·莫奈外光派色彩光学（4 套多色光晕弥散配方 + 紫罗兰有色阴影）、去 AI 味人话文案解剖（8 类恶习处刑 + 5 条黄金律 + 一页一景五源配额）与 12 大新一代非套路创新招式全书。

3. **`02_engine_and_tools/` —— 金库初始化器与向后兼容转发层**
   - `build_asset_vault.js`：一键生成并视觉无损量化本地 1080p 常驻底材与标准教学格线。
   - `vault_helper.js` / `ppt_motion_kit.py` / `render_and_audit.py` / `ppt_to_video.py` / `watch_video.py`：均为 10 行以内的轻量兼容转发壳，自动指向 `skills/*/scripts/` 真源。

4. **`03_asset_vault/` —— 常驻小教高审美资产金库与 108 站创意资源大户**
   - `RESOURCE_ATLAS.md`：本机 HTTP 实测核验零死链的 **108 个全品类国内外资源与创意成品 PPT 站点全图**（含优质 `.pptx` 成品库如 `SlidesMania` / `PresentationGO` / `Showeet`、创意展厅、名画取色博物馆、官方标准中国地图、甲骨文字源、免费商用字体、免抠实物与 3D 图标、课堂音效）+ 4 大免 Key 公版图像直拉 + `extractPaletteFromImage` 30ms 智能取色管线。
   - `textures/`（6 套 1080p 底材）、`edu_vectors/`（7 套标准格线与印章）、`icons/`（按需渲染缓存目录，受 `.gitignore` 保护不污染云端）。

5. **`04_style_archetypes/` & `05_showcase_decks/` —— 十大流派样板间与 12 页全栈旗舰大作**
   - `04_style_archetypes/`：详见 [`BENCHMARK_CATALOG.md`](./04_style_archetypes/BENCHMARK_CATALOG.md)，完整覆盖 `Archetype_A` 至 `Archetype_J`（60 页全 `CLEAN`）。
   - `05_showcase_decks/Monet_Light_And_Writing_12P/`：12 页全栈技术力旗舰大作《留住那一秒的光影流动：从莫奈名画破译写景动态描写》（集齐莫奈真迹取色与余弦融边、4 种封面/章节巨字设计范式、美术馆走廊漫游、光学聚光放大镜、无竖线深色胜出行高密度表、180°翻转闪卡、手摸刮刮卡、正误微震答题器、撕纸学生手迹红圈批注与《经济学人》哑铃图）。

6. **`USER_HABITS_AND_SANDBOX.md` —— 战前沙盘与创作者个人习惯独立侧挂本**
   - 置于主流程一侧，前期军火筹备阶段静置；正式课题动工后用于双视角观点碰撞与持续累积创作者个人审美偏好。

---

## 二、持续进化维护纪律

1. **改代码只改一处**：更新动效、质检或金库函数时，只编辑 `skills/*/scripts/` 下的唯一真源，修改后运行 `setup.ps1`（或 `setup.sh`）同步至全局技能挂载目录。
2. **新知识入卷不建 `batch`**：后续吸收的新教程或跨界新招式，提纯后直接增补进 `skills/elem-edu-pptx/references/` 对应速查卡与 `01_knowledge_base/` 四大专卷之一，严禁再新建 `batch6_*`、`phase3_*` 等过程态草稿文件夹。
3. **上云前必跑三检**：① `validate.py` 校验 OOXML 零错误；② 单套 `.pptx` 体积控制在 `0.4–5.0 MB` 以内（无未压缩巨图与野生缓存漏网）；③ 全仓检索本地个人用户名与硬编码绝对路径泄露数为 `0`。
