# 小学教育顶配 PPT 持久战工作区总账 (`WORKSPACE_STATE.md`)

> **工作区根路径**：`<WORKSPACE_ROOT>`
> **联动全局技能**：`~/.gemini/config/skills\elem-edu-pptx` (`v3.0`) & `video-deep-learner` (`v2.0`)
> **接棒指南**：任何新对话接手本工程时，**只需先读本文件 + `elem-edu-pptx/SKILL.md`**，5 秒掌握全部架构与资产，**严禁在主对话直接批量读取历史散图**（一切看课与审图均派独立 Gemini 4 High 子代理读单张 4K 合成拼图完成）。

---

## 一、五大标准目录地图

1. **`01_bili_digest/` —— 视频精读蒸馏归档库（累计 23 节高收藏比 B 站实战课）**
   - `BILI_DESIGN_DISTILL.md` / `batch2_*`：第一阶段 19 节公开课与写意版式蒸馏。
   - `batch3_motion/DISTILL_MOTION_OOXML.md`：高阶切换、阻尼缓动级联与 PowerPoint 16.0 原生 OOXML 70 项 XSD + 24fps 逐帧标定手册。
   - `batch3_archetypes/DISTILL_DENSE_AND_ARCHETYPES.md`：110–180 字重内容 4 大稳态构图武器、小学教育 6 大视觉流派与 5 类有效文字正向契约。
2. **`02_engine_and_tools/` —— 核心自动化引擎库（与全局技能 `scripts/` 实时同步）**
   - `watch_video.py` (`v2.0`)：在线字幕快车道 + 8 线程下载 + RTX 4090 `FunASR` + **单张 4K 图文合成大图 `atlas_4k.jpg`**（自动清理散帧与原视频）。
   - `render_and_audit.py` (`v3.0`)：PowerPoint COM 并发锁 + 4K 单图 `contact_sheet.jpg` + **四把反无意识小字物理断头台** + **`--check-motion` 24fps 真机动画连拍胶片 `motion_filmstrip.jpg`**。
   - `ppt_motion_kit.py` (`v3.0`)：**一句话丝滑原生动画与切换预设库**（23 种切换 + 14 种阻尼缓动进场 + 单击错峰级联 `cascade` + 任意顺序触发器 `triggers`）。
   - `vault_helper.js` (`v2.0`) & `build_asset_vault.js`：4ms 零白底 SVG 转 300DPI 透明 PNG 引擎（离线 `15,486` 个 Noto 绘本/Phosphor 异色双染/Lucide 图标 + 在线免 Key `Iconify 20万+` 与 `unDraw` 师生场景换色直拉）。
3. **`03_asset_vault/` —— 常驻小教高审美资产金库**
   - `textures/`：6 套 1080p 设计师级底材（`xuan_warm_paper`、`shanshui_mist_scroll`、`watercolor_storybook`、`chalkboard_eye_care`、`dotgrid_notebook`、`editorial_sunlight_mesh`）。
   - `edu_vectors/`：7 套标准教学矢量（红/墨田字格、红米字格、汉语拼音四线三格、英语四线三格、朱砂方印、水墨飞白笔触）。
   - `icons/`：本地与在线按需渲染缓存的高清零白底透明图标与插画。
   - `RESOURCE_ATLAS.md`：本机实测零死链的 **33 个国内外顶级背景、日系教科书插画（Soco-st / Loose Drawing / Irasutoya）、故宫公版古画、科学 SVG 与母版资源站全图**。
4. **`04_style_archetypes/` —— 多流派真机验证样板间**
   - `phase1_archive/`：第一阶段 4 套初始实验作品归档。
   - `phase2_benchmarks/`：**第二阶段 3 套全 `CLEAN` 满分传世标杆（含源码、动画 JSON、4K 静态总览与 24fps 动画连拍胶片）**：
     - `Archetype_A_Dongting_Scroll/`：四年级古诗《望洞庭》（连绵青绿山水 `push_left` 推入长卷 + 宋刻古籍 `page_curl` 3D 翻书 + `ripple` 涟漪 + 朱砂方印 + 红米字格）。
     - `Archetype_B_FrogPoetry_Storybook/`：一年级童话识字《青蛙写诗》（荷叶水珠关卡标 + `curtains` 剧场拉幕 + 伙伴化标点 900ms `morph` + 手绘荷叶盲盒 + `chalkboard_eye_care` 粉笔黑板擦除板书）。
     - `Archetype_C_Dense_Academic_Defense/`：五年制小教跨学科教研毕业答辩（单页 `163–170 字` 高密度 4 大稳态构图 + `blinds_vert` 百叶窗 + `wipe_btt` 破框柱图拔高 + `unDraw` 同色插画与双色图标 + 三线表 × 儿童访谈微引语）。
5. **根目录 `package.json` & `node_modules/`**：统一维护 `pptxgenjs`、`sharp`、`@resvg/resvg-js`、`lucide-static`、`@iconify-json/ph`、`@iconify-json/noto`。

---

## 二、长期持久战演进路线（未来随时可拓展方向）

- **母版库（`.potx`）沉淀**：可将已验证成熟的五大流派进一步导出为学校/个人专属徽标母版 `.potx` 存入 `03_asset_vault/templates/`。
- **更多细分学科拓展**：英语自然拼读音频联动课件、小学科学 PhET 仿真实验嵌入课件、班主任家长会/毕业典礼温情叙事流派。
- **持续喂课进化协议**：遇到任何惊艳的新 B 站教程，直接派子代理跑 `watch_video.py` 读单张 `atlas_4k.jpg`，将新构图或新动画预设合入 `references/` 与 `ppt_motion_kit.py`，保持主技能文件永远精炼百行！
