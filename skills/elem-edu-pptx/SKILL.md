---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or evolving PowerPoint (.pptx / .potx) decks for Elementary Education (小学教育各学科课堂互动课件、古诗水墨画卷、低段绘本闯关、说课竞赛、五年制小教教研汇报与高信息密度毕业答辩) or any high-aesthetic Chinese presentation requiring native animations, rich transitions, zero AI clutter, and authentic Microsoft PowerPoint verification.
---

# 小学教育顶配 PPT 进化体系 (`elem-edu-pptx` v3.5 · 六大流派全满贯持久战版)

> 沉淀自 **25 节高收藏比 B 站实战教程 4K 单图音画拆解**、**33 个零死链外部素材源与 15,486 个本地矢量管线**、**70 项 XSD + 24fps 微软原厂 OOXML 动态探针**，以及 **10 套（含第二/三阶段 6 大门派全满贯 36 页全 `CLEAN`）真机多轮打磨闭环**。
> 核心哲学：**70% 稳态美学骨架 + 30% 因题赋形独创留白** ｜ **零无意识废小字** ｜ **一句话丝滑复合动效与正误互动** ｜ **子代理单图隔离审阅永不变蠢**。

---

## 一、按需加载模块卡（动笔前只翻对应卡片，严禁盲猜或死套单一模板！）

1. **流派选型与重内容（`110–180 字/页`）稳态构图**：必读 `references/ARCHETYPES_AND_DENSE.md`
   - 涵盖 **6 大视觉流派**（① 低段绘本童话与粉笔黑板流；② 东方水墨连绵长卷与古籍流；③ 数学理性几何推演流；④ 科学博物探究闯关流；⑤ 师范竞赛双导航说课流；⑥ 高密度学术教研与答辩流）及 **4 大重内容不崩盘构图武器**。
   - **反八股铁律**：严禁把所有课件锁死成“浅米底 + 左上角棕色圆角胶囊”！每次必须围绕具体课题设计 **30% 独创巧思位**（如荷叶水珠关卡标、朱砂金石方印、连绵山水跨页卷轴、直尺游标顶轴、课文意象演进目录）。
2. **底材金库、光学镂空蒙版与零白底矢量插画管线**：必读 `references/RESOURCE_AND_VAULT_GUIDE.md`
   - 告别单一“临场 AI 生图硬抠白底”！优先通过 `scripts/vault_helper.js` 秒调 `03_asset_vault` 常驻 1080p 肌理（宣纸/山水卷/水彩纸/护眼黑板/点阵纸/晨光弥散）、标准田字格/米字格/四线三格、**一行生成 1080p 光学聚光灯镂空遮罩 (`buildSpotlightMask`) 与巨字镂空画窗 (`buildKnockoutTextMask`)**、本地 `15,486` 个绘本彩绘与异色双染 `Phosphor duotone` 图标，以及云端免 Key `Iconify 20万+` 与 `unDraw` 师生场景自动换色透明插画。
3. **一句话丝滑原生动画、路径位移、原位退场与正误双反馈互动题**：必读 `references/MOTION_AND_TRANSITIONS.md`
   - 调用 `scripts/ppt_motion_kit.py` v3.5 一行注入 `23` 种切换（`morph`、`push_left/up`、`page_curl`、`curtains`、`blinds_vert/horz`、`ripple` 等）+ `24` 种动效预设（含 `65%–70%` 阻尼上浮/飞入、擦除生长、**单页阻尼路径移动 `move_by`**、**精确角度旋转 `spin`**、**脉冲呼吸 `scale_pop`**、**原位退场换新 `fade_out`**）+ 单击错峰级联 `cascade` + **希沃触屏防误翻页锁 `lock_click`** + **点错摇晃/点对放大揭晓的一句话 `quiz` 答题器**。

---

## 二、根治“AI 无意识小字病”的正向契约与四把物理断头台

画布上**只准保留 5 类有真实教学/汇报增量的文字**（极简中文路标、核心命题主标、扫视支点大词、精炼原典/机制短句、真实数据溯源），所有导入串场、朗读提示、点击操作引导 **100% 沉入 `slide.addNotes()`**。`scripts/render_and_audit.py` v3.0 已实装四把物理断头台自动判 `FAIL`：
1. **`MICRO_TEXT_CLUTTER`（微字碎屑断头台）**：课堂课件任何 `< 20pt`（一年级建议 `≥ 24pt`）、说课与重内容汇报任何 `< 14pt` 的蚂蚁小字一律报错拦截。
2. **`DECORATIVE_ENGLISH_TAG`（伪洋气英文眉标/底标断头台）**：非英语学科严禁塞 `TEXTBOOK`、`PRECISION`、`PRIMARY RESEARCH 2026` 等凑槽位全大写英文标签。
3. **`UI_PROMPT_NOISE`（把老师当透明人的交互废话断头台）**：上屏严禁出现 `点我揭晓`、`点击卡片`、`请点击` 等操作提示词。
4. **`AI_META_SELF_BRAG`（自嗨邀功与假脚注断头台）**：严禁把提示词写成屏幕小字（如 `轻松写意汇报范式`、`配套真机实景`），严禁无中生有编造 `某小学 480 份问卷` 假样本脚注。

---

## 三、四步标准生产 + 子代理单图隔离审图闭环（保护主脑永不变蠢）

1. **定流派与净屏文字清单**：选定视觉流派与 30% 独创载体，剃净一切无增量小字，规划跨页动效与 `Notes` 逐字稿。
2. **代码构建 `.pptx` + 一句话注入丝滑动效**：
   - 使用工作区（默认 `~/.gemini/antigravity/scratch/elem-edu-pptx-lab` 或克隆仓库目录）的 `pptxgenjs` + `scripts/vault_helper.js` 生成原生 `.pptx`，结尾一行调用 `scripts/ppt_motion_kit.py --spec-file` 注入切换、级联动画与触发器。
   - 若安装了 `office-docs` 插件，运行其 `pptx/scripts/office/validate.py` 确保 `All validations PASSED!`。
3. **派独立子代理（Subagent）执行真机 4K 静态 + 24fps 动态连拍双审（主对话禁读渲染图！）**：
   ```bash
   python "<本技能目录>/scripts/render_and_audit.py" "<deck.pptx>" --mode classroom --check-motion
   # 说课用 --mode defense；110~180字重内容汇报用 --mode dense_report
   ```
   - 由子代理在隔离上下文里**仅读取合成好的单张 `contact_sheet.jpg`（4K 全览）与单张 `motion_filmstrip.jpg`（24fps 动画连拍条）**，严查孤字折行、对位偏差、断头台告警与动画流畅度。
4. **强制 v1 → v2 打磨至全 `CLEAN` 并清理散图**：根治所有视觉瑕疵重跑复核直至全页 `CLEAN`，删除临时 `slide_*.png` 只留拼图总览与成品 `.pptx`。

---

## 四、真机实测持续进化错题本（11 条黄金避坑铁律）

- **触发器单对象合一**：触发按钮必用 `addText(..., { shape: pres.ShapeType.roundRect, objectName: "Btn_1" })` 单对象合并，禁矩形叠独立文本框拦截点击。
- **Morph 对象禁叠进入动画**：跨页同名 `!!id` 对象在下一页严禁再绑进入动画（否则初始隐藏会破坏 Morph 插值）；跨页顶栏导航/关卡印章 100% 零进入动画。
- **擦除动画方向反转铁律**：元素滤镜 `filter="wipe(left)"` 视觉上是**从左向右生长**（已封装为直观别名 `wipe_ltr`）；柱图从下向上拔高必用 `wipe_btt`（底层 `wipe(down)`）。
- **3D 翻书与 `afterEffect` 规范**：双页卷曲翻页位于 `p15:prstTrans prst="pageCurlDouble"`（仅限左右对称版式）；`afterEffect` 依赖第 2 层波容器累积毫秒延迟，禁写 `<p:tn>`（`ppt_motion_kit.py` 已全自动编译）。
- **四线三格拼音基线校准**：Windows 字体框自带顶部行高内边距，搭配 `pinyin_four_lines.png` 时需将拼音文本框顶边相对格顶微下移约 `0.10"`，使中格韵母精准坐落第 2–3 线间。
- **`pptxgenjs` 4 元组 `margin` 顺序陷阱**：`margin: [a, b, c, d]` 映射 OOXML 的 **`[left, right, bottom, top]`**（非 CSS 顺序）！透明表格单元格必写 `fill: { color: "FFFFFF", transparency: 100 }`。
- **跨页连绵推入画卷无缝切分**：制作 `push_left` 横向山水长卷时，先在 `3840px` 双倍宽统一 SVG 坐标系内绘制连续贝塞尔曲线，再在 `x=1920` 精准裁切为左右两卷，实现 100% 亚像素无缝拼接。
- **数学内角扇形禁旋转内置 `pie`**：用 SVG / PIL 超采样渲染字永远正立的精确角度透明扇形 PNG，再配 `!!Angle1..3` 原生 Morph 飞下拼成 `180°` 平角。
