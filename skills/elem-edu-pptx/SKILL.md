---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or evolving PowerPoint (.pptx / .potx) decks for Elementary Education (小学教育各学科课堂互动课件、古诗水墨画卷、低段绘本闯关、说课竞赛、五年制小教教研汇报与高信息密度毕业答辩) or any high-aesthetic Chinese presentation requiring native animations, rich transitions, zero AI clutter, and authentic Microsoft PowerPoint verification.
---

# 小学教育顶配 PPT 进化体系 (`elem-edu-pptx` v4.0 · 跨界 UI 微交互 × 八大流派全科版)

> 沉淀自 **全网跨平台全球前沿 UI Motion（Apple Keynote Bento / Dynamic Island / Material 3 / Figma / Slidev）+ 国内外一线教育平台（国家中小学智慧教育平台 / 希沃 EN5 / Wordwall / Nearpod / Twinkl Go!）+ 25 节高赞视频拆解 + 70 项 XSD 与 24fps 视频探针 + 8 大门派 48 页全 `CLEAN` 真机打磨闭环**。
> 核心哲学：**“超过的就丢弃，创新点就拿走”** ｜ **70% 稳态骨架 + 30% 因题赋形独创留白** ｜ **零无意识废小字** ｜ **一句话丝滑 UI 级微交互** ｜ **子代理单图隔离审阅永不变蠢**。

---

## 一、按需加载四张模块卡（动笔前只翻对应卡片，严禁死套单一模板！）

1. **全科 8 大流派选型与重内容（`110–180 字/页`）稳态构图**：必读 `references/ARCHETYPES_AND_DENSE.md`
   - 涵盖 **8 大差异化流派**（① 低段绘本童话与粉笔黑板流；② 东方水墨连绵长卷与古籍流；③ 数学理性动态路径与正误闯关流；④ 科学博物巨字镂空与聚光放大镜变焦流；⑤ **英语灵动胶囊与磁吸拼读/翻转闪卡/词块换位流**；⑥ **道法/主题班会现代 Bento 微信冲突气泡与刮刮卡/抛物线分类流**；⑦ 国赛特等奖随课赋色画中画双轨说课流；⑧ 高密度学术教研与毕业答辩流）及 **4 大重内容不崩盘构图武器**。
2. **跨界 UI 动效与全平台游戏交互取舍宪章**：必读 `references/UI_MICROINTERACTIONS_AND_FILTER.md`
   - 严守 **7 条“超过必丢”淘汰红线**（禁纯黑赛博霓虹、禁重度伪毛玻璃、禁无限循环闪烁、禁耗时无思维增量的转盘砸金蛋与单人慢拖拽、禁红底黄字口号风）；
   - 活用 **8 套“创新必拿”跨界 UI 配方**（Apple 灵动胶囊分段滑块 `!!ActiveTabPill`、圆点变药丸步进器、Slidev 词块交叉换位语法 `Morph`、Phonics 磁吸滑块、180° 物理翻转闪卡、原生手摸刮刮卡、Twinkl 点选抛物线分类投递箱、红黄绿三态思辨信号灯）。
3. **底材金库、光学镂空/刮刮卡蒙版与零白底矢量管线**：必读 `references/RESOURCE_AND_VAULT_GUIDE.md`
   - 通过 `scripts/vault_helper.js` 秒调 6 大 1080p 底材、标准田字格/米字格/拼音及英语红基准四线三格、**一行生成聚光灯镂空遮罩 (`buildSpotlightMask`) / 巨字镂空画窗 (`buildKnockoutTextMask`) / 磨砂刮刮乐涂层 (`buildScratchCoating`)**、离线 `15,486` 个矢量及云端免 Key `Iconify 20万+` 与 `unDraw` 换色插画。
4. **一句话丝滑原生动画、抛物线路径与微交互引擎**：必读 `references/MOTION_AND_TRANSITIONS.md`
   - 调用 `scripts/ppt_motion_kit.py` v4.0 一行注入 `23` 种切换 + `27` 种动效预设（阻尼上浮/飞入、擦除生长、直线 `move_by` 与**三次贝塞尔抛物线跳跃 `arc_by`**、精确旋转 `spin`、脉冲 `scale_pop`、原位退场换新）+ **原生刮刮卡 `scratch_cards`** + **180° 翻转闪卡 `flip_cards`** + **正误双反馈选择题 `quiz`** + **希沃防误翻页锁 `lock_click`**。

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

## 四、真机实测持续进化错题本（12 条黄金避坑铁律）

- **同一对象禁混绑进入动画与 `scale_pop`**：PowerPoint 在同一形状上先后绑定 `entr` 与 `<p:animScale>` (`scale_pop`) 时，会在点击前提前泄露该形状的静态底框！若需弹出感，直接给进场选用 `"zoom_in"`，仅对进页已可见的锚点对象使用 `"scale_pop"`。
- **四线三格基线微调双定律**：汉语拼音框相对 `pinyin_four_lines.png` 顶边需下移约 `+0.10"`；英语单词框（`Calibri` Bold `64pt`）需踩准 `english_four_lines.png` 第三条红色基准线，使 `a, c` 稳居中格、`t` 伸上格。
- **触发器单对象合一**：触发按钮必用 `addText(..., { shape: pres.ShapeType.roundRect, objectName: "Btn_1" })` 单对象合并，禁矩形叠独立文本框拦截点击。
- **Morph 对象禁叠进入动画**：跨页同名 `!!id` 对象在下一页严禁再绑进入动画（否则初始隐藏会破坏 Morph 插值）；跨页顶栏导航/关卡印章 100% 零进入动画。
- **擦除动画方向反转铁律**：元素滤镜 `filter="wipe(left)"` 视觉上是**从左向右生长**（已封装为直观别名 `wipe_ltr`）；柱图从下向上拔高必用 `wipe_btt`（底层 `wipe(down)`）。
- **3D 翻书与 `afterEffect` 规范**：双页卷曲翻页位于 `p15:prstTrans prst="pageCurlDouble"`（仅限左右对称版式）；`afterEffect` 依赖第 2 层波容器累积毫秒延迟，禁写 `<p:tn>`（`ppt_motion_kit.py` 已全自动编译）。
- **四线三格拼音基线校准**：Windows 字体框自带顶部行高内边距，搭配 `pinyin_four_lines.png` 时需将拼音文本框顶边相对格顶微下移约 `0.10"`，使中格韵母精准坐落第 2–3 线间。
- **`pptxgenjs` 4 元组 `margin` 顺序陷阱**：`margin: [a, b, c, d]` 映射 OOXML 的 **`[left, right, bottom, top]`**（非 CSS 顺序）！透明表格单元格必写 `fill: { color: "FFFFFF", transparency: 100 }`。
- **跨页连绵推入画卷无缝切分**：制作 `push_left` 横向山水长卷时，先在 `3840px` 双倍宽统一 SVG 坐标系内绘制连续贝塞尔曲线，再在 `x=1920` 精准裁切为左右两卷，实现 100% 亚像素无缝拼接。
- **数学内角扇形禁旋转内置 `pie`**：用 SVG / PIL 超采样渲染字永远正立的精确角度透明扇形 PNG，再配 `!!Angle1..3` 原生 Morph 飞下拼成 `180°` 平角。
