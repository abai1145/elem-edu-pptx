---
name: elem-edu-pptx
description: >-
  Use when creating, redesigning, auditing, or evolving PowerPoint (.pptx / .potx) decks for Elementary Education (小学教育各学科课堂互动课件、古诗水墨画卷、低段绘本闯关、说课竞赛、五年制小教教研汇报与高信息密度毕业答辩) or any high-aesthetic Chinese presentation requiring native animations, rich transitions, zero AI clutter, and authentic Microsoft PowerPoint verification.
---

# 小学教育顶配 PPT 进化体系 (`elem-edu-pptx` v5.0 · 架构提纯定版)

> 沉淀自 **全球前沿 UI Motion & 瑞士编辑部 12 栏网格 + 《经济学人》高阶图表降噪 + 电影级裸眼 3D 视差 & 发布会滚动数字窗 + 国内外一线教育平台 + 10 大殿堂流派 60 页全 `CLEAN` 真机多轮打磨闭环**。
> 核心哲学：**“超过的就丢弃，创新点就拿走”** ｜ **70% 稳态骨架 + 30% 因题赋形独创留白** ｜ **零无意识废小字** ｜ **一句话殿堂级视觉与微交互** ｜ **子代理单图隔离审阅永不变蠢**。

---

## 一、两级知识加载体系（日常只翻轻量实战卡，深水区再查百科卷）

### 第一级：日常实战六张轻量模块卡（先读第 0 卡理清流程，再按课题翻 1–2 张专项卡）
0. **端到端制作总流程、高低密度变形与“什么情境插什么组件/资源/动画”总表（首次接手必读！）**：`references/WORKFLOW_AND_INSERTION_MATRIX.md`
   - 明确前 3 分钟“立两把尺子”、高低中三档密度转化、5 大母版式语义映射，以及 **16 类视觉/图表/交互组件的精准插入触发条件、最快资源获取与动画速配**。
1. **十大流派选型与重内容（`110–180 字/页`）稳态构图**：`references/ARCHETYPES_AND_DENSE.md`
   - 涵盖 **10 大差异化流派**（① 低段绘本与粉笔黑板流；② 东方水墨连绵推卷与古籍流；③ 数学动态路径与正误闯关流；④ 科学巨字镂空与聚光放大镜变焦流；⑤ 英语灵动胶囊与磁吸拼读/翻转闪卡/词块换位流；⑥ 道法/班会 Bento 微信冲突气泡与刮刮卡/抛物线分类流；⑦ 博物馆美育真迹无痕融图与裸眼 3D 多层视差流；⑧ 发布会里程表滚动数字与经济学人哑铃图/华夫饼温度育人叙事流；⑨ 国赛特等奖随课赋色画中画双轨说课流；⑩ 高密度学术教研与毕业答辩流）。
2. **殿堂级视觉特技、12 栏瑞士网格、8 套 WCAG 矿物色盘与高阶数据叙事**：必读 `references/STUDIO_MASTERY_AND_CHARTS.md`
   - 含三层 Z 轴图文空间穿插、`1 : 2.2 : 4.0` 裸眼 3D 差速视差推镜、Apple 发布会里程表滚动数字翻牌公式、8 套投影级高对比色盘、以及班主任“左手儿童手迹温度 × 右手量化证据”模型。
3. **跨界 UI 动效与全平台游戏交互取舍宪章**：必读 `references/UI_MICROINTERACTIONS_AND_FILTER.md`
   - 严守 **7 条“超过必丢”淘汰红线**，活用 **8 套“创新必拿”跨界 UI 配方**。
4. **底材金库、86 站资源大户、无痕融图/撕纸/蒙版与零白底矢量管线**：`references/RESOURCE_AND_VAULT_GUIDE.md`
   - 通过 `scripts/vault_helper.js` v5.0 秒调 4 大免 Key 公版库（`fetchWikimediaImage` / `fetchArticArtwork` / `fetchClevelandArtwork` / `fetchNasaImage`）+ 余弦平滑 Alpha 无痕融底 `meltImageEdges` + 手工撕纸卡片 `buildTornPaperCard` + 哑铃图/华夫饼阵/环形仪表盘 + 离线 `15,486` 与云端 `20万+` 矢量，联动 86 站外部资源图谱。
5. **一句话丝滑原生动画、抛物线路径与微交互引擎**：必读 `references/MOTION_AND_TRANSITIONS.md`
   - 调用 `scripts/ppt_motion_kit.py` v5.0 一行注入 `23` 种切换 + `27` 种动效预设 + `scratch_cards` / `flip_cards` / `quiz` / `lock_click`。

### 第二级：仓库深度溯源百科库与个人偏好侧挂本（位于工作区，按需翻阅）
- **五大百科专卷总导航**：`01_knowledge_base/INDEX.md`（含第五卷《端到端制作总流程与 16 类情境插入全景指南》、第一至四卷《版式栅格色盘》《3D 视差与数据叙事》《OOXML 70 项底层标定》《跨界 UI 与全科教学法》及 `04_style_archetypes/` 十大标杆）。
- **个人习惯与战前沙盘侧挂本（独立置于一侧，正式课题实战按需启用与养成）**：`USER_HABITS_AND_SANDBOX.md`。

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

## 四、真机实测持续进化错题本（14 条黄金避坑铁律）

- **发布会里程表滚动数字黄金步进常数**：使用齐线等高 `Calibri` Bold `92pt`（`lineSpacingMultiple: 1.0, margin: 0`）构建 `"0\n1...\n9"` 数字带，在 `y: 3.05"..4.45"`（高 `1.40"`）同底色遮罩视窗内，实测零露头居中公式为 `y(d) = 3.135 - d * 1.555`（英寸）！禁止在算式/滚动数字带使用下沉不等高的 `Georgia` 旧式数字。
- **博物馆古画扫描件裁边再余弦消融**：公版古画卷轴（如《千里江山图》）边缘常带老绢暗边或装裱折痕，调用 `meltImageEdges` 时须先用 `crop` 裁去边缘 `8%–12%` 暗边，再施加 `0.28–0.45` 宽幅余弦 Alpha 消融，可彻底消除矩形晕边感。
- **同一对象禁混绑进入动画与 `scale_pop`**：PowerPoint 在同一形状上先后绑定 `entr` 与 `<p:animScale>` (`scale_pop`) 时，会在点击前提前泄露该形状的静态底框！若需弹出感，直接给进场选用 `"zoom_in"`，仅对进页已可见的锚点对象使用 `"scale_pop"`。
- **四线三格基线微调双定律**：Windows 字体框自带顶部行高内边距，汉语拼音框相对 `pinyin_four_lines.png` 顶边需下移约 `+0.10"`（使中格韵母精准落第 2–3 线间）；英语单词框（`Calibri` Bold `64pt`）需踩准 `english_four_lines.png` 第三条红色基准线，使 `a, c` 稳居中格、`t` 伸上格。
- **触发器单对象合一**：触发按钮必用 `addText(..., { shape: pres.ShapeType.roundRect, objectName: "Btn_1" })` 单对象合并，禁矩形叠独立文本框拦截点击。
- **Morph 对象禁叠进入动画**：跨页同名 `!!id` 对象在下一页严禁再绑进入动画（否则初始隐藏会破坏 Morph 插值）；跨页顶栏导航/关卡印章 100% 零进入动画。
- **擦除动画方向反转铁律**：元素滤镜 `filter="wipe(left)"` 视觉上是**从左向右生长**（已封装为直观别名 `wipe_ltr`）；柱图从下向上拔高必用 `wipe_btt`（底层 `wipe(down)`）。
- **3D 翻书与 `afterEffect` 规范**：双页卷曲翻页位于 `p15:prstTrans prst="pageCurlDouble"`（仅限左右对称版式）；`afterEffect` 依赖第 2 层波容器累积毫秒延迟，禁写 `<p:tn>`（`ppt_motion_kit.py` 已全自动编译）。
- **高清融边大图与多页底材防膨胀铁律**：`meltImageEdges` 默认启用 8-bit Alpha 视觉无损量化将大图控制在数百 KB；多页共用同一肌理背景时，优先在 `defineSlideMaster` 注册或复用同一 `base64` 数据源，确保 6–15 页精品课件体积稳定在 `0.5–4.5 MB` 以内。
- **`pptxgenjs` 4 元组 `margin` 顺序陷阱**：`margin: [a, b, c, d]` 映射 OOXML 的 **`[left, right, bottom, top]`**（非 CSS 顺序）！透明表格单元格必写 `fill: { color: "FFFFFF", transparency: 100 }`。
- **跨页连绵推入画卷无缝切分**：制作 `push_left` 横向山水长卷时，先在 `3840px` 双倍宽统一 SVG 坐标系内绘制连续贝塞尔曲线，再在 `x=1920` 精准裁切为左右两卷，实现 100% 亚像素无缝拼接。
- **数学内角扇形禁旋转内置 `pie`**：用 SVG / PIL 超采样渲染字永远正立的精确角度透明扇形 PNG，再配 `!!Angle1..3` 原生 Morph 飞下拼成 `180°` 平角。
