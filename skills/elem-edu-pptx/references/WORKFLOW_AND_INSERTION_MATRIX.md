# 端到端 PPT 制作作战流程与“什么情境插什么”速查总卡 (`WORKFLOW_AND_INSERTION_MATRIX.md`)

> **首次接触必读主线卡**：明确从拿到一句指令/一段文字开始，**每一步该怎么干 → 高/中/低密度怎么排 → 什么情境插入什么视觉/交互组件 → 缺资源去哪调 → 动画何时加与怎么选**。详尽案例与 Mermaid 流程图见仓库 `01_knowledge_base/05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md`。

---

## 一、从零到成片 6 步标准作战流（拒绝上来就套死板圆角框！）

1. **立两把尺子**：默认走**极简素底主线**（纯白 `#FFFFFF` / 微冷灰 `#F8FAFC` + **1 个主色 + 明度滑杆一深一浅 2 阶**，点睛色 `≤5%`；莫奈动态取色/矿物色作为特色支线按需选配），锁死 `13.333"×7.500"` 画布 12 栏安全版心（左右 `0.667"`、上下 `0.600"`）。若需复现参考 PPT，先跑 `blueprint_extractor.py` `0.2s` 提取真实色盘与区块坐标。
2. **文案外科手术与密度波浪**：把串场话术、提问引导 100% 沉入 `slide.addNotes()`；长文变短句、短句提 4–6 字加粗锚点词；按 **“松（低密度钩子）→ 紧（中/高密度推演）→ 动（交互/Morph 释放）→ 收（板书/金句）”** 编排节奏，禁连排 4 页高密度字墙。
3. **语义映射 5 大母版式**：
   - **低密度（`<25 字`）** → **全图/半图无痕融边版式**：60% 画布铺余弦融边意境大图 + 极化大字（`72–96pt` 或巨字镂空/出血大序号） + 小方印/短细线收拢留白（禁居中摆一行小字或四角塞碎装饰）。
   - **中密度（`30–95 字`）** → **语义转图形**：`1带2~3总分` 用**拦腰版式**；`1带4~6或循环` 用**中心环绕/象限线**；`2~3步递进` 用**一深一浅纵向分割 + 贯穿箭头 + 大序号**；对比表格用**去网格线浅底 + 获胜行深色块反白**；多张杂乱截图用 **16:9 裁切 + 0% 去色 + 半透明主色蒙版**。
   - **高密度（`110–180 字`）** → **三级扫视 + 四大稳态武器**：提亮 4–6 字主色锚点词与 `Calibri` Bold 齐线核心数字，择一采用 **主腰带+无框三栏** / **`35:65` 左锚右流悬挂分栏** / **`4%` 明度差错落 Bento**（超 `185 字` 用共享锚点 `Morph` 拆两页，严禁缩字 `<14pt` 或盒子套盒子）。
4. **情境化插入组件与四级资源调取**（按下表精准触发，严禁同页混搭多种画风）。
5. **演员舞台级动效注入**：一行调用 `scripts/ppt_motion_kit.py` 注入版式绑定切换、重叠级联与 1–2 处课堂高价值互动（互动页必加 `"lock_click": true`）。
6. **原厂 XSD 校验与子代理单图双审**：跑 `validate.py` + `render_and_audit.py --check-motion`，由独立子代理审阅单张 4K `contact_sheet.jpg` 与 `motion_filmstrip.jpg` 至全页 `CLEAN`。

---

## 二、“什么情境下插入什么东西 / 调什么资源 / 配什么动画”一表通

| 内容情境（遇到什么） | 插入什么组件 / 视觉载体 | 资源获取最快调用（`vault_helper.js` & 108 站图谱） | 推荐切换 / 动画 (`ppt_motion_kit.py`) |
| :--- | :--- | :--- | :--- |
| **生字书写、拼音、英语规范词** | 标准田字格 / 米字格 / 拼音格 / 红基准英语四线格 | `vault.eduVectorPath("tianzige_red" \| "mizige_red" \| "pinyin_four_lines" \| "english_four_lines")`；甲骨文字源查 `汉典/小学堂` | `zoom_in` 或 `cascade` 错峰浮现 |
| **古诗词、写景散文、传统美育** | 朱砂方印 + 3840px 连绵山水双卷 / 北宋古画无痕融底 | 印章 `eduVectorPath("seal_stamp_red")`；名画直拉 `fetchWikimediaImage` / `fetchClevelandArtwork` + **`meltImageEdges` 余弦融边** | 横卷 **`push_left`** / 对称古籍 **`page_curl`** / 水波 **`ripple`** |
| **纪录片/博物封面破平面感** | 三层 Z 轴图文穿插（前景遮末字 `≤12%`）或巨字镂空窗 | 巨字窗 `vault.buildKnockoutTextMask(out, { text })`；太空自然真迹直拉 `fetchNasaImage` / `fetchArticArtwork` | 封面 `0` 点击动画；跨页推轨用 `1:2.2:4.0` 裸眼 3D **`morph`** |
| **全景图/解剖图聚焦局部细节** | 光学聚光灯圆形镂空放大镜 (`2.1×` 变焦) | `vault.buildSpotlightMask(out, { cxIn, cyIn, rIn })`；科学器材 SVG 查 `Bioicons` | 全景 ↔ 局部 **`morph`** + 镜内导管 `move_by` |
| **儿童日记手迹、古画矿物取色签** | 手工撕纸毛边卡片 + `STKaiti` 手迹红笔微批注 | `vault.buildTornPaperCard(out, { roughness: 12 })`；传统色值查 `中国传统色 / NIPPON COLORS` | `float_up`（65% 阻尼） |
| **前后测对比、班级个体点亮、大数增长** | 经济学人哑铃图 / 45 人华夫饼阵 / 环形表 / 里程表滚轮 | `buildDumbbellChart` / `buildWaffleGrid` / `buildRadialGauge`；滚轮用 `Calibri` 92pt 数字带 `y(d)=3.135-d*1.555` | 图表页 `blinds_vert`；柱图拔高 **`wipe_btt`**；滚轮 **`morph`** |
| **分论点缺图标、学情页缺师生场景** | 双色 `Phosphor duotone` 图标 / `Noto` 彩绘 / 换色师生插画 | 离线 `renderPhosphor` / `renderNoto`；在线 `fetchOnlineIconify` / `fetchUndrawScene`；教科书人物查 `Soco-st / Loose Drawing` | 1 带 N 必用 **`cascade` 单击 120ms 重叠级联**（禁逐个连点） |
| **涉及中国地图 / 动态数理实验** | 官方合规标准地图 / 科学数学仿真实验图 | **必走自然资源部标准地图 `bzdt.ch.mnr.gov.cn`**（零容错红线）；实验查 `PhET / GeoGebra` | 引导线先 `wipe_ltr` 预备引出，主体随后 `float_up` |
| **课堂猜谜揭秘、词卡记忆、随堂闯关、归类** | 手摸刮刮卡 / 180° 翻转闪卡 / 正误摇晃答题 / 抛物线归筐 | 刮刮涂层 `buildScratchCoating`；免抠实物查 `PNGimg / 3dicons`；课堂音效查 `Mixkit` | **`scratch_cards`** / **`flip_cards`** / **`quiz`** / **`arc_by`** + **`lock_click: true`** |
