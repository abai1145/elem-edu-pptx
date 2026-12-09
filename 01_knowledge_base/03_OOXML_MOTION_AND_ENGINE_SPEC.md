# 第三卷：PowerPoint 16.0 原生切换、阻尼路径与触发器 OOXML 底层权威标定手册

> **实证基线**：
> 1. **B 站高阶动效与切换实战课音画精读（4K 单图合成法）**：拆解 `BV1qL4y1T7k2`（页面切换与版式强绑定）与 `BV1234y1476U`（单次点击流式错峰级联时间轴），以及高阶视觉聚焦与交互触发器课程 `BV1de411j7J8`、`BV1kg4y1v7tX`。
> 2. **正版 Microsoft PowerPoint 16.0 真机双闭环验证**：全套 OOXML 原型经 18 页纯 Python OOXML 注入测试集实测，100% 通过 `office/validate.py` 全量 70 项 XSD Schema 校验（`With NEW errors: 0` / `All validations PASSED!`），并经 PowerPoint COM `CreateVideo(24fps, 720p)` 导出 723 帧真机视频逐帧像素遥测与像素边界核验生效，完整沉淀于自动化引擎唯一真源 `skills/elem-edu-pptx/scripts/ppt_motion_kit.py`（v5.0）。

---

## 一、动效审美克制 5 大铁律与版式物理绑定切换哲学

### 1. 调研样本元数据
| BV 号 | UP 主 / 标题 | 时长 | 核验数据（播 / 藏 / 收藏比） | 核心提炼价值 |
| :--- | :--- | :---: | :--- | :--- |
| `BV1qL4y1T7k2` | 设计师弎十二《万人嫌的PPT切换，原来可以这么玩！【PPT动画03】》 | 03:16 | 10.22万 / 2,656 / 2.60% | **“按切换物理特性逆向排版”**：长卷时间轴配 `推入`、对称双页配 `页面卷曲`、分栏网格配 `百叶窗` |
| `BV1234y1476U` | 设计师弎十二《一个小细节，让你的PPT动画更高级！【PPT动画04】》 | 04:08 | 4.47万 / 1,282 / 2.87% | **“单次点击 + `从上一项开始` + 等差微延迟”**：流式错峰级联时间轴、方向选项语义与组合节奏 |
| `BV1de411j7J8` | 乔乔乔ppt《[第五期] PPT教学——灯光展示效果》 | 02:14 | 16.35万 / 15,210 / **9.30%** | 25% 透明全黑暗房遮罩 + 顶部原图布尔相交 + `75pt` 柔化边缘高亮光斑，打造 `4:1` 明暗焦点对比 |
| `BV1kg4y1v7tX` | 高整只《如何用PPT制作竞赛答题器》 | 15:46 | 8.59万 / 5,178 / **6.02%** | 母版锁静 + 前景动态飞过、强制 `advClick="0"` 禁误触、组合转单图热区、已答触发消隐与分步揭晓 |

---

### 2. 页面切换（Slide Transitions）的“版式物理强绑定”哲学
> **第一性原理（源自 `BV1qL4y1T7k2`）**：“Low 的从来不是 PPT 自带切换，而是版面结构与切换的物理运动逻辑脱节。” 严禁脱离版式盲目乱套华丽特效。

1. **全景长卷 / 跨页时间轴 / 连续板书 → `push`（推入画卷切换）**
   - **痛点根治**：长流程或跨年时间轴硬塞一页会导致字号过小；拆成 2–3 页并保持背景装饰线/轴线首尾衔接（可采用 `3840px` 双倍宽统一 SVG 坐标系在 `x=1920` 精准裁切无缝拼接），配合同向 **`push`**，既保留长卷整体感，又自然引导视线向前推进。
   - **方向铁律**：横向时间轴往右看后续阶段用 **`dir="l"`**（`push_left`，画卷向左推进，新页从右侧接上）；竖向长卷往下阅读用 **`dir="u"`**（`push_up`，画卷向上推进，新页从底部接上）；推荐时长 **`700–850ms`**。
2. **左右对称双栏 / 绘本故事 / 宋刻古籍双页 → `page_curl`（双页立体卷曲）或 `pull`（揭开）**
   - **版式前提**：仅当版面明确划分为**左右对称书页（中缝留白或双栏阅读）**时，使用 `pageCurlDouble`（`900–1050ms`）才具有真实纸质绘本/古籍翻页高级感；非对称版式严禁乱用卷页。
3. **等分网格 / 规律对比表 / 多图阵列 → `blinds`（百叶窗切换）**
   - **版式前提**：当页面本身按垂直列（如 3–4 列对比模块/Bento 矩阵）或水平行（多行三线表/词卡）规整切分时，配 `<p:blinds dir="vert"/>` 或 `dir="horz"`（`700–800ms`）产生整齐的翻牌秩序感。
4. **同源对象空间运镜 → `morph`；情境破冰点缀 → `ripple` / `curtains`；柔和保底 → `fade`**
   - 跨页共享 `!!同名元素` 的缩放、割补、聚焦、视差展开首选 `morph`（`800–1000ms`；裸眼 3D 视差 `1200–1350ms`）。
   - `ripple`（水波涟漪，`900ms`）仅用于写水古诗、科学水循环/声波等开篇；`curtains`（剧场帷幕拉开，`1100ms`）仅用于童话剧场/绘本/班会开篇第 1→2 页仪式感揭幕——**两者全套课件均限用 ≤ 1 次**。
   - 拿不准版式方向或需快速干净翻页时，使用 `pull_left` / `wipe_right`（`720ms`）或柔和溶解 `fade`（`650ms`）。

---

### 3. 元素进入动画（Entrance Animations）的高级感三要素
1. **流式错峰级联（Staggered Cascade）取代机械连点（源自 `BV1234y1476U` 画面 #08–#11）**
   - **反面教材**：一页 4 张并列卡片设 4 个 `clickEffect`（迫使讲者连按 4 次鼠标打断语流），或 `delay=0` 齐刷刷呆板蹦出。
   - **黄金参数**：同逻辑组并列元素，**仅第 1 个设 `nodeType="clickEffect"`（`delay="0"`），第 2..N 个全设 `nodeType="withEffect"`，延迟按 `+120ms`（3–4 项常规组）或 `+90ms`（5–6 项紧凑组）等差递增**（即 `0ms → 120ms → 240ms → 360ms`）。点 1 次鼠标，整组元素如流水涟漪般依次轻盈落位。
2. **阻尼平滑减速（Smooth End / `decel`）消灭匀速撞墙感**
   - 默认位移是死板的线性匀速运动。所有带位移/缩放的进入动画必须开启 **65%–70% 阻尼减速**：
     - **温和上浮 `float_up`（主力首选）**：仅向上短距浮动 **画布高度的 `6%–8%`（默认 `0.07`）** + `fade` 渐显 + `decel="65000"`，耗时 **`420–520ms`**（实测落位精度 `err_xy = (0.0px, 0.0px)`）。
     - **四向丝滑飞入 `fly_in`**：仅用于需要大动势进场的边栏/底部抽屉面板，必须配 **`decel="70000"`**（70% 行程阻尼减速刹车），耗时 **`500–650ms`**。
     - **柔和居中缩放 `zoom_in`**：切忌从 `0%` 突兀炸开！采用 **`75% → 100%`（`<p:animScale>` `75000 → 100000`）+ `fade` 渐显 + `decel="65000"`**，耗时 **`420–500ms`**。
3. **擦除生长（`wipe`）的方向必须服从物理与阅读语义**
   - 横向时间轴线、箭头、进度条：**从左向右擦除生长**（`wipe_ltr` / `filter="wipe(left)"`，`500–650ms`）。
   - 柱状图数据柱、纵向生长图形：**从下向上擦除生长**（`wipe_btt` / `filter="wipe(down)"`，`500–650ms`）。
   - 垂挂古风卷轴、向下引针连线：**从上向下擦除展开**（`wipe_ttb` / `filter="wipe(up)"`，`450–600ms`）。

---

### 4. 动效审美克制 5 大铁律（五条死红线）

| 铁律编号 | 场景类型 | 动效策略（克制红线） |
| :---: | :--- | :--- |
| **铁律 1** | **跨页固定锚点**（顶栏一级导航、底栏 `01–04` 进度轴、学习任务条、关卡印章、页码） | **100% 严禁加任何进入动画！** 翻页瞬间必须稳如磐石在位，绝不允许每翻一页重新飞入或闪烁一次。 |
| **铁律 2** | **封面页、章节过渡页、一句话金句页、低段大字识字单字页（全页 ≤ 20 字）** | **0 点击进入动画！** 仅靠页面切换（`fade` / `morph` / `push` / `curtains` / `ripple` / `page_curl`）一次完整呈现，不让教师空按鼠标。 |
| **铁律 3** | **需要引导悬念 / 分步推导 / 防视线提前跑偏的多要点教学页** | **必须加分步点击或自由顺序触发动画**：用 `cascade` 单击错峰级联、或分步点击揭示、或 `interactiveSeq` 自由顺序点击触发器。 |
| **铁律 4** | **已配置 `morph` 平滑运镜的页面** | 参与 `!!同名` Morph 位移缩放的主角元素**严禁叠加进入动画**（否则进入页面时因注册 `bldLst` 而初始隐藏，直接破坏 Morph 插值！）；仅对新页**新增的补充文字块**可配 1 组轻柔 `float_up` 或 `fade`。 |
| **铁律 5** | **单页动画复杂度上限** | 同一页内：**元素动画种类 ≤ 2 种**（如 `float_up` + 线条 `wipe`），**总鼠标点击步数 ≤ 3–4 次**；常规课堂与答辩**严禁使用弹跳、螺旋飞入、回旋、折断、玻璃碎裂**等杂耍特效。 |

---

## 二、`<p:sld>` 严格 XSD 节点顺序与跨版本兼容架构

### 1. `<p:sld>` 严格 XSD 子节点顺序铁律
ISO-29500 PresentationML XSD 对 `<p:sld>` 的子节点顺序执行严格校验，任何越序插入都会导致 PowerPoint 打开报修复或 `validate.py` 报错：

```
<p:sld>
  ├── 1. <p:cSld>                     （页面形状树、背景等核心内容）
  ├── 2. <p:clrMapOvr>                （颜色映射覆盖，可选）
  ├── 3. <p:transition> 或            （页面切换；带 p14/p15/p159 扩展时必须包裹在
  │      <mc:AlternateContent>         <mc:AlternateContent> 内）
  ├── 4. <p:timing>                   （时间树、动画序列、交互触发器与 <p:bldLst>）
  └── 5. <p:extLst>                   （扩展列表，可选）
</p:sld>
```

代码插入时必须按 `["p:cSld", "p:clrMapOvr", "p:transition", "p:timing", "p:extLst"]` 索引定位（注意当切换被包在 `<mc:AlternateContent>` 内时，逻辑标签仍识别为 `"p:transition"`，且移除旧节点时需同时清掉直接的 `<p:transition>` 与含 `<p:transition>` 的 `<mc:AlternateContent>`）。

### 2. 命名空间 URI 权威常量表

```python
NS_P    = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC   = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14  = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P15  = "http://schemas.microsoft.com/office/powerpoint/2012/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
```

### 3. `mc:AlternateContent` 零报错兼容封装规则（XSD 踩坑实证）
- **痛点**：直接在 `<p:transition>` 上写 `p14:dur`、`<p14:ripple/>`、`<p15:prstTrans/>` 或 `<p159:morph/>` 时，若未声明或未隔离兼容块，极易在严格 ISO-29500 XSD 校验中失败。
- **黄金封装法**：
  1. 统一将所有带 `p14:dur` 或扩展切换的元素包裹在 `<mc:AlternateContent>` 内；
  2. 在 `<mc:AlternateContent>` 节点上**局部声明** `xmlns:mc`、`xmlns:p`、`xmlns:p14` 以及按需的 `xmlns:p15` / `xmlns:p159`，无需篡改 `<p:sld>` 根节点的 `mc:Ignorable`；
  3. `<mc:Choice Requires="p14|p15|p159">` 内写高版本精确属性与标签（其中 `spd` 映射规则：`dur_ms <= 420 -> "fast"`、`<= 780 -> "med"`、`> 780 -> "slow"`）；
  4. `<mc:Fallback>` 内写纯 OOXML 1.0 `<p:transition spd="..."><p:.../></p:transition>` 实现低版本优雅降级（其中 `advClick="0"` 属性若开启 `lock_click`，必须同时写入 `Choice` 与 `Fallback` 的 `<p:transition>` 上）。

---

## 三、页面切换（Slide Transitions）完整 XML 原型与 23 种切换映射表

### 1. 七大底层页面切换 XML 完整原型

#### (1) `morph` — 按对象 / 按词 / 按字符平滑切换（`Requires="p159"`）
支持 `option="byObject" | "byWord" | "byChar"`，默认 `"byObject"`。
```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                     xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">
  <mc:Choice Requires="p159">
    <p:transition spd="slow" p14:dur="850">
      <p159:morph option="byObject"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="slow"><p:fade/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

#### (2) `push` — 四向连贯长卷推入（`dir="l" | "r" | "u" | "d"`）
- 横向时间轴向右看下一页：`dir="l"`（新页从右向左推入，`dx < 0`）；
- 竖向长画卷向下看下一段：`dir="u"`（新页从底向上推入，`dy < 0`）。
```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <mc:Choice Requires="p14">
    <p:transition spd="med" p14:dur="780">
      <p:push dir="l"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="med"><p:push dir="l"/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

#### (3) `blinds` — 百叶窗切换（`dir="vert" | "horz"`）
```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <mc:Choice Requires="p14">
    <p:transition spd="med" p14:dur="750">
      <p:blinds dir="vert"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="med"><p:blinds dir="vert"/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

#### (4) `page_curl` / `page_curl_single` / `peel_off` / `curtains` — `p15:prstTrans` 3D 翻书、剥离与帷幕
> **真机大坑警示**：Microsoft PowerPoint 16.0 根本不存在 `<p14:curl/>`！拟真翻页卷曲与剧场帷幕全部位于 **`xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"`** 的 `<p15:prstTrans prst="..."/>`：
> - 双页书本卷曲：`prst="pageCurlDouble"`（反向左翻页加 `invX="1"`，Fallback 降级 `<p:pull dir="r"/>` 或 `<p:pull dir="l"/>`）；
> - 单页卷角翻页：`prst="pageCurlSingle"`；
> - 揭开贴纸剥离：`prst="peelOff"`；
> - 剧场拉幕开场：`prst="curtains"`（Fallback 降级为 `<p:split orient="vert" dir="out"/>`）。

```xml
<!-- 双页 3D 翻书卷曲原型（反向加 invX="1"） -->
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                     xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">
  <mc:Choice Requires="p15">
    <p:transition spd="slow" p14:dur="950">
      <p15:prstTrans prst="pageCurlDouble"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="slow"><p:pull dir="l"/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>

<!-- 剧场帷幕拉开幕布原型（curtains） -->
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                     xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">
  <mc:Choice Requires="p15">
    <p:transition spd="slow" p14:dur="1100">
      <p15:prstTrans prst="curtains"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="slow"><p:split orient="vert" dir="out"/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

#### (5) `pull`（揭开 Uncover）与 `cover`（覆盖）
OOXML 1.0 中“揭开 Uncover”标签名为 **`<p:pull/>`**（绝非 `<p:uncover/>`！），与 `<p:cover/>` 均支持 8 方向 `l | r | u | d | lu | ru | ld | rd`：
```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <mc:Choice Requires="p14">
    <p:transition spd="med" p14:dur="720">
      <p:pull dir="l"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="med"><p:pull dir="l"/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```
*(若为 `cover`，将 `<p:pull dir="l"/>` 替换为 `<p:cover dir="l"/>`。)*

#### (6) `ripple` — 水波涟漪切换（`Requires="p14"`）
中心波纹不写 `dir` 属性；若从四角起波，支持 `dir="lu" | "ru" | "ld" | "rd"`：
```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <mc:Choice Requires="p14">
    <p:transition spd="slow" p14:dur="900">
      <p14:ripple/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="slow"><p:fade/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

#### (7) `wipe` 与 `fade` — 页面级擦除（`dir="r" | "l" | "u" | "d"`）与柔和溶解
```xml
<!-- 页面级从左向右擦除 wipe_right -->
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <mc:Choice Requires="p14">
    <p:transition spd="med" p14:dur="720">
      <p:wipe dir="r"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="med"><p:wipe dir="r"/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>

<!-- 柔和溶解 fade -->
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <mc:Choice Requires="p14">
    <p:transition spd="med" p14:dur="650">
      <p:fade/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="med"><p:fade/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

### 2. 完整 23 种切换语义简写映射表（`TRANSITION_SHORTHANDS`）

| 序号 | 语义简写名 (`transition`) | 底层 `kind` | 默认时长 (`ms`) | `dir` / `option` 参数 | `invX` | 底层 XML 核心节点 | 适用版式与教学情境 |
| :---: | :--- | :--- | :---: | :--- | :---: | :--- | :--- |
| **1** | `"morph"` | `morph` | `850` | `"byObject"` | `False` | `<p159:morph option="byObject"/>` | 跨页 `!!id` 对象割补、聚焦、视差、胶囊滑块 |
| **2** | `"morph_word"` | `morph` | `850` | `"byWord"` | `False` | `<p159:morph option="byWord"/>` | 英语词句重排与古诗炼字词级演变 |
| **3** | `"morph_char"` | `morph` | `850` | `"byChar"` | `False` | `<p159:morph option="byChar"/>` | 拆字重组合字/字母重组（Anagram） |
| **4** | `"push_left"` | `push` | `780` | `"l"` | `False` | `<p:push dir="l"/>` | 横向山水长卷/时间轴向右展开下一页 |
| **5** | `"push_right"` | `push` | `780` | `"r"` | `False` | `<p:push dir="r"/>` | 横向长卷向左回溯上一段 |
| **6** | `"push_up"` | `push` | `780` | `"u"` | `False` | `<p:push dir="u"/>` | 竖向长轴向下推进下一环节 |
| **7** | `"push_down"` | `push` | `780` | `"d"` | `False` | `<p:push dir="d"/>` | 竖向长卷向上回溯 |
| **8** | `"blinds_vert"` | `blinds` | `750` | `"vert"` | `False` | `<p:blinds dir="vert"/>` | 多列 Bento 矩阵、纵向对比卡片页 |
| **9** | `"blinds_horz"` | `blinds` | `750` | `"horz"` | `False` | `<p:blinds dir="horz"/>` | 多行三线表、横向词卡阵列 |
| **10** | `"page_curl"` | `page_curl` | `950` | `None` | `False` | `<p15:prstTrans prst="pageCurlDouble"/>` | 左右对称宋刻古籍双页/绘本正向翻页 |
| **11** | `"page_curl_rev"` | `page_curl` | `950` | `None` | `True` | `<p15:prstTrans prst="pageCurlDouble" invX="1"/>` | 左右对称古籍/绘本反向左翻页 |
| **12** | `"page_curl_single"` | `page_curl_single` | `900` | `None` | `False` | `<p15:prstTrans prst="pageCurlSingle"/>` | 单页卷角翻阅、电子课本单页 |
| **13** | `"peel_off"` | `peel_off` | `850` | `None` | `False` | `<p15:prstTrans prst="peelOff"/>` | 揭开贴纸/便签剥离转场 |
| **14** | `"curtains"` | `curtains` | `1100` | `None` | `False` | `<p15:prstTrans prst="curtains"/>` | 低段童话剧场/班会开篇第 1→2 页揭幕（限 1 次） |
| **15** | `"ripple"` | `ripple` | `900` | `None` | `False` | `<p14:ripple/>` | 写水古诗/科学水循环声波导入（限 1 次） |
| **16** | `"pull_left"` | `pull` | `720` | `"l"` | `False` | `<p:pull dir="l"/>` | 说课/高密度答辩章节利落揭开翻篇 |
| **17** | `"pull_up"` | `pull` | `720` | `"u"` | `False` | `<p:pull dir="u"/>` | 纵向抽屉揭开式章节切换 |
| **18** | `"cover_left"` | `cover` | `720` | `"l"` | `False` | `<p:cover dir="l"/>` | 新卡片/侧边抽屉自右侧滑入覆盖原页 |
| **19** | `"wipe_right"` | `wipe` | `720` | `"r"` | `False` | `<p:wipe dir="r"/>` | 从左向右擦除揭示（如黑板擦出新板面） |
| **20** | `"wipe_left"` | `wipe` | `720` | `"l"` | `False` | `<p:wipe dir="l"/>` | 从右向左擦除揭示 |
| **21** | `"wipe_up"` | `wipe` | `720` | `"u"` | `False` | `<p:wipe dir="u"/>` | 从下向上擦除揭示 |
| **22** | `"wipe_down"` | `wipe` | `720` | `"d"` | `False` | `<p:wipe dir="d"/>` | 从上向下擦除揭示 |
| **23** | `"fade"` | `fade` | `650` | `None` | `False` | `<p:fade/>` | 通用柔和呼吸溶解保底切换 |

*(注：若在仅需锁死防误触且不指定视觉切换的页面调用 `set_slide_transition(kind=None, lock_click=True)`，则输出纯 `<p:transition advClick="0"/>` 节点。)*

---

## 四、元素擦除方向反转真机实证与缓动进入动画原型

### 1. 【真机大坑 1】页面 `<p:wipe>` 与元素 `filter="wipe(...)"` 方向反转实证表
经 24fps 真机视频逐帧像素边界实测标定：
- **页面切换 `<p:wipe dir="..."/>`**（以及 `<p:push>` / `<p:pull>` / `<p:cover>`）的 `dir` 表示**运动推进指向（Motion Vector）**。
- **元素动画 `<p:animEffect transition="in" filter="wipe(...)"/>`** 括号内的单词表示**起始擦除边（Origin Edge）**，与视觉生长指向**完全相反**！

| 期望屏幕视觉效果 | 页面切换 `<p:transition>` 写法 | 元素进入 `<p:animEffect>` 写法 | `ppt_motion_kit` 语义别名 | `presetSubtype` |
| :--- | :--- | :--- | :--- | :---: |
| **从左向右**推进 / 生长（`Left → Right`，时间轴/板书/横画） | `<p:wipe dir="r"/>` / `<p:push dir="r"/>` | **`filter="wipe(left)"`** | `"wipe_ltr"` | `"8"` |
| **从右向左**推进 / 生长（`Right → Left`，横卷翻下页） | `<p:wipe dir="l"/>` / `<p:push dir="l"/>` | **`filter="wipe(right)"`** | `"wipe_rtl"` | `"2"` |
| **从下向上**推进 / 生长（`Bottom → Top`，柱状图拔高） | `<p:wipe dir="u"/>` / `<p:push dir="u"/>` | **`filter="wipe(down)"`** | `"wipe_btt"` | `"4"` |
| **从上向下**推进 / 展开（`Top → Bottom`，垂挂引线/竖排诗） | `<p:wipe dir="d"/>` / `<p:push dir="d"/>` | **`filter="wipe(up)"`** | `"wipe_ttb"` | `"1"` |

### 2. 阻尼缓动（`accel` / `decel`）与进入动画 XML 原型
- **属性单位**：`accel`（平滑开始）与 `decel`（平滑结束）单位均为 **`1/1000 %`（千分比）**，即 `65000 = 65%` 阻尼平滑减速，`70000 = 70%` 阻尼平滑刹车。
- **前置铁律**：所有进入动画（`presetClass="entr"`）第 3 层 `<p:par>` 的 `<p:childTnLst>` 内第 1 个子行为**必须**是 `<p:set>` 将 `style.visibility` 设为 `"visible"`。

#### (1) `float_up` — 温和上浮浮现（主力推荐：`fade` + 相对路径 `0.07` + `decel="65000"`）
实测落位精度 `err_xy = (0.0px, 0.0px)`，无跨屏眩晕感。
```xml
<p:par>
  <p:cTn id="5" presetID="42" presetClass="entr" presetSubtype="0" decel="65000" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:set>
        <p:cBhvr>
          <p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:animEffect transition="in" filter="fade">
        <p:cBhvr>
          <p:cTn id="7" dur="480"/>
          <p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>
      <p:animMotion origin="layout" path="M 0 0.0700 L 0 0" pathEditMode="relative">
        <p:cBhvr>
          <p:cTn id="8" dur="480" decel="65000" fill="hold"/>
          <p:tgtEl><p:spTgt spid="12"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
        </p:cBhvr>
      </p:animMotion>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

#### (2) `fly_in` — 四向丝滑阻尼减速飞入（`presetID="2"`, `decel="70000"`）
四向精确参数映射（24fps 实测前 50% 时间完成 67% 位移，末端逐帧柔和刹车至 0）：
- **自底部飞入 (`fly_bottom`)**：`presetSubtype="4"`, `x0="#ppt_x"`, `y0="1+#ppt_h/2"`
- **自左侧飞入 (`fly_left`)**：`presetSubtype="8"`, `x0="0-#ppt_w/2"`, `y0="#ppt_y"`
- **自右侧飞入 (`fly_right`)**：`presetSubtype="2"`, `x0="1+#ppt_w/2"`, `y0="#ppt_y"`
- **自顶部飞入 (`fly_top`)**：`presetSubtype="1"`, `x0="#ppt_x"`, `y0="0-#ppt_h/2"`

```xml
<p:par>
  <p:cTn id="10" presetID="2" presetClass="entr" presetSubtype="4" decel="70000" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:set>
        <p:cBhvr>
          <p:cTn id="11" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="15"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:anim calcmode="lin" valueType="num">
        <p:cBhvr additive="base">
          <p:cTn id="12" dur="550" fill="hold"/>
          <p:tgtEl><p:spTgt spid="15"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:tavLst>
          <p:tav tm="0"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>
          <p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>
        </p:tavLst>
      </p:anim>
      <p:anim calcmode="lin" valueType="num">
        <p:cBhvr additive="base">
          <p:cTn id="13" dur="550" fill="hold"/>
          <p:tgtEl><p:spTgt spid="15"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:tavLst>
          <p:tav tm="0"><p:val><p:strVal val="1+#ppt_h/2"/></p:val></p:tav>
          <p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>
        </p:tavLst>
      </p:anim>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

#### (3) `wipe` — 四向擦除生长（`presetID="22"`，严守 Origin Edge 映射）
- `wipe_ltr`（向右生长 / 自左侧擦入）：`presetSubtype="8"`, `filter="wipe(left)"`
- `wipe_rtl`（向左生长 / 自右侧擦入）：`presetSubtype="2"`, `filter="wipe(right)"`
- `wipe_btt`（向上生长 / 自底部擦入）：`presetSubtype="4"`, `filter="wipe(down)"`
- `wipe_ttb`（向下生长 / 自顶部擦入）：`presetSubtype="1"`, `filter="wipe(up)"`

```xml
<p:par>
  <p:cTn id="20" presetID="22" presetClass="entr" presetSubtype="8" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:set>
        <p:cBhvr>
          <p:cTn id="21" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="18"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:animEffect transition="in" filter="wipe(left)">
        <p:cBhvr>
          <p:cTn id="22" dur="550"/>
          <p:tgtEl><p:spTgt spid="18"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

#### (4) `zoom_in` & `zoom_box` — 柔和居中缩放浮现（`75% → 100%` + `fade` + `decel="65000"`）与盒状展开
```xml
<p:par>
  <p:cTn id="30" presetID="23" presetClass="entr" presetSubtype="16" decel="65000" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:set>
        <p:cBhvr>
          <p:cTn id="31" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="21"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:animEffect transition="in" filter="fade">
        <p:cBhvr>
          <p:cTn id="32" dur="450"/>
          <p:tgtEl><p:spTgt spid="21"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>
      <p:animScale>
        <p:cBhvr>
          <p:cTn id="33" dur="450" fill="hold"/>
          <p:tgtEl><p:spTgt spid="21"/></p:tgtEl>
        </p:cBhvr>
        <p:from x="75000" y="75000"/>
        <p:to x="100000" y="100000"/>
      </p:animScale>
    </p:childTnLst>
  </p:cTn>
</p:par>
```
*(注：`zoom_box` 纯几何盒状中心展开：`presetID="4" presetSubtype="32"`，`decel="0"`，以单个 `<p:animEffect transition="in" filter="box(out)"/>` 替代 `fade + animScale`。纯净 `fade` 则为 `presetID="10" presetSubtype="0"` + `vis_set` + `<p:animEffect transition="in" filter="fade"/>`。)*

#### (5) `blinds_in` — 元素级百叶窗浮现（`presetID="3"`）
- 水平百叶条（`blinds_horz`）：`presetSubtype="10"`, `filter="blinds(horizontal)"`
- 垂直百叶条（`blinds_vert`）：`presetSubtype="5"`, `filter="blinds(vertical)"`

```xml
<p:par>
  <p:cTn id="40" presetID="3" presetClass="entr" presetSubtype="10" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:set>
        <p:cBhvr>
          <p:cTn id="41" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="25"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:animEffect transition="in" filter="blinds(horizontal)">
        <p:cBhvr>
          <p:cTn id="42" dur="480"/>
          <p:tgtEl><p:spTgt spid="25"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

---

## 五、四层 `<p:timing>` 时间树、`afterEffect` 累积偏移与 `<p:bldLst>` 铁律

### 1. 四层 `<p:par>` 时间树架构与 `afterEffect` 累积毫秒偏移规范（【大坑 3】）
> **禁写 `<p:tn val="..."/>` 铁律**：真机实测表明，若在第 2 层 `<p:par>` 写 `<p:cond evt="onEnd"><p:tn val="prev_id"/></p:cond>`，PowerPoint 放映与 `CreateVideo()` **会直接静默跳过不播放**！

**PowerPoint 16.0 原厂编译规则**：
1. **根层（`tmRoot`）**：`<p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">` 包裹所有 `<p:seq>`（主序列 `mainSeq` 与若干自由触发序列 `interactiveSeq`）。
2. **第 1 层（点击步容器 `<p:par>`）**：位于 `mainSeq`（或 `interactiveSeq` 内部包裹层）下。鼠标单击触发设 `<p:cond delay="indefinite"/>`；进页自动播放设 `<p:cond delay="0"/>`（此时首元素 `nodeType="withEffect"`）。该层内部建立以本次激活时刻 $t=0$ 为绝对零点的波容器列表。
3. **第 2 层（波容器 `<p:par>`，Wave Container）**：
   - **第 1 波（`w_idx == 0`，含 `clickEffect` 及同波所有 `withEffect`）**：第 2 层写 `<p:cond delay="0"/>`。计算波内最大结束时间：
     $$T_{\text{wave1}} = \max_i(\text{delay}_i + \text{dur}_i)$$
     （例如 4 卡片错峰 `0, 120, 240, 360ms`、每张 `480ms`，则 $T_{\text{wave1}} = 360 + 480 = 840\text{ms}$）。
   - **第 $k$ 波（`afterEffect` 触发新波）**：新建第 2 层 `<p:par>`，其 `<p:stCondLst>` 直接写 **`<p:cond delay="cum_wave_end_ms"/>`**（即上一波结束的累积毫秒数 `840`），而第 3 层 `nodeType="afterEffect"` 自身的 `<p:stCondLst>` 写自身的额外等待延迟（如 `<p:cond delay="100"/>`），之后更新 `cum_wave_end_ms = wave_start_ms + max_end_in_wave`。
4. **第 3 层（效果容器 `<p:par>`）**：携带 `presetID`、`presetClass`、`presetSubtype`、`accel`/`decel`、`fill="hold"`、`grpId="0"`、`nodeType="clickEffect" | "withEffect" | "afterEffect"`，其内部挂载具体行为（`<p:set>` / `<p:animEffect>` / `<p:animMotion>` / `<p:animScale>` / `<p:animRot>` / `<p:anim>`）。

### 2. 流式错峰级联（`cascade`）+ `afterEffect` 完整 `<p:timing>` 模板
> **真机实测表现（Slide 18 @ 24fps）**：单击 1 次鼠标，第 1 波内 4 张卡片分别在 `+0ms` (`f=693`)、`+125ms` (`f=696`)、`+250ms` (`f=699`)、`+375ms` (`f=702`) 依次丝滑上浮；第 2 波总结条在 `840ms + 100ms` 后无需二次点击自动向右擦除收尾。

```xml
<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:tnLst>
    <p:par>
      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
        <p:childTnLst>
          <p:seq concurrent="1" nextAc="seek">
            <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
              <p:childTnLst>
                <!-- 第 1 层：单次鼠标点击步 (delay="indefinite")；进页自动播放则设 delay="0" 且首元素 nodeType="withEffect" -->
                <p:par>
                  <p:cTn id="3" fill="hold">
                    <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                    <p:childTnLst>

                      <!-- 第 2 层 Wave 1 (delay="0")：承载 1 个 clickEffect + 3 个错峰延迟 withEffect -->
                      <p:par>
                        <p:cTn id="4" fill="hold">
                          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                          <p:childTnLst>
                            <!-- 元素 1：clickEffect, delay="0", dur="480" -->
                            <p:par>
                              <p:cTn id="5" presetID="42" presetClass="entr" presetSubtype="0" decel="65000" fill="hold" grpId="0" nodeType="clickEffect">
                                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                <p:childTnLst><!-- set visibility + fade + animMotion --></p:childTnLst>
                              </p:cTn>
                            </p:par>
                            <!-- 元素 2：withEffect, delay="120", dur="480" -->
                            <p:par>
                              <p:cTn id="9" presetID="42" presetClass="entr" presetSubtype="0" decel="65000" fill="hold" grpId="0" nodeType="withEffect">
                                <p:stCondLst><p:cond delay="120"/></p:stCondLst>
                                <p:childTnLst><!-- set visibility + fade + animMotion --></p:childTnLst>
                              </p:cTn>
                            </p:par>
                            <!-- 元素 3：withEffect, delay="240", dur="480" -->
                            <p:par>
                              <p:cTn id="13" presetID="42" presetClass="entr" presetSubtype="0" decel="65000" fill="hold" grpId="0" nodeType="withEffect">
                                <p:stCondLst><p:cond delay="240"/></p:stCondLst>
                                <p:childTnLst><!-- set visibility + fade + animMotion --></p:childTnLst>
                              </p:cTn>
                            </p:par>
                            <!-- 元素 4：withEffect, delay="360", dur="480" -> Wave 1 结束于 360+480 = 840ms -->
                            <p:par>
                              <p:cTn id="17" presetID="42" presetClass="entr" presetSubtype="0" decel="65000" fill="hold" grpId="0" nodeType="withEffect">
                                <p:stCondLst><p:cond delay="360"/></p:stCondLst>
                                <p:childTnLst><!-- set visibility + fade + animMotion --></p:childTnLst>
                              </p:cTn>
                            </p:par>
                          </p:childTnLst>
                        </p:cTn>
                      </p:par>

                      <!-- 第 2 层 Wave 2 (delay="840" 即上一波结束累积毫秒数！)：承载紧接其后的 afterEffect -->
                      <p:par>
                        <p:cTn id="21" fill="hold">
                          <p:stCondLst><p:cond delay="840"/></p:stCondLst>
                          <p:childTnLst>
                            <p:par>
                              <p:cTn id="22" presetID="22" presetClass="entr" presetSubtype="8" fill="hold" grpId="0" nodeType="afterEffect">
                                <p:stCondLst><p:cond delay="100"/></p:stCondLst>
                                <p:childTnLst><!-- set visibility + animEffect wipe(left) --></p:childTnLst>
                              </p:cTn>
                            </p:par>
                          </p:childTnLst>
                        </p:cTn>
                      </p:par>

                    </p:childTnLst>
                  </p:cTn>
                </p:par>
              </p:childTnLst>
            </p:cTn>
            <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
            <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
          </p:seq>
        </p:childTnLst>
      </p:cTn>
    </p:par>
  </p:tnLst>
  <!-- 必带 bldLst 注册首次动作为 entr 的形状 spid，确保进入页面时初始隐藏 -->
  <p:bldLst>
    <p:bldP spid="2" grpId="0" animBg="1"/>
    <p:bldP spid="3" grpId="0" animBg="1"/>
    <p:bldP spid="4" grpId="0" animBg="1"/>
    <p:bldP spid="5" grpId="0" animBg="1"/>
    <p:bldP spid="6" grpId="0" animBg="1"/>
  </p:bldLst>
</p:timing>
```

### 3. `<p:bldLst>` 注册铁律与“禁混绑 `entr` + `scale_pop`”铁律
1. **首次动作追踪铁律（`first_class[spid] == "entr"`）**：
   - `<p:bldLst>` 的作用是告知 PowerPoint“这些形状在进页第 0 帧必须初始隐藏，等待进入动画触发时才显示”。
   - **只有本页首次动画类别为 `entr`（进入）的 `spid` 才可注册进 `<p:bldLst>`**（如普通进场元素、翻转闪卡的背面 `back_id`、`quiz` 正确项揭示的解析面板 `ans_id`）。
   - **严禁入 `bldLst` 的情况**：首次动作为路径（`path`：`move_by` / `arc_by` / `shake`）、强调（`emph`：`scale_pop` / `spin`）或退出（`exit`：`fade_out` / `wipe_out_ltr` / `zoom_out` / `barn_out_vert` / 刮刮卡 `scratch_cards` 涂层 `mask_id` / 翻转闪卡正面 `front_id`）的元素，进页必须天然可见，**绝对禁止写入 `<p:bldLst>`**！
   - 若本页没有任何首次动作为 `entr` 的元素（`entr_spids` 为空），则整页不输出 `<p:bldLst/>` 标签；若无 `mainSeq` 动作（仅含 `interactiveSeq`），则 `<p:tnLst>/<p:par>/<p:cTn>/<p:childTnLst>` 内不留空 `mainSeq` 节点。
2. **同一形状禁混绑 `entr` + `scale_pop` 铁律**：
   - 真机实测发现：PowerPoint 在同一形状上先后绑定 `entr` 与 `<p:animScale>` (`scale_pop`) 时，会在点击前**提前泄露该形状的静态底框**！
   - **修正方案**：若需要弹出感，进场直接使用 `"zoom_in"`（`75% → 100% + fade`）；仅对进页初始可见的锚点对象（或 `quiz` 中进页可见的正确选项按钮）使用 `"scale_pop"`。

---

## 六、高阶运动、路径、退场与微交互底层 XML 原型

> 依据 `02_engine_and_tools/ppt_motion_kit.py` 实测校验实现（默认画布基准 `SLIDE_W_IN = 13.333"`, `SLIDE_H_IN = 7.5"`）。

### 1. 全量动效预设总表（`PRESET_ALIASES` 28 个别名）
| 别名 (`preset`) | `presetClass` | `presetID` | `presetSubtype` | 默认缓动 (`accel` / `decel`) | 核心底层 XML 机制 |
| :--- | :---: | :---: | :---: | :--- | :--- |
| `fade` | `entr` | `10` | `0` | `0` / 用户可选 | `vis_set` + `animEffect filter="fade"` |
| `float_up` | `entr` | `42` | `0` | `0` / `65000` | `vis_set` + `fade` + `animMotion path="M 0 0.0700 L 0 0"` |
| `fly_bottom` / `fly_left` / `fly_right` / `fly_top` | `entr` | `2` | `4` / `8` / `2` / `1` | `0` / `70000` | `vis_set` + 双 `<p:anim>` (`ppt_x`, `ppt_y`) |
| `wipe_ltr` / `wipe_rtl` / `wipe_btt` / `wipe_ttb` | `entr` | `22` | `8` / `2` / `4` / `1` | `0` / 用户可选 | `vis_set` + `animEffect filter="wipe(left/right/down/up)"` |
| `zoom_in` | `entr` | `23` | `16` | `0` / `65000` | `vis_set` + `fade` + `animScale (75000 → 100000)` |
| `zoom_box` | `entr` | `4` | `32` | `0` / `0` | `vis_set` + `animEffect filter="box(out)"` |
| `blinds_horz` / `blinds_vert` | `entr` | `3` | `10` / `5` | `0` / `0` | `vis_set` + `animEffect filter="blinds(horizontal/vertical)"` |
| `barn_in_vert` | `entr` | `16` | `26` | `0` / `70000` | `vis_set` + `animEffect filter="barn(outVertical)"`（180° 翻转后半程） |
| `scale_pop` / `pulse` | `emph` | `6` | `0` | `0` / `50000`（行为层） | `<p:animScale>` `autoRev="1"`，`dur = max(140, dur_ms//2)` |
| `spin` | `emph` | `8` | `0` | `20000` / `60000`（行为层） | `<p:animRot by="deg*60000">` `attrName="r"` |
| `shake` / `teeter` | `path` | `0` | `0` | `0` / `0` | `<p:animMotion>` 往返水平震荡 `±0.012 → ±0.007 → 0` |
| `move_by` | `path` | `0` | `0` | `25000` / `55000`（行为层） | `<p:animMotion>` 相对画布直线路径 `M 0 0 L nx ny` |
| `arc_by` | `path` | `0` | `0` | `20000` / `50000`（行为层） | `<p:animMotion>` 三次贝塞尔抛物线 `M 0 0 C ...` |
| `fade_out` | `exit` | `10` | `0` | `0` / `0` | `animEffect transition="out" filter="fade"` + `vis_hide` |
| `wipe_out_ltr` / `wipe_out_rtl` | `exit` | `22` | `8` / `2` | `0` / `0` | `animEffect transition="out" filter="wipe(left/right)"` + `vis_hide` |
| `zoom_out` | `exit` | `23` | `32` | `0` / `0` | `animEffect transition="out" filter="fade"` + `animScale (100000 → 75000)` + `vis_hide` |
| `barn_out_vert` | `exit` | `16` | `13` | `70000` / `0` | `animEffect transition="out" filter="barn(inVertical)"` + `vis_hide`（180° 翻转前半程） |

---

### 2. 直线阻尼路径 `<p:animMotion>` (`move_by`)
将英寸位移 `(dx_in, dy_in)` 按 16:9 画布尺寸换算为相对比例坐标：
$$n_x = \frac{\text{dx\_in}}{13.333}, \quad n_y = \frac{\text{dy\_in}}{7.5}$$
默认 `accel="25000"`（25% 平滑启动）、`decel="55000"`（55% 阻尼刹停）。注意：`move_by` 元素的 `spid` **不入 `bldLst`**。

```xml
<p:par>
  <p:cTn id="50" presetID="0" presetClass="path" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:animMotion origin="layout" path="M 0 0 L 0.33301 0.00000" pathEditMode="relative">
        <p:cBhvr>
          <p:cTn id="51" dur="1200" accel="25000" decel="55000" fill="hold"/>
          <p:tgtEl><p:spTgt spid="30"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
        </p:cBhvr>
      </p:animMotion>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

### 3. 三次贝塞尔抛物线路径 (`arc_by` 相对画布比例换算)
给定终点位移 `(dx_in, dy_in)` 与拱高 `arc_h_in`（负值表示向上跃起拱高，默认 `-1.4"`）：
$$n_x = \frac{\text{dx\_in}}{13.333}, \quad n_y = \frac{\text{dy\_in}}{7.5}, \quad p_y = \frac{\text{arc\_h\_in}}{7.5}$$
三次贝塞尔控制点精确换算公式（对应 `path="M 0 0 C c1x c1y c2x c2y nx ny"`）：
$$c_{1x} = 0.333\, n_x, \quad c_{2x} = 0.667\, n_x$$
$$c_{1y} = 0.333\, n_y + 1.333\, p_y, \quad c_{2y} = 0.667\, n_y + 1.333\, p_y$$
默认 `accel="20000"`、`decel="50000"`。

```xml
<!-- 示例：dx=4.8", dy=0.2", arc_h=-1.7" (nx=0.36001, ny=0.02667, peak_ny=-0.22667) -->
<p:par>
  <p:cTn id="52" presetID="0" presetClass="path" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:animMotion origin="layout" path="M 0 0 C 0.11988 -0.29327 0.24013 -0.28436 0.36001 0.02667" pathEditMode="relative">
        <p:cBhvr>
          <p:cTn id="53" dur="850" accel="20000" decel="50000" fill="hold"/>
          <p:tgtEl><p:spTgt spid="31"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
        </p:cBhvr>
      </p:animMotion>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

### 4. 精确角度旋转 `<p:animRot>` (`spin`)
角度换算单位为 **`1/60000 度`**：`rot_units = int(round(deg * 60000))`（例如 `180° -> 10800000`、`360° -> 21600000`、`90° -> 5400000`、`45°逆时针(-45°) -> -2700000`）。行为层默认 `accel="20000"`, `decel="60000"`, `attrName="r"`。

```xml
<p:par>
  <p:cTn id="54" presetID="8" presetClass="emph" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:animRot by="10800000">
        <p:cBhvr>
          <p:cTn id="55" dur="700" accel="20000" decel="60000" fill="hold"/>
          <p:tgtEl><p:spTgt spid="32"/></p:tgtEl>
          <p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst>
        </p:cBhvr>
      </p:animRot>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

### 5. 注意力脉冲呼吸 `<p:animScale>` (`scale_pop`)
半程时长 `half_dur = max(140, dur_ms // 2)`，通过 `autoRev="1"` 自动回弹恢复原尺寸，总耗时 `eff_dur = half_dur * 2`；`by` 比例为 `int(round(scale_mult * 100000))`（默认 `1.15 -> 115000`）。严禁对同页已绑 `entr` 的形状混绑！

```xml
<p:par>
  <p:cTn id="56" presetID="6" presetClass="emph" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:animScale>
        <p:cBhvr>
          <p:cTn id="57" dur="180" autoRev="1" decel="50000"/>
          <p:tgtEl><p:spTgt spid="33"/></p:tgtEl>
        </p:cBhvr>
        <p:by x="115000" y="115000"/>
      </p:animScale>
    </p:childTnLst>
  </p:cTn>
</p:par>
```

### 6. 原位退场换新（`exit` + `after` `visibility="hidden"`）
所有退出动画（`fade_out`, `wipe_out_ltr`, `wipe_out_rtl`, `zoom_out`, `barn_out_vert`）都在行为末尾于 `delay = max(1, dur_ms - 1)` 注入 `style.visibility = "hidden"` 防止最后一帧残留；后接同一波组内第 2 个波容器的 `afterEffect`（`zoom_in` / `float_up`），即可实现**单页不翻页的原位纠错或猜想替换**。

```xml
<!-- 退场原位隐藏原型：fade_out (dur=400 -> hide_delay=399) -->
<p:par>
  <p:cTn id="60" presetID="10" presetClass="exit" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
    <p:childTnLst>
      <p:animEffect transition="out" filter="fade">
        <p:cBhvr>
          <p:cTn id="61" dur="400"/>
          <p:tgtEl><p:spTgt spid="34"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>
      <p:set>
        <p:cBhvr>
          <p:cTn id="62" dur="1" fill="hold"><p:stCondLst><p:cond delay="399"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="34"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="hidden"/></p:to>
      </p:set>
    </p:childTnLst>
  </p:cTn>
</p:par>
```
*(若为 `zoom_out`：`presetID="23" presetSubtype="32"`，`filter="fade"` + `<p:animScale><p:from x="100000" y="100000"/><p:to x="75000" y="75000"/></p:animScale>` + `vis_hide`；若为 `wipe_out_ltr`：`presetID="22" presetSubtype="8"`，`filter="wipe(left)"` + `vis_hide`。)*

### 7. 180° 物理加速-阻尼翻转闪卡（`flip_cards`：`barn(inVertical)` + `barn(outVertical)`）
- **物理真实感密码**：真实卡片翻转前半程因旋转投影面积减小而呈“加速折叠”感，后半程因展开复位呈“阻尼减速”感：
  - **前半程折叠退场（`barn_out_vert`）**：`front_id`（进页可见，**不入 `bldLst`**），`presetID="16" presetClass="exit" presetSubtype="13" accel="70000"`，`filter="barn(inVertical)"`（`dur = half_ms`，默认 `210ms`）+ `vis_hide`；
  - **后半程展开揭晓（`barn_in_vert`）**：`back_id`（必须注册进 `bldLst` 初始隐藏！），放于第 2 波容器（`<p:cond delay="half_ms"/>`），`presetID="16" presetClass="entr" presetSubtype="26" decel="70000" nodeType="afterEffect"`，`vis_set` + `filter="barn(outVertical)"`（`dur = half_ms + 10`）。
- 正反卡必须共享完全一致的 `(x, y, w, h)`，且均须采用单对象 `addText(..., { shape: roundRect })` 合一。

```xml
<p:seq concurrent="1" nextAc="seek">
  <p:cTn id="70" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
    <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="40"/></p:tgtEl></p:cond></p:stCondLst>
    <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
    <p:childTnLst>
      <p:par>
        <p:cTn id="71" fill="hold">
          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
          <p:childTnLst>
            <!-- Wave 1 (0ms)：Front_1 70% 加速向垂直中轴折叠退场 -->
            <p:par>
              <p:cTn id="72" fill="hold">
                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="73" presetID="16" presetClass="exit" presetSubtype="13" accel="70000" fill="hold" grpId="0" nodeType="clickEffect">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>
                        <p:animEffect transition="out" filter="barn(inVertical)">
                          <p:cBhvr><p:cTn id="74" dur="210"/><p:tgtEl><p:spTgt spid="40"/></p:tgtEl></p:cBhvr>
                        </p:animEffect>
                        <p:set>
                          <p:cBhvr>
                            <p:cTn id="75" dur="1" fill="hold"><p:stCondLst><p:cond delay="209"/></p:stCondLst></p:cTn>
                            <p:tgtEl><p:spTgt spid="40"/></p:tgtEl>
                            <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                          </p:cBhvr>
                          <p:to><p:strVal val="hidden"/></p:to>
                        </p:set>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:par>
            <!-- Wave 2 (delay=210ms)：Back_1 70% 阻尼从垂直中轴展开显现 -->
            <p:par>
              <p:cTn id="76" fill="hold">
                <p:stCondLst><p:cond delay="210"/></p:stCondLst>
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="77" presetID="16" presetClass="entr" presetSubtype="26" decel="70000" fill="hold" grpId="0" nodeType="afterEffect">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>
                        <p:set>
                          <p:cBhvr>
                            <p:cTn id="78" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                            <p:tgtEl><p:spTgt spid="41"/></p:tgtEl>
                            <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                          </p:cBhvr>
                          <p:to><p:strVal val="visible"/></p:to>
                        </p:set>
                        <p:animEffect transition="in" filter="barn(outVertical)">
                          <p:cBhvr><p:cTn id="79" dur="220"/><p:tgtEl><p:spTgt spid="41"/></p:tgtEl></p:cBhvr>
                        </p:animEffect>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:par>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:childTnLst>
  </p:cTn>
  <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="40"/></p:tgtEl></p:cond></p:nextCondLst>
</p:seq>
```

### 8. 原生手摸刮刮卡擦除 (`scratch_cards`)
点击磨砂涂层自身 `mask_id`，触发 `wipe_out_ltr`（默认 `520ms`）擦除退场并置 `hidden` 露出底层答案图。`mask_id` 首次动作为 `exit`，**严禁写入 `bldLst`**。

```xml
<p:seq concurrent="1" nextAc="seek">
  <p:cTn id="80" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
    <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="45"/></p:tgtEl></p:cond></p:stCondLst>
    <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
    <p:childTnLst>
      <p:par>
        <p:cTn id="81" fill="hold">
          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
          <p:childTnLst>
            <p:par>
              <p:cTn id="82" fill="hold">
                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="83" presetID="22" presetClass="exit" presetSubtype="8" fill="hold" grpId="0" nodeType="clickEffect">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>
                        <p:animEffect transition="out" filter="wipe(left)">
                          <p:cBhvr><p:cTn id="84" dur="520"/><p:tgtEl><p:spTgt spid="45"/></p:tgtEl></p:cBhvr>
                        </p:animEffect>
                        <p:set>
                          <p:cBhvr>
                            <p:cTn id="85" dur="1" fill="hold"><p:stCondLst><p:cond delay="519"/></p:stCondLst></p:cTn>
                            <p:tgtEl><p:spTgt spid="45"/></p:tgtEl>
                            <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                          </p:cBhvr>
                          <p:to><p:strVal val="hidden"/></p:to>
                        </p:set>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:par>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:childTnLst>
  </p:cTn>
  <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="45"/></p:tgtEl></p:cond></p:nextCondLst>
</p:seq>
```

### 9. 多分支任意顺序点击触发器 `<p:seq concurrent="1" nextAc="seek">` 与正误双反馈选择题 (`quiz`)
每组自由触发按钮必须分配独立的 `<p:seq concurrent="1" nextAc="seek">` 节点，设 `nodeType="interactiveSeq"`、`restart="whenNotActive"`、`evtFilter="cancelBubble"`，并在结尾挂载 `<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>` 与 `<p:nextCondLst><p:cond evt="onClick" delay="0">...` 支持任意顺序独立重放：

- **错误选项 (`wrong` -> `shake`)**：原地微震 `380ms`（路径 `M 0 0 L -0.012 0 L 0.012 0 L -0.007 0 L 0.007 0 L 0 0`），不跳页、不注册进 `bldLst`，给学生保留二次纠错机会。
- **正确选项 (`right` -> `scale_pop` + `withEffect` 揭示解析)**：点击按钮本身触发 `scale_pop`（`360ms`，不入 `bldLst`），同波内 `nodeType="withEffect" delay="80"` 触发解析卡片 `ans_id` 执行 `zoom_in`（`440ms`，`ans_id` 必须注册进 `bldLst`）。

```xml
<!-- Quiz 错项摇晃触发序列 (w_btn_id = 51) -->
<p:seq concurrent="1" nextAc="seek">
  <p:cTn id="90" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
    <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="51"/></p:tgtEl></p:cond></p:stCondLst>
    <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
    <p:childTnLst>
      <p:par>
        <p:cTn id="91" fill="hold">
          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
          <p:childTnLst>
            <p:par>
              <p:cTn id="92" fill="hold">
                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="93" presetID="0" presetClass="path" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>
                        <p:animMotion origin="layout" path="M 0 0 L -0.012 0 L 0.012 0 L -0.007 0 L 0.007 0 L 0 0" pathEditMode="relative">
                          <p:cBhvr>
                            <p:cTn id="94" dur="380" fill="hold"/>
                            <p:tgtEl><p:spTgt spid="51"/></p:tgtEl>
                            <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
                          </p:cBhvr>
                        </p:animMotion>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:par>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:childTnLst>
  </p:cTn>
  <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="51"/></p:tgtEl></p:cond></p:nextCondLst>
</p:seq>

<!-- Quiz 对项脉冲 + 解析卡浮现触发序列 (r_btn_id = 52, ans_id = 55) -->
<p:seq concurrent="1" nextAc="seek">
  <p:cTn id="95" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
    <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="52"/></p:tgtEl></p:cond></p:stCondLst>
    <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
    <p:childTnLst>
      <p:par>
        <p:cTn id="96" fill="hold">
          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
          <p:childTnLst>
            <p:par>
              <p:cTn id="97" fill="hold">
                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                <p:childTnLst>
                  <!-- r_btn_id 脉冲缩放 -->
                  <p:par>
                    <p:cTn id="98" presetID="6" presetClass="emph" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>
                        <p:animScale>
                          <p:cBhvr><p:cTn id="99" dur="180" autoRev="1" decel="50000"/><p:tgtEl><p:spTgt spid="52"/></p:tgtEl></p:cBhvr>
                          <p:by x="115000" y="115000"/>
                        </p:animScale>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                  <!-- ans_id 解析卡延迟 80ms 缩放浮现 (需入 bldLst) -->
                  <p:par>
                    <p:cTn id="100" presetID="23" presetClass="entr" presetSubtype="16" decel="65000" fill="hold" grpId="0" nodeType="withEffect">
                      <p:stCondLst><p:cond delay="80"/></p:stCondLst>
                      <p:childTnLst>
                        <p:set>
                          <p:cBhvr>
                            <p:cTn id="101" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                            <p:tgtEl><p:spTgt spid="55"/></p:tgtEl>
                            <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                          </p:cBhvr>
                          <p:to><p:strVal val="visible"/></p:to>
                        </p:set>
                        <p:animEffect transition="in" filter="fade">
                          <p:cBhvr><p:cTn id="102" dur="440"/><p:tgtEl><p:spTgt spid="55"/></p:tgtEl></p:cBhvr>
                        </p:animEffect>
                        <p:animScale>
                          <p:cBhvr><p:cTn id="103" dur="440" fill="hold"/><p:tgtEl><p:spTgt spid="55"/></p:tgtEl></p:cBhvr>
                          <p:from x="75000" y="75000"/><p:to x="100000" y="100000"/>
                        </p:animScale>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:par>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:childTnLst>
  </p:cTn>
  <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="52"/></p:tgtEl></p:cond></p:nextCondLst>
</p:seq>
```

---

## 七、聚光灯光学遮罩与竞赛答题状态机（希沃触屏零翻车规范）

### 1. 希沃触屏防误翻页锁 `advClick="0"` (`lock_click`) 与触发按钮合一铁律
- **防误翻页锁**：在全部课堂互动页（选题总览、刮刮卡、翻转闪卡、答题页）的 `<p:transition>` 上显式写入 **`advClick="0"`**（在 `ppt_motion_kit.py` 中配置 `"lock_click": true`）。师生在触屏上点偏到按钮边缘空白处时绝不跳转到无关下一页。
- **组合转单图 / 隐形热区超链接防灰铁律（`BV1kg4y1v7tX`）**：PowerPoint 禁止直接给多形状组合（`<p:grpSp>`）添加 `<a:hlinkClick>`（界面置灰）；且“底框矩形 + 上层独立文本框”分离叠加会导致点击文字中心时事件被文本框拦截。代码侧必须二选一：① 合并为单对象 `addText(..., { shape: pres.ShapeType.roundRect, objectName: "Btn_1" })` 或单一透明 PNG；② 在组合上方盖一层无轮廓 + `99%–100%` 透明矩形热区专门挂载超链接或触发器。

### 2. 竞赛选题-正误两级状态机闭环（`BV1kg4y1v7tX` + `quiz`）
1. **一级总览调度层**：
   - **母版锁静 + 前景动态飞过**：将背景渐变/装饰插画下沉至母版（Slide Master Layout），前景题卡采用“飞过 + 弹跳”切换（压短至 `500–700ms`），点击进出时背景纹丝不动。
   - **跳转 + 自身触发消隐**：每个选题按钮 `题目_i` 同时绑定超链接跳至第 `K_i` 答题页 + `interactiveSeq` 触发自身执行 `zoom_out`（`500ms`）退出。答题完毕点左下角“返回”胶囊超链接回到总览页时，PPT 保持本页已触发状态，**已答题目自动消隐**防重复抽题。
2. **二级单题卡片骨架与反馈层（`13.333" × 7.5"`）**：
   - 居中悬浮主卡片 `{ x: 2.57, y: 1.45, w: 8.20, h: 4.45, rectRadius: 0.18 }` + `1pt` 浅白外框（`transparency: 35%`）；上缘题型标签胶囊（`w: 2.4", h: 0.42"`）；底部对称双功能胶囊（`y: 5.55"`, `w: 1.55", h: 0.46"`：左珊瑚红 `返回` 超链接 + 右暖橙黄 `答案` 触发器或内置 `quiz` 选项组）。

### 3. 舞台聚光灯遮罩与局部微放大（实证 `BV1de411j7J8`）
- **五层 Z-Order 原生参数**：
  - `L0`：基准内容全景图层（`x: 0, y: 0, w: 13.333, h: 7.5`）。
  - `L1`：暗房压暗遮罩层——纯黑 `#000000` 全屏矩形，**透明度 `25%`**（即不透明度 `75%` / `alpha = 0.75` / RGBA `(0, 0, 0, 191)`），非焦点保留 `25%` 透出上下文，与焦点区形成 `4:1` 高反差。
  - `L2`：顶部光源锚点（悬置射灯去底 PNG，`y: 0..0.65"`，对齐三栏中心 `cx = 3.10", 6.67", 10.23"`）。
  - `L3`：局部高光窗——等大基准全景图与直径 `4.8"–5.2"` 圆形布尔相交，设置 **柔化边缘（Soft Edge）= `75pt`**（OOXML `<a:effectLst><a:softEdge rad="952500"/></a:effectLst>`，换算关系 `1pt = 12700 EMU`）。
- **工程化 Morph 追光灯配方（零兼容死角）**：
  - 预渲染 `3840×2160` 超大画布**反相径向柔边黑遮罩 PNG**（`03_asset_vault` / `vault.buildSpotlightMask`）：中心光孔 $R_{\text{inner}} \approx 160\text{px}$ 处 `alpha = 0`，羽化带 $\Delta R \approx 100\text{px}$ 用余弦插值 $0.5 \cdot (1 - \cos(\pi t))$ 从 `0` 过渡到 `191`，环带外全画幅 `alpha = 191`；
  - 跨页命名 `objectName: "!!spotlight_mask"`，平移遮罩中心对齐各栏坐标并配 `morph: 850`，实现舞台追光灯丝滑横向扫光；叠加微距放大镜时，局部图片放大 `1.20×–1.35×`（或跨页 Morph 放大 `2.0×–2.2×`）并加 `1.5pt–2.0pt` 浅白半透明圆框描边（`#FFFFFF`, `transparency: 40%`）。

---

## 八、工程引擎 API 极简调用规范（`02_engine_and_tools/ppt_motion_kit.py`）

在 `pptxgenjs` 脚本内给目标元素赋予唯一 `objectName`（严格单对象合一），生成 `.pptx` 后一行调用引擎注入：

```javascript
const { execFileSync } = require("child_process");
const MOTION_KIT = "02_engine_and_tools/ppt_motion_kit.py"; // 相对工作区根目录

const motionSpec = {
  2: {
    transition: "push_left",
    cascade: [
      {
        shapes: ["Card_1", "Card_2", "Card_3"],
        preset: "float_up",
        stagger_ms: 120,
        dur: 480,
        then_after: { shape: "Summary_Line", preset: "wipe_ltr", delay: 90, dur: 500 },
      },
    ],
  },
  3: {
    transition: "blinds_vert",
    steps: [
      [
        { shape: "Car_A", preset: "move_by", dx: 4.44, dy: 0, dur: 1200, trigger: "click" },
        { shape: "Item_1", preset: "arc_by", dx: 4.8, dy: 0.2, arc_h: -1.7, dur: 850, trigger: "with" },
        { shape: "Basket_A", preset: "scale_pop", scale: 1.12, dur: 360, trigger: "after", delay: 40 },
      ],
    ],
  },
  4: {
    transition: "page_curl",
    lock_click: true,
    flip_cards: [["Front_1", "Back_1", 210]],
    scratch_cards: ["Mask_1"],
    quiz: {
      wrong: ["Opt_A", "Opt_C"],
      right: [["Opt_B", "Ans_Panel", "zoom_in"]],
    },
  },
};

execFileSync("python", [MOTION_KIT, outPptx, "--spec-json", JSON.stringify(motionSpec)], { stdio: "inherit" });
```

### ZIP 重写与校验收口铁律
- `apply_motion_spec()` 重写 `.pptx` ZIP 包时必须显式跳过目录项（`if item.is_dir(): continue`），彻底消除云端协作 `folder entries` 告警。
- 每次注入后若需最高合规验证，须运行 XSD 全量校验（`validate.py`）确认 `All validations PASSED!`，再由子代理运行 `02_engine_and_tools/render_and_audit.py <deck.pptx> --check-motion` 审阅单张 4K 静态总览与 24fps 动画连拍胶片 `motion_filmstrip.jpg` 完成双闭环核验。
