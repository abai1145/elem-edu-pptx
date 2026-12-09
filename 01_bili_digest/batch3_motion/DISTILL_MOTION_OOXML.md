# 高阶 PPT 动效心法与原生 OOXML 切换/缓动动画真机蒸馏手册 (`DISTILL_MOTION_OOXML.md`)

> **实证基线**：
> 1. **B 站高阶动效与切换实战课音画精读（4K 单图合成法）**：拆解此前未收录的 2 节硬核原生动效教程（`BV1qL4y1T7k2` 页面切换高级玩法、`BV1234y1476U` 原生元素动画节奏与错峰时间轴）。
> 2. **本机正版 Microsoft PowerPoint 16.0 真机双闭环验证**：在 `_probe/probe_motion_suite.py` 构建 18 页纯 Python OOXML 注入测试集，100% 通过 `office/validate.py` 全量 70 项 XSD Schema 校验（`With NEW errors: 0` / `All validations PASSED!`），并经 PowerPoint COM `CreateVideo(24fps, 720p)` 导出 723 帧真机视频逐帧像素遥测核验生效。

---

## 一、B 站实战教程拆解与动效设计黄金法则

### 1. 调研样本元数据
| BV 号 | UP 主 / 标题 | 时长 | 核验数据（播放 / 收藏 / 收藏比） | 核心提炼价值 |
| :--- | :--- | :--- | :--- | :--- |
| `BV1qL4y1T7k2` | 设计师弎十二《万人嫌的PPT切换，原来可以这么玩！【PPT动画03】》 | 03:16 | 10.22万 / 2,656 / 2.60% | **“按切换物理特性逆向排版”**：长卷时间轴配 `推入`、对称双页配 `页面卷曲`、分栏网格配 `百叶窗` |
| `BV1234y1476U` | 设计师弎十二《一个小细节，让你的PPT动画更高级！【PPT动画04】》 | 04:08 | 4.47万 / 1,282 / 2.87% | **“单次点击 + `从上一项开始` + 等差微延迟”**：流式错峰级联时间轴、方向选项语义与组合节奏 |

---

### 2. 页面切换（Slide Transitions）的“版式强绑定”四大心法
> **第一性原理（源自 `BV1qL4y1T7k2`）**：“Low 的从来不是 PPT 自带切换，而是版面结构与切换的物理运动逻辑脱节。” 严禁脱离版式盲目乱套华丽特效。

1. **全景长卷 / 跨页时间轴 / 连续板书 → `push`（推入画卷切换）**
   - **痛点根治**：长流程或跨年时间轴硬塞一页会导致字号过小；拆成 2–3 页并保持背景装饰线/轴线首尾衔接，配合同向 **`push`**，既保留长卷整体感，又自然引导视线向前推进。
   - **方向铁律**：横向时间轴往右看后续阶段用 **`dir="l"`**（画卷向左推进，新页从右侧接上）；竖向长卷往下阅读用 **`dir="u"`**（画卷向上推进，新页从底部接上）；推荐时长 **`700–850ms`**。
2. **左右对称双栏 / 绘本故事 / 古诗词左图右文 → `page_curl`（双页立体卷曲）或 `pull`（揭开）**
   - **版式前提**：仅当版面明确划分为**左右对称书页（中缝留白或双栏阅读）**时，使用 `pageCurlDouble`（`900–1050ms`）才具有真实纸质绘本翻页高级感；普通单栏汇报页严禁乱用卷页。
3. **等分网格 / 规律对比表 / 多图阵列 → `blinds`（百叶窗切换）**
   - **版式前提**：当页面本身按垂直列（如 3–4 列对比模块）或水平行（多行三线表/词卡）规整切分时，配 `<p:blinds dir="vert"/>` 或 `dir="horz"`（`700–800ms`）产生整齐的翻牌秩序感。
4. **同源对象空间运镜 → `morph`（平滑切换）；情境破冰点缀 → `ripple`（涟漪）**
   - 跨页共享 `!!同名元素` 的缩放、聚焦、视差展开首选 `morph`（`800–1000ms`）。
   - `ripple`（水波涟漪，`850–950ms`）仅用于课堂情境导入页（如江南水乡、池塘荷叶、科学水波实验开篇），**全套课件限用 ≤ 1 次**。

---

### 3. 元素进入动画（Entrance Animations）的高级感三要素

1. **流式错峰级联（Staggered Cascade）取代机械连点（源自 `BV1234y1476U` 画面 #08–#11）**
   - **反面教材**：一页 4 张并列卡片设 4 个 `clickEffect`（迫使讲者连按 4 次鼠标打断语流），或 `delay=0` 齐刷刷呆板蹦出。
   - **黄金参数**：同逻辑组并列元素，**仅第 1 个设 `nodeType="clickEffect"`（`delay="0"`），第 2..N 个全设 `nodeType="withEffect"`，延迟按 `+120ms`（3–4 项常规组）或 `+90ms`（5–6 项紧凑组）等差递增**（即 `0ms → 120ms → 240ms → 360ms`）。点 1 次鼠标，整组元素如流水涟漪般依次轻盈落位！
2. **阻尼平滑减速（Smooth End / `decel`）消灭匀速撞墙感**
   - 默认位移是死板的线性匀速运动。所有带位移/缩放的进入动画必须开启 **65%–70% 阻尼减速**：
     - **温和上浮 `float_up`（主力首选）**：仅向上短距浮动 **画布高度的 `6%–8%`（`0.06–0.08`）** + `fade` 渐显 + `decel="65000"`，耗时 **`420–520ms`**。比跨全屏飞入克制优雅十倍，适合 80% 的正文块、卡片与插图。
     - **四向丝滑飞入 `fly_in`**：仅用于需要大动势进场的边栏/底部抽屉面板，必须配 **`decel="70000"`**（70% 行程阻尼减速刹车），耗时 **`500–650ms`**。
     - **柔和居中缩放 `zoom_in`**：切忌从 `0%` 突兀炸开！采用 **`75% → 100%`（`<p:animScale>` `75000 → 100000`）+ `fade` 渐显 + `decel="65000"`**，耗时 **`420–500ms`**，呈现苹果发布会级的呼吸浮现感。
3. **擦除生长（`wipe`）的方向必须服从物理与阅读语义**
   - 横向时间轴线、箭头、进度条：**从左向右擦除生长**（`filter="wipe(left)"`，`500–650ms`）。
   - 柱状图数据柱、纵向生长图形：**从下向上擦除生长**（`filter="wipe(down)"`，`500–650ms`）。
   - 垂挂古风卷轴、向下引针连线：**从上向下擦除展开**（`filter="wipe(up)"`，`450–600ms`）。

---

### 4. 何时加动画 vs 何时必须克制不加（五条死红线）

| 场景类型 | 动效策略（克制铁律） |
| :--- | :--- |
| **跨页固定锚点**（顶栏一级导航、底栏 `01–04` 进度轴、小学课堂顶栏“学习任务条”、页码、角标） | **100% 严禁加任何进入动画！** 翻页瞬间必须稳如磐石在位，绝不允许每翻一页顶栏又重新飞入或闪烁一次。 |
| **封面页、章节过渡页、一句话金句页、低段大字识字单字页（全页 ≤ 20 字）** | **0 点击进入动画！** 仅靠页面切换（`fade` / `morph` / `push` / 绘本开卷 `page_curl`）一次完整呈现，绝不让老师多点一次空鼠标。 |
| **需要引导悬念 / 分步推导 / 防小学生视线提前跑偏的多要点教学页** | **必须加分步点击动画**（如先出问题 → 点 1 次出提示图 → 再点 1 次流式级联出 3 条结论；或用自由顺序点击触发器 `interactiveSeq`）。 |
| **已配置 `morph` 平滑运镜的页面** | 参与 `!!同名` Morph 位移缩放的主角元素**严禁叠加进入动画**（否则进入页面时会被隐藏，直接破坏 Morph 插值！）；仅对新页**新增的补充文字块**可配 1 组轻柔 `float_up` 或 `fade`。 |
| **单页动画复杂度上限** | 同一页内：**元素动画种类 ≤ 2 种**（如 `float_up` + 线条 `wipe`），**总鼠标点击步数 ≤ 3–4 次**；常规课堂与答辩**严禁使用弹跳、螺旋飞入、回旋、折断、玻璃碎裂**等杂耍特效。 |

---

## 二、真机核验最易踩的 4 个 OOXML 惊天大坑（必读！）

1. **【大坑 1】页面级 `<p:wipe>` 与元素级 `filter="wipe(...)"` 的方向参数定义恰好相反！**
   - 经 24fps 真机视频逐帧像素边界实测标定：
     - **页面切换 `<p:wipe dir="..."/>`**（以及 `<p:push>` / `<p:pull>` / `<p:cover>`）的 `dir` 表示**运动推进指向（Motion Vector）**。
     - **元素动画 `<p:animEffect transition="in" filter="wipe(...)"/>`** 括号内的单词表示**起始擦除边（Origin Edge）**，与视觉生长指向**完全相反**！

   | 期望屏幕视觉效果 | 页面切换 `<p:transition>` 写法 | 元素进入动画 `<p:animEffect>` 写法 | `presetSubtype` |
   | :--- | :--- | :--- | :--- |
   | **从左向右**推进 / 生长（`Left → Right`，时间轴/进度条首选） | `<p:wipe dir="r"/>` / `<p:push dir="r"/>` | **`filter="wipe(left)"`** | `"8"` |
   | **从右向左**推进 / 生长（`Right → Left`，横向长卷看下一页用 `push dir="l"`） | `<p:wipe dir="l"/>` / `<p:push dir="l"/>` | **`filter="wipe(right)"`** | `"2"` |
   | **从下向上**推进 / 生长（`Bottom → Top`，柱状图拔高/竖卷下滚用 `push dir="u"`） | `<p:wipe dir="u"/>` / `<p:push dir="u"/>` | **`filter="wipe(down)"`** | `"4"` |
   | **从上向下**推进 / 展开（`Top → Bottom`，垂挂引线/竖卷回滚） | `<p:wipe dir="d"/>` / `<p:push dir="d"/>` | **`filter="wipe(up)"`** | `"1"` |

2. **【大坑 2】拟真翻页卷曲（Page Curl）不在 `p14` 命名空间，而在 `p15` (`2012/main`) 的 `<p15:prstTrans>`！**
   - 微软 PowerPoint 16.0 根本不存在 `<p14:curl/>` 标签！原厂翻页卷曲是：
     - 命名空间：`xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"`
     - 双页书本卷曲：`<p15:prstTrans prst="pageCurlDouble"/>`（加 `invX="1"` 为反向左翻页）
     - 单页卷角翻页：`<p15:prstTrans prst="pageCurlSingle"/>`
     - 揭开贴纸剥离：`<p15:prstTrans prst="peelOff"/>`
   - 外层包 `<mc:Choice Requires="p15">`，`<mc:Fallback>` 降级为标准 `<p:pull dir="l"/>`（OOXML 1.0 的“揭开 Uncover”标签名为 `<p:pull/>`，而非 `<p:uncover/>`！）。

3. **【大坑 3】`afterEffect`（从上一项之后开始）在原厂 PowerPoint 中禁用 `<p:tn val="..."/>`，必须用第 2 层波容器的累积毫秒偏移！**
   - 真机实测发现：若在第 2 层 `<p:par>` 写 `<p:cond evt="onEnd"><p:tn val="prev_id"/></p:cond>`，PowerPoint 放映与 `CreateVideo()` **会直接静默跳过不播放**！
   - **PowerPoint 16.0 原厂编译规则**：同一个单击步（第 1 层 `<p:par>`, `delay="indefinite"`）下的所有第 2 层波容器 `<p:par>` 均以该次点击时刻 $t=0$ 为绝对零点：
     - 第 1 波（含 `clickEffect` 及同波所有 `withEffect`）：第 2 层 `<p:cond delay="0"/>`，计算波内最大结束时间 $T_{\text{wave1}} = \max_i(\text{delay}_i + \text{dur}_i)$（例如 `360ms + 480ms = 840ms`）；
     - 紧接其后的 `afterEffect`（第 2 波）：新建第 2 层 `<p:par>`，其 `<p:stCondLst>` 直接写 **`<p:cond delay="840"/>`**（即上一波结束累积毫秒数！），而第 3 层 `nodeType="afterEffect"` 自身的 `<p:stCondLst>` 写自身的额外延迟 `<p:cond delay="100"/>`！

4. **【大坑 4】如何让 `p14:dur`、`p14:ripple`、`p15:prstTrans`、`p159:morph` 100% 零警告通过 `office/validate.py` XSD 校验？**
   - 统一将所有带 `p14:dur` 的切换包裹在 `<mc:AlternateContent>` 内（在 `<mc:AlternateContent>` 节点上局部声明 `xmlns:mc`、`xmlns:p`、`xmlns:p14` 及按需的 `xmlns:p15` / `xmlns:p159`），`<mc:Fallback>` 内写纯 OOXML 1.0 `<p:transition spd="med"><p:.../></p:transition>`。这样既无需篡改 `<p:sld>` 根节点的 `mc:Ignorable`，又能 100% 通过严苛的 ISO-29500 XSD Schema 校验并在低版本软件优雅降级。
   - 元素顺序铁律：`<p:sld>` 子节点严格遵循 `p:cSld -> p:clrMapOvr -> mc:AlternateContent(p:transition) -> p:timing -> p:extLst`；所有参与进入动画的形状 `spid` 必须注册到 `<p:bldLst><p:bldP spid="..." grpId="0" animBg="1"/></p:bldLst>`（否则点击前形状不会初始隐藏！）。

---

## 三、经真机 `CreateVideo` + `validate.py` 100% 验证生效的精确 OOXML 模板库

### 1. 命名空间常量定义
```python
NS_P    = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC   = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14  = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P15  = "http://schemas.microsoft.com/office/powerpoint/2012/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
```

---

### 2. 六大类页面切换（Slide Transitions）精确 XML 模板

#### (1) `morph` — 按对象平滑切换（`Requires="p159"`）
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
- 横向时间轴向右看下一页：`dir="l"`（实测新页从右向左推入，`dx < 0`）
- 竖向长画卷向下看下一段：`dir="u"`（实测新页从底向上推入，`dy < 0`）
```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                     xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <mc:Choice Requires="p14">
    <p:transition spd="med" p14:dur="750">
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

#### (4) `page_curl` / `pull` (Uncover) / `cover` — 拟真书本卷曲翻页与揭开翻页
- **拟真双页卷曲（`Requires="p15"`，`prst="pageCurlDouble" | "pageCurlSingle" | "peelOff"`，反向翻页加 `invX="1"`，Fallback 自动降级为 `<p:pull dir="l"/>`）**：
```xml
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
```
- **标准揭开（Uncover = `<p:pull dir="l"/>`）与覆盖（Cover = `<p:cover dir="l"/>`）**：支持 8 方向 `l | r | u | d | lu | ru | ld | rd`，结构同 `push`，仅将 `<p:push dir="l"/>` 替换为 `<p:pull dir="l"/>` 或 `<p:cover dir="l"/>`。

#### (5) `ripple` — 水波涟漪切换（`Requires="p14"`，中心无 `dir` 属性，四角支持 `dir="lu" | "ru" | "ld" | "rd"`）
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

#### (6) `wipe` — 页面级擦除切换（`dir="r" | "l" | "u" | "d"`）
- 从左向右擦出新页用 `<p:wipe dir="r"/>`，结构同 `push`（包在 `<mc:Choice Requires="p14">` 内设置 `p14:dur="700"`）。

---

### 3. 五大类缓动元素进入动画（第 3 层 Effect `<p:par>` 精确 XML 模板）

> 所有进入动画的第 3 层 `<p:par>` 内第 1 个子行为**必须**是 `<p:set>` 将 `style.visibility` 设为 `visible`；`decel` 单位为 `1/1000 %`（`65000` = `65%` 阻尼平滑减速，`70000` = `70%` 阻尼平滑刹车）。

#### (1) `float_up` — 温和上浮浮现（主力推荐：透明度渐显 + 短距向上 `0.07` 相对路径 + `decel="65000"`）
- 实测落位精度：`err_xy = (0.0px, 0.0px)`，无跨屏眩晕感。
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
      <p:animMotion origin="layout" path="M 0 0.07 L 0 0" pathEditMode="relative">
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
- 四向精确参数映射（原厂公式，24fps 实测前 50% 时间完成 67% 位移，末端逐帧柔和刹车至 0）：
  - **自底部飞入 (`from_bottom`)**：`presetSubtype="4"`, `x0="#ppt_x"`, `y0="1+#ppt_h/2"`
  - **自左侧飞入 (`from_left`)**：`presetSubtype="8"`, `x0="0-#ppt_w/2"`, `y0="#ppt_y"`
  - **自右侧飞入 (`from_right`)**：`presetSubtype="2"`, `x0="1+#ppt_w/2"`, `y0="#ppt_y"`
  - **自顶部飞入 (`from_top`)**：`presetSubtype="1"`, `x0="#ppt_x"`, `y0="0-#ppt_h/2"`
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

#### (3) `wipe` — 四向擦除生长（`presetID="22"`，严守 Origin Edge 映射！）
- **向右生长 (`grow_right` / 自左侧擦入)**：`presetSubtype="8"`, `filter="wipe(left)"`
- **向左生长 (`grow_left` / 自右侧擦入)**：`presetSubtype="2"`, `filter="wipe(right)"`
- **向上生长 (`grow_up` / 自底部擦入)**：`presetSubtype="4"`, `filter="wipe(down)"`
- **向下生长 (`grow_down` / 自顶部擦入)**：`presetSubtype="1"`, `filter="wipe(up)"`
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

#### (4) `zoom_in` — 柔和居中缩放浮现（`75% → 100%` `<p:animScale>` + `fade` + `decel="65000"`，附 `box(out)` 备选）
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
*(注：若需纯几何盒状中心展开，可将 `presetID="4" presetSubtype="32"` 并用单个 `<p:animEffect transition="in" filter="box(out)"/>` 替代 `fade + animScale`。)*

#### (5) `blinds_in` — 元素级百叶窗浮现（`presetID="3"`）
- 水平百叶条：`presetSubtype="10"`, `filter="blinds(horizontal)"`
- 垂直百叶条：`presetSubtype="5"`, `filter="blinds(vertical)"`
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

### 4. 流式错峰级联（Staggered Cascade）+ `afterEffect` 原厂三层 `<p:timing>` 完整模板

> **真机实测表现（Slide 18 @ 24fps）**：
> - 单击 1 次鼠标：第 1 波内 4 张卡片分别在 `+0ms` (`f=693`)、`+125ms` (`f=696`)、`+250ms` (`f=699`)、`+375ms` (`f=702`) 依次丝滑上浮浮现；
> - 第 1 波最大结束时间为 `360 + 480 = 840ms`；第 2 波底部总结条设外层 `<p:cond delay="840"/>` + 内层 `nodeType="afterEffect"` `<p:cond delay="100"/>`，无需二次点击自动衔接向右擦除收尾！

```xml
<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:tnLst>
    <p:par>
      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
        <p:childTnLst>
          <p:seq concurrent="1" nextAc="seek">
            <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
              <p:childTnLst>
                <!-- 第 1 层：单次鼠标点击步 (delay="indefinite")；若希望进页自动播放则设 delay="0" 且首元素 nodeType="withEffect" -->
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
  <!-- 必带 bldLst 注册所有入场形状 spid，确保进入页面时初始隐藏 -->
  <p:bldLst>
    <p:bldP spid="2" grpId="0" animBg="1"/>
    <p:bldP spid="3" grpId="0" animBg="1"/>
    <p:bldP spid="4" grpId="0" animBg="1"/>
    <p:bldP spid="5" grpId="0" animBg="1"/>
    <p:bldP spid="6" grpId="0" animBg="1"/>
  </p:bldLst>
</p:timing>
```

---

## 四、给 `ppt_motion_kit.py` v2.0 升级的 API 设计建议

1. **统一语义化方向参数，屏蔽底层 `dir` 与 `filter` 的正反陷阱**：
   - 页面切换 `transition={"kind": "push", "dir": "left", "dur": 750}`（支持 `morph` / `push` / `blinds` / `page_curl` / `pull` / `cover` / `ripple` / `wipe` / `fade`）。
   - 元素动画 `wipe` 建议提供语义方向别名：`"grow_right"` (映射 `filter="wipe(left)"`)、`"grow_left"` (`wipe(right)`)、`"grow_up"` (`wipe(down)`)、`"grow_down"` (`wipe(up)`)，同时兼容底层别名并附清晰注释。
2. **一等公民支持流式级联语法（`cascade` 简写）**：
   - 例如 `{"cascade": ["Card1", "Card2", "Card3", "Card4"], "preset": "float_up", "step_delay": 120, "dur": 480}`：一行配置自动编译为 1 个 `clickEffect` + 3 个等差 `withEffect`，并自动维护 `cum_wave_end_ms` 支持后续衔接 `afterEffect` 与自由顺序课堂触发器 `interactiveSeq` 共存！
