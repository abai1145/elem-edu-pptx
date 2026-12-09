# 一句话丝滑原生动画与页面切换配方手册 (`MOTION_AND_TRANSITIONS.md`)

> 底层引擎：`scripts/ppt_motion_kit.py` v3.0（100% 微软原厂 OOXML + 70 项 XSD 校验通过 + 24fps 视频逐帧实测校准）。
> **核心价值**：一行 JSON / Python 字典即可注入带 `65%–70%` 阻尼减速缓动（SmoothEnd）的高阶进场动画、页面切换与任意顺序课堂点击触发器，**彻底告别手写冗长生硬的底层 XML**。

---

## 一、何时加动效、何时必须克制？（5 条黄金纪律）

1. **跨页固定锚点 100% 零进入动画**：顶栏一级导航、底栏 `01–04` 进度轴、课堂关卡印章/角标、页码必须翻页即稳如磐石在位，严禁每翻一页重新飞入或闪烁。
2. **封面、过渡页、≤20 字极简金句/大字页 0 点击动画**：只配优雅的页面切换（如水波 `ripple`、剧场拉幕 `curtains`、画卷推入 `push_left`），上屏即完整定格。
3. **参与 `!!同名` Morph 变形的元素严禁叠加进入动画**：Morph 依赖前后两页对象初始可见进行平滑插值，若给下页 `!!对象` 加了进入动画（初始隐藏），Morph 会直接失效！仅下页新增的解说文字可配 1 组 `float_up`。
4. **告别连点鼠标——并列组必用“单击流式错峰级联 (`cascade`)”**：3–4 张并列词卡、论点或田字格，绝不让老师连按 4 次鼠标，也绝不齐刷刷生硬蹦出；用 `cascade` 点 1 次鼠标，按 `120ms` 等差微延迟配合 `65%` 阻尼减速如水波般依次落位。
5. **全页克制上限**：单页动画种类 `≤ 2 种`，单页总点击步数 `≤ 3–4 步`；严禁弹跳、螺旋、回旋、碎裂等杂耍特效。

---

## 二、页面切换（Slide Transitions）版式物理绑定速查表

| 语义简写名 (`transition`) | 视觉物理效果与默认时长 | 最契合的版式与教学情境 |
| :--- | :--- | :--- |
| `"morph"` | 按对象空间平滑变形 (`850ms`) | 同源几何割补拼角、局部放大镜聚焦、水珠飞入诗行变标点（跨页对象赋同名 `objectName: "!!id"`） |
| `"push_left"` / `"push_up"` | 横向/纵向连绵画卷推入 (`780ms`) | **古诗词水墨山水横卷**（`push_left` 画卷向右展开）、历史/成长长轴演进（`push_up` 向下推进），要求前后两页边缘背景或轴线首尾衔接！ |
| `"page_curl"` / `"page_curl_single"` | 真实 3D 立体双页/单页翻书卷曲 (`950ms`) | **严格左右对称的古籍双页赏析、绘本故事跨页、电子课本翻阅**（非对称版式禁用） |
| `"curtains"` | 剧场立体帷幕向两侧拉开 (`1100ms`) | 低段童话剧场课、主题班会、绘本朗读开篇第 1→2 页仪式感揭幕（全套限用 1 次） |
| `"ripple"` | 湖面水波涟漪荡漾过渡 (`900ms`) | 写水古诗（《望洞庭》《饮湖上初晴后雨》）、科学水循环/声波课开篇（全套限用 1 次） |
| `"blinds_vert"` / `"blinds_horz"` | 垂直/水平秩序百叶窗翻转 (`750ms`) | **多列 Bento 矩阵、并列对比卡片、教研对比表格页**，与网格分栏线同向呼应 |
| `"pull_left"` / `"wipe_right"` | 杂志利落揭开 / 黑板擦亮擦除 (`720ms`) | 高密度说课/答辩章节利落翻篇（`pull_left`）、黑板板书总结页像板擦擦出新板面（`wipe_right`） |
| `"fade"` | 柔和呼吸溶解 (`650ms`) | 通用柔和过渡，拿不准版式方向时的最稳妥保底选择 |

---

## 三、元素进入动画（Entrance Presets）一句话选型表

| 预设名 (`preset`) | 缓动与运动细节（已校准 OOXML 方向） | 最佳适用对象 |
| :--- | :--- | :--- |
| `"float_up"` ⭐**主力首选** | 向上轻浮 `7%` 画布高 + 淡入 + **`65%` 阻尼减速刹停** | 几乎所有标题、论点悬挂条、古诗句、卡片组（温润高级，零撞墙感） |
| `"zoom_in"` / `"zoom_box"` | `75%→100%` 柔和居中放大 + 淡入 + `65%` 阻尼 | 田字格生字卡、绘本角色登场、互动触发揭晓的答案气泡 |
| `"wipe_ltr"` / `"wipe_rtl"` | **从左向右** (`ltr`) / 从右向左 (`rtl`) 线性擦除生长 | 时间轴横线、水墨分割线、破框引针、汉字横画、主腰带展开 |
| `"wipe_btt"` / `"wipe_ttb"` | **从下向上** (`btt`) / 从上向下 (`ttb`) 线性擦除生长 | **柱状图从底座向上拔高 (`wipe_btt`)**、树状板书垂线/古风竖排诗句展开 (`wipe_ttb`) |
| `"fly_bottom"` / `"fly_left"` / `"fly_right"` / `"fly_top"` | 四向长距滑入 + **`70%` 强阻尼平滑减速** | 底部总结抽屉栏、左右分屏大色块或插画滑入 |
| `"blinds_horz"` / `"blinds_vert"` | 元素原地水平/垂直百叶窗翻牌显现 | 识字词牌翻面、数据指标牌齐翻 |
| `"fade"` | 纯净透明度渐显 | 背景柔光层、低调补充注解 |

---

## 四、Node.js / CLI 一键注入极简调用示例

在 `pptxgenjs` 脚本给需要加动画或触发器的元素设置好唯一 `objectName`（**触发按钮严禁底框与文字拆成两层，必须单对象 `addText(..., { shape: pres.ShapeType.roundRect, objectName: "Btn_1" })`**），生成 `.pptx` 后直接一行注入：

```javascript
const path = require("path");
const os = require("os");
const { execFileSync } = require("child_process");
const MOTION_KIT = path.join(os.homedir(), ".gemini/config/skills/elem-edu-pptx/scripts/ppt_motion_kit.py");

const motionSpec = {
  2: {
    transition: "push_left",
    // 点 1 次鼠标：3 张卡片按 120ms 错峰阻尼上浮，紧接着底部结论条自动从左向右擦除生长！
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
    // 柱状图 4 根柱子从下向上错峰拔高生长
    steps: [
      [
        { shape: "Bar_1", preset: "wipe_btt", dur: 520, trigger: "click" },
        { shape: "Bar_2", preset: "wipe_btt", dur: 520, trigger: "with", delay: 110 },
        { shape: "Bar_3", preset: "wipe_btt", dur: 520, trigger: "with", delay: 220 },
        { shape: "Callout", preset: "float_up", dur: 450, trigger: "after", delay: 80 },
      ],
    ],
  },
  4: {
    transition: "page_curl",
    // 课堂任意顺序点击触发器（支持指定 zoom_in / float_up / wipe_ltr 揭晓动效！）
    triggers: [
      ["Btn_1", "Ans_1", "zoom_in"],
      ["Btn_2", "Ans_2", "zoom_in"],
      ["Btn_3", "Ans_3", "zoom_in"],
    ],
  },
};

execFileSync("python", [MOTION_KIT, OUT_PPTX, "--spec-json", JSON.stringify(motionSpec)], { stdio: "inherit" });
```
