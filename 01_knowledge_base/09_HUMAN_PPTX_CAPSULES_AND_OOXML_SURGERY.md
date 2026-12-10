# 第九卷：人类顶级原生 `.pptx` 母版基因胶囊工程与 OOXML 换血手术全书

> **历史转折背景**：在前八卷完成网格、色彩、动效与快速复现理论体系后，真机实战对比揭示了一条客观铁律——**纯靠代码从空白页绘制矩形/圆角框（Code-from-Scratch），无论提示词写得多严密，极易滑向同质化的“AI 预制菜”；而直接提取人类顶尖设计师打磨成熟的原生 `.pptx` 母版骨骼与物理叠层肌理（纸纹、斜切手账纸、带自然投影的拍立得相窗、半透明波点和纸胶带、上千条手绘 `<a:custGeom>` 贝塞尔曲线），通过底层 OOXML 净化与换血手术生成成品，能在视觉上限与文化契合度上实现跨代跃升。**

---

## 一、为什么原始外网 `.pptx` 不能直接塞进仓库无脑套用？

对全球主流设计源原生 `.pptx` 成品进行 4K 真机渲染与 XML 解剖后，我们定位了五大系统性工程暗礁：

1. **体积虚胖（15–30 MB/套）**：90% 体积来自内容页上未压缩的 3–4 MB 猫狗/风景占位照片（做新 PPT 时 100% 会被换掉），导致无法随 Git 仓库轻量分发。
2. **边缘转曲矢量水印（Vectorized `FREEFORM` Watermark）**：模板网站版权角标常被转为 `<a:custGeom>` 曲线路径置于画布左下外缘（如 `x=-0.51", y=6.69"`），常规文本检索完全无法发现。
3. **照片框隐藏镜像翻转（`<a:xfrm flipH="1">`）**：原设计师为调整占位图朝向勾选了水平翻转，直接换入历史原画、教材插图或带文字的照片会导致画面左右颠倒反字！
4. **跨母版合并主题串色（Theme Consolidation Bleed）**：当混编不同母版的页面时，次级母版的 `SlideLayout` 若归并至主母版 `theme1.xml` 名下，原本指向次级主题色的 `<a:schemeClr val="accent6"/>`（如和纸胶带）会在主主题中变成 `#FFFFFF` 纯白异物块，且主母版底图会穿透暗场页导致浅色文字隐形。
5. **跨机器字体静默回退与异源图片 `Morph` 退化**：外网 Google Fonts 在本地静默回退为 `Arial` 撑爆窄框；相邻页 `!!` 同名图片若未共享同一个 OPC `ImagePart` 或存在 `360°` (`rot="21600000"`) 伪旋转，PowerPoint 会放弃几何旋转缩放变形而退化为普通淡入。

---

## 二、净版母版胶囊提纯架构 (`distill_clean_capsules.py`)

为实现**“既 100% 保留人类手工肌理与矢量基因，又把单套母版从 26 MB 压缩至 200–700 KB 随 Git 云端离线秒用”**，提纯炉执行五道自动化工序：

```mermaid
flowchart LR
    A["原始人类 .pptx (5~30 MB)"] --> B["剔除尾附 Credits/图标倾倒页"]
    B --> C["拔除边缘转曲 FREEFORM 水印 & ‹#›"]
    C --> D["清零 p:pic flipH/flipV & 360°伪旋转"]
    D --> E["预映射中西文原生高颜值字体对"]
    E --> F["保留纸纹底与半透明装饰 PNG / 脱脂不透明占位照至 2KB"]
    F --> G["净版胶囊 capsules/*.pptx (0.2~0.7 MB) + CAPSULE_INDEX.json"]
```

- **智能媒体分层保留准则**：
  - **Master / Layout 层纹理**：全部保留（仅对超 `1600px` 的巨幅扫描件做视觉无损尺寸收敛）。
  - **Slide 层带 Alpha 半透明通道的装饰 PNG（`opaque_ratio < 0.975`）**：如拍立得白边投影框、半透明条纹/波点和纸胶带、金属燕尾夹、水彩晕染笔触——**100% 原生保留 Alpha 通道**。
  - **Slide 层完全不透明的内容占位照片（`opaque_ratio >= 0.975`）**：统一脱脂为 `2 KB` 柔和灰米槽位示意框，留待 `HumanDeckSurgeon.replace_image()` 注入高 DPI 课题真图。

---

## 三、跨流派克隆与换血手术引擎 (`human_deck_surgeon.py`)

1. **预烘焙色彩隔离合并（`_bake_scheme_colors_for_safe_merge`）**：
   在调用 PowerPoint COM 跨胶囊克隆页面前，引擎自动读取次级胶囊的 `theme1.xml`，将其页面与版式内的 `<a:schemeClr>` 冻结为精确 `<a:srgbClr>`，并在次级 `SlideLayout` 上写入 `showMasterSp="0"` 与原母版 `<p:bg>`，彻底根治跨流派混编串色。
2. **高 DPI 零拉伸换图与 8 大出版物滤镜**：
   按目标相框真实物理宽高 `ImageOps.fit` 裁切，内置 `natural`、`vintage_warm`、`sepia_portrait`、`engraving_warm`、`cave_gold`、`watercolor_soft`、`cinema_night_left_scrim`、`cinema_bottom_scrim`，并支持 `shared_key` 锁定同源 OPC `ImagePart` 触发 60fps 硬件级几何 `Morph`。
3. **单一电影级镜头护栏**：
   在 `surgeon.save()` 阶段自动拦截混用 `>= 2` 种杂耍切换（拉幕、百叶窗、卷页、涟漪）的配置，强制回归连续空间 `Morph` + 干净 `Fade`。
