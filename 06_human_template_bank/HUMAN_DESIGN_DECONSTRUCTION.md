# 人类顶级 PPT 视觉图鉴深度拆解与母版基因库 (`HUMAN_DESIGN_DECONSTRUCTION.md`)

> **核验基准**：基于本机 PowerPoint 1:1 渲染输出的 7 套人类设计师原生 `.pptx` 成品 4K Lookbook（共 141 页）、底层 OOXML `<a:custGeom>` / `<p:grpSp>` 节点测算及本机系统字体映射。

## 一、人类顶级成品赢在何处（对比普通 AI 代码手搓套路）

1. **物理级底材与环境肌理**：
   - `vintage_newspaper.pptx`：Master 层铺满真实做旧新闻纸扫描纹理（带页边自然折旧暗角）+ `0.5pt–1pt` 双线报头天眉，拒绝惨白或死板单色平涂。
   - `collage_magazine.pptx`：使用不规则斜切手账卡纸 `FREEFORM` 叠层 + **旋转 `9.0°` 拍立得白边底框 + 旋转 `9.3°` 照片 + 旋转 `17° / 45°` 半透明圆点/条纹和纸胶带 PNG 与金属燕尾夹**，具有真实桌面手工触感。
   - `cinema_dark_hendrix.pptx`：深炭黑舞台上铺设 `1,140` 条 `<a:custGeom>` 贝塞尔暗流等高线波纹，配合宽银幕横幅照暗部叠字与满高全出血竖图，营造电影分镜纵深。
   - `minimal_editorial.pptx` & `bauhaus_geometric.pptx`：分别依靠跨界色块咬合取景框与蒙德里安式强网格几何色块建立秩序。
2. **极强字号跨度与排版装饰锚点**：
   - 字号反差达 `14pt ~ 100pt`；善用哥特体巨型首字下沉半透明水印（Drop Cap Watermark）、巨型半透明双引号矢量组（`6.76" × 4.76"`）与手工剪报拼贴字母块建立第一眼视觉锚点。
3. **跨机器字体回退校准铁律**：
   - 外网 Google Slides / PowerPoint 成品常声明本机未安装的 Google Fonts（如 `UnifrakturMaguntia`、`IM Fell English SC`、`Montserrat ExtraBold`），直接渲染会回退为 `Calibri`/`Arial` 甚至在窄框内撑爆折行。
   - **原生移植必做字体校准**：哥特报头/首字下沉替换为高兼容 `Old English Text MT`；古典西文衬线替换为 `Georgia` / `Book Antiqua`；现代几何无衬线替换为 `Bahnschrift`；中文报刊标题采用 `STZhongsong`（华文中宋）、人文引文采用 `STKaiti`（华文楷体），并将原英文模板 `9–11pt` 微注统一抬升至 `14.5–16pt` 中文舒适阅读字号。

---

## 二、“直接照搬/手术改造人类成品 `.pptx`”实战验证的五大隐蔽暗礁与破解铁律

在基于 `vintage_newspaper` + `collage_magazine` + `cinema_dark_hendrix` 三套人类成品母版手术重制 10 页《汤姆·索亚历险记》的过程中，真机 4K 渲染与 24fps 录屏揭露了直接套用外部成品必踩的 **5 个底层 OOXML 暗礁**：

1. **暗礁 1：转曲矢量水印逃过文本扫描（Vectorized `FREEFORM` Watermark）**
   - 许多设计师模板左下角的网站署名（如竖排 `slidesmania.com`）并非文本框，而是转曲后的 `<p:sp>` `FREEFORM` 矢量路径（如 `x=-0.51", y=6.69", w=1.24"×0.13"`），`shape.has_text_frame` 为空！
   - **铁律**：清理母版时必须同时按空间几何特征清除画布边缘外的微型 `FREEFORM`（`x < -0.15"` 且 `y > 6.1"` 且 `w < 2.4"`）及字面量 `‹#›` 页码框。
2. **暗礁 2：原模板照片框暗藏 `flipH="1"` 导致历史插画/文字镜像反字**
   - 人类设计师为构图常对原占位照片勾选“水平翻转”（`<a:xfrm flipH="1">`）。若直接替换 `blip` 图像流而不清除 `flipH`/`flipV`，带版画标题或画家落款的历史原画会左右颠倒穿帮！
   - **铁律**：替换 `p:pic` 图像流时，必须遍历 `a:xfrm` 删除 `flipH` 与 `flipV` 属性，并清空残余 `a:srcRect` 裁剪框。
3. **暗礁 3：多母版合并后 `SlideLayout` 归并至 `SlideMaster 0` 引发主题串色与暗场失效**
   - 通过 PowerPoint COM 跨文件粘贴幻灯片时，不同模板的 `SlideLayout` 可能被统一挂载到 `slideMaster1.xml`（`theme1.xml`）名下：导致暗场电影页透出浅色母版底图使白字隐形，或使引用 `accent6` 的和纸胶带在 `theme1` 中变成 `#FFFFFF` 纯白异物块。
   - **铁律**：跨母版混编时，必须在异质 `SlideLayout` 上显式设置 `showMasterSp="0"`、注入独立 `<p:bg>` 渐变底色，并将关键装饰件（手账卡纸、和纸胶带、贴纸）的 `a:schemeClr` 替换为显式 `a:srgbClr`（含 `a:alpha`）。
4. **暗礁 4：跨页 `Morph` 平滑几何旋转推镜的“同源 OPC ImagePart + 零翻转 + 归一化旋转角”三定律**
   - PowerPoint 原生 `Morph` 对两张指向不同字节流图片（或一方 `flipH="1"`、或一方 `rot=360°` 另一方 `rot=9°`）的 `!!` 同名 `p:pic` 会放弃几何位移动画而退化为普通淡入切换！
   - **铁律**：跨页推镜/旋转的 `!!` 同名图片必须共享**同一个底层 `image_part`**、`flipH/flipV` 一致为空，且起始页 `360°` 伪零度必须归一化为 `0.0°`（过渡时长建议 `1000–1200ms`）。
5. **暗礁 5：冗余母版媒体膨胀与英文装饰小字水土不服**
   - 合并多套人类成品会带入数十 MB 未使用的原始占位 PNG；原英文模板的 `9–12pt` 全大写眉标与巨型英文首字水印（`M`/`T`）在中文课堂汇报中既压字又显“假洋鬼子装饰味”。
   - **铁律**：砍除无信息增量的全大写英文装饰条与压字首字水印，用朴素好中文（`≤ 115` 字/页，`≥ 14.5pt`）；构建末尾扫描活跃 `r:embed` 将未引用冗余媒体脱敏瘦身，使成品稳定在 `3–5 MB`。
