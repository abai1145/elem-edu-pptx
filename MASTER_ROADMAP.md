# `elem-edu-pptx` 总体架构路线与会话交接说明 (`MASTER_ROADMAP.md`)

> **会话交接基本准则**：每逢上下文压缩（`/compact`）或新会话接手时，先阅读本文件（百行以内的结构化摘要），避免退回“空白页手写绘制圆角框、印章与并排卡片”的旧做法，也避免将数万字文档一次性加载到新对话中。提示词与页面正文一律禁用圆点项目符号、emoji 表情、特殊装饰符与夸张形容词；调用任何子代理（`invoke_subagent`）必须显式指定 `Model="flash"`（简单批量小任务用 `Model="flash_lite"`），禁止默认 `inherit` 继承重型主模型。
> **设计逻辑总纲**：文字服务于信息，图片服务于理解（入页前必须肉眼核验实物对版，禁用无叙事价值的纯装饰图与盲拉错图），排版服务于认知（整套课件必须保持单一母体色卡与字号比例的视觉继承关系，严禁为炫技拼成多模板拼盘；留白不等于空洞，必须把故事与逻辑讲清楚），互动服务于高阶思维（指向方法探究、猜想验证与迁移应用），史实年份与名著引文必须查证准确。

## 一、三项核心设计重点（按优先级排序）

1. **第一重点：图片内容与非方框空间构图（Visual Content & Staging）**
   获取高清配图只是起点，重点在于图片与画布的空间布局关系，避免生硬直角方框贴图。项目沉淀并封装了 8 种空间构图方式：(1) 全出血宽幅渐变暗罩叠字；(2) 异形几何、古典拱门、团扇与拍立得相框遮罩；(3) 跨栏错位与柔和色块叠合；(4) 前景免抠主体延伸出框的前后层次穿插；(5) 五切片高低错落画廊拼合；(6) 大字笔画镂空嵌景；(7) 桌面多层相纸、胶带与回形针叠放；(8) 整套配图色调统一校准。同时支持极简几何布尔反选与单笔写意留白构图。

2. **第二重点：空间连续过渡动画与原装交互组件（Spatial Motion & Interactive Wheels）**
   避免混用拉幕、百叶窗、卷页等繁杂切换效果，但同时注重流畅自然的动态表达。项目整理并封装了 6 类原生 60fps 连续镜头与互动组件：(1) 大字镂空画窗 15 倍穿行（`Portal Dive Morph`），封面镂空大字放大移出画布，视线平滑进入笔画内部画面；(2) 三层差速景深视差推镜（`1 : 2.2 : 4.0 Depth Parallax Morph`），远景、中景、近景按不同位移与倍率变化营造空间纵深；(3) 五切片百叶错位归拢（`Venetian 5-Slice Convergence Morph`），错位竖条随翻页无缝归拢为完整画面；(4) 4000px 宽画布连续漫游（`Infinite Canvas Pan-and-Zoom Morph`），在宽幅长卷或导览地图上连续平移缩放；(5) 桌面相纸旋转放大与边缘章节轮盘切换（`Physical Desk Spin & Planetary Wheel Morph`），通过同源 `shared_key` 驱动相纸旋转特写或轮盘章节导航；(6) 原装课堂互动反馈（包含 180 度翻转闪卡、里程表数字滚轮、点击旋转抽题转盘与双向翻牌）。

3. **第三重点：简练中文文案与版面协调（Copy-Layout Coordination）**
   禁用夸张的双段冒号标题、竖线拼接标签与无实际意义的装饰性外文小字眉标；PPT 页面正文与卡片排版中同样禁止习惯性添加小圆点前缀、emoji 表情与奇怪装饰符号；标题与主图留白视线自然呼应，详细讲稿转入演讲者备注 `Notes`。

## 二、分层渐进式按需读取架构（Progressive Disclosure）

不将大量文档一次性注入新会话，统一实行 L0、L1、L2 三层按需读取机制：

| 层级 | 对应载体与规模控制 | 运行与读取机制 |
| :--- | :--- | :--- |
| **L0 按需微提示注入** | `hooks/inject_ppt_craft.py`（约 450 tokens 以内） | 仅在对话首轮按用户输入关键词（如含“动画、视差”、含“小学、公开课、绘本、闯关”、含“学术、说课、答辩”或“文学、历史、美育”）动态注入对应领域的简短规则与推荐母版 ID，无关规则不注入 |
| **L1 精简路由索引** | `skills/elem-edu-pptx/SKILL.md`（约 35 行） | 仅放置阶段路由表；需要图片构图时再读 `PILLAR1_IMAGE_STAGING.md`，需要连续动效时读 `PILLAR2_AWE_MOTION.md`，需要文案规范时读 `PILLAR3_COPY_TYPOGRAPHY.md`，需要极简写意构图时读 `EFFORTLESS_ONE_STROKE_MOVES.md`，选母版时查 `CATALOG.md` |
| **L2 脚本组件与净版母版** | `scripts/*.py`、`capsules/*.pptx` 与 `motion_wheels/*.pptx` | 将复杂的几何裁切、渐变遮罩、视差出血计算与跨页同源 `Morph` 封装为配置化脚本与已完成清理校验的净版 `.pptx` 母版文件 |

## 三、阶段里程碑记录

1. **M1（已完成）**：完成《汤姆索亚历险记》10 页设计师母版图文替换验证（`10/10 CLEAN`），定位并解决五类常见 OOXML 兼容性问题。
2. **M2（已完成）**：多渠道收集筛选模板并通过三路 4K 单图严格质检（淘汰 6 套低质量模板，保留优质设计师净版母版，完善 `human_deck_surgeon.py` 跨画布合并与 `cap{i}_` 布局防冲突机制）。
3. **M3（v8.0 已完成）**：
   (1) 构建 19 套净版设计师母版库（`06_human_template_bank/capsules/*.pptx`，共 461 页、9,216 条贝塞尔矢量路径）并随全局插件内置分发；
   (2) 编写三项核心设计重点参考文档（`PILLAR1_IMAGE_STAGING.md`、`PILLAR2_AWE_MOTION.md`、`PILLAR3_COPY_TYPOGRAPHY.md`，每份均控制在 4 KB 以内）与 `visual_and_motion_arsenal.py` 工具库，交付 24fps 动态验证样例 `05_showcase_decks/Awe_Visual_And_Motion_Reel_6P/`（`6/6 CLEAN`）；
   (3) 升级 `hooks/inject_ppt_craft.py` 为按关键词触发的渐进式提示词注入器。
4. **M4（v8.5 已完成：复用现成组件与节省 90% 上下文的配置化组装线）**：
   (1) 引入跨平台无 COM 组装引擎（`pptx-automizer`）与 40 行 JSON 配置化组装器（`deck_composer.py`），借鉴 `icip-cas/PPTAgent` 与 `Presenton` 样式继承思路，以 `deck_composer.py schema`（约 15 行精简槽位）加 `deck_composer.py build <blueprint.json>` 替代手写上千行 Python 代码，单次制作上下文开销降低 85% 至 92%，约 `1.4s` 完成跨母版合成并通过 `office/validate.py` OOXML XSD 校验；
   (2) 内置 5 套原装动态与课堂交互 `.pptx` 模板（`motion_wheels/*.pptx`，共 4.43 MB），全库 24 套 `.pptx` 统一规格为 `13.333" x 7.500"`，完整保留 `<p159:morph>` 轮播议程、`<p:animMotion>` 路径视差与 `interactiveSeq` 点击旋转抽题转盘触发器；
   (3) 构建 7 类免密钥高清图与 32-bit 透明彩色绘本贴纸拉取工具（`image_wheel_fetcher.py`），支持一键解析 `cleveland:`、`openverse:`、`openverse_png:`、`iconify:` 与 `artic:`。
5. **M5（v9.0 至 v9.2 已完成：无框透气排版、反盒子堆砌审计与高精度知识机理动画闭环）**：
   (1) 在 `render_and_audit.py` 中建立 `COVER_BOX_CLUTTER`、`BOX_FARM_CLUTTER` 与 `Object-Animated Slides` 覆盖率硬指标，在 `ppt_motion_kit.py` 中新增 `repeat="indefinite"` 无限循环与 `circle_orbit` 闭合圆周轨道动画；
   (2) 确立“全局上限重审”机制：删去冗余小框后重新分配阅读距离（小学课堂主要正文提高至 20 至 24pt），在同一色彩体系内穿插深色沉浸重点页与全幅动态科普剖面页以打破单一机械版式，严控物种形态与数学比例精度（如蝉若虫、破土、蜕壳、成虫四阶段与 2.4% 精确比例尺、等面积几何周长对比表、局部放大镜 120 度隔墙动态描线引导），杜绝局部打补丁思维。
