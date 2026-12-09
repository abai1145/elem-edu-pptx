# `elem-edu-pptx` 知识体系总索引与两级阅读导航 (`01_knowledge_base/INDEX.md`)

> 本仓库采用**“实战轻量化 × 溯源百科化”两级分层架构**，彻底解决 AI 啃了大量教程与跨平台经验后“笔记杂乱堆砌、上下文膨胀变傻、前后规则打架”的痛点。

---

## 一、两级知识加载协议（何时读哪一层？）

| 层级 | 所在目录 | 总量规模 | 目标读者与触发时机 |
| :--- | :--- | :--- | :--- |
| **第一级：极速实战路由层** | [`../skills/elem-edu-pptx/`](../skills/elem-edu-pptx/) | `SKILL.md` 约 75 行 + 6 张速查卡共 `< 48 KB` | **日常生成、修改或审核 PPT 时必读**。AI 主对话先读 `SKILL.md` 与 `WORKFLOW_AND_INSERTION_MATRIX.md`，再按课题挑 1–2 张专项卡片，保证上下文极度精炼、零视觉污染。 |
| **第二级：深度教研与工程溯源百科层** | `01_knowledge_base/`（本目录） | 五大专题卷共 `~155 KB` | **系统学习端到端改稿与情境插入总流程、查阅底层 OOXML XSD 节点规范、核对瑞士 12 栏精确英寸坐标/WCAG 对比度实算值、或深挖某学科课堂互动教学法依据时按卷查阅**。 |

---

## 二、五大专题百科卷导览

### ⭐ [第五卷（新手与首次接手必读总纲）：从零到殿堂端到端制作总流程、高低密度推演与“什么情况插入什么东西”全景指南](./05_END_TO_END_WORKFLOW_AND_INSERTION_GUIDE.md)
- **核心解决**：第一次接触本体系“不知道第一步怎么干、字多字少怎么变形、什么时候该插什么组件、去哪找对应资源、哪些动画该用或不该用”的总作战地图（含 Mermaid 全链路流程图、5 大母版式映射、16 类视觉与交互组件触发条件表、86 站资源寻宝路由与动画演员舞台 5 律）。

### 1. [第一卷：写意少字美学、瑞士 12 栏母网格、重内容稳态构图与 8 套 WCAG 色盘大全](./01_LAYOUT_GRIDS_AND_PALETTES.md)
- **核心解决**：双轨硬指标（课堂课件 `≥ 20pt` vs 说课答辩 `≥ 14pt` 四把反废小字断头台）、5 类有效文字正向契约、齐线数字 `Calibri` Bold 规范、写意破格量化比例、`13.333" × 7.500"` 画布 12 栏精确起止英寸坐标表、单页 `110–180 字` 四大稳态构图武器、8 套经 WCAG 2.1 `≥ 4.5:1` 教室投影校验的矿物/和纸/编辑部色盘。

### 2. [第二卷：电影级裸眼 3D 视差、发布会滚动数字、博物馆美育融图与《经济学人》数据叙事](./02_CINEMATIC_VISUALS_AND_DATA_STORY.md)
- **核心解决**：三层 Z 轴图文空间穿插（前景遮挡末字边角 `≤ 12%`）、`1 : 2.2 : 4.0` 裸眼 3D 差速视差推镜与 `12%–20%` 出血防穿帮公式、Apple 发布会里程表滚动数字翻牌步进公式 `y(d) = 3.135 - d * 1.555`、公版古画裁边 `8%–12%` + 余弦平滑 Alpha 无痕融底 (`meltImageEdges`)、手工撕纸 60/30/10 矿物取色卡、《经济学人》直接标注降噪（哑铃图 / 45 人班级华夫饼阵 / 环形仪表盘）与班主任“左手儿童手迹微批注 × 右手量化证据”模型。

### 3. [第三卷：PowerPoint 16.0 原生切换、阻尼路径与触发器 OOXML 底层权威标定手册](./03_OOXML_MOTION_AND_ENGINE_SPEC.md)
- **核心解决**：70 项 OOXML XSD 校验与 24fps 真机逐帧标定规范——`<p:sld>` 严格子节点顺序、`p14`/`p15` 跨版本 `mc:AlternateContent`（3D 双页翻书 `pageCurlDouble` / `ripple` / `curtains`）、元素级 `filter="wipe(left)"` 方向反转实证表、`65%–70%` 阻尼减速曲线、`afterEffect` 波容器延迟、`<p:bldLst>` 首次动作注册铁律、三次贝塞尔抛物线 `arc_by`、180° 物理翻转闪卡 `barn`、手摸刮刮卡、正误双反馈摇晃 `quiz` 与希沃防误翻锁 `advClick="0"`。

### 4. [第四卷：跨界 UI 微交互取舍宪章与小学全学科课堂互动教学法 Playbook](./04_UI_MOTION_AND_SUBJECT_PLAYBOOK.md)
- **核心解决**：“超过的就丢弃，创新点就拿走” **7 条过犹不及淘汰红线**（拒绝纯黑赛博霓虹、低对比伪毛玻璃、无限闪烁与吵闹伪游戏）+ **8 套跨界 UI 嫁接原生 `.pptx` 必拿配方**（Apple Dynamic Island 胶囊滑块、圆点变药丸步进器、Slidev 词块交叉换位语法 `Morph`、Phonics/汉字偏旁磁吸滑拢等），以及国家中小学智慧教育平台评审标尺与小学全学科（语数英科道法美音班会说课答辩）差异化互动剧本。

---

## 三、配套资产地图交叉索引

- **外部 86 站全品类零死链“资源大户”地图**：[`../03_asset_vault/RESOURCE_ATLAS.md`](../03_asset_vault/RESOURCE_ATLAS.md)
- **十大殿堂流派 60 页真机标杆与代码复用地图**：[`../04_style_archetypes/BENCHMARK_CATALOG.md`](../04_style_archetypes/BENCHMARK_CATALOG.md)
- **创作者个人审美习惯养成与战前沙盘侧挂档（实战按需启用）**：[`../USER_HABITS_AND_SANDBOX.md`](../USER_HABITS_AND_SANDBOX.md)
- **核心自动化代码唯一真源**：[`../skills/elem-edu-pptx/scripts/`](../skills/elem-edu-pptx/scripts/)（`ppt_motion_kit.py`、`vault_helper.js`、`render_and_audit.py`）与 [`../skills/video-deep-learner/scripts/watch_video.py`](../skills/video-deep-learner/scripts/watch_video.py)
