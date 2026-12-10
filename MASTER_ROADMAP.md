# `elem-edu-pptx` 终极进化总路线图与防失忆锚点 (`MASTER_ROADMAP.md`)

> **置顶防失忆铁律**：每逢上下文压缩（`/compact`）或新会话接棒，**先读本文件（< 100 行高密度锚点）**，严禁退回“空白页硬画圆角框/印章/撕纸墓碑卡”旧套路，严禁把几万字规则一股脑塞给新生 AI！

---

## 一、三大美学支柱优先级（核心价值观定锚）

1. **【第一优先级：图片内容与高阶视觉表现形式（Visual Content & Staging）】**
   - 拿到好图只是起点，**核心在于图片如何与画布发生空间关系**——拒绝“生硬方框贴图”！
   - 掌握并代码化 **8 大高阶图片表现形式**：① 全出血宽银幕渐变暗罩叠字（Scrim Bleed）；② 异形几何/古典拱门/水彩笔触/拍立得相窗遮罩（Organic & Arch Masking）；③ 跨栏破界与色块错位咬合（Cross-Grid Overlap）；④ 前景抠图主体冲出画框的 Z 轴穿插（Subject Pop-Out）；⑤ 五切片高低错落画廊拼合（Venetian Slice Split）；⑥ 巨字笔画物理嵌景（Typography Clipping Portal）；⑦ 多层桌面物理叠压（相纸阴影 + 半透明和纸胶带 + 回形针）；⑧ 全套影调统一校准（防刺眼数码色跳戏）。

2. **【第二优先级：震撼级动画表现形式（Awe-Inspiring Motion & Spatial Choreography）】**
   - **动画是最能带来视觉震撼与审美享受的核心武器**！“反对杂耍乱炖（拉幕+百叶窗+卷页乱混）”绝不等于“只做干瘪乏味的平淡翻页”！
   - 重点收集与代码化 **6 大真正让人起鸡皮疙瘩的原生 60fps 震撼镜头胶囊（Motion Capsules）**：
     1. **巨字画窗 `15×` 穿行（Portal Dive Morph）**：封面镂空巨字放大冲出银幕，视线穿入笔画内部世界；
     2. **三层裸眼 3D 差速视差推镜（`1 : 2.2 : 4.0` Depth Parallax Morph）**：远景/中景/近景按不同倍率位移缩放，营造真实电影纵深；
     3. **五切片百叶错位合拢（Venetian 5-Slice Convergence Morph）**：散落错位的切片随翻页丝滑归拢为一整幅高清巨画；
     4. **4000px 无限画布摇臂漫游（Infinite Canvas Pan-and-Zoom Morph）**：在巨幅画卷/探险地图/桌面上连续推拉摇移一镜到底；
     5. **桌面实物旋转特写与行星轮盘切换（Physical Desk Spin & Planetary Wheel Morph）**：同源 `shared_key` 驱动拍立得/标本卡旋转放大特写，或边缘圆盘旋转切换章节；
     6. **高质感交互反馈（物理 180° 翻转闪卡、苹果里程表数字滚轮、丝滑阻尼错峰浮现）**。

3. **【第三优先级：凝练文案与排版有机共生（Copy-Layout Symbiosis）】**
   - 拒绝营销号双段冒号标题、竖线标签八股与假洋鬼子微字眉标；标题直指人心且与图片留白视线咬合，详细口播入 `Notes`。

---

## 二、信息密度极致压缩与“渐进式按需浮现（Progressive Disclosure）”架构

绝不把海量文档一次性倾倒给新生 AI，严格实行 **L0 → L1 → L2 三层按需浮现**：

- **L0 · 动态意图感知微注入 (`hooks/inject_ppt_craft.py`, `< 450 tokens`)**：
  仅在首轮触发，且根据用户输入关键词（如含“动画/炫酷/视差”、含“小学/公开课/绘本/闯关”、含“学术/说课/答辩”、含“文学/历史/美育”）**动态按需浮现**对应的微型高密度提示词切片 + 推荐母版 ID，无关规则零注入！
- **L1 · 超高密度路由树 (`skills/elem-edu-pptx/SKILL.md`, `< 55 行`)**：
  只放决策索引表，需要图片表现时才打开 `VISUAL_STAGING_CAPSULES.md`，需要震撼动效时才打开 `CINEMATIC_MOTION_CAPSULES.md`，需要选人类母版时才查 `CATALOG.md`（每张微卡严格压缩在 `2–4 KB` 纯干货密度！）。
- **L2 · 知识即代码与净版胶囊 (`scripts/*.py` + `capsules/*.pptx`)**：
  把容易算错的复杂几何裁切、遮罩、视差出血与跨页同源 `Morph` 固化为一行调用的代码积木与已排雷的净版 `.pptx` 胶囊。

---

## 三、推进里程碑状态机（持续更新）

- [x] **M1**：完成《汤姆·索亚历险记》10P 人类母版换血验证（`10/10 CLEAN`）并定位五大 OOXML 暗礁。
- [x] **M2**：多源狩猎 + 3 路 4K 挑刺官铁面过筛（已淘汰 6 套水货/劣质模板，精选保留 17+ 套 S/A 级人类净版胶囊，修复 `human_deck_surgeon.py` 跨画布 `InsertFromFile` 与 `cap{i}_` 同名 Layout 防串底机制）。
- [x] **M3（v8.0 已达成并上云）**：
  1. 多源精选 + 3 路 4K 挑刺官铁面过筛，淘汰 6 套平庸/劣质模板，锻造 **19 套 S/A 级净版人类母版胶囊（`06_human_template_bank/capsules/*.pptx`，共 445 页、9,200+ 条贝塞尔矢量）** 并随全局插件内置分发；
  2. 构建三大支柱高密度微卡（`PILLAR1_IMAGE_STAGING.md`、`PILLAR2_AWE_MOTION.md`、`PILLAR3_COPY_TYPOGRAPHY.md`，每张 `<4 KB`）与 `visual_and_motion_arsenal.py`（一键生成巨字透明核锁定穿行、五切片连续像素消缝归拢、4000px 无限画布漫游、三层视差、32-bit 余弦聚光灯游走与古典拱门/团扇画窗），并交付 24fps 真机验证标杆 `05_showcase_decks/Awe_Visual_And_Motion_Reel_6P/`（`6/6 CLEAN`）；
  3. 升级 `hooks/inject_ppt_craft.py` 为意图感知渐进式按需浮现路由器（哪里需要，哪枚 ~110 字微片才浮现一次）。
- [x] **M4（v8.5 已达成并上云 —— 找现成轮子 & 制作过程省 90% 上下文总装线）**：
  1. **工业级跨平台零 COM 组装轮子 (`pptx-automizer`) + 40 行 JSON 零代码总装器 (`deck_composer.py`)**：师法 `icip-cas/PPTAgent` 与 `Presenton`，以 `deck_composer.py schema`（15 行超薄槽位）+ `deck_composer.py build <blueprint.json>` 取代每次手写 1,100 行 Python 脚本，单次制作上下文开支直降 **85%–92%**，`1.4s` 完成跨母版合体并通过官方 `office/validate.py` OOXML XSD 全量校验；
  2. **5 套人类原装动态与课堂交互 `.pptx` 轮子 (`motion_wheels/*.pptx`, 4.43 MB)**：全库 24 套 `.pptx` 100% 归一化为 `13.333"×7.500"`，原损保留 `<p159:morph>` 行星轮播、`<p:animMotion>` 路径视差与 `interactiveSeq` 点击旋转抽题大转盘触发器；
  3. **7 大免 Key 高清图与 32-bit 透明彩色绘本贴纸轮子 (`image_wheel_fetcher.py`)**：一键解析 `cleveland:`（3400px CC0 名画）、`openverse:` / `openverse_png:`（亿级摄影与透明物像）、`iconify:`（20万+ `fluent-emoji-flat`/`noto` 彩色免抠贴纸）、`artic:`。
- [ ] **M5（后续实战演进）**：
  1. 按用户大学专业课与小学试讲真实课题，用 `deck_composer.py` 极速低耗出片并持续打磨 `USER_HABITS_AND_SANDBOX.md` 个人品味偏好；大批量模板狩猎或长视频拆解可随时分发给“隔壁对话”异步并行入库。
