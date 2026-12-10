# 人类顶级原生 `.pptx` 净版母版胶囊选型与换血手术 SOP (`HUMAN_CAPSULE_SURGERY_GUIDE.md`)

> **核心范式转变（Human-DNA-First）**：停止在空白画布上用代码硬画同质化的矩形框、撕纸墓碑卡和 `01/02/03` 字墙！遇到需要独特审美质感与视觉世界观的课堂展示、文学美育、绘本公开课、路演或主题汇报时，**直接从 `06_human_template_bank/capsules/` 选取 1–3 套经过净版排雷的人类设计师原生 `.pptx` 母版胶囊**，用 `scripts/human_deck_surgeon.py` 无损克隆骨架并执行换血手术。

---

## 一、三步极速换血工作流（从选母版到成品仅需 3 分钟）

### 第 1 步：按课题世界观查表选胶囊（拒绝跨文化串味）
先读工作区 `06_human_template_bank/CATALOG.md`（或 `CAPSULE_INDEX.json`），按课题的**文化语境、受众年龄与视觉气质**挑选 1 套主胶囊（必要时可混搭 1–2 套副胶囊做高潮幕转场）：
- **西方文学 / 历史人文 / 经典研读** → `vintage_newspaper`（做旧新闻画报）+ `collage_magazine`（拍立得和纸胶带手账）+ `cinema_dark_hendrix`（1,140 线暗场电影幕）；**严禁混入中式红印章与“壹贰叁肆”**。
- **小学语文绘本 / 儿童诗 / 低段美育 / 主题班会** → `elem_watercolor_storybook`（手绘水彩绘本）、`elem_pastel_scrapbook`（便签夹子成长手账）。
- **小学科学自然 / 劳动实践 / 趣味闯关公开课** → `elem_botanical_science`（博物标本手记）、`elem_boardgame_quest`（棋盘闯关地图）、`elem_chalk_classroom`（黑板粉笔活页本）、`interactive_notebook`（彩色侧边索引标签手账）。
- **东方古诗词 / 传统文化美育** → `pro_oriental_aesthetic`（克制留白东方书卷/水墨雅韵，拒绝大红大金政务风）。
- **高校专业课学术汇报 / 见习调研 / 说课竞赛 / 开题答辩** → `uni_swiss_academic`（瑞士极简学术网格）、`uni_data_infographic`（原生矢量逻辑图库）、`uni_art_museum`（美术馆策展留白）、`uni_organic_psychology`（教育心理莫兰迪流体）或 `minimal_editorial`（独立杂志风）。
- **大创 / “互联网+” / AI+教育路演** → `pro_bento_keynote`（Apple Bento 便当盒模块化）、`pro_gradient_aurora` / `bauhaus_geometric` / `pro_editorial_poster`。

### 第 2 步：一键无损克隆指定页码并打印槽位地图
```bash
# 从 1 套或多套净版胶囊抽取页码，自动烘焙异质母版主题色并隔离背景，输出 13.333"×7.500" 骨架：
python skills/elem-edu-pptx/scripts/human_deck_surgeon.py clone \
  --out _skeleton.pptx \
  vintage_newspaper:1,2,15,7,14,18 collage_magazine:12,9 cinema_dark_hendrix:8,11
```
命令会自动打印每一页所有 `TEXT` 槽位与 `PHOTO` 槽位的精确索引 `[00..N]`、英寸坐标 `(x, y, w, h)` 与旋转角 `rot`，**严禁盲猜槽位编号**！

### 第 3 步：调用 `HumanDeckSurgeon` 换图、填好中文、绑同源 `Morph`
```python
from pathlib import Path
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from human_deck_surgeon import HumanDeckSurgeon

sg = HumanDeckSurgeon("_skeleton.pptx")

# 1. 无损高 DPI 裁切调色换图（自动清零 flipH/flipV 镜像陷阱与残余 srcRect！）
#    跨页 Morph 旋转/推镜特写务必传入相同的 morph_name="!!..." 与相同的 shared_key！
sg.replace_image(3, 0, "assets/fence_1876.png", mode="engraving_warm", pad_ratio=0.05,
                 morph_name="!!HeroPolaroid", shared_key="fence_master")
sg.replace_image(4, 0, "assets/fence_1876.png", mode="engraving_warm", pad_ratio=0.05,
                 morph_name="!!HeroPolaroid", shared_key="fence_master")

# 2. 注入克制隽永的好中文（<=115 字/页，字号 >=14.5pt，0 营销号双段冒号标题，0 假洋鬼子英文微标）
sg.set_text(1, 1, [
    {"text": "汤姆·索亚历险记", "font": "STZhongsong", "size": 64, "bold": True, "color": "#301A15", "align": PP_ALIGN.CENTER}
], anchor=MSO_ANCHOR.MIDDLE)

# 3. 详细口语讲词写入 Notes，画面留足呼吸感
sg.set_notes(1, "各位老师同学大家好，今天我们重读马克·吐温 1876 年初版经典……")

# 4. 锁定单一电影级镜头语言（仅用 morph + fade，严禁混用拉幕/百叶窗/卷纸）并自动瘦身冗余媒体
sg.save("Final_Deck.pptx", motion_plan={
    1: {"transition": "fade"},
    3: {"transition": "fade"},
    4: {"morph": 1200},
})
```

---

## 二、人类母版换血手术的五条铁律（必查清单）

1. **严禁残留英文占位符或假洋鬼子微字标签**：原模板中的 `Lorem ipsum`、`MM/DD/YYYY`、`TOPIC A` 必须 100% 替换或调用 `sg.remove_shapes(slide_num, [idx])` 移除；内页严禁堆砌 `10–13pt` 全大写英文装饰条。
2. **清除干扰中文阅读的英文首字水印与拼贴字母**：西方模板常在标题首字下放巨型英文单字母水印（如 `J`、`T`）或固定坐标的草书拼贴字母（如 `C-a-t-s`），换中文标题时必须果断移除，防止压字发糊。
3. **跨母版合并必核查坐标吸附与底色对比度**：部分三栏/时间轴 Placeholder 在跨母版粘贴后若发生轻微坐标偏移，直接在 `sg.set_text(..., box=(x, y, w, h))` 中显式指定框内居中坐标；暗场页照片叠字优先使用 `mode="cinema_night_left_scrim"` 或将正文置于纯暗舞台区（确保对比度 `≥ 10:1`）。
4. **真机 60fps 几何 `Morph` 三要素**：前后相邻页配对的 `!!` 图片必须 **① 同名（`!!Name`）；② 同源字节流（设相同 `shared_key`）；③ 零镜像翻转与零 `360°` 伪旋转**（`replace_image` 已自动保障 ② 与 ③），过渡时长设 `1000–1200ms`。
5. **出厂必过 `render_and_audit.py --check-motion` + `ppt-taste-critic` 4K 终审**：确认四边零水印、插画文字零镜像倒反、零行首孤立标点（避头点）、零末行孤字折行。
