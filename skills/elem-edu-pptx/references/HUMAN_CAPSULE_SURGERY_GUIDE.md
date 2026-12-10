# 设计师原生 `.pptx` 净版母版选型与图文替换操作指南 (`HUMAN_CAPSULE_SURGERY_GUIDE.md`)

> 基本工作方式：避免在空白画布上用代码重复绘制单调的并排矩形卡片与固定套路版式。面对需要良好版面质感的课堂展示、文学美育、绘本公开课、路演或学术汇报时，优先从 `06_human_template_bank/capsules/`（及 `motion_wheels/`）选取经过清理校验的设计师原生 `.pptx` 母版。常规任务推荐直接用 `scripts/deck_composer.py` 编写约 40 行 JSON 组装；需要深度调整图形坐标或精细控制元素时，按本指南调用 `scripts/human_deck_surgeon.py` 克隆骨架并替换图文。

## 一、三步母版克隆与图文替换流程

### 第 1 步：按课题题材与受众查表选定母版（避免文化风格错位）

先查阅工作区 `06_human_template_bank/CATALOG.md`（或 `CAPSULE_INDEX.json`），按课题的文化语境、受众年龄与视觉风格挑选 1 套主母版（必要时可搭配 1 至 2 套辅助母版用于章节转场）：

| 课题类别与教学场景 | 推荐选用的净版母版 ID | 选型注意事项 |
| :--- | :--- | :--- |
| **西方文学、历史人文与经典研读** | `vintage_newspaper`（复古新闻画报）、`collage_magazine`（拍立得胶带手账）、`cinema_dark_hendrix`（深色等高线宽银幕） | 严禁混入中式红印章与“壹贰叁肆”编号 |
| **小学语文绘本、儿童诗、低段美育与班会** | `elem_watercolor_storybook`（手绘水彩绘本）、`elem_pastel_scrapbook`（便签夹子成长手账）、`elem_papercut_origami`（剪纸折纸手工） | 保持柔和色彩与充足留白，单页不超过 55 字 |
| **小学科学自然、数学教具与趣味闯关课** | `elem_botanical_science`（博物植物手记）、`elem_boardgame_quest`（棋盘闯关地图）、`elem_chalk_classroom`（黑板粉笔）、`elem_math_manipulatives`（几何教具） | 可按需组合 `motion_wheels/` 中的点击旋转大转盘或双向翻牌 |
| **东方古诗词与传统文化美育** | `pro_oriental_aesthetic`（素雅留白宣纸水墨风格） | 保持清雅克制，避免大红大金浓重配色 |
| **高校专业课汇报、见习调研、说课与答辩** | `uni_swiss_academic`（瑞士简约学术网格）、`uni_data_infographic`（原生矢量逻辑图库）、`uni_art_museum`（美术馆留白）、`uni_organic_psychology`（柔和曲线心理风格） | 以结论型标题配原生矢量逻辑图或无竖线三线表为主 |
| **创新创业路演与数字产品展示** | `pro_bento_keynote`（深色模块化网格）、`pro_gradient_aurora`（柔和渐变毛玻璃风格）、`pro_cinematic_story`（多层景深叙事） | 统计数字与核心指标统一使用等高齐线字体 `Calibri Bold` |

### 第 2 步：克隆指定页码并输出槽位坐标清单

```bash
# 从 1 套或多套净版母版抽取指定页码，自动固化母版主题色并隔离背景，输出 13.333" x 7.500" 骨架：
python skills/elem-edu-pptx/scripts/human_deck_surgeon.py clone \
  --out _skeleton.pptx \
  vintage_newspaper:1,2,15,7,14,18 collage_magazine:12,9 cinema_dark_hendrix:8,11
```

该命令会自动打印每一页所有 `TEXT` 槽位与 `PHOTO` 槽位的索引编号 `[00..N]`、英寸坐标 `(x, y, w, h)` 与旋转角 `rot`，请严格依据输出索引操作，切勿盲目猜测槽位编号。

### 第 3 步：调用 `HumanDeckSurgeon` 替换图片、填入中文并绑定同源 `Morph`

```python
from pathlib import Path
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from human_deck_surgeon import HumanDeckSurgeon

sg = HumanDeckSurgeon("_skeleton.pptx")

# 1. 高清裁切与统一色调换图（自动清理 flipH/flipV 翻转属性与残余 srcRect）
#    跨页 Morph 旋转或推镜特写需传入相同的 morph_name="!!..." 与相同的 shared_key
sg.replace_image(3, 0, "assets/fence_1876.png", mode="engraving_warm", pad_ratio=0.05,
                 morph_name="!!HeroPolaroid", shared_key="fence_master")
sg.replace_image(4, 0, "assets/fence_1876.png", mode="engraving_warm", pad_ratio=0.05,
                 morph_name="!!HeroPolaroid", shared_key="fence_master")

# 2. 填入简练平实的中文文案（单页不超过 115 字，字号不少于 14.5pt，禁用圆点前缀、双段冒号标题与外文装饰小字）
sg.set_text(1, 1, [
    {"text": "汤姆索亚历险记", "font": "STZhongsong", "size": 64, "bold": True, "color": "#301A15", "align": PP_ALIGN.CENTER}
], anchor=MSO_ANCHOR.MIDDLE)

# 3. 详细口语讲稿写入 Notes，保持画面舒展留白
sg.set_notes(1, "各位老师同学大家好，今天我们共同研读马克吐温 1876 年出版的经典作品。")

# 4. 保持统一简洁的过渡效果（仅用 morph 与 fade，不混用拉幕、百叶窗、卷纸）并自动清理冗余媒体文件
sg.save("Final_Deck.pptx", motion_plan={
    1: {"transition": "fade"},
    3: {"transition": "fade"},
    4: {"morph": 1200},
})
```

## 二、母版图文替换的五项核查规范

1. **彻底清理残留英文占位符与装饰性外文小字**：原母版中的 `Lorem ipsum`、`MM/DD/YYYY`、`TOPIC A` 等占位文本必须全部替换，或调用 `sg.remove_shapes(slide_num, [idx])` 删除；中文内页禁止保留 `10` 至 `13pt` 无实际意义的全大写英文装饰条，页面正文与卡片中禁止添加圆点项目符号与 emoji 表情。
2. **移除干扰中文阅读的英文首字母底纹与装饰字母**：部分西文母版会在标题首字下方放置大号英文单字母底纹（如 `J`、`T`）或固定位置的拼贴字母，替换为中文标题时应一并移除，防止文字重叠发糊。
3. **跨母版合并后核查坐标对齐与底色对比度**：部分多栏或时间轴占位框在跨母版合并后若出现轻微偏移，可在 `sg.set_text(..., box=(x, y, w, h))` 中显式指定框内坐标；深色背景页叠放文字优先使用 `mode="cinema_night_left_scrim"` 或将正文置于深色净空区，确保明度对比度达标。
4. **核对真机 60fps 几何 `Morph` 三项条件**：相邻两页配对的 `!!` 图片必须满足：(1) 对象同名（`!!Name`）；(2) 引用同一底层图像字节流（设置相同 `shared_key`）；(3) 无水平或垂直镜像翻转且无 `360°` 伪零度旋转（`replace_image` 已自动处理第 2 项与第 3 项），过渡时长建议设为 `1000` 至 `1200ms`。
5. **出厂前执行动态渲染与 4K 单图质检**：运行 `render_and_audit.py --check-motion` 并指派 `ppt-taste-critic` 审阅合成后的 4K 拼图，确认四边无水印、插画文字无镜像倒反、无行首孤立标点与末行孤字折行。
