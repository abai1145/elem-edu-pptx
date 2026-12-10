# 设计师原生 `.pptx` 净版母版与动态组件目录 (`CATALOG.md`)

> **全库规模**：共 19 套跨风格设计师原生静态母版（总计 461 页版式、9,216 条手绘 `<a:custGeom>` 贝塞尔矢量路径，精简后体积 23.84 MB）与 5 套原装动态及课堂交互母版（体积 4.43 MB），全部随仓库本地离线可用。
> **五项净版预处理标准**：(1) 已清理边缘转曲 `FREEFORM` 与文本版权水印；(2) 已清除所有照片框 `flipH/flipV` 翻转属性与 `360°` 伪零度旋转；(3) 已预映射中西文清晰规范字体；(4) 完整保留纸纹底材与半透明拍立得相框、和纸胶带、水彩贴纸 PNG；(5) 已标注每页版式角色与槽位坐标，可直接供 `deck_composer.py` 或 `human_deck_surgeon.py` 调用。

## 一、按课题风格快速选型总表（静态母版 `capsules/`）

| 母版 ID (`capsule_id`) | 设计风格与视觉特征 | 适用课题（小学与高校双赛道） | 页数 | 矢量数 | 体积 | 常用版式页码速查 |
| :--- | :--- | :--- | :---: | :---: | :---: | :--- |
| `cinema_dark_hendrix` | 深色贝塞尔等高线与宽银幕叙事风格 | 小说冲突章节展示、戏剧与影视鉴赏、故事导入、深色背景思辨汇报 | 22P | 818 | 760KB | `cover_hero`(S01)；`visual_story_split`(S02,S08,S10)；`multi_column_grid`(S03,S06,S12)；`editorial_content`(S04,S05,S07) |
| `collage_magazine` | 拍立得阴影相框与和纸胶带手工剪报风格 | 儿童文学人物介绍、小学成长相册班会、校园实践记录、作品集展示 | 15P | 146 | 1303KB | `cover_hero`(S01)；`multi_visual_gallery`(S02,S09,S12)；`multi_column_grid`(S03,S10,S11)；`editorial_content`(S04,S05,S08) |
| `elem_boardgame_quest` | 桌面棋盘闯关与导览地图任务卡风格 | 小学各科单元复习闯关课（语文、数学、英语通用）、课堂小组积分问答活动、学期游园闯关展示 | 43P | 664 | 572KB | `cover_hero`(S01)；`editorial_content`(S02,S03,S04)；`section_divider`(S42)；`closing_epilogue`(S43) |
| `elem_botanical_science` | 自然科学博物手记与水彩植物田野观察风格 | 小学科学植物生长与生态观察探究课、劳动实践种植日记与自然研学汇报、环保主题班会 | 14P | 148 | 2968KB | `cover_hero`(S01)；`multi_visual_gallery`(S02,S03,S04)；`big_quote`(S09)；`closing_epilogue`(S14) |
| `elem_chalk_classroom` | 黑板粉笔手绘与课堂板书风格 | 小学数学思维导图与算理推导新授课、小学英语情景词汇板书课、科学实验记录与课堂讨论 | 25P | 804 | 2220KB | `cover_hero`(S01)；`editorial_content`(S02,S04,S06)；`multi_column_grid`(S03,S05,S07)；`closing_epilogue`(S24,S25) |
| `elem_math_manipulatives` | 小学数学几何积木与可视化教具风格 | 小学数学公开课、图形与几何探究、数学思维训练课、低中段算理演示 | 19P | 1318 | 1003KB | `cover_hero`(S01)；`illustrated_card`(S02,S07,S10)；`multi_column_grid`(S03,S04,S05)；`editorial_content`(S06,S14,S15) |
| `elem_papercut_origami` | 多层剪纸折纸与手工美育风格 | 小学美术与手工课、音乐律动美育、传统节气与非遗班会、低年级童话公开课 | 36P | 151 | 754KB | `cover_hero`(S01)；`editorial_content`(S02,S04,S05)；`visual_story_split`(S03,S10)；`section_divider`(S07,S15,S35) |
| `elem_pastel_scrapbook` | 柔和手账便签夹子与贴纸成长相册风格 | 小学读书分享会与好书推荐汇报、学生成长档案与学期总结班会、感恩主题活动与班级相册 | 24P | 1226 | 463KB | `cover_hero`(S01)；`multi_column_grid`(S02,S04,S12)；`illustrated_card`(S03)；`editorial_content`(S05,S06,S07) |
| `elem_watercolor_storybook` | 水彩手绘插画与儿童绘本故事书风格 | 小学语文绘本阅读课（寓言、童话叙事）、儿童诗与看图写话美育课、低年级故事分享会 | 27P | 219 | 1052KB | `cover_hero`(S01)；`multi_visual_gallery`(S02,S03,S04)；`closing_epilogue`(S25,S27) |
| `pro_bento_keynote` | 深色模块化 Bento 网格与科技发布会风格 | 大学生创新创业大赛路演、人工智能与教育产品架构展示、工程技术成果汇报答辩 | 20P | 120 | 1899KB | `cover_hero`(S01)；`illustrated_card`(S02,S16)；`visual_story_split`(S03,S04,S07)；`section_divider`(S05,S14) |
| `pro_cinematic_story` | 多层景深视差与宽画幅分镜叙事风格 | 视差推镜开场、宽画布故事漫游、科学地理探索、层次丰富的主题汇报 | 24P | 560 | 673KB | `cover_hero`(S01)；`illustrated_card`(S02,S17,S18)；`multi_column_grid`(S03,S12,S13)；`editorial_content`(S04,S05,S06) |
| `pro_gradient_aurora` | 柔和流体渐变与半透明毛玻璃风格 | 音乐美育、数字艺术鉴赏与视觉传达课程、创意设计提案、交互设计展示与现代主题汇报 | 40P | 160 | 298KB | `cover_hero`(S01)；`multi_column_grid`(S02,S04,S05)；`timeline_process`(S03,S09,S17)；`data_table_chart`(S25,S26) |
| `pro_oriental_aesthetic` | 素宣光影与简约东方水墨植物留白风格 | 中小学古诗词意境赏析与古典美学课、自然散文与文学研读汇报、简约人文社科说课展示 | 22P | 217 | 511KB | `cover_hero`(S01)；`visual_story_split`(S02,S08,S10)；`illustrated_card`(S03,S05,S12)；`editorial_content`(S04,S09,S11) |
| `uni_art_museum` | 美术馆艺术展览与现代画册留白风格 | 文学与名著研读、中小学美术鉴赏课、人物传记展示、美育公开课 | 23P | 1732 | 546KB | `cover_hero`(S01)；`illustrated_card`(S02,S22)；`multi_column_grid`(S03,S09,S11)；`editorial_content`(S04,S05,S06) |
| `uni_data_infographic` | 编辑部风格原生矢量逻辑图与信息图模板库 | 研究技术路线图、教学设计五环流程、实证数据对比、课程结构拆解 | 26P | 180 | 662KB | `cover_hero`(S01)；`timeline_process`(S02)；`editorial_content`(S03,S04,S05)；`visual_story_split`(S07,S18,S20) |
| `uni_history_archival` | 古典古籍纸卷与历史文献档案风格 | 教育史与思想史、中外历史人文课、古典名著导读、博物馆研学汇报 | 18P | 38 | 6645KB | `cover_hero`(S01)；`illustrated_card`(S02,S14,S17)；`multi_column_grid`(S03)；`editorial_content`(S04,S05,S06) |
| `uni_organic_psychology` | 莫兰迪柔和曲线与教育心理学清新风格 | 教育心理学汇报、儿童发展个案分享、心理健康主题班会、育人案例交流 | 22P | 633 | 590KB | `cover_hero`(S01)；`visual_story_split`(S02,S10,S11)；`multi_column_grid`(S03,S08,S12)；`editorial_content`(S04,S05,S06) |
| `uni_swiss_academic` | 瑞士国际主义简约学术与高校答辩网格风格 | 大学专业课汇报、毕业与大创开题答辩、竞赛匿名说课、教育见习调研报告 | 22P | 53 | 1026KB | `cover_hero`(S01)；`visual_story_split`(S02,S03,S04)；`illustrated_card`(S05,S06,S09)；`multi_visual_gallery`(S12,S13,S18) |
| `vintage_newspaper` | 复古新闻画报与经典文学专刊风格 | 外国文学与名著研读、历史新闻专题、人物传记画报、人文读书分享 | 19P | 29 | 462KB | `cover_hero`(S01)；`illustrated_card`(S02,S03,S10)；`editorial_content`(S04,S16,S17)；`visual_story_split`(S05,S06,S09) |

## 二、原装动态与课堂互动模板库 (`motion_wheels/*.pptx`，共 4.43 MB 内置)

| 动态模板 ID (`wheel_id`) | 原装 OOXML 动效与交互结构 | 适用教学或展示情境 | 页数 | 体积 | 推荐页码速查 |
| :--- | :--- | :--- | :---: | :---: | :--- |
| `wheel_morph_carousel_agenda` | 7 页原装 `<p159:morph option="byObject"/>` 环形平滑轮播加 2 页 `<p:timing>` | 章节目录轮播推进、四段式故事发展导航、人物群像轮换 | 8P | 530KB | `S01`(开场)，`S02~S05`(连续轮播聚焦议程) |
| `wheel_timing_parallax_motion` | 4 页原装 `<p:animMotion>` 路径视差与 `<p:animScale>` 分层入场 | 动态视觉开场、多层空间错位漫游过渡页 | 4P | 1687KB | `S01~S04`(单页抽取或连续抽取均自带原装时间轴动画) |
| `wheel_timing_earth_day_interactive` | 5 页原装 `<p:animRot>` 旋转动画加页面跳转互动卡片 | 小学科学、自然环保、主题班会互动探索课件 | 21P | 1723KB | `S01`(动态旋转封面)；`S03,S05`(动态图文互动页) |
| `wheel_interactive_spinner` | 原装点击触发旋转抽题大转盘（`interactiveSeq=3` 加 `<p:animRot>` 触发器） | 小学各科课堂随机点名、抽题闯关、班会互动游戏 | 48P | 350KB | `S04`(6扇区点击旋转大转盘)；`S12`(12扇区转盘)；`S26`(24扇区转盘) |
| `wheel_interactive_flashcards` | 30 组正反双向翻牌识字与问答卡（120 处原装 `hlinkClick` 对应跳转） | 小学语文生字词闪卡、英语单词记忆、专业课概念自测 | 62P | 250KB | `S03+S04`(第1组正反卡，可配合 JSON `links` 绑定跳转目标页) |

## 三、节省 90% 上下文的 JSON 配置化组装 (`deck_composer.py` 首选) 与脚本克隆 (`human_deck_surgeon.py`)

```bash
# [首选方式，节省90%上下文] 1. 查看任意静态母版或动态模板的约 15 行精简槽位与字数上限：
python skills/elem-edu-pptx/scripts/deck_composer.py schema vintage_newspaper --slides 1,2,15
python skills/elem-edu-pptx/scripts/deck_composer.py schema wheel_interactive_spinner --slides 4

# [首选方式，节省90%上下文] 2. 编写约 40 行 blueprint.json（支持组合 capsules、motion_wheels、内联 awe_move 与免密钥图源 URI），约 1.4s 无 COM 生成成品：
python skills/elem-edu-pptx/scripts/deck_composer.py build blueprint.json

# [深度几何定制备用] 从 1 至 3 套净版母版克隆指定页码组装为 13.333 x 7.5 骨架，再用 Python 精细调整：
python skills/elem-edu-pptx/scripts/human_deck_surgeon.py clone --out _skeleton.pptx \
    vintage_newspaper:1,2,15 collage_magazine:12,9 cinema_dark_hendrix:8,11
```
