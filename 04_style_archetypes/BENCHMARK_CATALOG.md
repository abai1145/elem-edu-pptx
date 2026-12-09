# 十大殿堂流派真机标杆与代码特技速查图谱 (`BENCHMARK_CATALOG.md`)

> 本目录下的 **10 套真机标杆（共 60 页）** 均已通过微软原厂 OOXML XSD `validate.py` 零报错校验，以及 `render_and_audit.py --check-motion` 四把反废小字物理断头台 + 24fps 视频逐帧双审全 `CLEAN`。
> 当为具体课题编写新 PPT 时，严禁整套死板套壳，请按需从下方对应标杆源码中**局部借鉴核心视觉组件或动效 JSON 配方**，并保留 `30%` 课题专属独创设计。

---

## 一、十套标杆全景定位与可复用代码组件索引

| 编号与目录 | 学科与学段场景 | 核心视觉构图与色彩 | 原生动效与交互王牌 (`ppt_motion_kit.py`) | 值得直接参考的代码特技位置 |
| :--- | :--- | :--- | :--- | :--- |
| **[Archetype_A_Dongting_Scroll](./Archetype_A_Dongting_Scroll/)** | 四年级语文古诗《望洞庭》 | 青绿水墨宣纸底 + 朱砂方印 + 红米字格精讲字源 + 宋刻古籍左右对称双页 | `ripple` 涟漪开篇 + **`push_left` 3840px 连绵山水无缝双卷推入** + **`page_curl` 3D 立体翻书** + 竹简点击触发器 | `build_dongting.js`：`3840×1080` 统一贝塞尔山水坐标系在 `x=1920` 亚像素无缝双切法 |
| **[Archetype_B_FrogPoetry_Storybook](./Archetype_B_FrogPoetry_Storybook/)** | 一年级语文识字童话《青蛙写诗》 | 水彩绘本纸 + 课文原生荷叶水珠关卡角标 + 末页切换护眼墨绿粉尘黑板 | `curtains` 剧场拉幕 + **蝌蚪/水泡泡/水珠飞入诗行化作逗号句号省略号 `Morph`** + `wipe_right` 板擦擦除小结 | `build_frog_poetry.js`：象形伙伴与标点跨页同名 `!!id` 空间变形、粉笔黑板田字格收束页 |
| **[Archetype_C_Dense_Academic_Defense](./Archetype_C_Dense_Academic_Defense/)** | 五年制小教跨学科教研与毕业论文答辩 | 晨光弥散底 + **单页 `163–170 字` 四大稳态构图**（主腰带分流 / 35:65 左锚右流 / 4% 明度 Bento） | `blinds_vert` 垂直百叶窗 + `pull_left` 揭页 + **`wipe_btt` 破框柱图拔高** + `cascade` 单击错峰级联 | `build_dense_defense.js`：无粗框三线统计表（纵贯结论高亮列）× 教育实习儿童访谈 `STKaiti` 微引语 |
| **[Archetype_D_Math_Motion_Encounter](./Archetype_D_Math_Motion_Encounter/)** | 五年级数学《相遇问题》动态建模 | 微点阵手账纸 + 顶边 `0.75pt` 直尺游标刻度轴 + 海蓝/珊瑚红数学语义锁色 | **双车 `65:55` 速度比单页阻尼路径 `move_by` 相向汇合** + 速度和分组 `Morph` + 原位 `fade_out` 纠错配 `360° spin` + **`quiz` 正误摇晃闯关** | `build_math_encounter.js`：单页精确英寸行程换算、原位退场换新纠错卡、`quiz` 双反馈配置 |
| **[Archetype_E_Science_Map_Expedition](./Archetype_E_Science_Map_Expedition/)** | 四年级科学《植物茎叶里的运输网》 | 达尔文博物亚麻底 + **巨字“脉”镂空画窗 (`buildKnockoutTextMask`)** + 手撕胶带探险牌 | **全景植株图 ↔ 光学聚光灯黄铜放大镜 (`buildSpotlightMask`) `2.1×` 变焦 `Morph`** + 镜内红蓝导管双向 `move_by` 输导 | `build_science_plant.js`：跨页放大镜视口坐标对齐计算、巨字镂空封面蒙版 |
| **[Archetype_F_Championship_Shuoke_DualLink](./Archetype_F_Championship_Shuoke_DualLink/)** | 国赛特等奖级《望洞庭》10 分钟随课赋色说课 | 纯白 + 4% 宣雾灰微差层 + 松烟青绿随课赋色 + **真实 `32:9` 长卷上课课件立体微投影画中画嵌入** | 底部定制洞庭水脉四阶曲线 `!!BottomActiveDot` `Morph` 游标 + `STKaiti` 动态生长结构化板书盖印 | `build_dongting_shuoke.js`：自动抽帧真实上课课件拼合 `32:9` 画中画微投影证据、双锁死导航栏 |
| **[Archetype_G_English_UI_Phonics](./Archetype_G_English_UI_Phonics/)** | 三年级英语《Animal Friends & Short "a"》 | 清爽浅雾白 + **Apple Dynamic Island 灵动胶囊滑块 (`!!ActiveTabPill`)** + 红基准英语四线三格 | **`[c][a][t]` 音素积木磁吸滑拢 `move_by`** + **3 张 180° 物理翻转闪卡 `flip_cards`** + **Slidev 式 `It/Is` 词块空中交叉换位语法 `Morph`** | `build_english_ui.js`：红基准第三线 `Calibri` 64pt 精准踩线、正反同坐标闪卡叠放与词块胶囊互换 |
| **[Archetype_H_Moral_Bento_ClassMeeting](./Archetype_H_Moral_Bento_ClassMeeting/)** | 四年级道法 / 主题班会《白色污染瘦身记》 | 温暖燕麦莫兰迪底 + 圆点拉伸药丸步进器 + 家庭微信群聊真实冲突气泡流 | **3 张原生手摸刮刮卡 `scratch_cards`** 揭秘土壤 200 年降解 + **三次贝塞尔高抛物线垃圾分类投递 `arc_by`** + 红黄绿三态思辨信号灯 | `build_moral_bento.js`：iMessage 亲密性气泡间距排布、磨砂斜纹涂层叠放、抛物线拱高 `arc_h` 设定 |
| **[Archetype_I_Qianli_Jiangshan_Art](./Archetype_I_Qianli_Jiangshan_Art/)** | 五年级美术《千里江山：中国画里的矿物色彩》 | 故宫北宋真迹裁边 + **`meltImageEdges` 余弦无痕融底** + 宋画青绿矿物色盘 | **三层 Z 轴图文穿插封面** + **`1:2.2:4.0` 裸眼 3D 差速视差推镜 `Morph`** + **手工撕纸 60/30/10 矿物取色卡** + 泥金气脉引导线 `wipe_ltr` | `build_qianli_art.js`：老绢暗边先裁后融参数、三层出血防穿帮视差坐标、手工撕纸叠印矿物色块 |
| **[Archetype_J_Keynote_Data_Storytelling](./Archetype_J_Keynote_Data_Storytelling/)** | 班主任育人实证汇报《看见微光：365 天成长图谱》 | 北欧晨雾纯色 `#F6F7F9` + 瑞士 `4+8` 网格巨字裁切封面 + 藏蓝/陶土权威配色 | **Apple 发布会里程表滚动数字翻牌 (`018 → 486`)** + 《经济学人》前后测哑铃图 + 45 人班级华夫饼温度阵 + 手工撕纸儿童日记红笔微批注 | `build_keynote_story.js`：`Calibri` Bold 92pt 零露头步进公式 `y(d) = 3.135 - d * 1.555` 与同色上下遮罩构建 |

---

## 二、每个标杆子目录的标准文件结构

- `build_*.js`：可一键独立重跑的原生 `pptxgenjs` 构建脚本（自动调用 `vault_helper.js` 与 `ppt_motion_kit.py`）。
- `motion*.json`：声明式切换、阻尼缓动级联与课堂交互触发器配置。
- `Archetype_*.pptx`：100% 原生可编辑 PowerPoint 成品（已在正版 PowerPoint 16.0 验证）。
- `Archetype_*_audit/`：
  - `contact_sheet.jpg`：单张 4K 静态全页总览拼图（供人类快速预览或 AI 子代理单图隔离审阅）。
  - `motion_filmstrip.jpg`：24fps 真机视频导出的切换与动画关键帧连拍条。
  - `audit_report.json`：四把反无意识小字物理断头台与字数/留白量化体检报告（全项 `CLEAN`）。
