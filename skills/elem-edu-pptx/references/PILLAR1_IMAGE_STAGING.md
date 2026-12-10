# 第一支柱：图片内容与高阶空间表现微胶囊 (`PILLAR1_IMAGE_STAGING.md`)

> 拒把方图硬塞方框！按题材免 Key 取真图，以非方框空间构图与统一影调引领视线。

---

## 一、选图审美与免 Key 精准获取路由

### 1. 5 类题材 × 4 大免 Key 接口 (`scripts/vault_helper.js`)
| 题材 | 免 Key 接口 | 选型要点 |
| :--- | :--- | :--- |
| 名画古籍 | `fetchArticArtwork` / Met API | 馆藏横画，留融底边 |
| 博物科学 | `fetchNasaImage` / `fetchWikimediaImage` | 1920px+ 深空或标本 |
| 现代纪实 | `fetchWikimediaImage` / Unsplash | 含大块负空间原片 |
| 绘本矢量 | `renderNoto` / `fetchUndrawScene` | 透明 PNG，同套画风 |
| 东方水墨 | `fetchClevelandArtwork` / `Wikimedia` | 留白宣纸，去杂题跋 |

### 2. 构图 4 铁律
- **负空间**：留 `≥35%` 暗墙或净空放字，禁压脸/高光。
- **视线流**：人物朝向指标题区，`centering` 锁焦点。
- **无瑕疵**：剔水印与残肢；`16:9` 选横图，竖图走拱门。
- **不过三**：单图禁嚼 3 遍；`Morph` 限 1 组且传 `shared_key`。

---

## 二、8 大非方框高阶表现 (`13.333"×7.500"`)
### ① 全出血余弦暗罩 (`Cinematic Scrim Bleed`)
- 范围：全屏 `(0,0,13.33,7.5)` 或右 `75%` `(3.33,0,10,7.5)`
- 罩层：余弦暗罩 `alpha 88%->0%` 压暗单侧
- 互动：亮白/琥珀大字直落暗部，禁色块垫底

### ② 异形与古典遮罩 (`Arch / Fan / Organic`)
- 形态：拱门 `round2SameRect(4.4"×5.6",r=2.2")`
- 扩展：团扇正圆 `4.8"×4.8"` 或莫兰迪贝塞尔窗
- 互动：弧顶外留 `0.45"` 呼吸带，顺弧排短眉标

### ③ 物理桌面多层叠压 (`Tactile Desk Layering`)
- 底层：微倾照片 `rot=6°~9.3°`
- 中顶：投影拍立得框(`pad_ratio=0.05`)+`17°/45°`胶带/回形针
- 互动：斜照叙事，对面水平栏 `(x=0.8",w=5.6")` 排正文

### ④ 五切片百叶错位 (`Venetian 5-Slice Stagger`)
- 切片：横图 X 轴均分 5 竖条(`gapPx=20,staggerPx=44`)
- 错位：画布 `y` 轴正负错落 `±0.35"`
- 互动：左栏 `(x=0.8",w=4.3")` 置主标；下页 `Morph` 合拢

### ⑤ 跨栏色块与咬合 (`Offset Color-Block`)
- 衬块：底层低饱和色块 `(1.1,1.3,4.6,5.1)`
- 错位：上层图偏移 `0.30"` `(1.4,1.0,4.6,5.1)`
- 互动：大标题横跨图边压入 `1~2` 字，Z 轴咬合

### ⑥ 前景抠图破框 (`Z-Axis Subject Pop-Out`)
- 底框：规范入框 `y=2.1",h=4.6"`
- 破框：透明主体上沿冲出 `0.35"~0.65"`(`y=1.55"`)
- 互动：主体微挡标题末字边角 `≤10%`，强景深

### ⑦ 巨字笔画嵌景 (`Typography Clipping Portal`)
- 字窗：`160~260pt`(`280~520px`) 超粗字透出背后大图
- 场景：专用于震撼封面与章节页
- 互动：副标缩至 `14~18pt` 落底缘 `y=6.4"`

### ⑧ 跨图影调统一 (`Editorial Color Grading`)
- 统调：同套锁死 `vintage_warm`/`engraving_warm`/微冷高调
- 禁忌：严禁高饱和亮蓝图硬怼暖纸底
- 互动：先定统一底调，再定文字对比色

---

## 三、一行代码调用映射

### 1. `HumanDeckSurgeon` (`scripts/human_deck_surgeon.py`)
```python
sg.replace_image(
  s, idx, "img.jpg",
  mode="cinema_night_left_scrim",
  box=(0, 0, 13.333, 7.5),
  centering=(0.65, 0.45),
  pad_ratio=0.05,
  shared_key="morph_01",
)
```
8 大 `mode`：
- `natural` / `watercolor_soft`
- `vintage_warm` / `engraving_warm`
- `sepia_portrait` / `cave_gold`
- `cinema_night_left_scrim` / `cinema_bottom_scrim`

### 2. `vault_helper.js` & `visual_and_motion_arsenal.py`
```javascript
await vault.meltImageEdges(src, out, { left: 0.38, bottom: 0.16 });
await vault.buildSplitSliceArtwork(src, out, { slices: 5, staggerPx: 44 });
await vault.buildTextTextureFill(src, out, { text: "光影", fontSizePx: 280 });
await vault.buildKnockoutTextMask(out, { text: "脉", fontSizePx: 520 });
```
`visual_and_motion_arsenal.py` 扩展入口同参透传上述加工与 8 大影调模式。
