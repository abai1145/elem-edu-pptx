# 第一设计重点：图片内容与非方框空间构图指南 (`PILLAR1_IMAGE_STAGING.md`)

> 基本原则：避免将方形图片生硬塞入直角框；按题材经免密钥接口拉取高清图，以非方框空间构图与统一色调引导视线。

## 一、选图准则与免密钥图源路由

### 1. 五类题材与免密钥图源对应表 (`image_wheel_fetcher.py` / `vault_helper.js`)

| 题材类别 | 免密钥 URI 或接口 | 选图要点 |
| :--- | :--- | :--- |
| 名画与古籍 | `artic:` / `cleveland:` / `fetchArticArtwork` | 优先馆藏横幅画作，边缘可做柔化融底 |
| 博物与科学 | `openverse:` / `fetchNasaImage` / `Wikimedia` | 1920px 以上深空摄影或清晰标本图 |
| 现代纪实 | `openverse:` / `fetchWikimediaImage` | 选用包含较大净空或暗部区域的原片 |
| 绘本与贴纸 | `iconify:` (`mode="sticker_png"`) / `renderNoto` | 32-bit 透明 PNG，同套课件保持统一画风 |
| 东方水墨 | `cleveland:` / `fetchClevelandArtwork` | 选用留白充足的宣纸水墨画，裁净边缘杂印 |

### 2. 四项基础构图准则
1. **预留负空间**：画面保留不少于 `35%` 的暗部或净空区域排字，文字严禁压住人物面部或刺眼高光。
2. **顺应视线方向**：人物或主体朝向应指向标题区域，裁切时通过 `centering` 参数对准视觉焦点。
3. **剔除边缘瑕疵**：裁净角落水印与残边；`16:9` 全屏优先选横构图，竖构图改用拱门或局部画窗承载。
4. **控制单图复用**：同一配图在整套课件中复用不超过 2 次；跨页 `Morph` 配对图片须传入相同 `shared_key`。

## 二、八种非方框空间构图方式（画布基准 `13.333" x 7.500"`）

| 序号与构图方式 | 几何尺寸与遮罩参数 | 文字落位与版面配合 |
| :--- | :--- | :--- |
| **1. 全出血渐变暗罩**<br>(`Cinematic Scrim Bleed`) | 全屏 `(0,0,13.33,7.5)` 或右侧 `75%` `(3.33,0,10,7.5)`；叠余弦暗罩（不透明度 `88%` 至 `0%`）压暗单侧 | 浅白或暖黄大字直落暗部区域，不再额外垫放矩形色块 |
| **2. 异形与古典画窗**<br>(`Arch / Fan / Organic`) | 拱门窗 `round2SameRect(4.4" x 5.6", r=2.2")`、团扇正圆窗 `4.8" x 4.8"` 或柔和曲线异形窗 | 弧顶外侧预留 `0.45"` 净空带，避免文字紧贴弧线边缘 |
| **3. 桌面实物多层叠放**<br>(`Tactile Desk Layering`) | 底层微倾照片 `rot=6°~9.3°`；上层投影拍立得框（`pad_ratio=0.05`）配倾斜胶带或回形针 | 一侧摆倾斜相纸组合，另一侧水平栏 `(x=0.8", w=5.6")` 排平实正文 |
| **4. 五切片百叶错位**<br>(`Venetian 5-Slice`) | 横图沿水平均分 5 竖条（`gapPx=20, staggerPx=44`），画布纵轴正负错开约 `0.35"` | 左栏 `(x=0.8", w=4.3")` 置主标题，下页经 `Morph` 平滑归拢为整图 |
| **5. 跨栏色块错位叠合**<br>(`Offset Color-Block`) | 底层低饱和衬块 `(1.1,1.3,4.6,5.1)`，上层主图向右上偏移 `0.30"` 至 `(1.4,1.0,4.6,5.1)` | 主标题横跨图边伸入 `1` 至 `2` 字宽，形成前后叠合层次 |
| **6. 前景免抠主体出框**<br>(`Z-Axis Subject Pop-Out`) | 背景底框置于 `y=2.1", h=4.6"`；透明背景主体上沿超出底框 `0.35"` 至 `0.65"`（约 `y=1.55"`） | 主体边缘可微挡大标题末字边角（不超过 `10%`），增强空间景深 |
| **7. 大字笔画镂空嵌景**<br>(`Typography Portal`) | `160` 至 `260pt`（`280` 至 `520px`）粗体大字笔画透出底层高清风景，用于封面或章节页 | 副标题缩至 `14` 至 `18pt` 安置在底部 `y=6.4"` 附近 |
| **8. 全套跨图色调统一**<br>(`Editorial Grading`) | 同套课件统一采用相近色调模式（如 `vintage_warm`、`engraving_warm` 或清透浅色调） | 禁止高饱和刺眼亮蓝图直贴暖米底板；先定统一底调再定高对比字色 |

## 三、代码调用示例

1. **`HumanDeckSurgeon` (`scripts/human_deck_surgeon.py`)**
```python
sg.replace_image(s, idx, "img.jpg", mode="cinema_night_left_scrim",
                 box=(0, 0, 13.333, 7.5), centering=(0.65, 0.45), pad_ratio=0.05, shared_key="morph_01")
```
内置 8 种 `mode`：`natural`、`watercolor_soft`、`vintage_warm`、`engraving_warm`、`sepia_portrait`、`cave_gold`、`cinema_night_left_scrim`、`cinema_bottom_scrim`。

2. **`vault_helper.js` 与 `visual_and_motion_arsenal.py`**
```javascript
await vault.meltImageEdges(src, out, { left: 0.38, bottom: 0.16 });
await vault.buildSplitSliceArtwork(src, out, { slices: 5, staggerPx: 44 });
await vault.buildTextTextureFill(src, out, { text: "光影", fontSizePx: 280 });
await vault.buildKnockoutTextMask(out, { text: "脉", fontSizePx: 520 });
```
