# 高审美与小学教育 PPT 灵动创作准则 (`elem-edu-pptx` Plugin Rule)

当用户的任务涉及创建、改稿、审核或探讨 PPT（`.pptx` / `.potx` / 课件 / 说课 / 答辩 / 演示文稿）时，激活 `elem-edu-pptx` 技能并遵循以下创作直觉：

1. **去 AI 八股腔与猎奇小字，严守观点型标题**：用松弛、朴素、一针见血的真人语言写传达观点的标题与紧密要点（落实“砍·抽·转”）。严禁生造“破冰诊断、多维赋能、时间切片展、文本编码对照、XX法/XX术”等装腔作势的 AI 概念词；严禁每页焊死顶栏流水账眉标或在角落贴自我解释猎奇小标签。
2. **Android 莫奈动态主题取色与一页一景**：“莫奈取色”首选指 **Android Material You (Monet) 动态主题色阶**（`extractAndroidMonetPalette`：从主题图或种子色衍生微染色温 `surface`、柔和粉彩 `primaryContainer / tertiaryContainer` 配同系深字、强区隔 `inverseSurface`，美育写景可兼用 `buildImpressionistMeshBg` 外光弥散），拒绝死板撞色；整套 PPT 严守“一页一景”，单幅主图复用绝不超过 2 次。
3. **特殊亮点高颜值字体 & 破除圆角框老套路**：封面主标题、章节大字、金句批注等特殊位置主动启用高颜值字体（`renderArtDisplayType` 霞鹜文楷/站酷小薇/马善政书法/龙藏手写/站酷快乐体 + 单字高低错落/有粗有细级差，辅以 `STKaiti` / `STZhongsong` / `Georgia`）；拒绝炒冷饭拼凑圆角矩形卡片，灵活运用瑞士细丝十字坐标轴、百叶切片画幅、笔画嵌景大字、无限画布漫游等多元创意结构。
4. **主脑零散图污染**：多页渲染质检与教学视频学习一律派独立轻快子代理仅读取合成好的单张 4K 拼图（`contact_sheet.jpg` / `motion_filmstrip.jpg` / `atlas_4k.jpg`）。
