"""Intent-Triggered Progressive Prompt Injector for `elem-edu-pptx` (v8.6).

Implements progressive disclosure so rules surface only when relevant:
1. Avoids loading large rule documents into a fresh AI session all at once.
2. Tracks per-conversation surfaced prompt slices (`CORE`, `AWE_MOTION`, `ELEM_CLASS`,
   `UNI_LIT_ART`, `UNI_ACAD_PITCH`) so each concise slice surfaces only when the user's
   current turn touches that topic, and at most once per conversation.
"""
import json
import re
import sys
from pathlib import Path

PPT_TRIGGER_RE = re.compile(
    r"(ppt|pptx|potx|幻灯片|课件|说课|答辩|演示文稿|汇报|公开课|板书|课堂展示|slides?|deck|keynote)",
    re.IGNORECASE,
)

PROGRESSIVE_SLICES: list[tuple[str, re.Pattern | None, str]] = [
    (
        "CORE",
        None,  # Surfaces on first PPT-related turn
        "[elem-edu-pptx v8.6 核心路由准则（设计重点顺序：1.图片与空间构图，2.连续Morph过渡与核心知识功能动画，3.无框留白与自然白话排版）]\n"
        "1. 优先复用现成组件并严守单一视觉体系：同一份 PPT 必须保持统一的母体色卡、字体比例与版式继承关系，严禁把多种冲突风格拼成多模板拼盘；所有设计服务于表达（文字服务信息、图片服务理解且入页前须核验实物对版、互动指向高阶思考、史实年份与原著引文须查证准确）。默认使用 `scripts/deck_composer.py` 配置化合成，节省上下文开销。\n"
        "2. 无框留白与自然白话铁律：第 1 页封面大留白零小框（只放主副标题，严禁摆卖点小卡或顶栏药丸标签）；内页删去顶栏药丸框与满屏重复小白框（严防 `BOX_FARM_CLUTTER`，单页带框小卡片不超过 2 个，优先零框排版，靠空白间距、左对齐基线、最多一根 `0.75pt` 细线与字号粗细对比分层）；严禁在段前安插四字/三字生硬总结小标题与半文半白电报缩写句，改用老师讲课般自然通顺的白话完整短句，且禁止圆点前缀与 emoji。\n"
        "3. 按需查阅参考文档（切勿一次全读）：模板选型查 `CATALOG.md`；极简几何反选写意排版读 `references/EFFORTLESS_ONE_STROKE_MOVES.md`；图片构图读 `references/PILLAR1_IMAGE_STAGING.md`；动画设计读 `references/PILLAR2_AWE_MOTION.md`；文案排版读 `references/PILLAR3_COPY_TYPOGRAPHY.md`。\n"
        "4. 交付前上限自审与单图隔离质检：绝不把“脚本没报错”当成“已经足够优秀”。生成后运行 `validate.py` 与 `render_and_audit.py --check-motion`，指派 `ppt-taste-critic`（显式传 `Model=\"flash\"`）仅读取单张 4K 拼图核查“满屏小方框、四字小标题与电报腔、核心知识缺位 `<p:timing>` 对象级功能动画”三大一票否决项。"
    ),
    (
        "AWE_MOTION",
        re.compile(r"(动画|动效|丝滑|变形|morph|视差|推镜|漫游|切片|穿行|转场|流畅|镜头|动态|转盘|翻牌|游戏|过渡|轨迹|生长|循环|拼合|拼接|实验)", re.IGNORECASE),
        "[按需提示 空间连续过渡与核心知识功能动画]\n"
        "1. 区分装饰动画与知识机理动画（拒绝静态偷懒）：禁止混用拉幕、百叶窗、卷页等繁杂切换，禁止将单张卡片拆成零碎元素逐个弹跳；但也绝不退化为全静态页或仅在结尾游戏页放动画。凡涉及生命生长迁移（如破土爬树）、循环往复实验（`circle_orbit` / `spin` + `repeat=\"indefinite\"`）、几何图形拼接拆合（`move_by` 分步贴合）及实验分步揭示（`steps`）的核心知识点，必须主动调用 `ppt_motion_kit.py` 配置原生 `<p:timing>` 对象级功能动画；跨页优先用 60fps 连续 `Morph`（1000 至 1250ms）。\n"
        "2. 常用实现路径：(1) 在 `deck_composer.py` 的 JSON 中内联 `awe_move`（含 `pentagon_invert` 五边形反选撞色推移、`portal_dive` 大字镂空穿行、`venetian_5slice` 五切片归拢、`spotlight_glide` 聚光灯平移、`infinite_roam` 4000px 画布漫游）；(2) 直接选用 `motion_wheels/` 原装动态模板（含 `wheel_morph_carousel_agenda`、`wheel_timing_parallax_motion`、`wheel_interactive_spinner`、`wheel_interactive_flashcards`）；(3) 调用 `ppt_motion_kit.py` 的 `apply_motion_spec()` 注入核心知识过程动画。"
    ),
    (
        "ELEM_CLASS",
        re.compile(r"(小学|[一二三四五六]年级|公开课|绘本|班会|闯关|识字|古诗|数学|科学|英语|童话|儿童诗)", re.IGNORECASE),
        "[按需提示 小学各科课堂与美育课件规范]\n"
        "1. 优先选用小学适用模板：`elem_watercolor_storybook`（水彩绘本）、`elem_botanical_science`（植物科学留白）、`elem_pastel_scrapbook`（活页手账）、`elem_boardgame_quest`（闯关棋盘）、`elem_math_manipulatives`（几何尺规教具）、`elem_chalk_classroom`（粉笔黑板）、`pro_oriental_aesthetic`（素雅水墨古诗）。\n"
        "2. 遵守课堂可读性与认知规律：正文字号不少于 20pt，单页文字不超过 55 字，保持一页一景；优先用无框大留白和图内就近细引线标注替代满屏小方框，新知转练习可设完整示范到半留白渐隐三阶页，核心机理页必配原生 `<p:timing>` 功能动画，取消常驻陪读卡通头像（详见 `references/BOOK_THEORY_INNOVATIONS.md`）。"
    ),
    (
        "UNI_LIT_ART",
        re.compile(r"(文学|小说|名著|历史|艺术|美术|美育|读书|人物|传记|大三|大学|课堂展示|汤姆|画报)", re.IGNORECASE),
        "[按需提示 高校人文文学与画册展览展示规范]\n"
        "1. 优先选用出版与展览风格模板：`vintage_newspaper`（复古新闻画报）、`collage_magazine`（拍立得胶带手账）、`cinema_dark_hendrix`（深色等高线宽银幕）、`uni_art_museum`（美术馆拱门留白）、`uni_history_archival`（古籍档案）、`pro_cinematic_story`。\n"
        "2. 避免文化元素错位与冗余框线装饰：西方或现代题材禁止混入中式红印章与“壹贰叁肆”编号；禁止使用四字总结标签、电报缩写句、双段冒号标题与 10 至 13pt 无意义英文装饰小字；页面约 70% 空间留给非方框构图（渐变暗罩压字、拱门画窗、拍立得叠放），详细讲稿写入 `Notes`。"
    ),
    (
        "UNI_ACAD_PITCH",
        re.compile(r"(说课|答辩|开题|调研|见习|论文|数据|图表|实证|路演|比赛|大创|挑战杯|心理学)", re.IGNORECASE),
        "[按需提示 高校简约学术汇报、说课与路演规范]\n"
        "1. 优先选用学术与路演模板：`uni_swiss_academic`（瑞士简约学术网格）、`uni_data_infographic`（原生矢量逻辑图库）、`uni_organic_psychology`（柔和曲线教育心理风格）、`pro_bento_keynote`（深色模块化路演风格），或调用 `blueprint_extractor.py` 快速测算复现优秀参考页版式。\n"
        "2. 版面、数据与理论规范：用结论型标题配合原生矢量逻辑图或无竖线三线表替代满屏小方框和四字标签堆砌（单页不超过 115 字，字号不少于 14.5pt，数字统一用 `Calibri Bold`）；图表采用全灰打底加唯一强调色并删图例贴线标注，说课答辩可结合 `references/BOOK_THEORY_INNOVATIONS.md` 中的梅耶多媒体学习原则与现状愿景交替叙事提升专业深度。"
    ),
]


def _emit_utf8(obj: dict) -> None:
    sys.stdout.buffer.write(json.dumps(obj, ensure_ascii=False).encode("utf-8"))
    sys.stdout.buffer.flush()


def main() -> None:
    try:
        raw = sys.stdin.buffer.read().decode("utf-8", errors="replace")
        if not raw.strip():
            _emit_utf8({})
            return
        payload = json.loads(raw)
    except Exception:
        _emit_utf8({})
        return

    inv_num = payload.get("invocationNum", 0)
    user_input = str(payload.get("lastUserInput") or "")
    if inv_num != 0 or not user_input.strip():
        _emit_utf8({})
        return

    art_dir = payload.get("artifactDirectoryPath")
    conv_id = str(payload.get("conversationId") or "default")
    marker = None
    state: dict[str, list[str]] = {}
    if art_dir:
        try:
            state_dir = Path(art_dir) / "scratch"
            state_dir.mkdir(parents=True, exist_ok=True)
            marker = state_dir / ".elem_edu_pptx_injected.json"
            if marker.exists():
                loaded = json.loads(marker.read_text(encoding="utf-8"))
                if isinstance(loaded, dict):
                    state = {k: (v if isinstance(v, list) else ["CORE"]) for k, v in loaded.items()}
        except Exception:
            state = {}

    already = set(state.get(conv_id, []))
    is_ppt_context = ("CORE" in already) or bool(PPT_TRIGGER_RE.search(user_input))
    if not is_ppt_context:
        _emit_utf8({})
        return

    to_surface: list[str] = []
    new_tags: list[str] = []
    for tag, pattern, text in PROGRESSIVE_SLICES:
        if tag in already:
            continue
        if pattern is None or pattern.search(user_input):
            to_surface.append(text)
            new_tags.append(tag)

    if not to_surface:
        _emit_utf8({})
        return

    if marker is not None:
        try:
            state[conv_id] = sorted(already | set(new_tags))
            marker.write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    _emit_utf8({
        "injectSteps": [{"systemMessage": {"systemMessage": "\n\n".join(to_surface)}}],
        "terminationBehavior": "",
    })


if __name__ == "__main__":
    main()
