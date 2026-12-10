"""Intent-Triggered Progressive Prompt Capsule Injector for `elem-edu-pptx` (v8.0).

Implements true Progressive Disclosure ("哪里需要，哪里才浮现"):
- Never dumps a giant wall of rules onto a fresh AI session.
- Tracks per-conversation surfaced micro-capsules (`CORE`, `AWE_MOTION`, `ELEM_CLASS`,
  `UNI_LIT_ART`, `UNI_ACAD_PITCH`) so each ~110-word high-density slice surfaces ONLY when
  the user's current turn actually touches that domain, and at most once per conversation!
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
        "[elem-edu-pptx v8.5 · 省流核心路由微核 (优先级：1.图片空间表现 > 2.震撼连续Morph/原装动态轮子 > 3.凝练好中文)]\n"
        "• 【零造轮子·省90%上下文】：严禁手写千行代码硬搓“暖米底+红印章+三墓碑卡”！默认走 `scripts/deck_composer.py`：`list/schema <id>` 查 15 行槽位 → 写 ~40 行 JSON Blueprint（可混编 19 套静态胶囊 `capsules/`、5 套原装动态/转盘轮子 `motion_wheels/`、内联 `awe_move` 穿行镜头，图片直接填 `cleveland:`/`openverse:`/`iconify:`/`artic:` 免 Key URI）→ `build` 1.4s 零 COM 出片。\n"
        "• 【按需渐进精读（勿一次全读）】：选型查 `CATALOG.md`；图片表现读 `references/PILLAR1_IMAGE_STAGING.md`；动效读 `references/PILLAR2_AWE_MOTION.md`；文案读 `references/PILLAR3_COPY_TYPOGRAPHY.md`。\n"
        "• 【单图隔离终审】：必跑 `validate.py` + `render_and_audit.py --check-motion`，派 `ppt-taste-critic` 仅读单张 4K 拼图。"
    ),
    (
        "AWE_MOTION",
        re.compile(r"(动画|动效|震撼|炫|丝滑|变形|morph|视差|推镜|漫游|切片|穿行|转场|流畅|镜头|动态|转盘|翻牌|游戏)", re.IGNORECASE),
        "[按需浮现 · 震撼级 60fps 镜头与原装动态轮子微胶囊]\n"
        "• 封杀廉价杂耍乱炖（禁混用拉幕/百叶窗/卷页 + 禁拆碎件打地鼠），直接复用现成动态轮子与 60fps 空间连续 `Morph (1000-1250ms)`：\n"
        "• ① `deck_composer.py` JSON 内联 `awe_move`（`portal_dive` 巨字透明核穿行、`venetian_5slice` 五切片消缝归拢、`spotlight_glide` 余弦聚光灯游走、`infinite_roam` 4000px 漫游）；② 直接抽 `motion_wheels/` 人类原装轮子（`wheel_morph_carousel_agenda` 原装轮播、`wheel_timing_parallax_motion` 路径视差、`wheel_interactive_spinner` 点击旋转抽题大转盘、`wheel_interactive_flashcards` 双向翻牌）。"
    ),
    (
        "ELEM_CLASS",
        re.compile(r"(小学|[一二三四五六]年级|公开课|绘本|班会|闯关|识字|古诗|数学|科学|英语|童话|儿童诗)", re.IGNORECASE),
        "[按需浮现 · 小学全科课堂与美育微胶囊]\n"
        "• 优先克隆小学净版胶囊：`elem_watercolor_storybook`（水彩绘本）、`elem_botanical_science`（植物科学大留白）、`elem_pastel_scrapbook`（回形针活页手账）、`elem_boardgame_quest`（20关荷叶闯关棋盘）、`elem_math_manipulatives`（几何尺规教具）、`elem_chalk_classroom`（粉笔黑板）、`pro_oriental_aesthetic`（清雅和纸水墨古诗）。\n"
        "• 严守课堂可读红线：字号 `≥20pt`、单页 `≤55字`、一页一景，善用 `ppt_motion_kit.py` 的 `flip_cards`（180°翻转闪卡）、`scratch_cards`（刮刮卡）与 `quiz`（正误摇晃弹跳）。"
    ),
    (
        "UNI_LIT_ART",
        re.compile(r"(文学|小说|名著|历史|艺术|美术|美育|读书|人物|传记|大三|大学|课堂展示|汤姆|画报)", re.IGNORECASE),
        "[按需浮现 · 大学人文文学与画报策展微胶囊]\n"
        "• 优先克隆出版物/策展胶囊：`vintage_newspaper`（复古老报纸）、`collage_magazine`（拍立得和纸胶带）、`cinema_dark_hendrix`（1061线暗场电影幕）、`uni_art_museum`（美术馆拱门留白）、`uni_history_archival`（手撕羊皮古地图）、`pro_cinematic_story`。\n"
        "• 严禁西方/现代题材混入中式红印章与“壹贰叁肆”；严禁“‘XX经济学’：……”营销号双段冒号标题与 `10-13pt` 假洋鬼子英文微标；70% 留给非方框高张力构图（余弦暗罩压字/拱门/拍立得叠压），详细讲词入 `Notes`。"
    ),
    (
        "UNI_ACAD_PITCH",
        re.compile(r"(说课|答辩|开题|调研|见习|论文|数据|图表|实证|路演|比赛|大创|挑战杯|心理学)", re.IGNORECASE),
        "[按需浮现 · 高校极简学术、说课与路演微胶囊]\n"
        "• 优先克隆：`uni_swiss_academic`（瑞士国际主义极简网格）、`uni_data_infographic`（27页纯原生矢量逻辑模型库）、`uni_organic_psychology`（莫兰迪教育心理流体）、`pro_bento_keynote`（Apple 暗夜 Bento 便当盒路演）或调用 `blueprint_extractor.py` 0.2s 逆向复现优秀参考页。\n"
        "• 以“结论型观点标题 + 原生矢量逻辑图/零竖线三线表”替代字墙（`≤115字/≥14.5pt`）；一切统计数字与表格强制锁等高齐线 `Calibri Bold`。"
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
