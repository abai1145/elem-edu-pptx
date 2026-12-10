"""Smart PreInvocation Prompt Booster for `elem-edu-pptx` Plugin.

Fires in <15ms before the first model call of a turn (`invocationNum == 0`).
Only injects the high-taste PPT creative & anti-AI-slop prompt capsule when the user's
message relates to presentations/slides/courseware, and deduplicates per conversation
so non-PPT chats and subsequent turns pay ZERO token overhead.
"""
import json
import re
import sys
from pathlib import Path

PPT_TRIGGER_RE = re.compile(
    r"(ppt|pptx|potx|幻灯片|课件|说课|答辩|演示文稿|汇报材料|公开课|板书|slides?|deck|keynote)",
    re.IGNORECASE,
)

CRAFT_PROMPT_CAPSULE = """[elem-edu-pptx v7.0 插件 · 反预制菜套娃、人类顶级成品基因、海报级少字美学与一镜到底 Morph 准则]
1. 【定制纯正世界观 & 吸收人类成品基因】：严禁所有 PPT 套用同一套“暖米底+砖红+墨绿+中式红印章+撕纸三列墓碑卡”预制菜模具！动工前先根据课题定制纯粹独特的视觉世界观（西方文学/现代题材严禁出现中式篆印与“壹贰叁肆”等串味符号），优先从 `06_human_template_bank/` 拆解借鉴风格匹配的人类顶尖设计师原生 `.pptx` 版式骨架、异形几何画窗与矢量构件。
2. 【封杀营销号冒号标题 & 竖线标签体】：严禁写“‘XX经济学’：把……变成……”“文坛掀桌：把……请下神坛”这类油腻双段冒号标题党！严禁写“旧传统 | ……”“破局者 | ……”“控诉·壹/贰/叁”或满屏“左小图+右 01/02/03”说明书字墙！大学课堂分享与高品质课件应是【海报/独立杂志级大视觉（70% 画面与整片留白）× 1~2 句干净隽永的真人短句点睛】，把详细讲述留进 `Notes`。
3. 【电影级单一镜头语言（严禁杂耍切换乱炖 & 零件打地鼠）】：全套 PPT 严禁混用拉幕(curtains)、百叶窗(blinds)、卷纸(page_curl)、左推右推等杂耍切换！全篇锁定【空间连续 Morph 平滑运镜 + 干净 Fade】单一高级镜头语言；卡片/图文单元必须保持整体稳定或随 Morph 平滑流转，严禁拆成十几个碎文本框/图标挨个蹦跳打地鼠！
4. 【规范字体 & 毒舌单图真机审阅】：数据数字用齐线 `Calibri Bold`；特殊焦点大字按世界观选用匹配字体（西方/复古衬线配 `Georgia`/`Playfair`，中文现代/人文配 `renderArtDisplayType` 或 `STZhongsong`/`STKaiti`，勿滥盖印章）；跑 `validate.py` 并派 `ppt-taste-critic` 审阅单张 4K `contact_sheet.jpg` 与 `motion_filmstrip.jpg` 严杀排版俗套与穿帮。"""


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
    if inv_num != 0 or not PPT_TRIGGER_RE.search(user_input):
        _emit_utf8({})
        return

    # Deduplicate once per conversation using artifactDirectoryPath/scratch/
    art_dir = payload.get("artifactDirectoryPath")
    conv_id = str(payload.get("conversationId") or "default")
    if art_dir:
        try:
            state_dir = Path(art_dir) / "scratch"
            state_dir.mkdir(parents=True, exist_ok=True)
            marker = state_dir / ".elem_edu_pptx_injected.json"
            seen = {}
            if marker.exists():
                seen = json.loads(marker.read_text(encoding="utf-8"))
            if seen.get(conv_id):
                _emit_utf8({})
                return
            seen[conv_id] = True
            marker.write_text(json.dumps(seen), encoding="utf-8")
        except Exception:
            pass

    result = {
        "injectSteps": [
            {
                "systemMessage": {
                    "systemMessage": CRAFT_PROMPT_CAPSULE
                }
            }
        ],
        "terminationBehavior": "",
    }
    _emit_utf8(result)


if __name__ == "__main__":
    main()
