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

CRAFT_PROMPT_CAPSULE = """[elem-edu-pptx v6.2 插件 · 极简主线优先、双轨分治、去 AI 味与快速复现提示词注入]
1. 【主支线分明 & 双赛道分治】：默认主线走【极简素净底】（纯白 #FFFFFF 或极浅素灰 #F8F9FB + 单一克制主色 + 强字号级差与严整对齐），绝不无故强套彩色染底；Android 莫奈动态色阶(`extractAndroidMonetPalette`)或外光弥散仅为【可选特色支线】。明确区分两大核心赛道：① 小学课堂/班会线（>=20pt、<=55字、一页一景与课堂微交互）；② 高校师范专业汇报/说课竞赛/课题答辩线（>=14pt、极简学术风、观点标题 + 教学泳道/理论模型/实证数据图解，禁幼稚贴纸）。
2. 【去 AI 味人话 & 观点型标题】：标题直接亮观点，内容按“砍·抽·转”紧咬核心点；严禁生造“XX法/破冰诊断/课眼锚点/赋能/抓手/闭环”等八股词；封面、章节、大图与提问页删掉顶栏横线与流水账眉标；严禁在角落贴猎奇小标签或编造假数据注脚（讲稿入 Notes）。
3. 【特殊位置高颜值字体 & 反老套圆角框】：封面主标、章节大字、金句特殊焦点按需启用高颜值字体(`renderArtDisplayType`: `xiaowei`/`wenkai`/`shufa`/`hand`/`kuaile` 或 `STZhongsong`/`STKaiti`/`Georgia`)；拒绝“顶线+左字右图+等宽圆角框(roundRect)”套路，善用瑞士细丝坐标网、无框分栏、百叶切片、笔画嵌景、无限画布漫游与学术流程图解。
4. 【优秀 PPT 逆向快速复现 & 单图隔离质检】：复刻参考图或视频神仙页时，先用 `blueprint_extractor.py` 0.2s 测算真实 60-30-10 色盘、四周边距与 `13.333"x7.5"` 分区坐标再精准迁移；成片跑 `validate.py` 并派 `ppt-taste-critic` 仅读单张 4K `contact_sheet.jpg` 严审。"""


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
