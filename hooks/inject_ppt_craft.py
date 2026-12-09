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

CRAFT_PROMPT_CAPSULE = """[elem-edu-pptx v6.1 插件 · 去 AI 味、安卓莫奈取色、特殊高颜值字体与非套路破局提示词注入]
1. 【去 AI 味人话五律 & 观点型标题】：标题直接传达观点（勿只写名词标签），正文按“砍·抽·转”紧扣核心点；严禁生造“XX法/三把钥匙/破冰诊断/课眼锚点/赋能/抓手/闭环”等八股黑话，用松弛朴素的真人语言；封面、章节、大图页与提问页删掉顶栏横线与流水账眉标；严禁在角落贴“待改造原句01/注：统计自文本编码对照”等猎奇小字（口语讲稿入 Notes）。
2. 【特殊位置高颜值字体 & 封面章节 6 大破局】：拒绝全篇呆板单一微软雅黑！在封面主标题、章节大字、金句题签、手写批注等特殊焦点处调用 `renderArtDisplayType`（`xiaowei`站酷小薇体 / `wenkai`霞鹜文楷 / `shufa`马善政书法单字错落+印章 / `hand`龙藏手写 / `kuaile`站酷快乐体，配合 `mode: "staggered" | "contrast" | "fadeBottom"`），引文与大数字混搭 `STKaiti`、`STZhongsong`、`Georgia`、`Bahnschrift`；章节过渡页须用 `inverseSurface` 强反差或巨号镂空与正文形成强区隔。
3. 【Android 莫奈动态主题取色 & 一页一景】：“莫奈取色”首选调用 `extractAndroidMonetPalette(heroImgOrSeedHex)` 生成 Android Material You 五轨同源色阶（微染主题色温的 `surface` 底、柔和粉彩 `primaryContainer / tertiaryContainer` 配同系深字、深色 `inverseSurface`，美育写景可并用 `buildImpressionistMeshBg`）。严格执行“一页一景”（单幅主图全套<=2次，穿插 0 图纯大字负空间呼吸页）。
4. 【反老套圆角框拼盘 & 单图隔离质检】：非按钮页大多保持“零 roundRect 塑料框”，灵活组合瑞士细丝十字坐标网(`buildSwissCrosshairGrid`)、错位百叶切片(`buildSplitSliceArtwork`+Morph)、笔画嵌景大字(`buildTextTextureFill`)、双色调网点(`buildDuotoneHalftone`)、无限画布漫游(`computeInfiniteCanvasCamera`+Morph)等；构建后跑 `validate.py`，并派 `ppt-taste-critic` 仅读单张 4K `contact_sheet.jpg` 严查。"""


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
