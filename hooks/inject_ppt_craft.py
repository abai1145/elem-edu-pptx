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

CRAFT_PROMPT_CAPSULE = """[elem-edu-pptx v6.0 插件 · 去 AI 味与新一代非套路破局提示词注入]
1. 【去 AI 味人话五律】：严禁生造“XX法/三把钥匙/破冰诊断/课眼锚点/赋能/抓手/闭环”等八股黑话，用松弛朴素的真人语言直指具体事物；封面、名画页、提问页彻底删掉顶栏横线与流水账眉标；严禁在卡片角落贴“待改造原句01/静态示例/注：统计自文本编码对照”等猎奇小字，不编造假数据脚注（口语讲稿入 Notes）。
2. 【反老套圆角框拼盘】：拒绝退回“顶线 + 左字右图 + 等宽圆角矩形(roundRect) + 旧翻牌拼盘”惯性！非按钮页至少 60%~70% 实现“零 roundRect 塑料框”，灵活组合：瑞士细丝十字准星坐标轴(buildSwissCrosshairGrid)、巨字出血 22% 豁口排文、错位百叶竖条切片(buildSplitSliceArtwork + Morph 合拢)、笔画物理嵌景大字(buildTextTextureFill)、双色调网点统一杂照(buildDuotoneHalftone)、4000px 无限画布一镜到底漫游(computeInfiniteCanvasCamera + Morph)、半藏行星旋转轮盘导航、四层静止 X 光滑动透视带或时间滑块连续演化。
3. 【真色彩光学与一页一景】：极简主线用纯净底+单主色；莫奈/印象派支线须呈现多焦点色光并置弥散与紫罗兰/群青有色柔影(buildImpressionistMeshBg / buildMonetCanvasFromImage + 74% 磨砂白透层)，禁涂死墨绿/纯黑扁平大块。严格执行“一页一景”五源配额（单幅主图全套<=2次，穿插 2~3 页 0 图纯字负空间呼吸页）。
4. 【单图隔离毒舌质检】：构建后运行 validate.py，并派 `ppt-taste-critic`（或轻快子代理）运行 `render_and_audit.py` 仅读单张 4K `contact_sheet.jpg` 严查 AI 造词腔、单图偷懒复用与版面细节。"""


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
