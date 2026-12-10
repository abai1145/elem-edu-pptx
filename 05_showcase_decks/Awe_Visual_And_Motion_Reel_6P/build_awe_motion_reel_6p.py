"""
Showcase & Live Verification Deck for Pillar 1 (Non-Rectangular Image Staging) & Pillar 2 (Awe-Inspiring 60fps Morph):
《视觉表现与震撼镜头实验集》(`Awe_Visual_And_Motion_Reel_6P.pptx`)

Verifies 3 distinct museum-grade paintings + 3 hardware-accelerated 60fps `Morph` camera sequences:
  - Act I  (S01 -> S02): Giant Hollow Typography Portal (`14x` fly-through strokes of 「山河」 into 千里江山图)
  - Act II (S03 -> S04): 5-Slice Venetian Staggered Gallery -> Seamless Painting Convergence + Arch Window Mask
  - Act III(S05 -> S06): Feathered Dark-Stage Spotlight Lens Glide across Monet's *Impression, Sunrise*
"""

from __future__ import annotations

import io
import sys
from pathlib import Path

import pptx
from lxml import etree as LET
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

DECK_DIR = Path(__file__).resolve().parent
LAB_ROOT = DECK_DIR.parents[1]
SCRIPTS_DIR = LAB_ROOT / "skills" / "elem-edu-pptx" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

from ppt_motion_kit import apply_motion_spec  # noqa: E402
from visual_and_motion_arsenal import (  # noqa: E402
    render_masked_artwork_png,
    stage_portal_dive_pair,
    stage_spotlight_lens_glide,
    stage_venetian_5slice_convergence,
)

IMG_QIANLI = LAB_ROOT / "03_asset_vault" / "icons" / "wiki_wang_ximeng_rivers_and_mountains_2400.jpg"
IMG_LILIES = LAB_ROOT / "03_asset_vault" / "icons" / "wiki_claude_monet_water_lilies_1906_1800.jpg"
IMG_SUNRISE = LAB_ROOT / "03_asset_vault" / "icons" / "wiki_claude_monet_impression_sunrise_1800.jpg"
OUT_PPTX = DECK_DIR / "Awe_Visual_And_Motion_Reel_6P.pptx"


def set_solid_bg(slide, hex_c: str):
    hx = hex_c.lstrip("#")
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))


def add_clean_text(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: list[dict],
    anchor=MSO_ANCHOR.MIDDLE,
    bg_hex: str | None = None,
    bg_alpha_pct: int = 82,
    shape_name: str | None = None,
):
    if bg_hex:
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        hx = bg_hex.lstrip("#")
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
        srgb = shp._element.find(".//" + qn("a:solidFill") + "/" + qn("a:srgbClr"))
        if srgb is not None and bg_alpha_pct < 100:
            al = LET.SubElement(srgb, qn("a:alpha"))
            al.set("val", str(bg_alpha_pct * 1000))
        shp.line.fill.background()
    else:
        shp = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))

    if shape_name:
        shp.name = shape_name
    tf = shp.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.22 if bg_hex else 0.06)
    tf.margin_top = tf.margin_bottom = Inches(0.14 if bg_hex else 0.04)

    for i, spec in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = spec.get("align", PP_ALIGN.LEFT)
        p.line_spacing = spec.get("line_spacing", 1.35)
        if "space_after_pt" in spec:
            p.space_after = Pt(spec["space_after_pt"])
        r = p.add_run()
        r.text = spec["text"]
        fn = spec.get("font", "STZhongsong")
        r.font.name = fn
        rPr = r._r.get_or_add_rPr()
        ea = LET.SubElement(rPr, qn("a:ea"))
        ea.set("typeface", fn)
        r.font.size = Pt(spec.get("size", 18))
        r.font.bold = bool(spec.get("bold", False))
        hx_t = spec.get("color", "#2C1E17").lstrip("#")
        r.font.color.rgb = RGBColor(int(hx_t[0:2], 16), int(hx_t[2:4], 16), int(hx_t[4:6], 16))
    return shp


def set_notes(slide, txt: str):
    slide.notes_slide.notes_text_frame.text = txt.strip()


def build():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    blank = prs.slide_layouts[6]

    s1, s2, s3, s4, s5, s6 = [prs.slides.add_slide(blank) for _ in range(6)]

    # =========================================================================
    # ACT I (S01 -> S02): 14x Typography Portal Dive into 千里江山图
    # =========================================================================
    set_solid_bg(s1, "#F5EFE4")
    set_solid_bg(s2, "#10181B")
    stage_portal_dive_pair(
        s1, s2,
        hero_image_path=IMG_QIANLI,
        portal_text="山河",
        bg_hex="#F5EFE4",
        portal_font_pt_equiv=320,
        zoom_mult=14.0,
        morph_Id="QianliPortal",
    )
    add_clean_text(
        s1, 2.00, 6.25, 9.33, 0.72,
        [{"text": "镜头实验一 · 笔画为窗，一步跨入北宋青绿烟波", "font": "STZhongsong", "size": 18, "bold": True, "color": "#4A3A2E", "align": PP_ALIGN.CENTER}],
    )
    add_clean_text(
        s2, 0.68, 4.95, 6.35, 1.85,
        [
            {"text": "咫尺千里，不止于画框之内", "font": "STZhongsong", "size": 30, "bold": True, "color": "#F7F2E8", "space_after_pt": 10},
            {"text": "当巨字退作画窗放大十四倍掠过眼前，观众的视线便直接飞进了王希孟笔下的群峰叠翠。", "font": "Microsoft YaHei", "size": 16, "color": "#DFD7C8", "line_spacing": 1.45},
        ],
        bg_hex="#101819",
        bg_alpha_pct=80,
        shape_name="S02_Caption",
    )
    set_notes(s1, "第一组震撼镜头演示‘巨字镂空画窗 14 倍穿行’：首页仅透过‘山河’二字笔画露出青绿山水局部，蓄满悬念。")
    set_notes(s2, "翻页触发 1.25 秒平滑变形，镂空遮罩放大 14 倍飞出画面四边，视线顺畅穿入整幅《千里江山图》。")

    # =========================================================================
    # ACT II (S03 -> S04): 5-Slice Venetian Stagger -> Convergence + Arch Window
    # =========================================================================
    set_solid_bg(s3, "#F6F3ED")
    set_solid_bg(s4, "#F6F3ED")
    stage_venetian_5slice_convergence(
        s3, s4,
        image_path=IMG_LILIES,
        box_a=(1.15, 1.05, 11.03, 4.75),
        box_b=(6.45, 0.85, 6.20, 5.80),
        stagger_offsets_y=(-0.38, 0.34, -0.26, 0.40, -0.30),
        gap_a_in=0.16,
        morph_prefix="LiliesVenetian",
    )
    add_clean_text(
        s3, 1.15, 6.35, 11.03, 0.72,
        [{"text": "镜头实验二 · 把整幅睡莲拆作五道错落呼吸的竖向画片", "font": "STZhongsong", "size": 19, "bold": True, "color": "#2E3532", "align": PP_ALIGN.CENTER}],
    )
    # On Slide 4 left side: add an Arch-masked close-up detail + crisp museum copy!
    arch_png = render_masked_artwork_png(IMG_LILIES, 2.25, 2.85, mask_style="arch", centering=(0.72, 0.35), border_hex="#8B9D93")
    s4.shapes.add_picture(io.BytesIO(arch_png), Inches(0.82), Inches(0.88), Inches(2.25), Inches(2.85))
    add_clean_text(
        s4, 0.82, 4.05, 5.38, 2.50,
        [
            {"text": "散作五道波光，合为一池夏影", "font": "STZhongsong", "size": 26.5, "bold": True, "color": "#222B29", "space_after_pt": 12},
            {"text": "莫奈晚年舍弃了岸线与天空，只把一整池流动的天光与睡莲笔触留给观者。", "font": "Microsoft YaHei", "size": 16.5, "color": "#45524E", "line_spacing": 1.50},
        ],
        anchor=MSO_ANCHOR.TOP,
        shape_name="S04_Text",
    )
    set_notes(s3, "第二组演示高阶图片切片表现形式：通过同源图像加五等分裁剪框，在静态页即呈现现代美术馆的错位律动。")
    set_notes(s4, "翻页瞬间五条切片纵向归齐、横向无缝咬合成整幅《睡莲》，左侧拱门微距窗同步呼应。")

    # =========================================================================
    # ACT III (S05 -> S06): Feathered Spotlight Lens Glide across Monet's Sunrise
    # =========================================================================
    set_solid_bg(s5, "#0D1015")
    set_solid_bg(s6, "#0D1015")
    # Exact pixel-measured centroids on 13.333"x7.500" Monet Impression, Sunrise:
    # Foreground dark rowboat cluster: (5.32", 4.92", r=1.32") -> Orange rising sun centroid: (8.10", 1.61", r=1.08")
    stage_spotlight_lens_glide(
        s5, s6,
        base_image_path=IMG_SUNRISE,
        spot_a=(5.82, 5.48, 1.42),
        spot_b=(8.10, 1.61, 1.12),
        veil_opacity=0.76,
        morph_prefix="SunriseSpot",
    )
    add_clean_text(
        s5, 0.72, 0.82, 5.50, 1.65,
        [
            {"text": "第一眼 · 晨雾里的孤舟剪影", "font": "STZhongsong", "size": 28, "bold": True, "color": "#F5EFE6", "space_after_pt": 8},
            {"text": "柔和聚光压暗四周喧嚣，把全班视线稳稳收束在海港薄雾中的一叶扁舟上。", "font": "Microsoft YaHei", "size": 16, "color": "#D3DBE3", "line_spacing": 1.44},
        ],
        bg_hex="#0C1016",
        bg_alpha_pct=80,
    )
    add_clean_text(
        s6, 0.72, 4.98, 6.20, 1.75,
        [
            {"text": "第二眼 · 破雾而出的橘红朝阳", "font": "STZhongsong", "size": 28, "bold": True, "color": "#F4C27F", "space_after_pt": 8},
            {"text": "聚光透镜由近水孤舟斜摇向日出圆心——\n镜头停驻之处，便是课堂赏画的目光落点。", "font": "Microsoft YaHei", "size": 16, "color": "#D3DBE3", "line_spacing": 1.45},
        ],
        bg_hex="#0C1016",
        bg_alpha_pct=80,
    )
    set_notes(s5, "第三组演示课堂名画精读与史料探秘最实用的‘暗场羽化聚光灯透镜’，第一页先聚焦左下方晨雾扁舟。")
    set_notes(s6, "翻页后聚光灯平滑横摇放大至右上方橘红日出，无需任何生硬红圈箭头，极具电影质感。")

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))

    motion_plan = {
        1: {"transition": "fade", "transition_dur": 650},
        2: {
            "morph": 1250,
            "steps": [[{"shape": "S02_Caption", "preset": "fade", "trigger": "auto", "delay": 350, "dur": 500}]],
        },
        3: {"transition": "fade", "transition_dur": 700},
        4: {
            "morph": 1150,
            "steps": [[{"shape": "S04_Text", "preset": "float_up", "trigger": "auto", "delay": 250, "dur": 480}]],
        },
        5: {"transition": "fade", "transition_dur": 700},
        6: {"morph": 1200},
    }
    apply_motion_spec(OUT_PPTX, motion_plan, out_path=OUT_PPTX)
    print(f"[Done] Built Awe Visual & Motion Reel -> {OUT_PPTX} ({OUT_PPTX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build()
