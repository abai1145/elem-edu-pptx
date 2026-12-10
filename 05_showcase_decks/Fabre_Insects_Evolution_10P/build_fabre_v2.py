"""
《昆虫记：荒石园里的生命实录》10页统编版小学语文五年级名著导读课件构建脚本 (v2)
设计体系：南法博物手账暖米色盘 + 统一顶栏导轨 + 220DPI圆角实景裁剪 + 同源Morph过渡 + 第10页原装旋转转盘融合
"""

from __future__ import annotations

import io
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import numpy as np
import pptx
from lxml import etree as LET
from PIL import Image, ImageDraw, ImageEnhance, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# 路径定位
SCRIPT_PATH = Path(__file__).resolve()
DECK_DIR = SCRIPT_PATH.parent
REPO_ROOT = DECK_DIR.parents[1]
ASSETS_DIR = DECK_DIR / "verified_assets"
WHEEL_PPTX = REPO_ROOT / "06_human_template_bank" / "motion_wheels" / "wheel_interactive_spinner.pptx"
AUTOMIZER_MERGE_JS = REPO_ROOT / "skills" / "elem-edu-pptx" / "scripts" / "_automizer_merge.js"
SCRIPTS_DIR = REPO_ROOT / "skills" / "elem-edu-pptx" / "scripts"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ppt_motion_kit import apply_motion_spec  # noqa: E402
from human_deck_surgeon import HumanDeckSurgeon  # noqa: E402

OUT_PRIMARY = DECK_DIR / "Fabre_Insects_Evolution_10P.pptx"
OUT_CN = DECK_DIR / "昆虫记_荒石园里的生命实录_10P.pptx"

# 画布尺寸 13.333 x 7.500 英寸
SLIDE_W = 13.333333333333334
SLIDE_H = 7.5

# 全局博物手账色盘
C_BG_PAPER = "#F6F2E8"
C_CARD_WHITE = "#FCFBF7"
C_CARD_SAND = "#EFE9DA"
C_BORDER = "#D8CFC0"
C_BORDER_COLD = "#B8B2A6"
C_BRAND_GREEN = "#214436"
C_GREEN_MID = "#35614F"
C_GREEN_PALE = "#E7EFEA"
C_AMBER = "#C47A22"
C_AMBER_GOLD = "#F5C469"
C_AMBER_PALE = "#F7EAD7"
C_TEXT_TITLE = "#1B3027"
C_TEXT_DARK = "#242E29"
C_TEXT_MUTED = "#54635B"
C_RAIL = "#D5CCB8"
C_SKY_PALE = "#E6F1F3"
C_SOIL_BROWN = "#5E4636"
C_CLAY = "#B97A57"
C_BRICK_RED = "#B44B39"

FONT_TITLE = "STZhongsong"
FONT_BODY = "Microsoft YaHei"
FONT_NUM = "Calibri"


def rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_shape_transparency(shape, alpha_pct: int):
    """设置形状填充透明度（alpha_pct 为不透明度百分比 0..100，如 88 表示 12% 透明）"""
    spPr = shape._element.spPr
    solidFill = spPr.find(qn("a:solidFill"))
    if solidFill is None:
        return
    clr = solidFill[0]
    for old_a in clr.findall(qn("a:alpha")):
        clr.remove(old_a)
    alpha_el = LET.SubElement(clr, qn("a:alpha"))
    alpha_el.set("val", str(int(alpha_pct * 1000)))


def set_no_line(shape):
    shape.line.fill.background()


def set_solid_line(shape, color_hex: str, width_pt: float = 0.75):
    shape.line.color.rgb = rgb(color_hex)
    shape.line.width = Pt(width_pt)


def clear_paragraph_bullets(p):
    """彻底移除段落默认项目符号并写入 a:buNone"""
    pPr = p._p.get_or_add_pPr()
    for tag in ("a:buChar", "a:buAutoNum", "a:buBlip", "a:buClr", "a:buClrTx", "a:buFont", "a:buSzPct", "a:buSzPts"):
        for node in pPr.findall(qn(tag)):
            pPr.remove(node)
    if pPr.find(qn("a:buNone")) is None:
        pPr.append(LET.Element(qn("a:buNone")))


def bind_run_fonts(run, cjk_font: str, latin_font: str | None = None):
    lat = latin_font or cjk_font
    run.font.name = lat
    rPr = run._r.get_or_add_rPr()
    for tag, tf_name in (("a:latin", lat), ("a:ea", cjk_font), ("a:cs", cjk_font)):
        el = rPr.find(qn(tag))
        if el is None:
            el = LET.SubElement(rPr, qn(tag))
        el.set("typeface", tf_name)


def fill_text_frame(
    tf,
    lines: list[tuple[str, float, str, bool, str]],
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    margins=(0.06, 0.06, 0.04, 0.04),
    line_spacing: float = 1.25,
    space_after_pt: float = 4.0,
):
    """
    填充文本框：
    lines 每项为 (text, font_pt, color_hex, bold, font_family)
    margins 为 (left, right, top, bottom) 英寸
    """
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    # 锁定不自动缩字
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    if bodyPr is not None:
        for t in ("a:spAutoFit", "a:normAutofit"):
            for n in bodyPr.findall(qn(t)):
                bodyPr.remove(n)
        if bodyPr.find(qn("a:noAutofit")) is None:
            bodyPr.append(LET.Element(qn("a:noAutofit")))

    while len(tf.paragraphs) > 1:
        p0 = tf.paragraphs[-1]._p
        p0.getparent().remove(p0)

    for idx, (text, pt_sz, col_hex, is_bold, f_name) in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if idx < len(lines) - 1:
            p.space_after = Pt(space_after_pt)
        clear_paragraph_bullets(p)
        p.text = ""
        r = p.add_run()
        r.text = text
        r.font.size = Pt(pt_sz)
        r.font.bold = is_bold
        r.font.color.rgb = rgb(col_hex)
        lat_f = FONT_NUM if (f_name == FONT_NUM) else f_name
        bind_run_fonts(r, cjk_font=f_name if f_name != FONT_NUM else FONT_BODY, latin_font=lat_f)


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: list[tuple[str, float, str, bool, str]],
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    margins=(0.04, 0.04, 0.02, 0.02),
    line_spacing: float = 1.25,
    space_after_pt: float = 4.0,
    name: str | None = None,
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    fill_text_frame(tf=tb.text_frame, lines=lines, align=align, anchor=anchor, margins=margins, line_spacing=line_spacing, space_after_pt=space_after_pt)
    return tb


def add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_hex: str | None = C_CARD_WHITE,
    border_hex: str | None = C_BORDER,
    border_pt: float = 0.75,
    rounded: bool = True,
    radius_adj: float = 0.04,
    alpha_pct: int = 100,
    name: str | None = None,
):
    shp_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shp_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        sh.name = name
    if rounded and len(sh.adjustments) > 0:
        sh.adjustments[0] = radius_adj
    if fill_hex is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill_hex)
        if alpha_pct < 100:
            set_shape_transparency(sh, alpha_pct)
    else:
        sh.fill.background()
    if border_hex is not None and border_pt > 0:
        set_solid_line(sh, border_hex, border_pt)
    else:
        set_no_line(sh)
    # 清除默认文本占位空段属性
    if sh.has_text_frame:
        clear_paragraph_bullets(sh.text_frame.paragraphs[0])
    return sh


def set_slide_bg(slide, hex_str: str = C_BG_PAPER):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_str)


def add_header_chrome(
    slide,
    chapter_label: str,
    page_num: int,
    total_pages: int,
    title_text: str,
    title_pt: float = 25.5,
    capsule_fill: str = C_BRAND_GREEN,
    capsule_text_color: str = C_CARD_WHITE,
):
    """S02-S10 统一顶栏导航基因、导轨线与页面主标题"""
    cap_w = max(2.25, min(3.15, 0.55 + len(chapter_label) * 0.24))
    cap = add_rect(
        slide,
        0.72,
        0.34,
        cap_w,
        0.32,
        fill_hex=capsule_fill,
        border_hex=None,
        border_pt=0,
        rounded=True,
        radius_adj=0.45,
        name=f"Header_Capsule_{page_num}",
    )
    fill_text_frame(
        cap.text_frame,
        [(chapter_label, 14.0, capsule_text_color, True, FONT_BODY)],
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.08, 0.08, 0.0, 0.0),
        line_spacing=1.0,
        space_after_pt=0.0,
    )

    # 右侧页码
    add_textbox(
        slide,
        11.20,
        0.34,
        1.41,
        0.32,
        [(f"{page_num:02d} / {total_pages:02d}", 14.0, C_TEXT_MUTED, True, FONT_NUM)],
        align=PP_ALIGN.RIGHT,
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.0, 0.0, 0.0, 0.0),
        line_spacing=1.0,
        name=f"Page_Number_{page_num}",
    )

    # 细导轨线 y=0.74"
    rail = add_rect(
        slide,
        0.72,
        0.74,
        11.89,
        0.012,
        fill_hex=C_RAIL,
        border_hex=None,
        border_pt=0,
        rounded=False,
        name=f"Header_Rail_{page_num}",
    )
    rail.height = Pt(0.75)

    # 页面主标题
    add_textbox(
        slide,
        0.72,
        0.86,
        11.89,
        0.62,
        [(title_text, title_pt, C_TEXT_TITLE, True, FONT_TITLE)],
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.0, 0.0, 0.0, 0.0),
        line_spacing=1.08,
        name=f"Slide_Title_{page_num}",
    )


def prepare_rounded_photo(
    src_path: Path,
    out_path: Path,
    target_w_in: float,
    target_h_in: float,
    dpi: int = 220,
    radius_px: int = 12,
    centering: tuple[float, float] = (0.5, 0.5),
    tint_mode: str | None = None,
    contain_bg: str | None = None,
) -> Path:
    """用 PIL 高清裁剪(220 DPI)、按需暖色调和、加 12px 圆角输出 PNG"""
    tw = max(80, int(round(target_w_in * dpi)))
    th = max(80, int(round(target_h_in * dpi)))

    with Image.open(src_path) as raw:
        im = ImageOps.exif_transpose(raw)
        if im.mode != "RGB":
            im = im.convert("RGB")

        if contain_bg is not None:
            pad = int(round(min(tw, th) * 0.04))
            sub = ImageOps.contain(im, (tw - 2 * pad, th - 2 * pad), Image.Resampling.LANCZOS)
            bg_im = Image.new("RGB", (tw, th), contain_bg)
            bg_im.paste(sub, ((tw - sub.width) // 2, (th - sub.height) // 2))
            im = bg_im
        else:
            im = ImageOps.fit(im, (tw, th), method=Image.Resampling.LANCZOS, centering=centering)

        if tint_mode == "warm_archival":
            # 将黑白老照片转为温润复古棕褐博物档案色调，禁止冷灰黑白
            g = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=1)
            im = ImageOps.colorize(g, black="#2A221A", mid="#8B7862", white="#F6EFE2")
        elif tint_mode == "warm_engraving":
            # 将黑白线刻插页调为博物暖米纸墨色调
            g = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=1)
            im = ImageOps.colorize(g, black="#21352C", mid="#677A70", white="#F9F5EB")
        elif tint_mode == "natural_warm":
            im = ImageEnhance.Color(im).enhance(1.04)
            im = ImageEnhance.Contrast(im).enhance(1.03)

        if radius_px > 0:
            rgba = im.convert("RGBA")
            mask = Image.new("L", (tw, th), 0)
            draw = ImageDraw.Draw(mask)
            draw.rounded_rectangle([0, 0, tw - 1, th - 1], radius=radius_px, fill=255)
            rgba.putalpha(mask)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            rgba.save(out_path, format="PNG", optimize=True)
        else:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            im.save(out_path, format="JPEG", quality=93, subsampling=0)
    return out_path


def prepare_honeycomb_lens(
    src_path: Path,
    out_path: Path,
    diameter_in: float = 3.55,
    dpi: int = 220,
    center_xy: tuple[float, float] = (0.74, 0.56),
    crop_ratio: float = 0.56,
) -> Path:
    """从高清蜂巢照片裁剪正圆三壁 120° 交汇局部并加 3pt 暖白内环与 1.5pt 琥珀金外环"""
    px_size = int(round(diameter_in * dpi))
    with Image.open(src_path) as raw:
        im = ImageOps.exif_transpose(raw).convert("RGB")
        iw, ih = im.size
        side = int(round(min(iw, ih) * crop_ratio))
        cx = int(round(iw * center_xy[0]))
        cy = int(round(ih * center_xy[1]))
        x0 = max(0, min(iw - side, cx - side // 2))
        y0 = max(0, min(ih - side, cy - side // 2))
        crop_im = im.crop((x0, y0, x0 + side, y0 + side))
        crop_im = ImageEnhance.Contrast(crop_im).enhance(1.08)
        crop_im = ImageEnhance.Sharpness(crop_im).enhance(1.15)
        crop_im = crop_im.resize((px_size, px_size), Image.Resampling.LANCZOS).convert("RGBA")

    # 圆形遮罩
    mask = Image.new("L", (px_size, px_size), 0)
    m_draw = ImageDraw.Draw(mask)
    m_draw.ellipse([2, 2, px_size - 3, px_size - 3], fill=255)
    canvas = Image.new("RGBA", (px_size, px_size), (0, 0, 0, 0))
    canvas.paste(crop_im, (0, 0), mask)

    # 双层圆环：外环 1.5pt 琥珀金，内环 3pt 暖白
    ring_draw = ImageDraw.Draw(canvas)
    outer_w = max(4, int(round(dpi * (1.8 / 72.0))))
    inner_w = max(8, int(round(dpi * (3.2 / 72.0))))
    ring_draw.ellipse([2, 2, px_size - 3, px_size - 3], outline=(196, 122, 34, 255), width=outer_w)
    ring_draw.ellipse(
        [2 + outer_w, 2 + outer_w, px_size - 3 - outer_w, px_size - 3 - outer_w],
        outline=(252, 251, 247, 255),
        width=inner_w,
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_path, format="PNG", optimize=True)
    return out_path


def recolor_sticker_icon(src_path: Path, out_path: Path, kind: str) -> Path:
    """保留原图标 Alpha 通道，将彩色元素统一重染为森林墨绿 #214436 与蜂蜡琥珀 #C47A22 双色调"""
    with Image.open(src_path) as raw:
        rgba = raw.convert("RGBA")
    arr = np.asarray(rgba, dtype=np.float32)
    r, g, b, a = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2], arr[:, :, 3]
    lum = 0.299 * r + 0.587 * g + 0.114 * b

    out = np.zeros_like(arr)
    out[:, :, 3] = a

    def set_rgb(mask, hex_c: str):
        hx = hex_c.lstrip("#")
        cr, cg, cb = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
        out[mask, 0] = cr
        out[mask, 1] = cg
        out[mask, 2] = cb

    if kind == "magnifier":
        # 深紫边框/手柄 -> #214436；亮蓝镜片 -> 柔和浅琥珀金 #F4D8A6；白色高光 -> #FCFBF7
        is_white = lum > 225
        is_dark = lum < 105
        is_lens = (~is_white) & (~is_dark)
        set_rgb(is_dark, C_BRAND_GREEN)
        set_rgb(is_lens, "#F0CE91")
        set_rgb(is_white, C_CARD_WHITE)
    elif kind == "bee":
        # 浅蓝翅膀 -> 浅暖鼠尾草 #DAE8DF；黄色腹纹 -> 蜂蜡琥珀 #C47A22；深紫头/腿/深纹 -> #214436
        is_wing = (b > r + 25) & (lum > 155)
        is_amber = (r > 180) & (g > 110) & (b < 100)
        is_dark = (~is_wing) & (~is_amber)
        set_rgb(is_dark, C_BRAND_GREEN)
        set_rgb(is_amber, C_AMBER)
        set_rgb(is_wing, "#D9E8DE")
    else:
        # 笔记本：左书脊暗部 -> #193429；封面主体 -> #214436；底部书页 -> #EFE9DA；装订底边 -> #35614F；糖豆纹理 -> #C47A22 与 #E6C78E
        is_page = (r > 195) & (g > 195) & (b > 195)
        is_spine = (lum < 48)
        is_cover = (r < 110) & (g < 80) & (b < 125) & (~is_spine)
        is_pink_dot = (r > 200) & (b > 130) & (g < 140)
        is_blue_dot = (b > 190) & (r < 120)
        is_other = (~is_page) & (~is_spine) & (~is_cover) & (~is_pink_dot) & (~is_blue_dot)
        set_rgb(is_spine, "#183328")
        set_rgb(is_cover, C_BRAND_GREEN)
        set_rgb(is_page, C_CARD_SAND)
        set_rgb(is_pink_dot, C_AMBER)
        set_rgb(is_blue_dot, "#E5BF78")
        set_rgb(is_other, "#8AA798")

    out_im = Image.fromarray(np.clip(out, 0, 255).astype(np.uint8), mode="RGBA")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_im.save(out_path, format="PNG", optimize=True)
    return out_path


def prepare_soft_botanical_bg(src_path: Path, out_path: Path, blend_paper_ratio: float = 0.38) -> Path:
    """将水彩博物封面与暖米棉纸按 38% 混合柔化，并对左下角区域渐变追加柔化避免植物叶尖碰触转盘"""
    tw, th = 1920, 1080
    with Image.open(src_path) as raw:
        bg_im = ImageOps.fit(raw.convert("RGB"), (tw, th), method=Image.Resampling.LANCZOS)
    bg_arr = np.asarray(bg_im, dtype=np.float32)

    hx = C_BG_PAPER.lstrip("#")
    paper_rgb = np.array([int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)], dtype=np.float32)

    # 基础柔化权重 alpha = blend_paper_ratio (0.38)
    alpha = np.full((th, tw), blend_paper_ratio, dtype=np.float32)

    # 左下角 (x < 0.34*tw, y > 0.62*th) 平滑渐变混入更多暖米棉纸，使植物叶尖远离转盘边缘
    xg = np.linspace(0.0, 1.0, tw, dtype=np.float32)[None, :]
    yg = np.linspace(0.0, 1.0, th, dtype=np.float32)[:, None]
    wx = np.clip((0.34 - xg) / 0.34, 0.0, 1.0)
    wy = np.clip((yg - 0.62) / 0.38, 0.0, 1.0)
    alpha = np.clip(alpha + 0.50 * (wx * wy), 0.0, 0.90)

    blended_arr = bg_arr * (1.0 - alpha[:, :, None]) + paper_rgb[None, None, :] * alpha[:, :, None]
    blended = Image.fromarray(np.clip(blended_arr, 0, 255).astype(np.uint8), mode="RGB")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    blended.save(out_path, format="JPEG", quality=92, subsampling=0)
    return out_path


def build_first_nine_slides(tmp_dir: Path, cache_dir: Path) -> Path:
    """构建前 9 页统一博物手账风格演示文稿"""
    prs = pptx.Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank_layout = prs.slide_layouts[6]

    # 预先生成并缓存供 Morph 复用的高清圆角图片（同一文件路径保证共享同一 OPC MediaPart）
    cicada_png = prepare_rounded_photo(
        ASSETS_DIR / "06_cicada_on_branch.jpg",
        cache_dir / "cicada_morph.png",
        4.46,
        4.15,
        dpi=220,
        radius_px=12,
        centering=(0.45, 0.50),
        tint_mode="natural_warm",
    )
    honeycomb_png = prepare_rounded_photo(
        ASSETS_DIR / "01_real_honeycomb.jpg",
        cache_dir / "honeycomb_base.png",
        5.65,
        4.32,
        dpi=220,
        radius_px=12,
        centering=(0.50, 0.50),
        tint_mode="natural_warm",
    )
    lens_png = prepare_honeycomb_lens(
        ASSETS_DIR / "01_real_honeycomb.jpg",
        cache_dir / "honeycomb_lens.png",
        diameter_in=3.55,
        dpi=220,
        center_xy=(0.74, 0.56),
        crop_ratio=0.56,
    )

    # =========================================================================
    # S01 封面：水彩博物绘本画卷
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s1, C_BG_PAPER)
    cover_bg = prepare_rounded_photo(
        ASSETS_DIR / "bg_botanical_cover.jpg",
        cache_dir / "s01_cover_bg.jpg",
        SLIDE_W,
        SLIDE_H,
        dpi=144,
        radius_px=0,
    )
    bg_pic = s1.shapes.add_picture(str(cover_bg), Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H))
    bg_pic.name = "Cover_Botanical_BG"

    # 左上角标签框
    tag_box = add_rect(
        s1, 0.88, 1.15, 4.45, 0.46,
        fill_hex=C_CARD_WHITE, border_hex=C_BRAND_GREEN, border_pt=1.0,
        rounded=True, radius_adj=0.45, alpha_pct=88, name="Cover_Badge"
    )
    fill_text_frame(
        tag_box.text_frame,
        [("统编版小学语文五年级名著导读", 16.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0.10, 0.10, 0.0, 0.0), line_spacing=1.0
    )

    # 主标题与副标题
    add_textbox(
        s1, 0.88, 1.85, 10.60, 0.85,
        [("《昆虫记》：荒石园里的生命实录", 40.0, C_TEXT_TITLE, True, FONT_TITLE)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.05, name="Cover_Title"
    )
    add_textbox(
        s1, 0.88, 2.85, 10.20, 0.48,
        [("跟着法布尔去野地看活虫、做实验、读懂有温度的科学经典", 19.0, "#3B4D44", False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.15, name="Cover_Subtitle"
    )

    # 下方 3 张半透明暖白导读小卡（三枚小图标统一重染为森林墨绿与蜂蜡琥珀双色调）
    ico_mag = recolor_sticker_icon(ASSETS_DIR / "icon_magnifier.png", cache_dir / "s01_ico_mag.png", "magnifier")
    ico_bee = recolor_sticker_icon(ASSETS_DIR / "icon_bee.png", cache_dir / "s01_ico_bee.png", "bee")
    ico_nb = recolor_sticker_icon(ASSETS_DIR / "icon_notebook.png", cache_dir / "s01_ico_nb.png", "notebook")

    cover_cards = [
        (ico_mag, "实地追踪活虫", "走出标本盒蹲守野地"),
        (ico_bee, "巧设实验求真", "用证据打破民间传言"),
        (ico_nb, "文学笔法写活", "科学严谨又亲切生动"),
    ]
    for idx, (ico_path, c_title, c_desc) in enumerate(cover_cards):
        cx = 0.88 + idx * 3.51
        cy = 4.05
        add_rect(
            s1, cx, cy, 3.25, 1.45,
            fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75,
            rounded=True, radius_adj=0.08, alpha_pct=88, name=f"Cover_Card_{idx+1}"
        )
        ico_p = s1.shapes.add_picture(str(ico_path), Inches(cx + 0.22), Inches(cy + 0.40), Inches(0.64), Inches(0.64))
        ico_p.name = f"Cover_Icon_{idx+1}"
        add_textbox(
            s1, cx + 0.96, cy + 0.22, 2.15, 1.02,
            [
                (c_title, 18.5, C_BRAND_GREEN, True, FONT_BODY),
                (c_desc, 14.5, "#3B4D44", False, FONT_BODY),
            ],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.22, space_after_pt=4.0
        )

    s1.notes_slide.notes_text_frame.text = (
        "欢迎来到五年级名著导读课《昆虫记：荒石园里的生命实录》。今天我们不把昆虫只当作冷冰冰的知识条目，"
        "而是跟着法国昆虫学家法布尔走进南法普罗旺斯的荒石园，从实地追踪活虫、巧设实验求真和文学笔法写活三条线索，"
        "一起打开这部既有科学精度又有生命温度的经典著作。"
    )

    # =========================================================================
    # S02 第一章 走近荒石园 | 02 / 10
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s2, C_BG_PAPER)
    add_header_chrome(s2, "第一章  走近荒石园", 2, 10, "56 岁买下乱石荒地，他在荒石园潜心观察了 36 年")

    # 左侧历史实证画廊区（收短图片高度 0.08" 为底部图注留出均衡下内边距）
    add_rect(s2, 0.72, 1.66, 3.02, 5.18, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.04)
    p_portrait = prepare_rounded_photo(
        ASSETS_DIR / "07_fabre_portrait.jpg", cache_dir / "s02_portrait.png", 2.78, 4.38, dpi=220, radius_px=12, centering=(0.50, 0.24)
    )
    s2.shapes.add_picture(str(p_portrait), Inches(0.84), Inches(1.78), Inches(2.78), Inches(4.38))
    add_textbox(
        s2, 0.80, 6.24, 2.86, 0.44,
        [("法布尔（1823—1915）", 14.0, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 右上：荒石园故居（暖棕档案调色）
    add_rect(s2, 3.92, 1.66, 2.26, 2.50, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.05)
    p_garden = prepare_rounded_photo(
        ASSETS_DIR / "08_harmas_garden.jpg", cache_dir / "s02_garden.png", 2.06, 1.76, dpi=220, radius_px=10, tint_mode="warm_archival"
    )
    s2.shapes.add_picture(str(p_garden), Inches(4.02), Inches(1.76), Inches(2.06), Inches(1.76))
    add_textbox(
        s2, 3.96, 3.58, 2.18, 0.44,
        [("荒石园故居（1914）", 14.0, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 右下：1897法文原版插页（暖米雕版调色）
    add_rect(s2, 3.92, 4.34, 2.26, 2.50, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.05)
    p_book = prepare_rounded_photo(
        ASSETS_DIR / "09_fabre_book_page.jpg", cache_dir / "s02_book.png", 2.06, 1.76, dpi=220, radius_px=10, tint_mode="warm_engraving", contain_bg="#F9F5EB"
    )
    s2.shapes.add_picture(str(p_book), Inches(4.02), Inches(4.44), Inches(2.06), Inches(1.76))
    add_textbox(
        s2, 3.96, 6.26, 2.18, 0.44,
        [("1897 法文版插页", 14.0, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 右侧暖白故事时间轴卡
    add_rect(s2, 6.45, 1.66, 6.16, 5.18, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.03)
    # 纵向森林绿细轴线
    add_rect(s2, 6.96, 2.26, 0.03, 3.55, fill_hex=C_GREEN_MID, border_hex=None, border_pt=0, rounded=False)

    timeline_items = [
        ("1823—1878", "苦读任教，清贫坚持野外观察。"),
        ("1879（56岁）", "买下百里香荒地取名荒石园。"),
        ("1879—1915", "观察 36 年，著十卷《昆虫记》。"),
    ]
    for idx, (yr_str, desc_str) in enumerate(timeline_items):
        ny = 2.15 + idx * 1.64
        node_dot = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6.855), Inches(ny + 0.06), Inches(0.24), Inches(0.24))
        node_dot.fill.solid()
        node_dot.fill.fore_color.rgb = rgb(C_AMBER)
        set_solid_line(node_dot, C_CARD_WHITE, 2.0)
        clear_paragraph_bullets(node_dot.text_frame.paragraphs[0])

        add_textbox(
            s2, 7.30, ny - 0.05, 4.95, 1.15,
            [
                (yr_str, 20.0, C_AMBER, True, FONT_NUM),
                (desc_str, 16.5, C_TEXT_DARK, False, FONT_BODY),
            ],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), line_spacing=1.28, space_after_pt=6.0
        )

    s2.notes_slide.notes_text_frame.text = (
        "法布尔 1823 年出生在法国南部贫苦农家，靠自学成才当了多年乡村中学教师。直到 1879 年 56 岁时，他才买下塞里尼昂一块"
        "长满百里香和乱石的荒地，取名“荒石园”（Harmas），意思是供荒草野虫自在栖息的乐园。从 56 岁到 1915 年 92 岁辞世，"
        "他在这里实地追踪了整整 36 年，写成十卷本《昆虫记》。"
    )

    # =========================================================================
    # S03 第二章 观察方法 | 03 / 10
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s3, C_BG_PAPER)
    add_header_chrome(s3, "第二章  观察方法", 3, 10, "学者解剖死标本，他蹲草丛记活虫")

    # 左卡：传统标本法
    add_rect(s3, 0.72, 1.62, 5.78, 3.66, fill_hex=C_CARD_WHITE, border_hex=C_BORDER_COLD, border_pt=1.0, rounded=True, radius_adj=0.04)
    p_box = prepare_rounded_photo(
        ASSETS_DIR / "03_pinned_specimen_box.jpg", cache_dir / "s03_pinned.png", 2.72, 3.26, dpi=220, radius_px=12, tint_mode="natural_warm"
    )
    s3.shapes.add_picture(str(p_box), Inches(0.90), Inches(1.82), Inches(2.72), Inches(3.26))
    add_textbox(
        s3, 3.80, 2.02, 2.52, 2.86,
        [
            ("传统标本法", 19.0, "#4D5550", True, FONT_BODY),
            ("钉入木盒，仅查形态。", 16.5, C_TEXT_DARK, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.35, space_after_pt=12.0
    )

    # 右卡：田野活体法
    add_rect(s3, 6.83, 1.62, 5.78, 3.66, fill_hex=C_CARD_WHITE, border_hex=C_BRAND_GREEN, border_pt=1.5, rounded=True, radius_adj=0.04)
    p_mantis = prepare_rounded_photo(
        ASSETS_DIR / "04_live_mantis_grass.jpg", cache_dir / "s03_mantis.png", 2.72, 3.26, dpi=220, radius_px=12, centering=(0.50, 0.42), tint_mode="natural_warm"
    )
    s3.shapes.add_picture(str(p_mantis), Inches(7.01), Inches(1.82), Inches(2.72), Inches(3.26))
    add_textbox(
        s3, 9.91, 2.02, 2.52, 2.86,
        [
            ("田野活体法", 19.0, C_BRAND_GREEN, True, FONT_BODY),
            ("草丛蹲守，追踪生命。", 16.5, C_TEXT_DARK, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.35, space_after_pt=12.0
    )

    # 下半部暖沙色原著直引通栏
    add_rect(s3, 0.72, 5.52, 11.89, 1.38, fill_hex=C_CARD_SAND, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.05)
    add_rect(s3, 0.72, 5.52, 0.08, 1.38, fill_hex=C_AMBER, border_hex=None, border_pt=0, rounded=False)
    add_textbox(
        s3, 1.05, 5.62, 11.30, 1.18,
        [
            ("“你们是把昆虫开膛破肚，而我是在它们活蹦乱跳的情况下进行研究的；", 16.0, C_TEXT_TITLE, False, FONT_TITLE),
            ("你们探究死亡，而我却探究生命。”  ——《昆虫记》卷二", 16.0, C_TEXT_TITLE, False, FONT_TITLE),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.25, space_after_pt=4.0
    )

    s3.notes_slide.notes_text_frame.text = (
        "先请同学对比左右两张真图：左边是传统动物学把甲虫钉在干燥木盒里数触角和腿节，却不知道它吃什么、怎样筑巢；"
        "右边是法布尔趴在阳光草丛里观察鲜活的翠绿螳螂。他在《昆虫记》第二卷里写下这段名言："
        "“你们是把昆虫开膛破肚，而我是在它们活蹦乱跳的情况下进行研究的；你们探究死亡，而我却探究生命。”"
    )

    # =========================================================================
    # S04 第三章 实验求证 | 04 / 10 —— 蝉生命周期剖面比例图 + !!Cicada_Photo
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s4, C_BG_PAPER)
    add_header_chrome(s4, "第三章  实验求证", 4, 10, "蝉的一生有多悬殊？地底黑暗潜伏四年，换枝头歌唱五周")

    # 左侧原生矢量剖面与比例图卡
    add_rect(s4, 0.72, 1.65, 6.85, 5.15, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.03)
    # 上半层：浅暖天青地面阳光层
    add_rect(s4, 0.94, 1.85, 6.41, 1.24, fill_hex=C_SKY_PALE, border_hex=None, border_pt=0, rounded=True, radius_adj=0.06)
    sun = s4.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.22), Inches(2.14), Inches(0.56), Inches(0.56))
    sun.fill.solid()
    sun.fill.fore_color.rgb = rgb("#E69F34")
    set_no_line(sun)
    clear_paragraph_bullets(sun.text_frame.paragraphs[0])
    add_textbox(
        s4, 1.98, 1.98, 5.15, 0.88,
        [("地面阳光歌唱：仅约 5 周（30 余天）", 16.5, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )
    # 地平线嫩绿草地分割条
    add_rect(s4, 0.94, 3.04, 6.41, 0.12, fill_hex="#4E7B5B", border_hex=None, border_pt=0, rounded=False)

    # 下半层：温润深棕地底泥土层（上收底边留出清晰呼吸间距）
    add_rect(s4, 0.94, 3.16, 6.41, 2.14, fill_hex=C_SOIL_BROWN, border_hex=None, border_pt=0, rounded=True, radius_adj=0.04)
    # 泥土层中的温和洞穴与石块点缀
    for sx, sy, sw, sh in [(1.25, 3.50, 0.42, 0.24), (6.45, 4.74, 0.55, 0.26), (1.55, 4.72, 0.65, 0.26)]:
        pebble = s4.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx), Inches(sy), Inches(sw), Inches(sh))
        pebble.fill.solid()
        pebble.fill.fore_color.rgb = rgb("#765A47")
        set_no_line(pebble)
        clear_paragraph_bullets(pebble.text_frame.paragraphs[0])
    add_textbox(
        s4, 1.18, 3.60, 5.95, 1.25,
        [("地底黑暗掘土：长达 4 年（约 1400 天）", 18.5, C_AMBER_GOLD, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 底部双行对齐比例对比条（各高 0.48"，间距 0.14"）
    bar_4y = add_rect(s4, 0.94, 5.50, 6.41, 0.48, fill_hex=C_SOIL_BROWN, border_hex=None, border_pt=0, rounded=True, radius_adj=0.14)
    fill_text_frame(
        bar_4y.text_frame,
        [("4 年地底潜伏", 14.5, C_CARD_WHITE, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.0
    )

    # 第二条：浅暖沙底槽 #E6DEC8 配 0.75pt #C5B99E 细边框 + 左侧真实占比短琥珀条
    bar_5w_track = add_rect(s4, 0.94, 6.12, 6.41, 0.48, fill_hex="#E6DEC8", border_hex="#C5B99E", border_pt=0.75, rounded=True, radius_adj=0.14)
    fill_text_frame(
        bar_5w_track.text_frame,
        [("5 周鸣唱", 14.5, C_AMBER, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.0
    )
    add_rect(s4, 0.94, 6.12, 0.24, 0.48, fill_hex="#E69F34", border_hex=None, border_pt=0, rounded=True, radius_adj=0.20)

    # 右侧高清彩照相框（命名 !!Cicada_Photo 供下一页 Morph 缩放平移）
    add_rect(s4, 7.85, 1.65, 4.76, 5.15, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.04)
    pic_s4 = s4.shapes.add_picture(str(cicada_png), Inches(8.00), Inches(1.80), Inches(4.46), Inches(4.15))
    pic_s4.name = "!!Cicada_Photo"
    add_textbox(
        s4, 8.00, 6.05, 4.46, 0.62,
        [("夏日枝头鸣蝉：出洞蜕壳后抓紧短暂阳光鸣唱", 14.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.2
    )

    s4.notes_slide.notes_text_frame.text = (
        "法布尔观察蝉后写下了著名的感叹：蝉在地下黑暗的泥土里挖洞、吸食树根汁液，整整潜伏 4 年大约 1400 天，"
        "才在一个夏夜爬出地面蜕壳，在阳光枝头欢唱短短 5 周。看左边底部那根长度比例条，4 年与 5 周悬殊惊人，让我们明白生命值得珍惜。"
    )

    # =========================================================================
    # S05 第三章 实验求证 | 05 / 10 —— 同源 Morph 推进土铳测蝉听觉
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s5, C_BG_PAPER)
    add_header_chrome(s5, "第三章  实验求证", 5, 10, "蝉听得见歌声吗？他借土铳做实验")

    # 左侧同源 !!Cicada_Photo 缩小停驻在左上角（收扁图注框使其与 S04 图注条体量一致）
    add_rect(s5, 0.72, 1.65, 4.15, 5.15, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.04)
    pic_s5 = s5.shapes.add_picture(str(cicada_png), Inches(0.87), Inches(1.80), Inches(3.85), Inches(4.06))
    pic_s5.name = "!!Cicada_Photo"
    cap_s5 = add_rect(s5, 0.87, 6.00, 3.85, 0.62, fill_hex=C_AMBER_PALE, border_hex=C_AMBER, border_pt=0.75, rounded=True, radius_adj=0.10)
    fill_text_frame(
        cap_s5.text_frame,
        [("视觉敏锐却不惧巨响", 15.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0.08, 0.08, 0.0, 0.0), line_spacing=1.1
    )

    # 右侧 2x2 四步科学探究流程网格（1-3步序号圆圈森林墨绿，第4步琥珀橙强调）
    steps_s5 = [
        ("1", "提出疑问", "传言蝉听力极灵，果真如此？", C_CARD_WHITE, C_BORDER),
        ("2", "设计实验", "树下架起两门土铳装药放炮。", C_CARD_WHITE, C_BORDER),
        ("3", "观察证据", "炮声震耳，树上蝉照唱不误。", C_CARD_WHITE, C_BORDER),
        ("4", "得出结论", "蝉听不见巨响，科学靠实证。", "#FBF4E8", C_AMBER),
    ]
    for idx, (num_s, st_title, st_body, bg_h, bd_h) in enumerate(steps_s5):
        r_idx, c_idx = divmod(idx, 2)
        gx = 5.15 + c_idx * 3.86
        gy = 1.65 + r_idx * 2.70
        gw, gh = 3.60, 2.45
        add_rect(s5, gx, gy, gw, gh, fill_hex=bg_h, border_hex=bd_h, border_pt=1.25 if idx == 3 else 0.75, rounded=True, radius_adj=0.05)

        badge = s5.shapes.add_shape(MSO_SHAPE.OVAL, Inches(gx + 0.24), Inches(gy + 0.24), Inches(0.46), Inches(0.46))
        badge.fill.solid()
        badge.fill.fore_color.rgb = rgb(C_BRAND_GREEN if idx < 3 else C_AMBER)
        set_no_line(badge)
        fill_text_frame(
            badge.text_frame,
            [(num_s, 16.5, C_CARD_WHITE, True, FONT_NUM)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.0
        )

        add_textbox(
            s5, gx + 0.84, gy + 0.24, gw - 1.05, 0.46,
            [(st_title, 18.5, C_BRAND_GREEN, True, FONT_BODY)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
        )
        add_textbox(
            s5, gx + 0.26, gy + 0.92, gw - 0.52, 1.32,
            [(st_body, 16.0, C_TEXT_DARK, False, FONT_BODY)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), line_spacing=1.35
        )

    s5.notes_slide.notes_text_frame.text = (
        "乡亲们常说蝉的听觉特别灵敏，拍一下手就会吓飞。法布尔不信传言，决定设计一个经典实验：他借来两门庆典用的土铳，"
        "装满火药架在蝉鸣最响的树下连放两炮，结果炮声震耳欲聋，树上的蝉却连一声都没停！原来蝉眼很尖，对空气传来的巨响却充耳不闻。"
    )

    # =========================================================================
    # S06 第三章 实验求证 | 06 / 10 —— 松毛虫花盆绕圈七天七夜环形图
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s6, C_BG_PAPER)
    add_header_chrome(s6, "第三章  实验求证", 6, 10, "本能有多固执？松毛虫沿花盆绕行七天七夜")

    # 左侧原生矢量环形实验示意图
    add_rect(s6, 0.72, 1.65, 5.35, 5.15, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.04)
    cx_w, cy_w = 3.395, 3.80
    pot_d = 3.64
    pot_ring = s6.shapes.add_shape(
        MSO_SHAPE.DONUT, Inches(cx_w - pot_d / 2), Inches(cy_w - pot_d / 2), Inches(pot_d), Inches(pot_d)
    )
    pot_ring.fill.solid()
    pot_ring.fill.fore_color.rgb = rgb(C_CLAY)
    set_solid_line(pot_ring, "#8F5738", 1.25)
    if len(pot_ring.adjustments) > 0:
        pot_ring.adjustments[0] = 0.16
    clear_paragraph_bullets(pot_ring.text_frame.paragraphs[0])

    # 8 个松毛虫队列胶囊节点与顺时针箭头沿环分布
    r_mid = pot_d * 0.42
    for k in range(8):
        ang = math.radians(-90 + k * 45)
        nx = cx_w + r_mid * math.cos(ang)
        ny = cy_w + r_mid * math.sin(ang)
        seg = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx - 0.18), Inches(ny - 0.10), Inches(0.36), Inches(0.20))
        seg.rotation = math.degrees(ang) + 90
        seg.fill.solid()
        seg.fill.fore_color.rgb = rgb(C_BRAND_GREEN if k % 2 == 0 else C_GREEN_MID)
        set_solid_line(seg, C_CARD_WHITE, 1.0)
        if len(seg.adjustments) > 0:
            seg.adjustments[0] = 0.45
        clear_paragraph_bullets(seg.text_frame.paragraphs[0])

        # 每隔两步加一个琥珀金方向指示三角
        if k % 2 == 0:
            ang_arr = math.radians(-67.5 + k * 45)
            ax = cx_w + (r_mid + 0.36) * math.cos(ang_arr)
            ay = cy_w + (r_mid + 0.36) * math.sin(ang_arr)
            arr = s6.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(ax - 0.10), Inches(ay - 0.10), Inches(0.20), Inches(0.20))
            arr.rotation = math.degrees(ang_arr) + 180
            arr.fill.solid()
            arr.fill.fore_color.rgb = rgb(C_AMBER)
            set_no_line(arr)
            clear_paragraph_bullets(arr.text_frame.paragraphs[0])

    # 圆心正中：盆内松针
    in_d = 1.92
    center_disk = s6.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx_w - in_d / 2), Inches(cy_w - in_d / 2), Inches(in_d), Inches(in_d)
    )
    center_disk.fill.solid()
    center_disk.fill.fore_color.rgb = rgb(C_GREEN_PALE)
    set_solid_line(center_disk, C_GREEN_MID, 1.5)
    fill_text_frame(
        center_disk.text_frame,
        [("盆内松针", 16.5, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0.05, 0.05, 0.05, 0.05)
    )

    add_textbox(
        s6, 1.00, 6.18, 4.79, 0.42,
        [("擦去来路丝线", 15.0, C_AMBER, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 右侧三张实证卡片
    s6_cards = [
        ("实验设计", "引虫上盆沿，抹掉来路使首尾相接。", C_CARD_WHITE, C_BORDER, C_BRAND_GREEN),
        ("84 小时绕 335 圈", "食物就在盆内，虫群却绕行七天七夜。", C_CARD_WHITE, C_BORDER, C_AMBER),
        ("科学发现", "昆虫本能面对固定环境精巧，遇变故不知变通。", C_CARD_SAND, C_BRAND_GREEN, C_BRAND_GREEN),
    ]
    for idx, (t_str, b_str, bg_h, bd_h, title_h) in enumerate(s6_cards):
        cy_c = 1.65 + idx * 1.79
        add_rect(s6, 6.35, cy_c, 6.26, 1.57, fill_hex=bg_h, border_hex=bd_h, border_pt=1.25 if idx == 2 else 0.75, rounded=True, radius_adj=0.05)
        add_textbox(
            s6, 6.62, cy_c + 0.16, 5.72, 1.25,
            [
                (t_str, 18.5, title_h, True, FONT_BODY),
                (b_str, 15.5, C_TEXT_DARK, False, FONT_BODY),
            ],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.28, space_after_pt=6.0
        )

    s6.notes_slide.notes_text_frame.text = (
        "松毛虫出门觅食总是一只挨着一只、顺着前虫吐出的丝线排队前行。法布尔把整队松毛虫引上圆形花盆沿，等排头接上排尾后，"
        "擦掉了它们爬上花盆的丝线。结果松毛虫整整绕了 84 小时、335 圈，走完七天七夜的死循环，而新鲜松针就在花盆中央几厘米处！"
        "这生动揭示了昆虫本能的精巧与局限。"
    )

    # =========================================================================
    # S07 第三章 几何之谜 | 07 / 10 —— 真实蜂巢彩照 + 三种几何拼接对比
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s7, C_BG_PAPER)
    add_header_chrome(s7, "第三章  几何之谜", 7, 10, "真实蜂巢观察：蜜蜂建蜂房为什么偏偏选正六边形？")

    # 左侧金黄色天然蜂蜡巢脾彩照 + 预埋同源 !!Honeycomb_Lens
    add_rect(s7, 0.72, 1.65, 5.95, 5.15, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.04)
    hb_s7 = s7.shapes.add_picture(str(honeycomb_png), Inches(0.87), Inches(1.80), Inches(5.65), Inches(4.32))
    hb_s7.name = "!!Honeycomb_Base"

    # 在中心点 (0.74, 0.56) 预埋同位 0.85" 放大镜圆片，并叠加 2pt 暖白清晰描边取景圈
    lx0 = 0.87 + 5.65 * 0.74 - 0.425
    ly0 = 1.80 + 4.32 * 0.56 - 0.425
    hl_s7 = s7.shapes.add_picture(str(lens_png), Inches(lx0), Inches(ly0), Inches(0.85), Inches(0.85))
    hl_s7.name = "!!Honeycomb_Lens"
    lens_ring_s7 = s7.shapes.add_shape(MSO_SHAPE.OVAL, Inches(lx0), Inches(ly0), Inches(0.85), Inches(0.85))
    lens_ring_s7.name = "Lens_Focus_Ring"
    lens_ring_s7.fill.background()
    set_solid_line(lens_ring_s7, C_CARD_WHITE, 2.0)
    clear_paragraph_bullets(lens_ring_s7.text_frame.paragraphs[0])

    add_textbox(
        s7, 0.87, 6.22, 5.65, 0.44,
        [("天然蜜蜂金黄蜂蜡巢脾实拍", 14.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 右上提问卡
    add_rect(s7, 6.95, 1.65, 5.66, 1.85, fill_hex=C_CARD_SAND, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.05)
    add_rect(s7, 6.95, 1.65, 0.08, 1.85, fill_hex=C_BRAND_GREEN, border_hex=None, border_pt=0, rounded=False)
    add_textbox(
        s7, 7.24, 1.82, 5.18, 1.52,
        [
            ("课堂猜想", 19.0, C_BRAND_GREEN, True, FONT_BODY),
            ("用最少蜂蜡围出紧挨的房间，选哪种形状最划算？", 16.0, C_TEXT_DARK, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.30, space_after_pt=8.0
    )

    # 右下三种几何拼接对比图
    geo_cards = [
        ("circle", "圆形相切", "漏出废缝", C_CARD_WHITE, C_BORDER, C_BRICK_RED),
        ("square", "正方形格", "周长偏长", C_CARD_WHITE, C_BORDER, C_TEXT_MUTED),
        ("hex", "正六边形", "无缝最省", C_AMBER_PALE, C_AMBER, C_AMBER),
    ]
    for idx, (g_kind, g_title, g_sub, bg_h, bd_h, sub_col) in enumerate(geo_cards):
        gx = 6.95 + idx * 1.94
        gy = 3.75
        gw, gh = 1.78, 3.05
        add_rect(s7, gx, gy, gw, gh, fill_hex=bg_h, border_hex=bd_h, border_pt=1.5 if idx == 2 else 0.75, rounded=True, radius_adj=0.06)

        cx_g = gx + gw / 2
        cy_g = gy + 0.96
        if g_kind == "circle":
            r_c = 0.30
            d_c = 2 * r_c
            # 上1下2紧密相切
            pts = [
                (cx_g, cy_g - r_c * 1.15),
                (cx_g - r_c, cy_g + r_c * 0.58),
                (cx_g + r_c, cy_g + r_c * 0.58),
            ]
            # 中间空隙填醒目砖红三角块标出废缝
            gap = s7.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(cx_g - 0.14), Inches(cy_g - 0.10), Inches(0.28), Inches(0.26))
            gap.fill.solid()
            gap.fill.fore_color.rgb = rgb(C_BRICK_RED)
            set_no_line(gap)
            clear_paragraph_bullets(gap.text_frame.paragraphs[0])
            for px, py in pts:
                ov = s7.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - r_c), Inches(py - r_c), Inches(d_c), Inches(d_c))
                ov.fill.solid()
                ov.fill.fore_color.rgb = rgb(C_GREEN_PALE)
                set_solid_line(ov, C_GREEN_MID, 1.25)
                clear_paragraph_bullets(ov.text_frame.paragraphs[0])
        elif g_kind == "square":
            sq_s = 0.56
            for rr in range(2):
                for cc in range(2):
                    sx = cx_g - sq_s + cc * sq_s
                    sy = cy_g - sq_s + rr * sq_s
                    sq = s7.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(sx), Inches(sy), Inches(sq_s), Inches(sq_s))
                    sq.fill.solid()
                    sq.fill.fore_color.rgb = rgb(C_GREEN_PALE)
                    set_solid_line(sq, C_GREEN_MID, 1.25)
                    clear_paragraph_bullets(sq.text_frame.paragraphs[0])
        else:
            # 3 个紧密咬合正六边形（flat-top 默认 HEXAGON：宽 W，高 H = W * sqrt(3)/2，adj=0.25）
            hw = 0.66
            hh = hw * 0.8660254
            hex_pts = [
                (cx_g - hw * 0.375, cy_g - hh * 0.5),
                (cx_g - hw * 0.375, cy_g + hh * 0.5),
                (cx_g + hw * 0.375, cy_g),
            ]
            for px, py in hex_pts:
                hx = s7.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(px - hw / 2), Inches(py - hh / 2), Inches(hw), Inches(hh))
                if len(hx.adjustments) > 0:
                    hx.adjustments[0] = 0.25
                hx.fill.solid()
                hx.fill.fore_color.rgb = rgb("#F5CF8B")
                set_solid_line(hx, C_AMBER, 1.25)
                clear_paragraph_bullets(hx.text_frame.paragraphs[0])

        add_textbox(
            s7, gx + 0.10, gy + 1.88, gw - 0.20, 0.95,
            [
                (g_title, 16.0, C_BRAND_GREEN, True, FONT_BODY),
                (g_sub, 15.0, sub_col, idx == 2, FONT_BODY),
            ],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.22, space_after_pt=4.0
        )

    s7.notes_slide.notes_text_frame.text = (
        "请大家仔细观察左边这张真实的金黄色天然蜂巢照片，蜜蜂正在上面忙碌。老师抛出一个有趣的数学与自然问题："
        "如果让同学们用最少的蜂蜡围出很多紧挨着的储蜜小房间，大家觉得圆形、正方形还是正六边形最划算？"
        "看右下三种图形对比，圆形之间有浪费空隙，正方形虽无缝却偏耗材料，只有正六边形既严丝合缝又最省料。"
    )

    # =========================================================================
    # S08 第三章 几何之谜 | 08 / 10 —— Morph 1150ms 放大镜聚焦揭晓
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s8, C_BG_PAPER)
    add_header_chrome(s8, "第三章  几何之谜", 8, 10, "正六边形无缝共享隔墙，在同样容积下最节省蜂蜡")

    # 左侧同位 !!Honeycomb_Base + 柔和暖暗蒙层 + 平滑放大的 !!Honeycomb_Lens
    add_rect(s8, 0.72, 1.65, 5.95, 5.15, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.04)
    hb_s8 = s8.shapes.add_picture(str(honeycomb_png), Inches(0.87), Inches(1.80), Inches(5.65), Inches(4.32))
    hb_s8.name = "!!Honeycomb_Base"

    scrim = add_rect(s8, 0.87, 1.80, 5.65, 4.32, fill_hex="#1E2823", border_hex=None, border_pt=0, rounded=True, radius_adj=0.03, alpha_pct=46)
    scrim.name = "Honeycomb_Dim_Overlay"

    hl_s8 = s8.shapes.add_picture(str(lens_png), Inches(1.92), Inches(2.14), Inches(3.55), Inches(3.55))
    hl_s8.name = "!!Honeycomb_Lens"

    add_textbox(
        s8, 0.87, 6.22, 5.65, 0.44,
        [("三壁 120° 交汇结构", 15.0, C_AMBER, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 右侧两张清晰结论卡
    s8_cards = [
        ("隔墙共享零浪费", "每面蜂蜡薄墙都由相邻两间蜂房共用，不浪费一丝材料空间。", C_CARD_WHITE, C_BORDER),
        ("周长最短结构最稳", "同面积下正六边形周长更短，能稳稳承托蜂蜜。", C_AMBER_PALE, C_AMBER),
    ]
    for idx, (c_t, c_b, bg_h, bd_h) in enumerate(s8_cards):
        cy_c = 1.65 + idx * 2.70
        add_rect(s8, 6.95, cy_c, 5.66, 2.45, fill_hex=bg_h, border_hex=bd_h, border_pt=1.25 if idx == 1 else 0.75, rounded=True, radius_adj=0.05)
        add_rect(s8, 6.95, cy_c, 0.08, 2.45, fill_hex=C_AMBER if idx == 1 else C_BRAND_GREEN, border_hex=None, border_pt=0, rounded=False)
        add_textbox(
            s8, 7.28, cy_c + 0.28, 5.10, 1.88,
            [
                (c_t, 19.0, C_BRAND_GREEN, True, FONT_BODY),
                (c_b, 16.0, C_TEXT_DARK, False, FONT_BODY),
            ],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.35, space_after_pt=10.0
        )

    s8.notes_slide.notes_text_frame.text = (
        "放大镜头看蜂巢交界处，可以清楚看到三面蜂蜡薄壁总以 120 度角交汇在一起。每一面隔墙同时属于两间相邻蜂房，"
        "没有任何夹缝浪费；而且在同样容积下，正六边形周长最短、受力最均衡，能让小蜜蜂用最省的蜡造出最结实的粮仓。"
    )

    # =========================================================================
    # S09 第四章 笔法与迁移 | 09 / 10 —— 圣甲虫推球图 + 文本对比阅读 + 校园三步
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s9, C_BG_PAPER)
    add_header_chrome(s9, "第四章  笔法与迁移", 9, 10, "同样写圣甲虫，百科词条和法布尔有何不同？")

    # 左侧真实圣甲虫推球彩照
    add_rect(s9, 0.72, 1.65, 4.85, 3.58, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.04)
    p_beetle = prepare_rounded_photo(
        ASSETS_DIR / "05_dung_beetle_ball.jpg", cache_dir / "s09_beetle.png", 4.57, 2.90, dpi=220, radius_px=12, centering=(0.55, 0.45), tint_mode="natural_warm"
    )
    s9.shapes.add_picture(str(p_beetle), Inches(0.86), Inches(1.78), Inches(4.57), Inches(2.90))
    add_textbox(
        s9, 0.86, 4.74, 4.57, 0.40,
        [("圣甲虫后足推球实拍", 14.0, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )

    # 右侧上下对比阅读卡
    add_rect(s9, 5.85, 1.65, 6.76, 1.66, fill_hex=C_CARD_WHITE, border_hex=C_BORDER_COLD, border_pt=1.0, rounded=True, radius_adj=0.05)
    add_textbox(
        s9, 6.12, 1.78, 6.22, 1.40,
        [
            ("普通百科词条", 18.5, "#4D5550", True, FONT_BODY),
            ("“属金龟子科，滚粪球入土产卵。”", 16.0, C_TEXT_DARK, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.28, space_after_pt=6.0
    )

    add_rect(s9, 5.85, 3.48, 6.76, 1.75, fill_hex=C_AMBER_PALE, border_hex=C_BRAND_GREEN, border_pt=1.5, rounded=True, radius_adj=0.05)
    add_textbox(
        s9, 6.12, 3.60, 6.22, 1.50,
        [
            ("法布尔《昆虫记》", 18.5, C_BRAND_GREEN, True, FONT_BODY),
            ("称“穿黑礼服的清洁工”，写它蹬球摔下仍爬起。", 16.0, C_TEXT_TITLE, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.28, space_after_pt=6.0
    )

    # 底部通栏：校园三步
    add_rect(s9, 0.72, 5.46, 11.89, 1.38, fill_hex=C_CARD_SAND, border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.05)
    add_textbox(
        s9, 0.98, 5.65, 2.05, 1.00,
        [("校园三步", 19.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0)
    )
    steps_s9 = ["1 蹲地看活虫", "2 做无害实验", "3 记动作细节"]
    for idx, st_txt in enumerate(steps_s9):
        bx = 3.12 + idx * 3.10
        pill = add_rect(s9, bx, 5.78, 2.86, 0.74, fill_hex=C_CARD_WHITE, border_hex=C_GREEN_MID, border_pt=1.0, rounded=True, radius_adj=0.40)
        fill_text_frame(
            pill.text_frame,
            [(st_txt, 16.5, C_BRAND_GREEN, True, FONT_BODY)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0.06, 0.06, 0, 0), line_spacing=1.0
        )

    s9.notes_slide.notes_text_frame.text = (
        "为什么《昆虫记》既是科学巨著又是文学经典？看左边圣甲虫后足倒推圆球的实拍：地底梨形球芯是留给幼虫的细嫩口粮。"
        "普通词条干巴巴地写“属金龟子科，滚粪球入土产卵”，而法布尔称它为“穿黑礼服的草原清洁工”，写它后腿钩球翻坡摔下几十次"
        "依然固执爬起。同学们也可以用底部这三步去校园草地写观察日记。"
    )

    nine_path = tmp_dir / "fabre_9p_base.pptx"
    prs.save(str(nine_path))
    return nine_path


def merge_with_spinner(nine_path: Path, merged_path: Path, tmp_dir: Path):
    """调用 _automizer_merge.js 将前 9 页与 wheel_interactive_spinner.pptx 第 4 页无损合并"""
    spec = {
        "out_pptx": str(merged_path.resolve()),
        "sources": [
            {"alias": "base", "full_path": str(nine_path.resolve())},
            {"alias": "wheel", "full_path": str(WHEEL_PPTX.resolve())},
        ],
        "slides": [{"alias": "base", "slide_num": i} for i in range(1, 10)]
        + [{"alias": "wheel", "slide_num": 4}],
    }
    spec_path = tmp_dir / "merge_spec.json"
    spec_path.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    proc = subprocess.run(
        ["node", str(AUTOMIZER_MERGE_JS), str(spec_path)],
        cwd=str(REPO_ROOT),
        capture_output=True,
        text=True,
        timeout=90,
    )
    if proc.returncode != 0 or not merged_path.exists():
        raise RuntimeError(f"_automizer_merge.js failed:\nSTDOUT:{proc.stdout}\nSTDERR:{proc.stderr}")


def customize_slide10_and_save(merged_path: Path, cache_dir: Path):
    """深度融合第 10 页转盘背景、扇区配色、正向水平文本与右侧思辨任务卡，并绑定全片过渡动画"""
    prs = pptx.Presentation(str(merged_path))
    s10 = prs.slides[9]
    set_slide_bg(s10, C_BG_PAPER)

    # 识别第 10 页关键原装形状
    g_wheel = None
    freeform_ring = None
    g_pointer = None
    g_center = None
    old_extras = []
    for sh in s10.shapes:
        if sh.name == "Group 10":
            g_wheel = sh
        elif sh.name == "Freeform: Shape 1195":
            freeform_ring = sh
        elif sh.name == "Group 1161":
            g_pointer = sh
        elif sh.name == "Group 70":
            g_center = sh
        elif sh.name in ("Title 1211", "Content Placeholder 12", "Rectangle 27"):
            old_extras.append(sh)

    # 清理原右侧占位框（不删除，避免任何潜在 spid 风险，清空文本且设完全透明无边框并缩至角落）
    for ex in old_extras:
        if ex.has_text_frame:
            for p in ex.text_frame.paragraphs:
                p.text = ""
                clear_paragraph_bullets(p)
        ex.fill.background()
        set_no_line(ex)
        ex.left = Inches(0.10)
        ex.top = Inches(0.10)
        ex.width = Inches(0.10)
        ex.height = Inches(0.10)

    # 对原转盘组件做整体等比缩放与精准定位（避开顶栏和标题，居中于左侧舞台）
    # 原 Group 10: left=1.314, top=0.696, w=6.072, h=6.071 -> 原中心 (4.350, 3.732)
    old_cx, old_cy = 4.350, 3.732
    new_cx, new_cy = 3.720, 4.220
    scale = 0.85
    for comp in (g_wheel, freeform_ring, g_pointer, g_center):
        if comp is None:
            continue
        ox = comp.left.inches
        oy = comp.top.inches
        ow = comp.width.inches
        oh = comp.height.inches
        comp.left = Inches(new_cx + (ox - old_cx) * scale)
        comp.top = Inches(new_cy + (oy - old_cy) * scale)
        comp.width = Inches(ow * scale)
        comp.height = Inches(oh * scale)

    # 重染转盘 6 个扇区与修复扇区文字正向朝上水平排布
    sector_colors = ["#264E3E", "#B57324", "#8F4A36", "#3E6B5C", "#6E533B", "#3A5D6E"]
    insect_names = ["圣甲虫", "夏蝉", "松毛虫", "小蜜蜂", "绿螳螂", "小蟋蟀"]

    if g_wheel is not None:
        tb_idx = 0
        for sub in g_wheel.shapes:
            if sub.name == "Group 1198" and sub.shape_type == 6:
                for p_idx, wedge in enumerate(sub.shapes):
                    wedge.fill.solid()
                    wedge.fill.fore_color.rgb = rgb(sector_colors[p_idx % len(sector_colors)])
                    set_solid_line(wedge, C_CARD_WHITE, 1.5)
            elif sub.has_text_frame and tb_idx < len(insect_names):
                # 保留每个文本框的中心点不变，彻底移除 spPr/a:xfrm 的旋转角使全部 6 个虫名水平端正朝上
                cx_t = sub.left.inches + sub.width.inches / 2.0
                cy_t = sub.top.inches + sub.height.inches / 2.0
                new_tw = 1.68
                new_th = 0.56
                sub.left = Inches(cx_t - new_tw / 2.0)
                sub.top = Inches(cy_t - new_th / 2.0)
                sub.width = Inches(new_tw)
                sub.height = Inches(new_th)
                sub.rotation = 0

                for xfrm in sub._element.findall(f".//{qn('a:xfrm')}"):
                    if "rot" in xfrm.attrib:
                        del xfrm.attrib["rot"]

                # 设 21pt（随 Group 缩放 0.85 后视觉约 17.9pt >= 14pt）
                fill_text_frame(
                    sub.text_frame,
                    [(insect_names[tb_idx], 21.0, C_CARD_WHITE, True, FONT_BODY)],
                    align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE,
                    margins=(0.02, 0.02, 0.02, 0.02),
                    line_spacing=1.0,
                )
                tb_idx += 1

    # Freeform 1195 原为左上月牙遮罩，设为透明无边以免遮住转盘扇区
    if freeform_ring is not None:
        freeform_ring.fill.background()
        set_no_line(freeform_ring)

    if g_center is not None:
        for i_c, c_sub in enumerate(g_center.shapes):
            if i_c == 0:
                c_sub.fill.solid()
                c_sub.fill.fore_color.rgb = rgb(C_BRAND_GREEN)
                set_solid_line(c_sub, "#D4B483", 1.5)
            elif i_c == 1:
                c_sub.fill.solid()
                c_sub.fill.fore_color.rgb = rgb("#D4B483")
                set_no_line(c_sub)
            else:
                c_sub.fill.solid()
                c_sub.fill.fore_color.rgb = rgb(C_CARD_WHITE)
                set_no_line(c_sub)

    if g_pointer is not None:
        # 指针略往外拉 0.16"，用亮蜂蜡琥珀底色配暖白粗边，显眼高级
        g_pointer.left = Inches(g_pointer.left.inches + 0.16)
        for p_sub in g_pointer.shapes:
            if p_sub.shape_type == 6:
                for p_leaf in p_sub.shapes:
                    p_leaf.fill.solid()
                    p_leaf.fill.fore_color.rgb = rgb(C_BRAND_GREEN)
                    set_solid_line(p_leaf, C_CARD_WHITE, 1.5)
            else:
                p_sub.fill.solid()
                p_sub.fill.fore_color.rgb = rgb(C_AMBER)
                set_solid_line(p_sub, C_CARD_WHITE, 1.75)

    # 先构建全屏柔化水彩博物手账底图与转盘暖白底托，并移至 spTree 最底层
    soft_bg_path = prepare_soft_botanical_bg(ASSETS_DIR / "bg_botanical_cover.jpg", cache_dir / "s10_soft_bg.jpg", blend_paper_ratio=0.38)
    bg_pic = s10.shapes.add_picture(str(soft_bg_path), Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H))
    bg_pic.name = "Slide10_Soft_Botanical_BG"

    # 以实际圆心盖 g_center 中心为准，垫直径 5.42" 暖白圆盘底托在转盘正下方
    disk_cx = (g_center.left.inches + g_center.width.inches / 2.0) if g_center is not None else new_cx
    disk_cy = (g_center.top.inches + g_center.height.inches / 2.0) if g_center is not None else new_cy
    base_d = 5.42
    base_disk = s10.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(disk_cx - base_d / 2.0), Inches(disk_cy - base_d / 2.0), Inches(base_d), Inches(base_d)
    )
    base_disk.name = "Wheel_Platter_Base"
    base_disk.fill.solid()
    base_disk.fill.fore_color.rgb = rgb(C_CARD_WHITE)
    set_solid_line(base_disk, "#D4B483", 2.0)
    clear_paragraph_bullets(base_disk.text_frame.paragraphs[0])

    # 将 bg_pic 和 base_disk 按顺序移到 spTree 最底端（index 2 = 紧跟 nvGrpSpPr 和 grpSpPr 之后）
    spTree = s10.shapes._spTree
    spTree.remove(base_disk._element)
    spTree.remove(bg_pic._element)
    spTree.insert(2, bg_pic._element)
    spTree.insert(3, base_disk._element)

    # 加上与前 9 页完全一致的统一顶栏导轨与 25.5pt 主标题
    add_header_chrome(
        s10,
        "第四章  思辨与迁移",
        10,
        10,
        "草丛观察家思辨转盘：用科学眼光读昆虫",
        title_pt=25.5,
    )

    # 右侧暖白博物思辨任务卡
    card_x, card_y, card_w, card_h = 7.75, 1.60, 4.86, 5.20
    add_rect(s10, card_x, card_y, card_w, card_h, fill_hex=C_CARD_WHITE, border_hex=C_BORDER, border_pt=1.0, rounded=True, radius_adj=0.04, alpha_pct=96)
    # 森林绿顶栏
    card_hdr = add_rect(s10, card_x, card_y, card_w, 0.72, fill_hex=C_BRAND_GREEN, border_hex=None, border_pt=0, rounded=True, radius_adj=0.08)
    fill_text_frame(
        card_hdr.text_frame,
        [("抽中昆虫后，任选一题小组探究", 18.0, C_CARD_WHITE, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0.12, 0.12, 0.0, 0.0), line_spacing=1.0
    )

    tasks_s10 = [
        ("1", "看方法：法布尔如何观察或做实验？"),
        ("2", "品笔法：比作什么，哪处动作传神？"),
        ("3", "试迁移：校园遇见它做什么小实验？"),
    ]
    for idx, (q_num, q_txt) in enumerate(tasks_s10):
        qy = card_y + 0.98 + idx * 1.34
        add_rect(s10, card_x + 0.24, qy, card_w - 0.48, 1.12, fill_hex=C_CARD_SAND if idx == 2 else "#FAF8F2", border_hex=C_BORDER, border_pt=0.75, rounded=True, radius_adj=0.08)
        q_badge = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(card_x + 0.40), Inches(qy + 0.34), Inches(0.44), Inches(0.44))
        q_badge.fill.solid()
        q_badge.fill.fore_color.rgb = rgb(C_AMBER)
        set_no_line(q_badge)
        fill_text_frame(
            q_badge.text_frame,
            [(q_num, 16.0, C_CARD_WHITE, True, FONT_NUM)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.0
        )
        add_textbox(
            s10, card_x + 0.98, qy + 0.12, card_w - 1.34, 0.88,
            [(q_txt, 15.5, C_TEXT_DARK, False, FONT_BODY)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), line_spacing=1.30
        )

    s10.notes_slide.notes_text_frame.text = (
        "课堂思辨互动环节：老师点击转盘右侧的指针按钮启动转盘，再次点击停止，看看转盘停在哪一种昆虫上！"
        "请被点到的小组从右侧三道高阶思辨题中任选一题展开讨论：看方法、品笔法或试迁移，"
        "把法布尔在荒石园里的科学精神带回我们自己的校园观察。"
    )

    # 校验合并后第 10 页 <p:timing> 中的 spid 是否与 Group 10 和 Group 1161 一致
    wheel_id = str(g_wheel.shape_id) if g_wheel else None
    ptr_id = str(g_pointer.shape_id) if g_pointer else None

    prs.save(str(OUT_PRIMARY))

    # 精简未引用冗余媒体（使用 HumanDeckSurgeon 静态清理工具）
    HumanDeckSurgeon._slim_unreferenced_media(OUT_PRIMARY)

    # 校验第 10 页 timing 触发器绑定（确保 spid 完全对齐）
    _verify_and_repair_slide10_timing(OUT_PRIMARY, wheel_id, ptr_id)

    # 绑定全片克制平滑的镜头切换（S05/S08 为同源 Morph 1150ms，其余为柔和 Fade 650ms，保留第 10 页原装 timing）
    motion_plan = {
        1: {"transition": "fade", "dur_ms": 650},
        2: {"transition": "fade", "dur_ms": 650},
        3: {"transition": "fade", "dur_ms": 650},
        4: {"transition": "fade", "dur_ms": 650},
        5: {"transition": "morph", "dur_ms": 1150},
        6: {"transition": "fade", "dur_ms": 650},
        7: {"transition": "fade", "dur_ms": 650},
        8: {"transition": "morph", "dur_ms": 1150},
        9: {"transition": "fade", "dur_ms": 650},
        10: {"transition": "fade", "dur_ms": 650},
    }
    apply_motion_spec(OUT_PRIMARY, motion_plan, out_path=OUT_PRIMARY)

    # 同步复制为中文文件名版本
    shutil.copy2(OUT_PRIMARY, OUT_CN)


def _verify_and_repair_slide10_timing(pptx_path: Path, wheel_id: str | None, ptr_id: str | None):
    """检查并确保第 10 页 interactiveSeq 与 animRot 的 spTgt spid 指向实际转盘和指针"""
    tmp_p = pptx_path.with_suffix(".timing_chk.pptx")
    with zipfile.ZipFile(pptx_path, "r") as zin:
        s10_xml = zin.read("ppt/slides/slide10.xml").decode("utf-8")
        has_inter = "interactiveSeq" in s10_xml
        has_rot = "animRot" in s10_xml
        if not (has_inter and has_rot):
            raise RuntimeError("第 10 页缺少原装 interactiveSeq 或 animRot 触发器！")
        spids_in_timing = set(re.findall(r'spid="(\d+)"', s10_xml[s10_xml.find("<p:timing"):]))
        print(f"[Slide10 Timing] interactiveSeq={has_inter}, animRot={has_rot}, timing_spids={sorted(spids_in_timing)}, actual_wheel={wheel_id}, actual_ptr={ptr_id}")

        # 若 automizer 重映射了 spid，则自动修正 timing 中的映射
        if wheel_id and ptr_id and (wheel_id not in spids_in_timing or ptr_id not in spids_in_timing):
            root = LET.fromstring(s10_xml.encode("utf-8"))
            ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
            timing = root.find(f"{{{ns_p}}}timing")
            if timing is not None:
                # 在原模板中指针在 stCondLst/nextCondLst，转盘在 animRot/set 内
                for cond in timing.findall(f".//{{{ns_p}}}stCondLst/{{{ns_p}}}cond/{{{ns_p}}}tgtEl/{{{ns_p}}}spTgt") + timing.findall(f".//{{{ns_p}}}nextCondLst/{{{ns_p}}}cond/{{{ns_p}}}tgtEl/{{{ns_p}}}spTgt"):
                    cond.set("spid", ptr_id)
                for tgt in timing.findall(f".//{{{ns_p}}}cBhvr/{{{ns_p}}}tgtEl/{{{ns_p}}}spTgt"):
                    tgt.set("spid", wheel_id)
                new_xml = LET.tostring(root, encoding="utf-8", xml_declaration=True)
                with zipfile.ZipFile(tmp_p, "w", zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = new_xml if item.filename == "ppt/slides/slide10.xml" else zin.read(item.filename)
                        zout.writestr(item, data)
                tmp_p.replace(pptx_path)
                print(f"[Slide10 Timing] Repaired spids -> wheel={wheel_id}, ptr={ptr_id}")


def main():
    tmp_dir = Path(tempfile.mkdtemp(prefix="fabre_v2_"))
    cache_dir = tmp_dir / "img_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    try:
        nine_path = build_first_nine_slides(tmp_dir, cache_dir)
        merged_path = tmp_dir / "fabre_10p_merged.pptx"
        merge_with_spinner(nine_path, merged_path, tmp_dir)
        customize_slide10_and_save(merged_path, cache_dir)
        print(f"[BUILT] {OUT_PRIMARY} ({OUT_PRIMARY.stat().st_size / 1024:.1f} KB)")
        print(f"[BUILT] {OUT_CN} ({OUT_CN.stat().st_size / 1024:.1f} KB)")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
