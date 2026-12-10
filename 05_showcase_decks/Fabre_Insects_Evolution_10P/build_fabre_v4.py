"""
《昆虫记》10 页统编版五年级名著导读公开课课件构建脚本 (v4 第四代出版级高精版)
核心升级：
1. 专属科学 SVG 高精度矢量渲染（@resvg/resvg-js）：彻底杜绝物种张冠李戴，精准绘制大树地下根系剖面、
   蝉的镰刀前足若虫、纵裂空蝉蜕、半透明翅成虫、簇状真松针枝、14 只首尾吐丝相连的连续松毛虫环形队列，
   以及精准校准的 120° 蜂房三面共用隔墙视觉引导层与封面博物铜圈昆虫徽章。
2. 课堂大字号与视觉节奏起伏：内页讲课正文全面升至 20~23pt，表格 17.5~18.5pt，全片绝无低于 15pt 的字号；
   并在 S03 安排全宽深林墨绿原著金句色带，在 S08 打造深林墨绿全屏沉浸暗室聚光高潮页。
3. 核心知识原生 <p:timing> 功能动画：9/10 页具备原生动画（时间轴浮现、原著金句入场、4 年 vs 5 周 2.4% 精确比例尺
   与四阶段破土蜕壳成虫动画、炮声三步揭示、14 只毛虫闭环匀速绕行、等面积三图形拼接对比、同源 Morph 放大镜
   + 120° 亮线引导、文风对读与点击旋转抽题转盘）。
"""

from __future__ import annotations

import json
import math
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
from PIL import Image, ImageDraw, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

SCRIPT_PATH = Path(__file__).resolve()
DECK_DIR = SCRIPT_PATH.parent
REPO_ROOT = DECK_DIR.parents[1]
WHEEL_PPTX = REPO_ROOT / "06_human_template_bank" / "motion_wheels" / "wheel_interactive_spinner.pptx"
AUTOMIZER_MERGE_JS = REPO_ROOT / "skills" / "elem-edu-pptx" / "scripts" / "_automizer_merge.js"
SCRIPTS_DIR = REPO_ROOT / "skills" / "elem-edu-pptx" / "scripts"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from human_deck_surgeon import HumanDeckSurgeon  # noqa: E402
from ppt_motion_kit import apply_motion_spec  # noqa: E402

OUT_PRIMARY = DECK_DIR / "Fabre_Insects_Evolution_10P.pptx"
OUT_V4_COPY = DECK_DIR / "昆虫记_无框留白与动态知识版_10P.pptx"
OUT_LEGACY_COPY = DECK_DIR / "昆虫记_荒石园里的生命实录_10P.pptx"
OUT_SAFE_COPY = DECK_DIR / "昆虫记_课堂高精动态定本_10P.pptx"

SLIDE_W = 13.333333333333334
SLIDE_H = 7.5

# 南法博物棉纸与深林墨绿配色体系
C_BG_PAPER = "#F6F2E8"
C_CARD_WHITE = "#FCFBF7"
C_DARK_FOREST = "#1D3B2F"
C_DARK_CHAMBER = "#1C362B"
C_BRAND_GREEN = "#214436"
C_GREEN_MID = "#2D5A47"
C_GREEN_SOFT = "#35614F"
C_GREEN_PALE = "#DCEBE3"
C_AMBER = "#C87D20"
C_AMBER_GOLD = "#D48422"
C_AMBER_BRIGHT = "#F2B45A"
C_AMBER_LIGHT = "#F5C26B"
C_TEXT_TITLE = "#1B3027"
C_TEXT_DARK = "#242E29"
C_TEXT_SUB = "#35483F"
C_TEXT_MUTED = "#54635B"
C_TEXT_WARM_WHITE = "#F7F4EC"
C_TEXT_WARM_CREAM = "#F5EFE4"
C_PAGE_NUM = "#8A8273"
C_PAGE_NUM_DARK = "#C5BCA9"
C_LINE_SAND = "#CFC6B4"
C_SOIL_BROWN = "#634836"
C_CLAY = "#B97A57"
C_BRICK_RED = "#B44B39"

FONT_TITLE = "STZhongsong"
FONT_BODY = "Microsoft YaHei"
FONT_NUM = "Calibri"


def rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_shape_transparency(shape, alpha_pct: int):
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
    pPr = p._p.get_or_add_pPr()
    for tag in (
        "a:buChar",
        "a:buAutoNum",
        "a:buBlip",
        "a:buClr",
        "a:buClrTx",
        "a:buFont",
        "a:buSzPct",
        "a:buSzPts",
    ):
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
    margins=(0.0, 0.0, 0.0, 0.0),
    line_spacing: float = 1.28,
    space_after_pt: float = 6.0,
):
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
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


def fill_rich_paragraphs(
    tf,
    paragraphs_runs: list[list[tuple[str, float, str, bool, str]]],
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    margins=(0.0, 0.0, 0.0, 0.0),
    line_spacing: float = 1.32,
    space_after_pt: float = 6.0,
):
    """支持同段落内多样式强调 run（如亮琥珀重点词、序号高亮）"""
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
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

    for idx, runs_spec in enumerate(paragraphs_runs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if idx < len(paragraphs_runs) - 1:
            p.space_after = Pt(space_after_pt)
        clear_paragraph_bullets(p)
        p.text = ""
        for text, pt_sz, col_hex, is_bold, f_name in runs_spec:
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
    margins=(0.0, 0.0, 0.0, 0.0),
    line_spacing: float = 1.28,
    space_after_pt: float = 6.0,
    name: str | None = None,
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    fill_text_frame(
        tf=tb.text_frame,
        lines=lines,
        align=align,
        anchor=anchor,
        margins=margins,
        line_spacing=line_spacing,
        space_after_pt=space_after_pt,
    )
    return tb


def add_rich_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    paragraphs_runs: list[list[tuple[str, float, str, bool, str]]],
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    margins=(0.0, 0.0, 0.0, 0.0),
    line_spacing: float = 1.32,
    space_after_pt: float = 6.0,
    name: str | None = None,
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    fill_rich_paragraphs(
        tf=tb.text_frame,
        paragraphs_runs=paragraphs_runs,
        align=align,
        anchor=anchor,
        margins=margins,
        line_spacing=line_spacing,
        space_after_pt=space_after_pt,
    )
    return tb


def add_line(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color_hex: str = C_LINE_SAND,
    width_pt: float = 0.75,
    name: str | None = None,
):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x1),
        Inches(y1),
        Inches(x2),
        Inches(y2),
    )
    if name:
        conn.name = name
    conn.line.color.rgb = rgb(color_hex)
    conn.line.width = Pt(width_pt)
    return conn


def add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_hex: str | None = None,
    border_hex: str | None = None,
    border_pt: float = 0.0,
    rounded: bool = False,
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
    if sh.has_text_frame:
        clear_paragraph_bullets(sh.text_frame.paragraphs[0])
    return sh


def set_slide_bg(slide, hex_str: str = C_BG_PAPER):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_str)


def add_clean_header(
    slide,
    page_num: int,
    title_text: str,
    title_pt: float = 28.0,
    title_color: str = C_TEXT_TITLE,
    num_color: str = C_PAGE_NUM,
):
    """无框大留白内页页眉：仅主标题与右上角轻页码"""
    add_textbox(
        slide,
        0.78,
        0.52,
        10.75,
        0.64,
        [(title_text, title_pt, title_color, True, FONT_TITLE)],
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.08,
        name=f"Slide_Title_{page_num:02d}",
    )
    add_textbox(
        slide,
        11.70,
        0.58,
        0.85,
        0.44,
        [(f"{page_num:02d}", 16.5, num_color, False, FONT_NUM)],
        align=PP_ALIGN.RIGHT,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.0,
        name=f"Page_Num_{page_num:02d}",
    )


def set_cell_borders(cell, top_hex=None, top_pt=0.75, bottom_hex=None, bottom_pt=0.75):
    """为原生表格单元格设置纯净三线表上下横线（无竖线）"""
    tcPr = cell._tc.get_or_add_tcPr()
    for side in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(qn(f"a:{side}"))
        if old is not None:
            tcPr.remove(old)

    def _mk_ln(tag: str, hex_col: str | None, pt_w: float):
        ln = LET.Element(qn(f"a:{tag}"))
        if hex_col is None:
            ln.set("w", "0")
            LET.SubElement(ln, qn("a:noFill"))
        else:
            ln.set("w", str(int(pt_w * 12700)))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            sf = LET.SubElement(ln, qn("a:solidFill"))
            srgb = LET.SubElement(sf, qn("a:srgbClr"))
            srgb.set("val", hex_col.lstrip("#").upper())
        return ln

    tcPr.append(_mk_ln("lnL", None, 0.0))
    tcPr.append(_mk_ln("lnR", None, 0.0))
    tcPr.append(_mk_ln("lnT", top_hex, top_pt))
    tcPr.append(_mk_ln("lnB", bottom_hex, bottom_pt))


def extract_verified_images(src_pptx: Path, extract_dir: Path) -> dict[str, Path]:
    """按精确 pic_name + 尺寸特征从核验过的 PPTX 无损提取全部高清真图，防止二次重跑误取新生成的 SVG PNG"""
    extract_dir.mkdir(parents=True, exist_ok=True)
    ns_p = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

    slide_pics: dict[int, list[tuple[str, str, bytes]]] = {}
    with zipfile.ZipFile(src_pptx, "r") as zf:
        for s_idx in range(1, 11):
            s_path = f"ppt/slides/slide{s_idx}.xml"
            rels_path = f"ppt/slides/_rels/slide{s_idx}.xml.rels"
            if s_path not in zf.namelist() or rels_path not in zf.namelist():
                continue
            rels_root = ET.fromstring(zf.read(rels_path))
            rid_map = {rel.attrib.get("Id", ""): rel.attrib.get("Target", "") for rel in rels_root}
            s_root = ET.fromstring(zf.read(s_path))
            pics: list[tuple[str, str, bytes]] = []
            for pic in s_root.iter(f"{ns_p}pic"):
                cnv = pic.find(f".//{ns_p}cNvPr")
                pic_name = cnv.attrib.get("name", "") if cnv is not None else ""
                blip = pic.find(f".//{ns_a}blip")
                if blip is None:
                    continue
                rid = blip.attrib.get(f"{ns_r}embed", "")
                tgt = rid_map.get(rid, "")
                if "media/" not in tgt:
                    continue
                media_zip_path = "ppt/media/" + tgt.split("media/")[-1]
                if media_zip_path not in zf.namelist():
                    continue
                ext = Path(media_zip_path).suffix.lower() or ".png"
                pics.append((pic_name, ext, zf.read(media_zip_path)))
            slide_pics[s_idx] = pics

    def find_pic(s_idx: int, name_substr: str | None = None, fallback_idx: int | None = None) -> tuple[str, str, bytes]:
        pics = slide_pics[s_idx]
        if name_substr:
            for item in pics:
                if name_substr in item[0]:
                    return item
        if fallback_idx is not None and fallback_idx < len(pics):
            return pics[fallback_idx]
        return max(pics, key=lambda x: len(x[2]))

    def save_blob(key: str, item: tuple[str, str, bytes]) -> Path:
        out = extract_dir / f"{key}{item[1]}"
        out.write_bytes(item[2])
        return out

    assets: dict[str, Path] = {}
    assets["s01_bg"] = save_blob("s01_bg", find_pic(1, "Cover_Botanical_BG"))

    # S02 三张历史真迹：按命名或按字节大小降序
    s2_portrait = next((p for p in slide_pics[2] if "Portrait" in p[0]), None)
    s2_garden = next((p for p in slide_pics[2] if "Harmas" in p[0]), None)
    s2_book = next((p for p in slide_pics[2] if "Book1897" in p[0]), None)
    if not (s2_portrait and s2_garden and s2_book):
        s2_sorted = sorted(slide_pics[2], key=lambda item: len(item[2]), reverse=True)
        s2_portrait, s2_garden, s2_book = s2_sorted[0], s2_sorted[1], s2_sorted[2]
    assets["s02_portrait"] = save_blob("s02_portrait", s2_portrait)
    assets["s02_garden"] = save_blob("s02_garden", s2_garden)
    assets["s02_book"] = save_blob("s02_book", s2_book)

    assets["s03_pinned"] = save_blob("s03_pinned", find_pic(3, "Photo_Pinned_Box", 0))
    assets["s03_mantis"] = save_blob("s03_mantis", find_pic(3, "Photo_Live_Mantis", 1))
    assets["cicada"] = save_blob("cicada", find_pic(4, "Cicada_Photo"))
    assets["honeycomb_base"] = save_blob("honeycomb_base", find_pic(7, "Honeycomb_Base", 0))
    assets["honeycomb_lens"] = save_blob("honeycomb_lens", find_pic(7, "Honeycomb_Lens", 1))
    assets["dung_beetle"] = save_blob("dung_beetle", find_pic(9, "Photo_Dung_Beetle", 0))
    return assets


def _build_processionary_ring_svg() -> str:
    """精确构造 880x880 正方形画布上的 14 只首尾吐丝紧连、沿顺时针圆弧弯曲的松毛虫连续闭环队列 SVG"""
    cx, cy = 440.0, 440.0
    R = 328.0
    n = 14
    step = 2.0 * math.pi / n
    arc_span = step * 0.80  # 每只毛虫占弧长 80%，留 20% 极小首尾间隙由亮白丝线相连

    parts = [
        '<svg xmlns="http://www.w3.org/2000/svg" width="880" height="880" viewBox="0 0 880 880">',
        '<defs>',
        '<filter id="softShadow" x="-10%" y="-10%" width="120%" height="120%">',
        '<feDropShadow dx="0" dy="3" stdDeviation="2.5" flood-color="#1E1812" flood-opacity="0.22"/>',
        '</filter>',
        '</defs>',
    ]

    # 1. 连续细白吐丝底层圆环（连接前一只尾巴与后一只头部）
    parts.append(
        f'<circle cx="{cx}" cy="{cy}" r="{R}" fill="none" stroke="#F6F3EA" '
        f'stroke-width="2.6" stroke-dasharray="6 4" opacity="0.92"/>'
    )

    # 2. 逐只沿圆弧切线弯曲绘制 14 只松毛虫（顺时针爬行，头在前尾在后）
    for i in range(n):
        a_mid = -math.pi / 2.0 + i * step
        a_tail = a_mid - arc_span * 0.50
        a_head = a_mid + arc_span * 0.50

        # 画丝线连接头尾间隙的加固高亮小段
        a_next_tail = a_mid + step - arc_span * 0.50
        sx1 = cx + R * math.cos(a_head)
        sy1 = cy + R * math.sin(a_head)
        sx2 = cx + R * math.cos(a_next_tail)
        sy2 = cy + R * math.sin(a_next_tail)
        parts.append(
            f'<line x1="{sx1:.1f}" y1="{sy1:.1f}" x2="{sx2:.1f}" y2="{sy2:.1f}" '
            f'stroke="#FFFDF7" stroke-width="3.2" stroke-linecap="round"/>'
        )

        # 每只毛虫由 8 节沿圆弧自然弯曲的圆润节段构成，外加毛刺与头部
        g_parts = ['<g filter="url(#softShadow)">']
        num_segs = 8
        for s in range(num_segs):
            t = s / (num_segs - 1)  # 0=尾, 1=颈
            ang = a_tail + t * (a_head - a_tail - 0.045)
            # 轻微波浪蠕动偏移，让每只虫活灵活现
            wobble = math.sin(t * math.pi * 2.0 + i * 0.9) * 2.5
            r_seg = R + wobble
            px = cx + r_seg * math.cos(ang)
            py = cy + r_seg * math.sin(ang)
            # 虫体中段稍粗，首尾略收
            seg_r = 9.5 + 4.8 * math.sin(t * math.pi)

            # 两侧细密刚毛（朝圆弧法线内外两侧伸出）
            nx = math.cos(ang)
            ny = math.sin(ang)
            tx = -math.sin(ang)
            ty = math.cos(ang)
            for side in (-1.0, 1.0):
                for h_ang in (-0.35, 0.35):
                    hx0 = px + nx * side * (seg_r * 0.72)
                    hy0 = py + ny * side * (seg_r * 0.72)
                    hx1 = px + nx * side * (seg_r + 7.2) + tx * h_ang * 5.0
                    hy1 = py + ny * side * (seg_r + 7.2) + ty * h_ang * 5.0
                    g_parts.append(
                        f'<line x1="{hx0:.1f}" y1="{hy0:.1f}" x2="{hx1:.1f}" y2="{hy1:.1f}" '
                        f'stroke="#6C492B" stroke-width="1.6" stroke-linecap="round" opacity="0.88"/>'
                    )

            # 棕褐色圆润体节
            body_col = "#6E4726" if s % 2 == 0 else "#5A381D"
            g_parts.append(
                f'<circle cx="{px:.1f}" cy="{py:.1f}" r="{seg_r:.1f}" '
                f'fill="{body_col}" stroke="#3E2511" stroke-width="1.3"/>'
            )
            # 背部橙黄色纵斑（松毛虫典型特征）
            g_parts.append(
                f'<circle cx="{px:.1f}" cy="{py:.1f}" r="{seg_r * 0.48:.1f}" '
                f'fill="#E29332" opacity="0.95"/>'
            )

        # 头部（位于最前方顺时针方向）
        hx = cx + R * math.cos(a_head - 0.01)
        hy = cy + R * math.sin(a_head - 0.01)
        head_deg = math.degrees(a_head) + 90.0
        g_parts.append(f'<g transform="translate({hx:.1f},{hy:.1f}) rotate({head_deg:.1f})">')
        g_parts.append('<ellipse cx="0" cy="0" rx="12.5" ry="10.5" fill="#2B1D14" stroke="#18100A" stroke-width="1.2"/>')
        g_parts.append('<circle cx="5.5" cy="-4.2" r="2.2" fill="#F5E5C0"/>')
        g_parts.append('<circle cx="5.5" cy="4.2" r="2.2" fill="#F5E5C0"/>')
        g_parts.append('<path d="M 10 -3 Q 16 -7 18 -10 M 10 3 Q 16 7 18 10" fill="none" stroke="#2B1D14" stroke-width="1.8" stroke-linecap="round"/>')
        g_parts.append('</g>')
        g_parts.append('</g>')
        parts.extend(g_parts)

    parts.append('</svg>')
    return "\n".join(parts)


def render_scientific_svgs(extract_dir: Path) -> dict[str, Path]:
    """用 @resvg/resvg-js 高精度超采样渲染全部专属科学透明 PNG 组件"""
    svg_defs: dict[str, tuple[str, int]] = {}

    # 1. 封面右侧复古博物铜圈放大镜昆虫徽章
    svg_defs["cover_emblem"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="720" height="720" viewBox="0 0 720 720">
  <defs>
    <radialGradient id="glassTint" cx="45%" cy="40%" r="55%">
      <stop offset="0%" stop-color="#FCF9F0" stop-opacity="0.72"/>
      <stop offset="75%" stop-color="#EFE6D2" stop-opacity="0.58"/>
      <stop offset="100%" stop-color="#D9C7A3" stop-opacity="0.65"/>
    </radialGradient>
    <linearGradient id="wingFill" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#B9D4AC" stop-opacity="0.78"/>
      <stop offset="100%" stop-color="#E8C67B" stop-opacity="0.58"/>
    </linearGradient>
  </defs>
  <!-- 外圈复古细植物枝叶与刻度环 -->
  <circle cx="340" cy="340" r="258" fill="url(#glassTint)" stroke="#B87A2E" stroke-width="6" stroke-opacity="0.78"/>
  <circle cx="340" cy="340" r="240" fill="none" stroke="#35614F" stroke-width="2" stroke-dasharray="5 9" stroke-opacity="0.55"/>
  <circle cx="340" cy="340" r="218" fill="none" stroke="#B87A2E" stroke-width="1.8" stroke-opacity="0.50"/>
  <!-- 放大镜铜柄（指向右下但不遮挡底花） -->
  <g transform="translate(518,518) rotate(45)">
    <rect x="-15" y="-12" width="30" height="142" rx="14" fill="#9E6526" fill-opacity="0.82" stroke="#6E4417" stroke-width="2.5"/>
    <rect x="-8" y="6" width="8" height="106" rx="4" fill="#DDA65A" fill-opacity="0.55"/>
  </g>
  <!-- 中心植物枝条 -->
  <path d="M 190 432 Q 330 390 486 248" fill="none" stroke="#4D6E4A" stroke-width="5.5" stroke-linecap="round"/>
  <g fill="#5C855A" fill-opacity="0.75" stroke="#2D4D34" stroke-width="1.8">
    <ellipse cx="222" cy="400" rx="28" ry="12" transform="rotate(-38 222 400)"/>
    <ellipse cx="268" cy="414" rx="26" ry="11" transform="rotate(14 268 414)"/>
    <ellipse cx="438" cy="245" rx="28" ry="11" transform="rotate(-48 438 245)"/>
    <ellipse cx="468" cy="288" rx="24" ry="10" transform="rotate(8 468 288)"/>
  </g>
  <!-- 徽章中央工笔鸣蝉 -->
  <g transform="translate(340,335) rotate(-32)">
    <!-- 腹部与胸部 -->
    <ellipse cx="-26" cy="4" rx="64" ry="26" fill="#4A3A24" fill-opacity="0.88" stroke="#2B2114" stroke-width="2"/>
    <path d="M -54 -14 Q -48 4 -54 22 M -34 -18 Q -28 4 -34 26 M -14 -18 Q -8 4 -14 26 M 6 -16 Q 12 4 6 24" fill="none" stroke="#D5A65A" stroke-width="2.2" stroke-opacity="0.65"/>
    <ellipse cx="44" cy="0" rx="34" ry="28" fill="#2A4D3B" fill-opacity="0.92" stroke="#1B3027" stroke-width="2"/>
    <!-- 头与复眼 -->
    <ellipse cx="76" cy="0" rx="18" ry="24" fill="#3B2E1E"/>
    <circle cx="78" cy="-19" r="8.5" fill="#9E482C"/>
    <circle cx="78" cy="19" r="8.5" fill="#9E482C"/>
    <!-- 半透明双翅与翅脉 -->
    <path d="M 32 -12 C -25 -68, -125 -52, -148 -14 C -115 -4, -30 -4, 32 -12 Z" fill="url(#wingFill)" stroke="#3D593D" stroke-width="2.2"/>
    <path d="M 32 12 C -25 68, -125 52, -148 14 C -115 4, -30 4, 32 12 Z" fill="url(#wingFill)" stroke="#3D593D" stroke-width="2.2"/>
    <path d="M 18 -14 L -95 -28 M -18 -20 L -78 -36 M -45 -24 L -115 -18" fill="none" stroke="#5E7348" stroke-width="1.3" opacity="0.75"/>
    <path d="M 18 14 L -95 28 M -18 20 L -78 36 M -45 24 L -115 18" fill="none" stroke="#5E7348" stroke-width="1.3" opacity="0.75"/>
  </g>
</svg>""",
        720,
    )

    # 2. S04 完整的地面与地下分叉树根大树剖面插画 (960x848 -> 地面线严格在 y=508 处)
    svg_defs["tree_roots_cross_section"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="960" height="848" viewBox="0 0 960 848">
  <!-- 地下分叉树根系 (y >= 508，自然延伸入泥土层) -->
  <g fill="none" stroke-linecap="round" stroke-linejoin="round">
    <!-- 主根群阴影外描边以增强在棕褐泥土上的清晰对比 -->
    <path d="M 520 500 C 510 560, 445 620, 345 675 C 275 712, 200 725, 130 718" stroke="#3D2617" stroke-width="32"/>
    <path d="M 538 504 C 542 575, 515 655, 488 742 C 474 785, 452 808, 430 822" stroke="#3D2617" stroke-width="28"/>
    <path d="M 556 502 C 585 572, 650 638, 745 690 C 795 716, 845 724, 882 720" stroke="#3D2617" stroke-width="26"/>
    <path d="M 498 504 C 455 548, 365 576, 265 588 C 210 594, 165 585, 135 576" stroke="#3D2617" stroke-width="20"/>
    <path d="M 568 504 C 618 548, 700 572, 785 580" stroke="#3D2617" stroke-width="18"/>

    <!-- 主根棕褐主体 -->
    <path d="M 520 500 C 510 560, 445 620, 345 675 C 275 712, 200 725, 130 718" stroke="#9B6E4C" stroke-width="24"/>
    <path d="M 538 504 C 542 575, 515 655, 488 742 C 474 785, 452 808, 430 822" stroke="#9B6E4C" stroke-width="20"/>
    <path d="M 556 502 C 585 572, 650 638, 745 690 C 795 716, 845 724, 882 720" stroke="#9B6E4C" stroke-width="19"/>
    <path d="M 498 504 C 455 548, 365 576, 265 588 C 210 594, 165 585, 135 576" stroke="#9B6E4C" stroke-width="14"/>
    <path d="M 568 504 C 618 548, 700 572, 785 580" stroke="#9B6E4C" stroke-width="13"/>

    <!-- 细分支须根 -->
    <path d="M 355 668 C 325 718, 292 758, 250 788" stroke="#A97C59" stroke-width="9"/>
    <path d="M 272 706 C 232 678, 196 656, 152 648" stroke="#A97C59" stroke-width="7"/>
    <path d="M 516 648 C 546 694, 578 738, 622 778" stroke="#A97C59" stroke-width="10"/>
    <path d="M 648 632 C 668 682, 682 722, 676 765" stroke="#A97C59" stroke-width="8"/>
    <path d="M 738 684 C 778 656, 818 636, 858 630" stroke="#A97C59" stroke-width="7"/>
  </g>

  <!-- 地上粗壮树干与右侧横枝 -->
  <path d="M 490 512 C 504 420, 506 310, 496 205 L 574 205 C 566 310, 568 420, 588 512 Z" fill="#7D5438" stroke="#533520" stroke-width="3"/>
  <!-- 左侧小分枝与右侧大横枝 -->
  <path d="M 512 292 C 460 250, 412 222, 365 204 L 376 184 C 425 204, 474 232, 524 268 Z" fill="#7D5438" stroke="#533520" stroke-width="2.5"/>
  <path d="M 556 262 C 645 232, 745 224, 862 232 L 858 258 C 755 254, 658 265, 566 298 Z" fill="#7D5438" stroke="#533520" stroke-width="3"/>
  <!-- 树皮自然纹理线 -->
  <g stroke="#533520" stroke-width="2.8" stroke-linecap="round" opacity="0.65" fill="none">
    <path d="M 518 478 C 520 422, 522 368, 520 318"/>
    <path d="M 548 492 C 546 436, 545 362, 550 296"/>
    <path d="M 534 398 C 534 344, 535 282, 534 228"/>
    <path d="M 642 256 C 698 242, 756 240, 815 244"/>
  </g>

  <!-- 翠绿椭圆形层叠树冠叶团 -->
  <g stroke="#294D35" stroke-width="2.5">
    <ellipse cx="420" cy="168" rx="112" ry="68" fill="#3E6E4E"/>
    <ellipse cx="675" cy="158" rx="145" ry="76" fill="#3A6949"/>
    <ellipse cx="818" cy="198" rx="108" ry="62" fill="#4B7E5A"/>
    <ellipse cx="545" cy="116" rx="135" ry="74" fill="#4F855E"/>
    <ellipse cx="378" cy="195" rx="82" ry="48" fill="#5A9268"/>
    <ellipse cx="645" cy="186" rx="118" ry="56" fill="#5F996D"/>
    <ellipse cx="520" cy="148" rx="95" ry="54" fill="#6AA477"/>
  </g>
</svg>""",
        960,
    )

    # 3. 弧形虚线破土路径 (连接左根若虫到树干基部)
    svg_defs["burrow_arc"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="380" height="320" viewBox="0 0 380 320">
  <path d="M 32 276 Q 112 108, 326 42" fill="none" stroke="#FFFDF7" stroke-width="7.5" stroke-dasharray="18 14" stroke-linecap="round"/>
  <polygon points="348,35 314,26 324,58" fill="#FFFDF7"/>
</svg>""",
        380,
    )

    # 4. S04 蝉的真实地下若虫（暖黄褐分节虫体 + 粗壮镰刀状前开掘足 + 无大翅仅有小翅芽）
    svg_defs["cicada_nymph"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="360" height="360" viewBox="0 0 360 360">
  <g transform="translate(180,185) rotate(-25)">
    <!-- 背面两对步行足（在身体下方伸出） -->
    <g fill="none" stroke="#7A481D" stroke-width="11" stroke-linecap="round" stroke-linejoin="round">
      <path d="M 5 18 L -12 68 L -32 90"/>
      <path d="M -28 24 L -58 68 L -82 88"/>
      <path d="M 5 -18 L -12 -68 L -32 -90"/>
      <path d="M -28 -24 L -58 -68 L -82 -88"/>
    </g>
    <!-- 显著的粗壮镰刀状前开掘足（掘土前肢，带锯齿爪刺） -->
    <g fill="#B67638" stroke="#6E3F18" stroke-width="4.5" stroke-linejoin="round">
      <!-- 上侧前开掘足 -->
      <path d="M 48 -24 C 72 -58, 108 -68, 128 -44 C 138 -32, 126 -14, 106 -22 C 92 -28, 86 -42, 66 -12 Z"/>
      <path d="M 105 -52 L 116 -64 M 118 -46 L 132 -54" stroke="#6E3F18" stroke-width="4" stroke-linecap="round"/>
      <!-- 下侧前开掘足 -->
      <path d="M 48 24 C 72 58, 108 68, 128 44 C 138 32, 126 14, 106 22 C 92 28, 86 42, 66 12 Z"/>
      <path d="M 105 52 L 116 64 M 118 46 L 132 54" stroke="#6E3F18" stroke-width="4" stroke-linecap="round"/>
    </g>
    <!-- 椭圆形分节腹部 -->
    <ellipse cx="-42" cy="0" rx="68" ry="42" fill="#C98A48" stroke="#7A481D" stroke-width="4.5"/>
    <path d="M -78 -28 Q -70 0 -78 28 M -56 -37 Q -48 0 -56 37 M -34 -40 Q -26 0 -34 40 M -12 -39 Q -4 0 -12 39" fill="none" stroke="#8F5422" stroke-width="3.8"/>
    <!-- 胸部与小小背翅芽（无飞翅！） -->
    <ellipse cx="22" cy="0" rx="40" ry="38" fill="#B97837" stroke="#7A481D" stroke-width="4.5"/>
    <path d="M 4 -28 C -20 -36, -34 -22, -26 -8 C -12 -10, 0 -14, 4 -28 Z" fill="#DDA667" stroke="#7A481D" stroke-width="3"/>
    <path d="M 4 28 C -20 36, -34 22, -26 8 C -12 10, 0 14, 4 28 Z" fill="#DDA667" stroke="#7A481D" stroke-width="3"/>
    <!-- 圆头、复眼与短触角 -->
    <ellipse cx="64" cy="0" rx="24" ry="28" fill="#C98A48" stroke="#7A481D" stroke-width="4.5"/>
    <circle cx="70" cy="-21" r="8.5" fill="#3D220E"/>
    <circle cx="70" cy="21" r="8.5" fill="#3D220E"/>
    <path d="M 84 -10 Q 102 -18 112 -14 M 84 10 Q 102 18 112 14" fill="none" stroke="#6E3F18" stroke-width="3.5" stroke-linecap="round"/>
    <!-- 背部温润高光 -->
    <ellipse cx="-25" cy="-10" rx="42" ry="12" fill="#F2CFA0" opacity="0.35"/>
  </g>
</svg>""",
        360,
    )

    # 5. S04 树干抓附的空蝉蜕（琥珀棕褐半透明壳 + 六足抓附 + 背部清晰纵裂开口）
    svg_defs["cicada_exuvia"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="320" height="380" viewBox="0 0 320 380">
  <g transform="translate(160,195)">
    <!-- 抓附树干的六只空壳弯曲足 -->
    <g fill="none" stroke="#8C592B" stroke-width="10" stroke-linecap="round" stroke-linejoin="round" opacity="0.92">
      <!-- 前镰刀抓附足 -->
      <path d="M -26 -58 C -64 -82, -88 -114, -70 -138"/>
      <path d="M 26 -58 C 64 -82, 88 -114, 70 -138"/>
      <!-- 中、后步行足抓树皮 -->
      <path d="M -32 -12 C -74 -18, -96 4, -84 32"/>
      <path d="M 32 -12 C 74 -18, 96 4, 84 32"/>
      <path d="M -34 32 C -74 44, -92 78, -72 104"/>
      <path d="M 34 32 C 74 44, 92 78, 72 104"/>
    </g>
    <!-- 琥珀半透明外壳虫体 -->
    <ellipse cx="0" cy="64" rx="42" ry="72" fill="#C4884D" fill-opacity="0.72" stroke="#7A4920" stroke-width="4"/>
    <path d="M -34 40 Q 0 50 34 40 M -38 66 Q 0 76 38 66 M -36 92 Q 0 102 36 92 M -28 116 Q 0 124 28 116" fill="none" stroke="#8C592B" stroke-width="3.2" opacity="0.8"/>
    <ellipse cx="0" cy="-22" rx="40" ry="44" fill="#CD9358" fill-opacity="0.76" stroke="#7A4920" stroke-width="4"/>
    <ellipse cx="0" cy="-76" rx="28" ry="22" fill="#C4884D" fill-opacity="0.78" stroke="#7A4920" stroke-width="4"/>
    <!-- 透明空复眼壳 -->
    <circle cx="-23" cy="-80" r="9.5" fill="#E6BE8A" fill-opacity="0.85" stroke="#7A4920" stroke-width="3"/>
    <circle cx="23" cy="-80" r="9.5" fill="#E6BE8A" fill-opacity="0.85" stroke="#7A4920" stroke-width="3"/>
    <!-- 核心识别特征：背部中央清晰浅米色纵裂蜕壳开口！ -->
    <path d="M 0 -64 C 13 -38, 14 2, 0 28 C -14 2, -13 -38, 0 -64 Z" fill="#FBF5E6" stroke="#7A4920" stroke-width="3.5"/>
    <path d="M 0 -58 L 0 22" stroke="#D9C3A3" stroke-width="2" stroke-dasharray="4 3"/>
  </g>
</svg>""",
        320,
    )

    # 6. S04 枝头羽化成虫（深棕胸背 + 修长半透明浅金绿带翅脉折叠双翼）
    svg_defs["cicada_adult_hanging"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="400" height="320" viewBox="0 0 400 320">
  <defs>
    <linearGradient id="cicWing" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#D9EAC8" stop-opacity="0.82"/>
      <stop offset="60%" stop-color="#B9D9A2" stop-opacity="0.70"/>
      <stop offset="100%" stop-color="#E5D594" stop-opacity="0.62"/>
    </linearGradient>
  </defs>
  <g transform="translate(195,165) rotate(12)">
    <!-- 抓枝的足 -->
    <g fill="none" stroke="#4A3420" stroke-width="7" stroke-linecap="round">
      <path d="M -52 -24 L -68 -52 L -56 -72"/>
      <path d="M -18 -26 L -22 -56 L -10 -74"/>
      <path d="M 16 -24 L 22 -52 L 34 -68"/>
    </g>
    <!-- 腹部（暗棕分节） -->
    <ellipse cx="38" cy="18" rx="84" ry="30" fill="#4E3924" stroke="#2D1E10" stroke-width="3"/>
    <path d="M -10 -4 Q -4 18 -10 40 M 18 -8 Q 24 18 18 44 M 46 -8 Q 52 18 46 44 M 74 -5 Q 80 18 74 41" fill="none" stroke="#B68548" stroke-width="2.6" opacity="0.75"/>
    <!-- 深棕橄榄胸背 -->
    <ellipse cx="-48" cy="-4" rx="44" ry="32" fill="#3B492D" stroke="#232C1A" stroke-width="3"/>
    <path d="M -68 -14 Q -48 -24 -28 -14" fill="none" stroke="#859E63" stroke-width="3" stroke-linecap="round"/>
    <!-- 头部与亮红褐大复眼 -->
    <ellipse cx="-92" cy="-10" rx="22" ry="26" fill="#362A1D" stroke="#1E160E" stroke-width="2.5"/>
    <circle cx="-94" cy="-30" r="10.5" fill="#8C3D24" stroke="#4D1E10" stroke-width="2"/>
    <circle cx="-94" cy="10" r="10.5" fill="#8C3D24" stroke="#4D1E10" stroke-width="2"/>
    <!-- 两片修长半透明浅金绿带翅脉折叠双翼 -->
    <path d="M -38 -16 C 28 -48, 128 -28, 178 24 C 138 56, 36 46, -32 8 Z" fill="url(#cicWing)" stroke="#48633B" stroke-width="3"/>
    <path d="M -22 6 C 42 36, 130 58, 172 34" fill="none" stroke="#48633B" stroke-width="2.2" opacity="0.75"/>
    <!-- 清晰翅脉网络 -->
    <g fill="none" stroke="#4F6B3F" stroke-width="2" opacity="0.82">
      <path d="M -32 -8 Q 52 -16 156 22"/>
      <path d="M -10 -12 Q 62 -24 132 6"/>
      <path d="M 18 4 Q 82 22 146 34"/>
      <path d="M 74 -4 L 94 14 M 106 4 L 122 22 M 50 10 L 66 28"/>
    </g>
  </g>
</svg>""",
        400,
    )

    # 7. S06 真实的折断松枝与簇状细长松针束 (绝非圣诞树！)
    svg_defs["pine_needle_sprig"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="480" height="400" viewBox="0 0 480 400">
  <g stroke-linecap="round" stroke-linejoin="round">
    <!-- 5 簇呈放射扇形散开的细长翠绿松针束 -->
    <!-- 簇 1 (左上) -->
    <g stroke="#2B5B3B" stroke-width="4.2">
      <path d="M 142 226 Q 92 142 54 88"/>
      <path d="M 142 226 Q 112 128 96 66" stroke="#3D7B4E"/>
      <path d="M 142 226 Q 138 122 142 62" stroke="#539862"/>
      <path d="M 142 226 Q 162 134 182 78" stroke="#3D7B4E"/>
      <path d="M 142 226 Q 76 168 38 132" stroke="#498A58"/>
    </g>
    <!-- 簇 2 (左下侧) -->
    <g stroke="#2B5B3B" stroke-width="4.0">
      <path d="M 176 244 Q 118 274 68 312"/>
      <path d="M 176 244 Q 134 294 102 342" stroke="#3D7B4E"/>
      <path d="M 176 244 Q 158 302 148 352" stroke="#539862"/>
      <path d="M 176 244 Q 98 248 48 262" stroke="#498A58"/>
    </g>
    <!-- 簇 3 (中上) -->
    <g stroke="#295738" stroke-width="4.2">
      <path d="M 232 192 Q 194 102 174 44"/>
      <path d="M 232 192 Q 222 92 220 34" stroke="#3E7F50"/>
      <path d="M 232 192 Q 254 96 268 42" stroke="#5AA36A"/>
      <path d="M 232 192 Q 280 112 312 64" stroke="#3E7F50"/>
      <path d="M 232 192 Q 172 120 138 78" stroke="#4C915C"/>
    </g>
    <!-- 簇 4 (中下) -->
    <g stroke="#2B5B3B" stroke-width="4.0">
      <path d="M 278 206 Q 262 288 264 348"/>
      <path d="M 278 206 Q 294 286 312 342" stroke="#498A58"/>
      <path d="M 278 206 Q 324 274 358 320" stroke="#5AA36A"/>
      <path d="M 278 206 Q 232 276 212 328" stroke="#3D7B4E"/>
    </g>
    <!-- 簇 5 (右端枝梢主簇) -->
    <g stroke="#2B5B3B" stroke-width="4.2">
      <path d="M 334 156 Q 354 78 378 34"/>
      <path d="M 334 156 Q 384 96 424 66" stroke="#3E7F50"/>
      <path d="M 334 156 Q 402 128 450 114" stroke="#5AA36A"/>
      <path d="M 334 156 Q 406 164 452 174" stroke="#3E7F50"/>
      <path d="M 334 156 Q 388 198 430 226" stroke="#498A58"/>
      <path d="M 334 156 Q 324 84 328 36" stroke="#5AA36A"/>
    </g>

    <!-- 折断的棕褐松树小枝（木质断口 + 鳞状节痕） -->
    <path d="M 88 272 Q 205 224 342 152" fill="none" stroke="#5A3A22" stroke-width="20"/>
    <path d="M 88 272 Q 205 224 342 152" fill="none" stroke="#855836" stroke-width="14"/>
    <!-- 断口浅木质截面 -->
    <ellipse cx="88" cy="272" rx="9" ry="12" transform="rotate(-24 88 272)" fill="#D9B88F" stroke="#5A3A22" stroke-width="2.5"/>
    <!-- 枝条上的褐金色松针鞘芽点 -->
    <g fill="#7A4C2A" stroke="#4D2F18" stroke-width="2">
      <circle cx="142" cy="226" r="8"/>
      <circle cx="176" cy="244" r="7.5"/>
      <circle cx="232" cy="192" r="8"/>
      <circle cx="278" cy="206" r="7.5"/>
      <circle cx="334" cy="156" r="8.5"/>
    </g>
  </g>
</svg>""",
        480,
    )

    # 8. S06 14 只首尾吐丝紧连的松毛虫连续闭环队列 (880x880)
    svg_defs["processionary_ring_14"] = (_build_processionary_ring_svg(), 880)

    # 9. S08 放大镜中心三面共用隔墙与 120° 夹角引导标注透明层 (781x781 与 lens 1:1 像素级对齐)
    # 实测蜂蜡脊精准坐标：交汇顶点 (412, 260)，左上壁 -> (318, 60)，左下壁 -> (230, 361)，右下壁 -> (664, 326)
    svg_defs["wall_120_overlay"] = (
        """<svg xmlns="http://www.w3.org/2000/svg" width="781" height="781" viewBox="0 0 781 781">
  <defs>
    <clipPath id="lensClip">
      <circle cx="390.5" cy="390.5" r="365"/>
    </clipPath>
  </defs>
  <g clip-path="url(#lensClip)">
    <!-- 3 个真实蜂蜡壁夹角微透琥珀扇区（圆心精确锚定三壁交汇点 412,260，半径 68） -->
    <path d="M 412 260 L 383 199 A 68 68 0 0 1 478 277 Z" fill="#F2B45A" fill-opacity="0.28"/>
    <path d="M 412 260 L 478 277 A 68 68 0 0 1 353 293 Z" fill="#F2B45A" fill-opacity="0.34"/>
    <path d="M 412 260 L 353 293 A 68 68 0 0 1 383 199 Z" fill="#F2B45A" fill-opacity="0.26"/>

    <!-- 交汇角度虚线圆环 -->
    <circle cx="412" cy="260" r="68" fill="none" stroke="#FFFDF7" stroke-width="3.2" stroke-dasharray="10 6" opacity="0.92"/>

    <!-- 外层深墨绿对比衬底（让亮金线在明亮蜂蜡照片脊线上清晰醒目） -->
    <g stroke="#1C362B" stroke-width="15" stroke-linecap="round" opacity="0.72">
      <line x1="412" y1="260" x2="318" y2="60"/>
      <line x1="412" y1="260" x2="230" y2="361"/>
      <line x1="412" y1="260" x2="664" y2="326"/>
    </g>
    <!-- 亮暖白底层线 -->
    <g stroke="#FFFDF7" stroke-width="8.5" stroke-linecap="round">
      <line x1="412" y1="260" x2="318" y2="60"/>
      <line x1="412" y1="260" x2="230" y2="361"/>
      <line x1="412" y1="260" x2="664" y2="326"/>
    </g>
    <!-- 核心亮琥珀金线（100% 沿着真实蜂蜡墙脊中心延伸） -->
    <g stroke="#F5C242" stroke-width="4.2" stroke-linecap="round">
      <line x1="412" y1="260" x2="318" y2="60"/>
      <line x1="412" y1="260" x2="230" y2="361"/>
      <line x1="412" y1="260" x2="664" y2="326"/>
    </g>

    <!-- 交汇中心发光节点 -->
    <circle cx="412" cy="260" r="14" fill="#1C362B"/>
    <circle cx="412" cy="260" r="10.5" fill="#FFFDF7"/>
    <circle cx="412" cy="260" r="6.5" fill="#E8931E"/>

    <!-- 清晰的 120° 夹角数字标牌（稳居相邻巢室暗部中央，不压亮线） -->
    <g transform="translate(435,392)">
      <rect x="-66" y="-31" width="132" height="62" rx="31" fill="#1C362B" fill-opacity="0.92" stroke="#F5C26B" stroke-width="3.5"/>
      <text x="0" y="13" text-anchor="middle" font-family="Calibri, Arial, sans-serif" font-size="40" font-weight="bold" fill="#FFFDF7">120°</text>
    </g>
    <g transform="translate(522,166)">
      <rect x="-56" y="-27" width="112" height="54" rx="27" fill="#1C362B" fill-opacity="0.88" stroke="#F5C26B" stroke-width="3"/>
      <text x="0" y="11" text-anchor="middle" font-family="Calibri, Arial, sans-serif" font-size="34" font-weight="bold" fill="#F5C26B">120°</text>
    </g>
  </g>
</svg>""",
        781,
    )

    out_paths: dict[str, Path] = {}
    items_for_node = []
    for key, (svg_str, width_px) in svg_defs.items():
        svg_file = extract_dir / f"svg_{key}.svg"
        png_file = extract_dir / f"svg_{key}.png"
        svg_file.write_text(svg_str, encoding="utf-8")
        out_paths[key] = png_file
        items_for_node.append((str(svg_file), str(png_file), width_px))

    node_code = f"""
    const fs = require('fs');
    const {{ Resvg }} = require('@resvg/resvg-js');
    const items = {json.dumps(items_for_node)};
    for (const [svgPath, pngPath, widthPx] of items) {{
      const svg = fs.readFileSync(svgPath, 'utf8');
      const resvg = new Resvg(svg, {{
        fitTo: {{ mode: 'width', value: widthPx }},
        background: 'rgba(0,0,0,0)'
      }});
      const pngData = resvg.render();
      fs.writeFileSync(pngPath, pngData.asPng());
    }}
    """
    proc = subprocess.run(
        ["node", "-e", node_code],
        cwd=str(REPO_ROOT),
        capture_output=True,
        text=True,
        timeout=60,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"resvg SVG render failed:\nSTDERR:{proc.stderr}\nSTDOUT:{proc.stdout}")
    return out_paths


def prepare_fitted_rounded(
    src_path: Path,
    out_path: Path,
    target_w_in: float,
    target_h_in: float,
    dpi: int = 220,
    radius_px: int = 12,
    centering: tuple[float, float] = (0.5, 0.5),
) -> Path:
    """将原图裁去边缘残留白角后等比裁剪并重新铺平滑圆角"""
    tw = max(80, int(round(target_w_in * dpi)))
    th = max(80, int(round(target_h_in * dpi)))
    with Image.open(src_path) as raw:
        rgba = raw.convert("RGBA")
        iw, ih = rgba.size
        pad_trim = min(12, iw // 25, ih // 25)
        cropped = rgba.crop((pad_trim, pad_trim, iw - pad_trim, ih - pad_trim)) if pad_trim > 0 else rgba
        bg = Image.new("RGB", cropped.size, C_BG_PAPER)
        bg.paste(cropped, (0, 0), cropped)
        fitted = ImageOps.fit(bg, (tw, th), method=Image.Resampling.LANCZOS, centering=centering)
        out_rgba = fitted.convert("RGBA")
        mask = Image.new("L", (tw, th), 0)
        draw = ImageDraw.Draw(mask)
        draw.rounded_rectangle([0, 0, tw - 1, th - 1], radius=radius_px, fill=255)
        out_rgba.putalpha(mask)
        out_rgba.save(out_path, format="PNG", optimize=True)
    return out_path


def prepare_s10_soft_bg(src_cover_bg: Path, out_path: Path) -> Path:
    """基于水彩植物封面柔化生成第 10 页全屏底图"""
    tw, th = 1920, 1080
    with Image.open(src_cover_bg) as raw:
        bg_im = ImageOps.fit(raw.convert("RGB"), (tw, th), method=Image.Resampling.LANCZOS)
    bg_arr = np.asarray(bg_im, dtype=np.float32)

    hx = C_BG_PAPER.lstrip("#")
    paper_rgb = np.array([int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)], dtype=np.float32)

    xg = np.linspace(0.0, 1.0, tw, dtype=np.float32)[None, :]
    yg = np.linspace(0.0, 1.0, th, dtype=np.float32)[:, None]

    alpha = np.full((th, tw), 0.44, dtype=np.float32)
    wx_l = np.clip((0.36 - xg) / 0.36, 0.0, 1.0)
    wy_b = np.clip((yg - 0.58) / 0.42, 0.0, 1.0)
    alpha = np.clip(alpha + 0.48 * (wx_l * wy_b), 0.0, 0.92)
    wx_r = np.clip((xg - 0.48) / 0.16, 0.0, 1.0)
    wy_mid = np.clip(1.0 - np.abs(yg - 0.48) / 0.55, 0.0, 1.0)
    alpha = np.clip(alpha + 0.50 * (wx_r * wy_mid), 0.0, 0.94)

    blended_arr = bg_arr * (1.0 - alpha[:, :, None]) + paper_rgb[None, None, :] * alpha[:, :, None]
    blended = Image.fromarray(np.clip(blended_arr, 0, 255).astype(np.uint8), mode="RGB")
    blended.save(out_path, format="JPEG", quality=92, subsampling=0)
    return out_path


def build_first_nine_slides(tmp_dir: Path, assets: dict[str, Path], svgs: dict[str, Path]) -> Path:
    prs = pptx.Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank_layout = prs.slide_layouts[6]

    # =========================================================================
    # S01 封面：大留白水彩画境 + 右侧博物铜圈昆虫徽章，0 个方框
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s1, C_BG_PAPER)
    bg_pic = s1.shapes.add_picture(str(assets["s01_bg"]), Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H))
    bg_pic.name = "Cover_Botanical_BG"

    # 右侧偏中（不压右下角花草）放置复古博物铜圈昆虫徽章
    emblem = s1.shapes.add_picture(str(svgs["cover_emblem"]), Inches(8.60), Inches(1.12), Inches(3.25), Inches(3.25))
    emblem.name = "Cover_Insect_Emblem"

    add_textbox(
        s1, 1.02, 1.98, 7.60, 1.15,
        [("《昆虫记》", 60.0, C_TEXT_TITLE, True, FONT_TITLE)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.02, name="Cover_Title"
    )
    add_textbox(
        s1, 1.02, 3.28, 7.60, 0.62,
        [("走进荒石园，认识法布尔的昆虫朋友", 24.0, C_TEXT_SUB, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15, name="Cover_Subtitle"
    )
    add_textbox(
        s1, 1.02, 5.82, 7.20, 0.50,
        [("五年级上册整本书阅读导读", 18.0, "#5E6D64", False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.10, name="Cover_Course"
    )
    s1.notes_slide.notes_text_frame.text = (
        "同学们好，今天我们一起开启五年级上册名著导读课《昆虫记》。"
        "让我们跟着法国博物学家法布尔走进普罗旺斯的荒石园，认识他笔下活生生的昆虫朋友们。"
    )

    # =========================================================================
    # S02 荒石园里的三十六年 —— 放大真迹画册 + 高低节点时间轴 (20pt 大字)
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s2, C_BG_PAPER)
    add_clean_header(s2, 2, "荒石园里的三十六年", title_pt=28.0)

    s2.shapes.add_picture(str(assets["s02_portrait"]), Inches(0.78), Inches(1.48), Inches(2.90), Inches(4.58)).name = "Portrait_Fabre"
    add_textbox(
        s2, 0.78, 6.16, 2.90, 0.42,
        [("法布尔（1823—1915）", 16.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
    )

    s2.shapes.add_picture(str(assets["s02_garden"]), Inches(3.92), Inches(1.48), Inches(2.44), Inches(2.08)).name = "Photo_Harmas"
    add_textbox(
        s2, 3.92, 3.64, 2.44, 0.40,
        [("塞里尼昂荒石园", 16.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
    )

    s2.shapes.add_picture(str(assets["s02_book"]), Inches(3.92), Inches(4.14), Inches(2.44), Inches(2.04)).name = "Photo_Book1897"
    add_textbox(
        s2, 3.92, 6.24, 2.44, 0.40,
        [("1897 年手绘插页", 16.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
    )

    # 右侧纵向时间轴（1.5pt 绿琥珀轴线 + 3 个实心圆点锚点）
    add_line(s2, 6.82, 1.66, 6.82, 6.50, color_hex=C_GREEN_MID, width_pt=1.5, name="Timeline_Spine")

    bio_items = [
        ("Bio_1", "1823", "生于农家，自学当上乡村教师，\n攒薪水购买观察器材。", 1.52),
        ("Bio_2", "1879", "五十六岁买下乱石荒地，\n取名“荒石园”观察百虫。", 3.38),
        ("Bio_3", "1915", "追踪三十六年写完《昆虫记》，\n九十二岁在荒石园辞世。", 5.20),
    ]
    for b_name, yr_str, desc_str, by in bio_items:
        dot = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6.73), Inches(by + 0.16), Inches(0.18), Inches(0.18))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(C_AMBER)
        set_solid_line(dot, C_BG_PAPER, 1.5)
        clear_paragraph_bullets(dot.text_frame.paragraphs[0])

        add_textbox(
            s2, 7.12, by, 5.42, 1.52,
            [
                (yr_str, 26.0, C_AMBER, True, FONT_NUM),
                (desc_str, 20.0, C_TEXT_DARK, False, FONT_BODY),
            ],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.30, space_after_pt=4.0, name=b_name
        )

    s2.notes_slide.notes_text_frame.text = (
        "法布尔 1823 年生于法国农家，靠自学成为乡村教师，微薄薪水几乎全拿去买了观察器材。"
        "1879 年五十六岁时，他买下长满百里香和乱石的荒地，取名“荒石园”观察百虫。"
        "他在园中潜心追踪三十六年，写完十卷《昆虫记》，九十二岁辞世。"
    )

    # =========================================================================
    # S03 不在木盒里数虫腿，去野地看活虫 —— 视觉节奏变奏：下半幅深林墨绿通栏原著金句
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s3, C_BG_PAPER)
    add_clean_header(s3, 3, "不在木盒里数虫腿，去野地看活虫", title_pt=28.0)

    s3_pinned_fit = prepare_fitted_rounded(
        assets["s03_pinned"], tmp_dir / "s03_pinned_fit.png", 5.65, 2.66, dpi=220, radius_px=14, centering=(0.50, 0.50)
    )
    s3_mantis_fit = prepare_fitted_rounded(
        assets["s03_mantis"], tmp_dir / "s03_mantis_fit.png", 5.65, 2.66, dpi=220, radius_px=14, centering=(0.50, 0.44)
    )

    s3.shapes.add_picture(str(s3_pinned_fit), Inches(0.78), Inches(1.40), Inches(5.65), Inches(2.66)).name = "Photo_Pinned_Box"
    add_textbox(
        s3, 0.78, 4.22, 5.65, 0.88,
        [("学者把昆虫钉在木盒里，只测量翅膀和腿。", 20.0, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.30, name="Desc_Pinned"
    )

    s3.shapes.add_picture(str(s3_mantis_fit), Inches(6.90), Inches(1.40), Inches(5.65), Inches(2.66)).name = "Photo_Live_Mantis"
    add_textbox(
        s3, 6.90, 4.22, 5.75, 0.88,
        [("法布尔蹲在草丛里，连日看活虫捕猎筑巢。", 20.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.30, name="Desc_Live"
    )

    # 下半幅带宣纸画边距的深林墨绿沉浸引言带（提升留白呼吸感，box_count=1 远低于上限）
    add_rect(s3, 0.78, 5.26, 11.77, 1.68, fill_hex=C_DARK_FOREST, border_hex=None, rounded=False, name="S03_Dark_Band")
    add_rich_textbox(
        s3,
        1.14,
        5.36,
        11.08,
        1.48,
        [
            [
                ("“你们是把昆虫开膛破肚，而我是在它们活蹦乱跳的情况下进行研究的；", 21.0, C_TEXT_WARM_WHITE, False, FONT_TITLE),
            ],
            [
                ("你们", 21.0, C_TEXT_WARM_WHITE, False, FONT_TITLE),
                ("探究死亡", 21.0, C_AMBER_BRIGHT, True, FONT_TITLE),
                ("，而我却", 21.0, C_TEXT_WARM_WHITE, False, FONT_TITLE),
                ("探究生命", 21.0, C_AMBER_BRIGHT, True, FONT_TITLE),
                ("。”  ——《昆虫记》卷二", 21.0, C_TEXT_WARM_WHITE, False, FONT_TITLE),
            ],
        ],
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.38,
        space_after_pt=6.0,
        name="Quote_Fabre",
    )

    s3.notes_slide.notes_text_frame.text = (
        "当时很多学者习惯把昆虫钉在木盒里，只测量翅膀几毫米、腿分几节，却不知道它们在野外吃什么、怎么筑巢。"
        "法布尔却蹲在阳光草丛里，连续几天耐心观察活虫捕猎和筑巢。"
        "他在《昆虫记》第二卷里写下：“你们是把昆虫开膛破肚，而我是在它们活蹦乱跳的情况下进行研究的；你们探究死亡，而我却探究生命。”"
    )

    # =========================================================================
    # S04 地下四年，枝头五周 —— 完整四阶段生命周期剖面 + 精确 2.4% 比例尺
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s4, C_BG_PAPER)
    add_clean_header(s4, 4, "地下四年，枝头五周", title_pt=28.0)

    # 左侧背景分层：天空浅暖米区 (y=1.44~3.98) + 棕褐泥土剖面 (y=3.98~5.70)
    add_textbox(
        s4, 0.78, 1.52, 3.20, 0.44,
        [("生命的漫长等待", 19.0, C_GREEN_SOFT, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Sky_Stage_Tag"
    )
    add_line(s4, 0.78, 3.98, 8.20, 3.98, color_hex="#4E7B5B", width_pt=2.5, name="Ground_Line")
    add_rect(s4, 0.78, 3.99, 7.42, 1.72, fill_hex=C_SOIL_BROWN, border_hex=None, rounded=True, radius_adj=0.03, name="Soil_Layer")

    add_textbox(
        s4, 0.96, 4.14, 3.10, 0.68,
        [("地下生长：吸食树根汁液", 17.5, C_TEXT_WARM_CREAM, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.25, name="Soil_Caption"
    )

    # 完整树干树冠与地下分叉树根系（y=1.44~5.68, 地面线 y_norm=0.5991 精准对齐 y=3.98"）
    tree_pic = s4.shapes.add_picture(str(svgs["tree_roots_cross_section"]), Inches(3.25), Inches(1.44), Inches(4.80), Inches(4.24))
    tree_pic.name = "Tree_Roots_Illustration"

    # 白色虚线弧形破土路径 (连接左根若虫到树干基部)
    burrow_pic = s4.shapes.add_picture(str(svgs["burrow_arc"]), Inches(3.96), Inches(3.66), Inches(1.58), Inches(1.33))
    burrow_pic.name = "Burrow_Arc_Path"

    # 若虫（初始停在地下树根吸汁处，动画沿着弧线破土而出）
    nymph = s4.shapes.add_picture(str(svgs["cicada_nymph"]), Inches(3.54), Inches(4.62), Inches(0.82), Inches(0.82))
    nymph.name = "Cicada_Nymph"

    # 阶段文字：破土（左移避开若虫破土终点 x=4.92，保持零重叠）
    add_textbox(
        s4, 4.02, 3.44, 0.82, 0.40,
        [("破土", 17.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, name="Label_Emerge"
    )

    # 树干蜕壳组（空蝉蜕 + “蜕壳”）
    grp_exuvia = s4.shapes.add_group_shape()
    grp_exuvia.name = "Stage_Exuvia"
    ex_pic = grp_exuvia.shapes.add_picture(str(svgs["cicada_exuvia"]), Inches(5.38), Inches(2.74), Inches(0.66), Inches(0.78))
    ex_pic.name = "Exuvia_Img"
    ex_lbl = grp_exuvia.shapes.add_textbox(Inches(4.64), Inches(2.94), Inches(0.76), Inches(0.38))
    fill_text_frame(ex_lbl.text_frame, [("蜕壳", 17.0, C_AMBER, True, FONT_BODY)], align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    # 枝头羽化成虫组（悬垂半透明翅成虫 + “成虫”）
    grp_adult = s4.shapes.add_group_shape()
    grp_adult.name = "Stage_Adult"
    ad_pic = grp_adult.shapes.add_picture(str(svgs["cicada_adult_hanging"]), Inches(6.62), Inches(2.58), Inches(0.96), Inches(0.77))
    ad_pic.name = "Adult_Img"
    ad_lbl = grp_adult.shapes.add_textbox(Inches(7.52), Inches(2.86), Inches(0.72), Inches(0.38))
    fill_text_frame(ad_lbl.text_frame, [("成虫", 17.0, C_BRAND_GREEN, True, FONT_BODY)], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # 底部精确 2.4% 时间比例尺（总宽 7.42"：4年 = 7.24" (97.6%)，5周 = 0.18" (2.4%)）
    bar_x0 = 0.78
    bar_y = 5.96
    bar_w_4y = 7.24
    bar_w_5w = 0.18
    add_rect(s4, bar_x0, bar_y, bar_w_4y, 0.24, fill_hex=C_GREEN_MID, border_hex=None, rounded=True, radius_adj=0.35, name="Bar_4Years")
    add_rect(s4, bar_x0 + bar_w_4y + 0.02, bar_y, bar_w_5w, 0.24, fill_hex=C_AMBER_GOLD, border_hex=None, rounded=True, radius_adj=0.45, name="Bar_5Weeks")

    add_textbox(
        s4, bar_x0, 6.28, 3.80, 0.44,
        [("约 4 年地下生活", 19.0, C_TEXT_DARK, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Label_4Years"
    )
    add_textbox(
        s4, 4.42, 6.28, 3.80, 0.44,
        [("5 周地面生活（仅占 2.4%）", 19.0, C_AMBER, True, FONT_BODY)],
        align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, name="Label_5Weeks"
    )

    # 右侧大幅展示枝头鸣蝉彩照 + 20pt 舒朗白话
    pic_s4 = s4.shapes.add_picture(str(assets["cicada"]), Inches(8.52), Inches(1.44), Inches(4.04), Inches(3.76))
    pic_s4.name = "!!Cicada_Photo"
    add_textbox(
        s4, 8.52, 5.42, 4.04, 1.28,
        [("四年黑暗掘土，只为换来枝头五个星期的阳光与歌唱。", 20.0, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.34, name="Cicada_Caption_S4"
    )

    s4.notes_slide.notes_text_frame.text = (
        "请同学们看左边的生命剖面动画：蝉的若虫靠粗壮的前开掘足在地下吸食树根汁液整整四年，占了生命 97.6% 的时光；"
        "之后顺着弧线破土爬上树干蜕掉背裂的空壳，羽化成翅脉透明的成虫，换来仅占 2.4% 的五个星期枝头歌唱。"
    )

    # =========================================================================
    # S05 树下的两声炮响：蝉会被巨响吓跑吗？ —— Morph 放大 + 01/02/03 21pt 分步揭示
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s5, C_BG_PAPER)
    add_clean_header(s5, 5, "树下的两声炮响：蝉会被巨响吓跑吗？", title_pt=28.0)

    pic_s5 = s5.shapes.add_picture(str(assets["cicada"]), Inches(0.78), Inches(1.52), Inches(4.36), Inches(4.06))
    pic_s5.name = "!!Cicada_Photo"
    add_textbox(
        s5, 0.78, 5.72, 4.36, 0.44,
        [("树枝上的鸣蝉", 16.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Cicada_Note_S5"
    )

    # 右侧 01 / 02 / 03 大字号分步故事揭示 + 右下角科学严谨补充
    s5_steps = [
        ("Cannon_Step0", "01", "乡亲说蝉一有响动就飞，法布尔决定亲手试探。", 1.48, C_TEXT_DARK, False),
        ("Cannon_Step1", "02", "他借来两门土铳装火药，架在鸣蝉树下放炮。", 2.98, C_TEXT_DARK, False),
        ("Cannon_Step2", "03", "炮声震耳，树上的蝉却依然鸣叫，一只没飞。", 4.48, C_BRAND_GREEN, True),
    ]
    for idx_s, (sname, num_lbl, txt_lbl, sy, col_txt, is_b) in enumerate(s5_steps):
        add_rich_textbox(
            s5, 5.56, sy, 7.00, 1.10,
            [[
                (num_lbl + "   ", 24.0, C_AMBER, True, FONT_NUM),
                (txt_lbl, 21.0, col_txt, is_b, FONT_BODY),
            ]],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.34, name=sname
        )
        if idx_s < 2:
            add_line(s5, 5.56, sy + 1.24, 12.55, sy + 1.24, color_hex=C_LINE_SAND, width_pt=0.75, name=f"S05_Rule_{idx_s+1}")

    add_line(s5, 5.56, 5.76, 12.55, 5.76, color_hex=C_GREEN_SOFT, width_pt=0.75, name="S05_Science_Rule")
    add_textbox(
        s5, 5.56, 5.90, 7.00, 0.85,
        [("科学视角：蝉腹听器主要辨识同类鸣声，不躲避炮响。", 17.5, C_GREEN_SOFT, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.28, name="S05_Science_Note"
    )

    s5.notes_slide.notes_text_frame.text = (
        "乡亲们都说蝉听力很灵，一有动静就会飞走。法布尔借来两门庆典土铳装满火药，直接架在鸣蝉聚集的大树下点火放炮。"
        "炮声震耳欲聋，树上的蝉却依然鸣叫，没有一只受惊飞逃。"
        "科学视角补充：后世研究发现，蝉的腹部其实有听器，主要用来辨识同类特定频率的鸣声，因此对土铳巨响不作逃避反应。"
    )

    # =========================================================================
    # S06 松毛虫为什么绕着花盆走了七天七夜？ —— 真松针枝 + 14 只连续毛虫队列匀速绕行
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s6, C_BG_PAPER)
    add_clean_header(s6, 6, "松毛虫为什么绕着花盆走了七天七夜？", title_pt=28.0)

    cx_w, cy_w = 3.25, 4.12
    # 盆内柔和泥土底圆
    pot_inner = s6.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx_w - 1.42), Inches(cy_w - 1.42), Inches(2.84), Inches(2.84))
    pot_inner.name = "Flower_Pot_Soil"
    pot_inner.fill.solid()
    pot_inner.fill.fore_color.rgb = rgb("#EDE6D6")
    set_no_line(pot_inner)
    clear_paragraph_bullets(pot_inner.text_frame.paragraphs[0])

    # 陶土花盆沿（中心半径 1.66"，外径 3.82"，内径 2.82"）
    pot_d = 3.82
    pot_ring = s6.shapes.add_shape(
        MSO_SHAPE.DONUT, Inches(cx_w - pot_d / 2), Inches(cy_w - pot_d / 2), Inches(pot_d), Inches(pot_d)
    )
    pot_ring.name = "Flower_Pot_Rim"
    pot_ring.fill.solid()
    pot_ring.fill.fore_color.rgb = rgb("#CCA082")
    set_solid_line(pot_ring, "#9C694C", 1.5)
    if len(pot_ring.adjustments) > 0:
        pot_ring.adjustments[0] = 0.131
    clear_paragraph_bullets(pot_ring.text_frame.paragraphs[0])

    # 盆心放置真实的簇状折断松针枝（绝非圣诞树！）
    pine_pic = s6.shapes.add_picture(str(svgs["pine_needle_sprig"]), Inches(cx_w - 0.94), Inches(cy_w - 1.06), Inches(1.88), Inches(1.56))
    pine_pic.name = "Pine_Food_Icon"
    add_textbox(
        s6, cx_w - 0.95, cy_w + 0.66, 1.90, 0.36,
        [("盆内松针", 16.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Pine_Food_Label"
    )

    # 盆外左下角原始上盆丝线（GROUP 命名 Original_Trail，先淡出刷去）
    trail_grp = s6.shapes.add_group_shape()
    trail_grp.name = "Original_Trail"
    for k in range(6):
        t = k / 5.0
        sx = 1.24 + t * 0.78
        sy = 6.32 - t * 0.68
        dash = trail_grp.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(sx - 0.065), Inches(sy - 0.02), Inches(0.13), Inches(0.04))
        dash.rotation = -41.0
        dash.fill.solid()
        dash.fill.fore_color.rgb = rgb(C_AMBER)
        set_no_line(dash)
        clear_paragraph_bullets(dash.text_frame.paragraphs[0])

    add_textbox(
        s6, 0.78, 6.42, 2.65, 0.38,
        [("刷去上盆原始丝线", 16.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Trail_Cap"
    )

    # 14 只首尾吐丝紧连的连续松毛虫环形队列（4.46" x 4.46"，半径 328/440 * 2.23 = 1.662"，严丝合缝踩在花盆沿正中）
    ring_sz = 4.46
    cat_ring = s6.shapes.add_picture(
        str(svgs["processionary_ring_14"]),
        Inches(cx_w - ring_sz / 2),
        Inches(cy_w - ring_sz / 2),
        Inches(ring_sz),
        Inches(ring_sz),
    )
    cat_ring.name = "Caterpillar_Ring"

    # 右侧 34pt 琥珀大数字领衔 20.5pt 严谨正文
    add_textbox(
        s6, 6.32, 1.62, 6.22, 0.72,
        [("84 小时   335 圈", 34.0, C_AMBER, True, FONT_NUM)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Metric_335"
    )
    add_line(s6, 6.32, 2.50, 12.54, 2.50, color_hex=C_LINE_SAND, width_pt=0.75, name="S06_Rule_1")
    add_textbox(
        s6, 6.32, 2.78, 6.22, 1.50,
        [("松毛虫习惯紧跟前虫丝线排队。法布尔引它们爬上花盆沿，刷去来路，使头尾相接。", 20.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.38, name="S06_Story_1"
    )
    add_line(s6, 6.32, 4.48, 12.54, 4.48, color_hex=C_LINE_SAND, width_pt=0.75, name="S06_Rule_2")
    add_textbox(
        s6, 6.32, 4.78, 6.22, 1.50,
        [("松针就在几厘米外，虫群仍沿闭环丝线绕走七天七夜，直到力竭滑落才脱困。", 20.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.38, name="S06_Story_2"
    )

    s6.notes_slide.notes_text_frame.text = (
        "松毛虫觅食时习惯紧跟前虫留下的丝线排成连续队列。法布尔把虫群引上圆形花盆边缘，刷去上盆原始丝线，使领头虫接上了队尾。"
        "松针就在几厘米外，虫群却始终顺着闭环丝线爬行，足足走了 84 小时、335 圈，直到力竭滑落才偶然脱困。"
    )

    # =========================================================================
    # S07 蜂房为什么偏偏是正六边形？ —— 金黄真蜂巢 + 等面积三图形拼合 + 周长三线表
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s7, C_BG_PAPER)
    add_clean_header(s7, 7, "蜂房为什么偏偏是正六边形？", title_pt=28.0)

    hb_s7 = s7.shapes.add_picture(str(assets["honeycomb_base"]), Inches(0.78), Inches(1.52), Inches(5.52), Inches(4.22))
    hb_s7.name = "!!Honeycomb_Base"

    lx0 = 0.78 + 5.52 * 0.74 - 0.425
    ly0 = 1.52 + 4.22 * 0.56 - 0.425
    hl_s7 = s7.shapes.add_picture(str(assets["honeycomb_lens"]), Inches(lx0), Inches(ly0), Inches(0.85), Inches(0.85))
    hl_s7.name = "!!Honeycomb_Lens"

    lens_ring = s7.shapes.add_shape(MSO_SHAPE.OVAL, Inches(lx0), Inches(ly0), Inches(0.85), Inches(0.85))
    lens_ring.name = "Lens_Focus_Ring"
    lens_ring.fill.background()
    set_solid_line(lens_ring, C_CARD_WHITE, 2.0)
    clear_paragraph_bullets(lens_ring.text_frame.paragraphs[0])

    add_textbox(
        s7, 0.78, 5.92, 5.52, 0.44,
        [("蜜蜂与蜂巢", 16.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Honeycomb_Cap_S7"
    )

    # 右侧：小标题 + 等面积三图形并排动态拼合 + 原生三线表
    add_textbox(
        s7, 6.62, 1.48, 5.95, 0.48,
        [("相同面积下的三种图形拼接比较", 19.5, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="S07_Subhead"
    )

    # 1) 圆形组 (cx1=7.55, cy=2.60)
    cx1, cy_g = 7.55, 2.58
    r_c = 0.29
    d_c = 2 * r_c
    off_c = 0.22
    gap_tri = s7.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(cx1 - 0.10), Inches(cy_g - 0.05), Inches(0.20), Inches(0.18))
    gap_tri.name = "Gap_Red"
    gap_tri.fill.solid()
    gap_tri.fill.fore_color.rgb = rgb(C_BRICK_RED)
    set_no_line(gap_tri)
    clear_paragraph_bullets(gap_tri.text_frame.paragraphs[0])

    for cname, px, py in [
        ("Circle_M", cx1, cy_g - r_c * 1.15),
        ("Circle_L", cx1 - r_c - off_c, cy_g + r_c * 0.58),
        ("Circle_R", cx1 + r_c + off_c, cy_g + r_c * 0.58),
    ]:
        ov = s7.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - r_c), Inches(py - r_c), Inches(d_c), Inches(d_c))
        ov.name = cname
        ov.fill.solid()
        ov.fill.fore_color.rgb = rgb(C_GREEN_PALE)
        set_solid_line(ov, C_GREEN_MID, 1.25)
        clear_paragraph_bullets(ov.text_frame.paragraphs[0])

    # 2) 正方形 2x2 组 (cx2=9.58, cy=2.58) —— 恰好 4 个 RECTANGLE (<5，无其他矩形)
    cx2 = 9.58
    sq_s = 0.48
    off_sq = 0.10
    sq_specs = [
        ("Sq_TL", cx2 - sq_s - off_sq, cy_g - sq_s - off_sq),
        ("Sq_TR", cx2 + off_sq, cy_g - sq_s - off_sq),
        ("Sq_BL", cx2 - sq_s - off_sq, cy_g + off_sq),
        ("Sq_BR", cx2 + off_sq, cy_g + off_sq),
    ]
    for sname, sx, sy in sq_specs:
        add_rect(s7, sx, sy, sq_s, sq_s, fill_hex="#EDE3CD", border_hex="#9A8361", border_pt=1.25, rounded=False, name=sname)

    # 3) 正六边形 3 个咬合组 (cx3=11.62, cy=2.58)
    cx3 = 11.62
    hw = 0.64
    hh = hw * 0.8660254
    off_h = 0.22
    for hname, px, py in [
        ("Hex_M", cx3, cy_g - hh * 0.36),
        ("Hex_L", cx3 - hw * 0.75 - off_h, cy_g + hh * 0.14),
        ("Hex_R", cx3 + hw * 0.75 + off_h, cy_g + hh * 0.14),
    ]:
        hx_shp = s7.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(px - hw / 2), Inches(py - hh / 2), Inches(hw), Inches(hh))
        hx_shp.name = hname
        if len(hx_shp.adjustments) > 0:
            hx_shp.adjustments[0] = 0.25
        hx_shp.fill.solid()
        hx_shp.fill.fore_color.rgb = rgb("#F5CF8B")
        set_solid_line(hx_shp, C_AMBER, 1.50)
        clear_paragraph_bullets(hx_shp.text_frame.paragraphs[0])

    wall_grp = s7.shapes.add_group_shape()
    wall_grp.name = "Shared_Wall_HL"
    w_len = hw * 0.50
    for sign, ang_w in [(-1, -60.0), (1, 60.0)]:
        wx = cx3 + sign * 0.375 * hw
        wy = cy_g - 0.11 * hh
        w_bar = wall_grp.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(wx - w_len / 2), Inches(wy - 0.022), Inches(w_len), Inches(0.044)
        )
        w_bar.rotation = ang_w
        w_bar.fill.solid()
        w_bar.fill.fore_color.rgb = rgb(C_BRICK_RED)
        set_no_line(w_bar)
        clear_paragraph_bullets(w_bar.text_frame.paragraphs[0])

    # 图形下方精简标注（留足垂直呼吸距离）
    for lbl_txt, lx in [("圆形", cx1), ("正方形", cx2), ("正六边形", cx3)]:
        add_textbox(
            s7, lx - 0.68, 3.32, 1.36, 0.36,
            [(lbl_txt, 16.5, C_TEXT_MUTED, False, FONT_BODY)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
        )

    # 下方原生无竖线三线表 (面积为 1 时的周长精准对比)
    tbl_shape = s7.shapes.add_table(4, 3, Inches(6.62), Inches(3.86), Inches(5.95), Inches(2.26))
    tbl_shape.name = "S07_Perimeter_Table"
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(1.45)
    tbl.columns[1].width = Inches(1.95)
    tbl.columns[2].width = Inches(2.55)

    table_rows = [
        (["图形", "能否无缝铺满", "面积为 1 时的周长"], True, False),
        (["圆形", "不能（有缝隙）", "3.545"], False, False),
        (["正方形", "能", "4.000"], False, False),
        (["正六边形", "能", "3.722（最省材料）"], False, True),
    ]
    for r_idx, (vals, is_hdr, is_hi) in enumerate(table_rows):
        tbl.rows[r_idx].height = Inches(0.56 if not is_hdr else 0.54)
        for c_idx, val in enumerate(vals):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if is_hdr:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb("#EDE7D9")
                set_cell_borders(cell, top_hex=C_BRAND_GREEN, top_pt=1.5, bottom_hex=C_BRAND_GREEN, bottom_pt=1.0)
            elif is_hi:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb("#F9E9CA")
                set_cell_borders(cell, top_hex=None, bottom_hex=C_BRAND_GREEN, bottom_pt=1.5)
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(C_BG_PAPER)
                set_cell_borders(cell, top_hex=None, bottom_hex=C_LINE_SAND, bottom_pt=0.75)

            al = PP_ALIGN.LEFT if c_idx == 0 else (PP_ALIGN.CENTER if c_idx == 1 else PP_ALIGN.RIGHT)
            txt_col = C_BRAND_GREEN if (is_hdr or is_hi) else C_TEXT_DARK
            if is_hi and c_idx == 2:
                txt_col = C_AMBER
            pt_sz = 17.5 if is_hdr else 18.0
            is_num_col = (not is_hdr and c_idx == 2)
            f_use = FONT_NUM if is_num_col else FONT_BODY
            fill_text_frame(
                cell.text_frame,
                [(val, pt_sz, txt_col, is_hdr or is_hi, f_use)],
                align=al,
                anchor=MSO_ANCHOR.MIDDLE,
                margins=(0.08, 0.08, 0.03, 0.03),
                line_spacing=1.1,
            )

    add_textbox(
        s7, 6.62, 6.26, 5.95, 0.44,
        [("说明：等面积无缝铺满图形中，正六边形周长最短。", 16.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="S07_Table_Note"
    )

    s7.notes_slide.notes_text_frame.text = (
        "观察左边真实的天然蜜蜂巢脾，再来比较右边的等面积拼接实验：圆形虽然周长只有 3.545，但挤在一起会漏出三角废缝；"
        "正方形能无缝铺满，可面积为 1 时周长高达 4.000；只有正六边形既能无缝铺满，周长又降到 3.722，最省蜂蜡材料。"
    )

    # =========================================================================
    # S08 蜂房的秘密：共用的隔墙 —— 深林墨绿全屏沉浸高潮页 + 放大镜 120° 动态描线引导
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s8, C_DARK_CHAMBER)
    add_clean_header(s8, 8, "蜂房的秘密：共用的隔墙", title_pt=28.0, title_color=C_TEXT_WARM_WHITE, num_color=C_PAGE_NUM_DARK)

    hb_s8 = s8.shapes.add_picture(str(assets["honeycomb_base"]), Inches(0.78), Inches(1.52), Inches(5.52), Inches(4.22))
    hb_s8.name = "!!Honeycomb_Base"

    add_rect(s8, 0.78, 1.52, 5.52, 4.22, fill_hex="#13241D", border_hex=None, rounded=True, radius_adj=0.03, alpha_pct=52, name="Honeycomb_Dim_Overlay")

    hl_s8 = s8.shapes.add_picture(str(assets["honeycomb_lens"]), Inches(1.62), Inches(1.70), Inches(3.85), Inches(3.85))
    hl_s8.name = "!!Honeycomb_Lens"

    # 精准叠放 120° 三面共用隔墙描线与角度标注透明层
    wall_guide = s8.shapes.add_picture(str(svgs["wall_120_overlay"]), Inches(1.62), Inches(1.70), Inches(3.85), Inches(3.85))
    wall_guide.name = "Wall_120_Guide"

    add_textbox(
        s8, 0.78, 5.92, 5.52, 0.44,
        [("放大镜下：三壁 120° 交汇处", 17.0, C_AMBER_LIGHT, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Honeycomb_Cap_S8"
    )

    add_rich_textbox(
        s8, 6.72, 1.82, 5.82, 1.85,
        [[
            ("顺着亮线看：每面薄蜡墙都不是单间独享，而是", 22.0, C_TEXT_WARM_WHITE, False, FONT_BODY),
            ("相邻两间蜂房共用", 22.0, C_AMBER_LIGHT, True, FONT_BODY),
            ("，省下一半材料。", 22.0, C_TEXT_WARM_WHITE, False, FONT_BODY),
        ]],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.42, name="Bee_Story_1"
    )
    add_line(s8, 6.72, 3.88, 12.54, 3.88, color_hex="#3E6755", width_pt=0.75, name="S08_Rule")
    add_rich_textbox(
        s8, 6.72, 4.12, 5.82, 1.85,
        [[
            ("三面蜡墙都以 ", 22.0, C_TEXT_WARM_WHITE, False, FONT_BODY),
            ("120° 夹角", 22.0, C_AMBER_LIGHT, True, FONT_BODY),
            (" 均匀交汇，受力稳固，能稳稳托住沉甸甸的蜂蜜。", 22.0, C_TEXT_WARM_WHITE, False, FONT_BODY),
        ]],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.42, name="Bee_Story_2"
    )

    s8.notes_slide.notes_text_frame.text = (
        "进入深林墨绿暗室聚光页，随着放大镜平滑推近，亮琥珀线条直接勾勒出三面薄蜡墙以 120 度夹角交汇的交界处。"
        "每一面蜡墙都由相邻两间蜂房共同使用，省下一半材料，而且 120 度夹角让整体受力平衡又稳固。"
    )

    # =========================================================================
    # S09 同样写圣甲虫，法布尔为何更动人？ —— 20.5pt 大字号文风对读
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s9, C_BG_PAPER)
    add_clean_header(s9, 9, "同样写圣甲虫，法布尔为何更动人？", title_pt=28.0)

    s9.shapes.add_picture(str(assets["dung_beetle"]), Inches(0.78), Inches(1.52), Inches(5.15), Inches(3.38)).name = "Photo_Dung_Beetle"
    add_textbox(
        s9, 0.78, 5.14, 5.15, 1.40,
        [("挖开地洞才知，粪球内部最细嫩的部分是留给幼虫的口粮。", 20.0, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.38, name="Beetle_Story_S9"
    )

    # 右侧无框双竖线对比阅读
    add_line(s9, 6.32, 1.62, 6.32, 3.30, color_hex="#A7AEA8", width_pt=2.5, name="Compare_Line_Gray")
    add_textbox(
        s9, 6.62, 1.56, 5.92, 1.82,
        [
            ("普通百科：", 20.0, C_TEXT_MUTED, True, FONT_BODY),
            ("“圣甲虫属金龟子科，滚粪球入土产卵。”", 20.0, C_TEXT_MUTED, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.35, space_after_pt=6.0, name="Fabre_Compare_1"
    )

    cmp2_grp = s9.shapes.add_group_shape()
    cmp2_grp.name = "Fabre_Compare_2"
    amber_bar = cmp2_grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.30), Inches(3.84), Inches(0.06), Inches(2.65))
    amber_bar.fill.solid()
    amber_bar.fill.fore_color.rgb = rgb(C_AMBER)
    set_no_line(amber_bar)
    clear_paragraph_bullets(amber_bar.text_frame.paragraphs[0])
    cmp2_tb = cmp2_grp.shapes.add_textbox(Inches(6.62), Inches(3.78), Inches(5.92), Inches(2.78))
    fill_text_frame(
        cmp2_tb.text_frame,
        [
            ("《昆虫记》笔法：", 20.5, C_BRAND_GREEN, True, FONT_BODY),
            ("穿黑礼服的清洁工后腿钩球爬坡，滚落仍固执往上推，既真实又写活了生命。", 20.5, C_TEXT_DARK, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.40, space_after_pt=8.0
    )

    s9.notes_slide.notes_text_frame.text = (
        "法布尔挖开地洞发现，圣甲虫把梨形粪球内部最细嫩的部分留给幼虫作口粮。"
        "普通百科只冷静介绍科属和习性；而法布尔写出“穿黑礼服的清洁工”用后腿钩着圆球爬土坡，哪怕滚落几十次仍固执往上推——既有科学真实，又写活了生命情态。"
    )

    nine_path = tmp_dir / "fabre_v4_9p.pptx"
    prs.save(str(nine_path))
    return nine_path


def merge_with_spinner(nine_path: Path, merged_path: Path, tmp_dir: Path):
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


def _verify_and_repair_slide10_timing(pptx_path: Path, wheel_id: str | None, ptr_id: str | None):
    tmp_p = pptx_path.with_suffix(".timing_chk.pptx")
    with zipfile.ZipFile(pptx_path, "r") as zin:
        s10_xml = zin.read("ppt/slides/slide10.xml").decode("utf-8")
        has_inter = "interactiveSeq" in s10_xml
        has_rot = "animRot" in s10_xml
        if not (has_inter and has_rot):
            raise RuntimeError("第 10 页缺少原装 interactiveSeq 或 animRot 触发器！")
        spids_in_timing = set(re.findall(r'spid="(\d+)"', s10_xml[s10_xml.find("<p:timing"):]))
        print(f"[Slide10 Timing] interactiveSeq={has_inter}, animRot={has_rot}, wheel={wheel_id}, ptr={ptr_id}, spids={sorted(spids_in_timing)}")
        if wheel_id and ptr_id and (wheel_id not in spids_in_timing or ptr_id not in spids_in_timing):
            root = LET.fromstring(s10_xml.encode("utf-8"))
            ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
            timing = root.find(f"{{{ns_p}}}timing")
            if timing is not None:
                for cond in (
                    timing.findall(f".//{{{ns_p}}}stCondLst/{{{ns_p}}}cond/{{{ns_p}}}tgtEl/{{{ns_p}}}spTgt")
                    + timing.findall(f".//{{{ns_p}}}nextCondLst/{{{ns_p}}}cond/{{{ns_p}}}tgtEl/{{{ns_p}}}spTgt")
                ):
                    cond.set("spid", ptr_id)
                for tgt in timing.findall(f".//{{{ns_p}}}cBhvr/{{{ns_p}}}tgtEl/{{{ns_p}}}spTgt"):
                    tgt.set("spid", wheel_id)
                new_xml = LET.tostring(root, encoding="utf-8", xml_declaration=True)
                with zipfile.ZipFile(tmp_p, "w", zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = new_xml if item.filename == "ppt/slides/slide10.xml" else zin.read(item.filename)
                        zout.writestr(item, data)
                tmp_p.replace(pptx_path)


def customize_slide10_and_save(merged_path: Path, tmp_dir: Path, assets: dict[str, Path]):
    prs = pptx.Presentation(str(merged_path))
    s10 = prs.slides[9]
    set_slide_bg(s10, C_BG_PAPER)

    g_wheel = g_pointer = g_center = freeform_ring = None
    unused_shapes = []
    for sh in s10.shapes:
        if sh.name == "Group 10":
            g_wheel = sh
        elif sh.name == "Freeform: Shape 1195":
            freeform_ring = sh
        elif sh.name == "Group 1161":
            g_pointer = sh
        elif sh.name == "Group 70":
            g_center = sh
        else:
            unused_shapes.append(sh)

    for ex in unused_shapes:
        if ex.has_text_frame:
            for p in ex.text_frame.paragraphs:
                p.text = ""
                clear_paragraph_bullets(p)
        if hasattr(ex, "fill"):
            ex.fill.background()
        if hasattr(ex, "line"):
            set_no_line(ex)
        ex.left = Inches(0.05)
        ex.top = Inches(0.05)
        ex.width = Inches(0.05)
        ex.height = Inches(0.05)

    if freeform_ring is not None:
        freeform_ring.fill.background()
        set_no_line(freeform_ring)

    old_cx, old_cy = 4.350, 3.732
    new_cx, new_cy = 3.650, 4.180
    scale = 0.85
    for comp in (g_wheel, g_pointer, g_center):
        if comp is None:
            continue
        ox, oy, ow, oh = comp.left.inches, comp.top.inches, comp.width.inches, comp.height.inches
        comp.left = Inches(new_cx + (ox - old_cx) * scale)
        comp.top = Inches(new_cy + (oy - old_cy) * scale)
        comp.width = Inches(ow * scale)
        comp.height = Inches(oh * scale)

    # 6 个与前文及课本阅读材料精准匹配的昆虫扇区（20pt 正向水平大字）
    sector_colors = ["#264E3E", "#B57324", "#8F4A36", "#3E6B5C", "#6E533B", "#3A5D6E"]
    insect_names = ["圣甲虫", "夏蝉", "松毛虫", "小蜜蜂", "绿螳螂", "田野蟋蟀"]
    if g_wheel is not None:
        tb_idx = 0
        for sub in g_wheel.shapes:
            if sub.name == "Group 1198" and sub.shape_type == 6:
                for p_idx, wedge in enumerate(sub.shapes):
                    wedge.fill.solid()
                    wedge.fill.fore_color.rgb = rgb(sector_colors[p_idx % len(sector_colors)])
                    set_solid_line(wedge, C_CARD_WHITE, 1.5)
            elif sub.has_text_frame and tb_idx < len(insect_names):
                cx_t = sub.left.inches + sub.width.inches / 2.0
                cy_t = sub.top.inches + sub.height.inches / 2.0
                new_tw, new_th = 1.72, 0.56
                sub.left = Inches(cx_t - new_tw / 2.0)
                sub.top = Inches(cy_t - new_th / 2.0)
                sub.width = Inches(new_tw)
                sub.height = Inches(new_th)
                sub.rotation = 0
                for xfrm in sub._element.findall(f".//{qn('a:xfrm')}"):
                    if "rot" in xfrm.attrib:
                        del xfrm.attrib["rot"]
                fill_text_frame(
                    sub.text_frame,
                    [(insect_names[tb_idx], 20.0, C_CARD_WHITE, True, FONT_BODY)],
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0
                )
                tb_idx += 1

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

    s10_soft = prepare_s10_soft_bg(assets["s01_bg"], tmp_dir / "s10_soft_bg.jpg")
    bg_pic = s10.shapes.add_picture(str(s10_soft), Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H))
    bg_pic.name = "Slide10_Soft_Botanical_BG"

    disk_cx = (g_center.left.inches + g_center.width.inches / 2.0) if g_center is not None else new_cx
    disk_cy = (g_center.top.inches + g_center.height.inches / 2.0) if g_center is not None else new_cy
    base_d = 5.42
    base_disk = s10.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(disk_cx - base_d / 2.0), Inches(disk_cy - base_d / 2.0), Inches(base_d), Inches(base_d)
    )
    base_disk.name = "Wheel_Platter_Base"
    base_disk.fill.solid()
    base_disk.fill.fore_color.rgb = rgb(C_CARD_WHITE)
    set_solid_line(base_disk, "#D4B483", 1.75)
    clear_paragraph_bullets(base_disk.text_frame.paragraphs[0])

    spTree = s10.shapes._spTree
    spTree.remove(base_disk._element)
    spTree.remove(bg_pic._element)
    spTree.insert(2, bg_pic._element)
    spTree.insert(3, base_disk._element)

    add_clean_header(s10, 10, "挑一位昆虫朋友，聊聊你的阅读发现", title_pt=28.0)

    questions = [
        ("1. 法布尔用了怎样的观察或实验，揭开这位朋友的秘密？", 1.80),
        ("2. 书里哪一处动作描写，让你觉得这位昆虫朋友生动可亲？", 3.55),
        ("3. 如果在校园草地遇见它，怎样不打扰它做一次小观察？", 5.30),
    ]
    for q_idx, (q_txt, qy) in enumerate(questions):
        add_textbox(
            s10, 7.30, qy, 5.32, 1.25,
            [(q_txt, 20.0, C_TEXT_TITLE, False, FONT_BODY)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.38, name=f"S10_Q{q_idx+1}"
        )
        if q_idx < 2:
            line_y = qy + 1.48
            add_line(s10, 7.30, line_y, 12.60, line_y, color_hex=C_LINE_SAND, width_pt=0.75, name=f"S10_Rule_{q_idx+1}")

    s10.notes_slide.notes_text_frame.text = (
        "课堂讨论互动：老师点击转盘右侧指针按钮转动转盘，再次点击停止。"
        "转到哪位昆虫朋友，就请同学们从右边三道讨论题里选一题，结合本节课学到的观察方法与描写细节分享阅读发现。"
    )

    wheel_id = str(g_wheel.shape_id) if g_wheel else None
    ptr_id = str(g_pointer.shape_id) if g_pointer else None

    prs.save(str(OUT_PRIMARY))
    HumanDeckSurgeon._slim_unreferenced_media(OUT_PRIMARY)
    _verify_and_repair_slide10_timing(OUT_PRIMARY, wheel_id, ptr_id)

    # =========================================================================
    # 原生 <p:timing> 功能动画配置（9/10 页覆盖，90%！）
    # =========================================================================
    motion_plan = {
        1: {"transition": "fade", "dur_ms": 650},
        2: {
            "transition": "fade",
            "dur_ms": 650,
            "cascade": [
                {"shapes": ["Bio_1", "Bio_2", "Bio_3"], "preset": "float_up", "stagger_ms": 180, "dur": 480, "auto": True},
            ],
        },
        3: {
            "transition": "fade",
            "dur_ms": 650,
            "steps": [
                [{"shape": "Quote_Fabre", "preset": "float_up", "dur": 520, "trigger": "auto", "delay": 180}],
            ],
        },
        4: {
            "transition": "fade",
            "dur_ms": 650,
            "steps": [
                [
                    {"shape": "Bar_4Years", "preset": "wipe_ltr", "dur": 1200, "trigger": "auto", "delay": 350},
                    {"shape": "Burrow_Arc_Path", "preset": "wipe_ltr", "dur": 900, "trigger": "after", "delay": 200},
                    {"shape": "Cicada_Nymph", "preset": "arc_by", "dx": 1.38, "dy": -1.25, "arc_h": -0.35, "dur": 2200, "trigger": "with", "delay": 0},
                    {"shape": "Label_Emerge", "preset": "fade", "dur": 420, "trigger": "after", "delay": 0},
                    {"shape": "Stage_Exuvia", "preset": "zoom_in", "dur": 720, "trigger": "after", "delay": 150},
                    {"shape": "Stage_Adult", "preset": "float_up", "dur": 750, "trigger": "after", "delay": 150},
                    {"shape": "Bar_5Weeks", "preset": "zoom_in", "dur": 550, "trigger": "with", "delay": 0},
                ],
            ],
        },
        5: {
            "transition": "morph",
            "dur_ms": 1150,
            "steps": [
                [{"shape": "Cannon_Step1", "preset": "float_up", "dur": 480, "trigger": "click", "delay": 0}],
                [{"shape": "Cannon_Step2", "preset": "float_up", "dur": 520, "trigger": "click", "delay": 0}],
            ],
        },
        6: {
            "transition": "fade",
            "dur_ms": 650,
            "steps": [
                [
                    {"shape": "Original_Trail", "preset": "fade_out", "dur": 780, "trigger": "auto", "delay": 200},
                    {"shape": "Caterpillar_Ring", "preset": "spin", "deg": 360, "dur": 8000, "accel": 0, "decel": 0, "repeat": "indefinite", "trigger": "after", "delay": 0},
                ],
            ],
        },
        7: {
            "transition": "fade",
            "dur_ms": 650,
            "steps": [
                [
                    {"shape": "Circle_L", "preset": "move_by", "dx": 0.22, "dy": 0.0, "dur": 1150, "trigger": "auto", "delay": 420},
                    {"shape": "Circle_R", "preset": "move_by", "dx": -0.22, "dy": 0.0, "dur": 1150, "trigger": "with", "delay": 420},
                    {"shape": "Gap_Red", "preset": "fade", "dur": 450, "trigger": "after", "delay": 80},
                    {"shape": "Sq_TL", "preset": "move_by", "dx": 0.10, "dy": 0.10, "dur": 1150, "trigger": "after", "delay": 200},
                    {"shape": "Sq_TR", "preset": "move_by", "dx": -0.10, "dy": 0.10, "dur": 1150, "trigger": "with", "delay": 0},
                    {"shape": "Sq_BL", "preset": "move_by", "dx": 0.10, "dy": -0.10, "dur": 1150, "trigger": "with", "delay": 0},
                    {"shape": "Sq_BR", "preset": "move_by", "dx": -0.10, "dy": -0.10, "dur": 1150, "trigger": "with", "delay": 0},
                    {"shape": "Hex_L", "preset": "move_by", "dx": 0.22, "dy": 0.0, "dur": 1150, "trigger": "after", "delay": 200},
                    {"shape": "Hex_R", "preset": "move_by", "dx": -0.22, "dy": 0.0, "dur": 1150, "trigger": "with", "delay": 0},
                    {"shape": "Shared_Wall_HL", "preset": "fade", "dur": 500, "trigger": "after", "delay": 80},
                ],
            ],
        },
        8: {
            "transition": "morph",
            "dur_ms": 1150,
            "steps": [
                [
                    {"shape": "Wall_120_Guide", "preset": "zoom_in", "dur": 720, "trigger": "auto", "delay": 100},
                    {"shape": "Bee_Story_1", "preset": "float_up", "dur": 620, "trigger": "after", "delay": 160},
                    {"shape": "Bee_Story_2", "preset": "float_up", "dur": 620, "trigger": "after", "delay": 220},
                ],
            ],
        },
        9: {
            "transition": "fade",
            "dur_ms": 650,
            "steps": [
                [{"shape": "Fabre_Compare_2", "preset": "float_up", "dur": 520, "trigger": "click", "delay": 0}],
            ],
        },
        10: {"transition": "fade", "dur_ms": 650},
    }
    apply_motion_spec(OUT_PRIMARY, motion_plan, out_path=OUT_PRIMARY)

    shutil.copy2(OUT_PRIMARY, OUT_V4_COPY)
    shutil.copy2(OUT_PRIMARY, OUT_SAFE_COPY)
    try:
        shutil.copy2(OUT_PRIMARY, OUT_LEGACY_COPY)
    except (PermissionError, OSError) as exc:
        print(f"[WARN] 无法覆盖被占用的历史副本 {OUT_LEGACY_COPY.name}，已跳过：{exc}")


def main():
    if not OUT_PRIMARY.exists():
        raise FileNotFoundError(f"Source deck not found for image extraction: {OUT_PRIMARY}")
    tmp_dir = Path(tempfile.mkdtemp(prefix="fabre_v4_"))
    try:
        extract_dir = tmp_dir / "extracted_assets"
        assets = extract_verified_images(OUT_PRIMARY, extract_dir)
        svgs = render_scientific_svgs(extract_dir)
        nine_path = build_first_nine_slides(tmp_dir, assets, svgs)
        merged_path = tmp_dir / "fabre_v4_merged.pptx"
        merge_with_spinner(nine_path, merged_path, tmp_dir)
        customize_slide10_and_save(merged_path, tmp_dir, assets)
        for p in (OUT_PRIMARY, OUT_V4_COPY, OUT_SAFE_COPY, OUT_LEGACY_COPY):
            if p.exists():
                print(f"[BUILT v4] {p.name} ({p.stat().st_size / 1024:.1f} KB)")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
