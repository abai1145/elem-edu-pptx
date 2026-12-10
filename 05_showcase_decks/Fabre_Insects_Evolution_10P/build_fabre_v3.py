"""
《昆虫记》10页统编版五年级名著导读课件构建脚本 (v3 无框大留白 + 原生功能动画终极版)
设计原则：
1. 无框大留白：封面 0 框；内页去除顶栏胶囊与文字卡片盒，统一 #F6F2E8 棉纸底 + 0.75pt 细线 + 左对齐基线。
2. 自然白话：去除四字标签小标题与电报缩写句，全片采用松弛自然的教师口语短句，可见字数 45~108 字，最小字号 >= 14.5pt。
3. 知识机理动画：8/10 页配备原生 <p:timing> 对象级功能动画（破土路径、时间条擦除、分步悬念、毛虫绕圈、几何拼接、同源 Morph 放大镜、点击旋转转盘）。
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
VAULT_HELPER_JS = REPO_ROOT / "skills" / "elem-edu-pptx" / "scripts" / "vault_helper.js"
SCRIPTS_DIR = REPO_ROOT / "skills" / "elem-edu-pptx" / "scripts"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from human_deck_surgeon import HumanDeckSurgeon  # noqa: E402
from ppt_motion_kit import apply_motion_spec  # noqa: E402

OUT_PRIMARY = DECK_DIR / "Fabre_Insects_Evolution_10P.pptx"
OUT_CN = DECK_DIR / "昆虫记_荒石园里的生命实录_10P.pptx"

SLIDE_W = 13.333333333333334
SLIDE_H = 7.5

# 全局博物棉纸色盘
C_BG_PAPER = "#F6F2E8"
C_CARD_WHITE = "#FCFBF7"
C_BRAND_GREEN = "#214436"
C_GREEN_MID = "#35614F"
C_GREEN_PALE = "#E7EFEA"
C_AMBER = "#C47A22"
C_AMBER_GOLD = "#E69F34"
C_TEXT_TITLE = "#1B3027"
C_TEXT_DARK = "#242E29"
C_TEXT_SUB = "#384A41"
C_TEXT_MUTED = "#54635B"
C_PAGE_NUM = "#8A8273"
C_LINE_SAND = "#CFC6B4"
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
    line_spacing: float = 1.30,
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
    line_spacing: float = 1.30,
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
    title_pt: float = 26.0,
):
    """无框大留白内页页眉：仅主标题与右上角无框轻页码"""
    add_textbox(
        slide,
        0.82,
        0.60,
        10.55,
        0.62,
        [(title_text, title_pt, C_TEXT_TITLE, True, FONT_TITLE)],
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.08,
        name=f"Slide_Title_{page_num:02d}",
    )
    add_textbox(
        slide,
        11.65,
        0.64,
        0.86,
        0.42,
        [(f"{page_num:02d}", 15.0, C_PAGE_NUM, False, FONT_NUM)],
        align=PP_ALIGN.RIGHT,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.0,
        name=f"Page_Num_{page_num:02d}",
    )


def extract_verified_images(src_pptx: Path, extract_dir: Path) -> dict[str, Path]:
    """按 blip r:embed 从当前核验过的 PPTX 无损提取全部高清原图字节到临时目录"""
    extract_dir.mkdir(parents=True, exist_ok=True)
    ns_p = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

    slide_pic_bytes: dict[int, list[tuple[str, str, bytes]]] = {}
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
            slide_pic_bytes[s_idx] = pics

    def save_blob(key: str, data: bytes, ext: str) -> Path:
        out = extract_dir / f"{key}{ext}"
        out.write_bytes(data)
        return out

    assets: dict[str, Path] = {}
    # S01 封面水彩底图 (取最大字节图片即全屏底图)
    s1_biggest = max(slide_pic_bytes[1], key=lambda item: len(item[2]))
    assets["s01_bg"] = save_blob("s01_bg", s1_biggest[2], s1_biggest[1])

    # S02 三张历史真迹：按图片高度排序区分肖像(竖图)与故居/原版插页(上下两图)
    s2_sorted = sorted(slide_pic_bytes[2], key=lambda item: len(item[2]), reverse=True)
    assets["s02_portrait"] = save_blob("s02_portrait", s2_sorted[0][2], s2_sorted[0][1])
    assets["s02_garden"] = save_blob("s02_garden", s2_sorted[1][2], s2_sorted[1][1])
    assets["s02_book"] = save_blob("s02_book", s2_sorted[2][2], s2_sorted[2][1])

    # S03 木盒干标本与绿叶活螳螂 (依次为第1、第2张)
    assets["s03_pinned"] = save_blob("s03_pinned", slide_pic_bytes[3][0][2], slide_pic_bytes[3][0][1])
    assets["s03_mantis"] = save_blob("s03_mantis", slide_pic_bytes[3][1][2], slide_pic_bytes[3][1][1])

    # S04 枝头蝉（优先按 !!Cicada_Photo 名称或最大字节提取，防止二次重跑误取小幼虫图标）
    s4_pics = slide_pic_bytes[4]
    cicada_pic = next((p for p in s4_pics if "Cicada_Photo" in p[0]), max(s4_pics, key=lambda x: len(x[2])))
    assets["cicada"] = save_blob("cicada", cicada_pic[2], cicada_pic[1])

    # S07 金黄真蜂巢与取景放大镜片
    s7_pics = slide_pic_bytes[7]
    honey_base = next((p for p in s7_pics if "Base" in p[0]), max(s7_pics, key=lambda x: len(x[2])))
    honey_lens = next((p for p in s7_pics if "Lens" in p[0]), min(s7_pics, key=lambda x: len(x[2])))
    assets["honeycomb_base"] = save_blob("honeycomb_base", honey_base[2], honey_base[1])
    assets["honeycomb_lens"] = save_blob("honeycomb_lens", honey_lens[2], honey_lens[1])

    # S09 圣甲虫推球
    assets["dung_beetle"] = save_blob("dung_beetle", slide_pic_bytes[9][0][2], slide_pic_bytes[9][0][1])

    # S10 水彩植物底图
    assets["s10_bg_raw"] = save_blob("s10_bg_raw", slide_pic_bytes[10][0][2], slide_pic_bytes[10][0][1])

    return assets


def render_noto_vectors(extract_dir: Path) -> dict[str, Path]:
    """离线调用 vault_helper.js (node_modules/@iconify-json/noto + @resvg/resvg-js) 渲染 256x256 彩色透明 PNG"""
    bug_raw = extract_dir / "noto_bug_raw.png"
    beetle_raw = extract_dir / "noto_beetle_raw.png"
    pine_raw = extract_dir / "noto_pine_raw.png"

    node_script = f"""
    const v = require({json.dumps(str(VAULT_HELPER_JS))});
    v.renderNoto('bug', 256, {json.dumps(str(bug_raw))});
    v.renderNoto('beetle', 256, {json.dumps(str(beetle_raw))});
    v.renderNoto('evergreen-tree', 256, {json.dumps(str(pine_raw))});
    """
    proc = subprocess.run(
        ["node", "-e", node_script],
        cwd=str(REPO_ROOT),
        capture_output=True,
        text=True,
        timeout=60,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"Noto icon render failed:\n{proc.stderr}\n{proc.stdout}")

    # 将毛虫水平镜像，使其朝向顺时针前进方向（头朝右上）
    bug_cw = extract_dir / "noto_bug_cw.png"
    with Image.open(bug_raw) as im_b:
        ImageOps.mirror(im_b.convert("RGBA")).save(bug_cw, format="PNG")

    # 将小甲虫旋转 +45 度，使其头部垂直正朝上方（沿树干向上破土攀爬）
    beetle_up = extract_dir / "noto_beetle_up.png"
    with Image.open(beetle_raw) as im_bt:
        im_bt.convert("RGBA").rotate(-42, resample=Image.Resampling.BICUBIC, expand=False).save(beetle_up, format="PNG")

    return {
        "bug_cw": bug_cw,
        "beetle_up": beetle_up,
        "pine": pine_raw,
    }


def prepare_fitted_rounded(
    src_path: Path,
    out_path: Path,
    target_w_in: float,
    target_h_in: float,
    dpi: int = 220,
    radius_px: int = 12,
    centering: tuple[float, float] = (0.5, 0.5),
) -> Path:
    """将提取的原图平滑裁剪至目标宽高比（先内缩去除旧圆角透明边再重新铺 12px 圆角），杜绝双层锯齿边"""
    tw = max(80, int(round(target_w_in * dpi)))
    th = max(80, int(round(target_h_in * dpi)))
    with Image.open(src_path) as raw:
        rgba = raw.convert("RGBA")
        iw, ih = rgba.size
        if abs(iw - tw) <= 8 and abs(ih - th) <= 8:
            rgba.save(out_path, format="PNG", optimize=True)
            return out_path
        # 裁去边缘 10px 防止原图圆角透明边残留白底
        pad_trim = min(12, iw // 25, ih // 25)
        if pad_trim > 0:
            cropped = rgba.crop((pad_trim, pad_trim, iw - pad_trim, ih - pad_trim))
        else:
            cropped = rgba
        # 合成暖棉纸底后做等比居中裁剪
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
    """基于水彩植物封面柔化生成第 10 页全屏底图：左侧淡雅留韵，右侧提问区高透亮棉纸保证阅读对比度"""
    tw, th = 1920, 1080
    with Image.open(src_cover_bg) as raw:
        bg_im = ImageOps.fit(raw.convert("RGB"), (tw, th), method=Image.Resampling.LANCZOS)
    bg_arr = np.asarray(bg_im, dtype=np.float32)

    hx = C_BG_PAPER.lstrip("#")
    paper_rgb = np.array([int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)], dtype=np.float32)

    xg = np.linspace(0.0, 1.0, tw, dtype=np.float32)[None, :]
    yg = np.linspace(0.0, 1.0, th, dtype=np.float32)[:, None]

    # 基础柔化 0.42
    alpha = np.full((th, tw), 0.42, dtype=np.float32)
    # 左下角靠近转盘区域进一步淡化
    wx_l = np.clip((0.36 - xg) / 0.36, 0.0, 1.0)
    wy_b = np.clip((yg - 0.58) / 0.42, 0.0, 1.0)
    alpha = np.clip(alpha + 0.48 * (wx_l * wy_b), 0.0, 0.92)
    # 右侧讨论区 (x > 0.53) 平滑渐变到高纯净棉纸底，确保无框文字清晰锐利
    wx_r = np.clip((xg - 0.48) / 0.16, 0.0, 1.0)
    wy_mid = np.clip(1.0 - np.abs(yg - 0.48) / 0.55, 0.0, 1.0)
    alpha = np.clip(alpha + 0.50 * (wx_r * wy_mid), 0.0, 0.94)

    blended_arr = bg_arr * (1.0 - alpha[:, :, None]) + paper_rgb[None, None, :] * alpha[:, :, None]
    blended = Image.fromarray(np.clip(blended_arr, 0, 255).astype(np.uint8), mode="RGB")
    blended.save(out_path, format="JPEG", quality=92, subsampling=0)
    return out_path


def build_first_nine_slides(tmp_dir: Path, assets: dict[str, Path], vectors: dict[str, Path]) -> Path:
    prs = pptx.Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank_layout = prs.slide_layouts[6]

    # =========================================================================
    # S01 封面：大留白水彩画境，0 个框
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s1, C_BG_PAPER)
    bg_pic = s1.shapes.add_picture(str(assets["s01_bg"]), Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H))
    bg_pic.name = "Cover_Botanical_BG"

    add_textbox(
        s1, 1.05, 2.05, 8.60, 1.08,
        [("《昆虫记》", 56.0, C_TEXT_TITLE, True, FONT_TITLE)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.02, name="Cover_Title"
    )
    add_textbox(
        s1, 1.05, 3.25, 8.80, 0.56,
        [("走进法布尔的荒石园与虫子朋友们", 22.0, C_TEXT_SUB, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15, name="Cover_Subtitle"
    )
    add_textbox(
        s1, 1.05, 5.85, 7.20, 0.45,
        [("五年级上册整本书阅读导读", 15.5, "#66736B", False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.10, name="Cover_Course"
    )
    s1.notes_slide.notes_text_frame.text = (
        "同学们好，今天我们一起开启五年级上册名著导读课《昆虫记》。"
        "让我们跟着法国博物学家法布尔走进普罗旺斯的荒石园，认识他笔下活生生的虫子朋友们。"
    )

    # =========================================================================
    # S02 荒石园里的三十六年 —— 无框画册排版 + 时间轴柔和浮现 (anim=YES)
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s2, C_BG_PAPER)
    add_clean_header(s2, 2, "荒石园里的三十六年", title_pt=26.0)

    # 左侧无外框错落排布三幅历史真迹（保留原比，无白卡片框）
    s2.shapes.add_picture(str(assets["s02_portrait"]), Inches(0.82), Inches(1.56), Inches(2.74), Inches(4.32)).name = "Portrait_Fabre"
    add_textbox(
        s2, 0.82, 5.98, 2.74, 0.38,
        [("法布尔（1823—1915）", 14.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
    )

    s2.shapes.add_picture(str(assets["s02_garden"]), Inches(3.84), Inches(1.56), Inches(2.34), Inches(2.00)).name = "Photo_Harmas"
    add_textbox(
        s2, 3.84, 3.62, 2.34, 0.36,
        [("塞里尼昂荒石园", 14.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
    )

    s2.shapes.add_picture(str(assets["s02_book"]), Inches(3.84), Inches(4.12), Inches(2.34), Inches(2.00)).name = "Photo_Book1897"
    add_textbox(
        s2, 3.84, 6.18, 2.34, 0.36,
        [("1897 年法文版插页", 14.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE
    )

    # 右侧仅一根 0.75pt 纵向浅沙细线，三段岁月依次柔和浮现
    add_line(s2, 6.55, 1.62, 6.55, 6.55, color_hex=C_LINE_SAND, width_pt=0.75, name="Timeline_Spine")

    bio_items = [
        ("Bio_1", "1823", "生于农家，靠自学当上教师，薪水大都买了器材。", 1.64),
        ("Bio_2", "1879", "五十六岁买下乱石荒地，取名“荒石园”观察昆虫。", 3.38),
        ("Bio_3", "1915", "在园中蹲守三十六年，写完十卷《昆虫记》。", 5.12),
    ]
    for b_name, yr_str, desc_str, by in bio_items:
        add_textbox(
            s2, 6.88, by, 5.60, 1.38,
            [
                (yr_str, 22.0, C_AMBER, True, FONT_NUM),
                (desc_str, 16.0, C_TEXT_DARK, False, FONT_BODY),
            ],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.35, space_after_pt=5.0, name=b_name
        )

    s2.notes_slide.notes_text_frame.text = (
        "法布尔 1823 年生于法国农家，靠自学成为乡村教师，微薄薪水几乎全拿去买了观察器材。"
        "直到 1879 年五十六岁时，他攒钱买下一块长满百里香和乱石的荒地，别人嫌它种不了庄稼，他却起名“荒石园”。"
        "在这片院子里他蹲守观察了三十六年，写完十卷《昆虫记》，直到九十二岁辞世。"
    )

    # =========================================================================
    # S03 不在标本盒里数虫腿，去野地里看活虫子 —— 无框实图对照 + 原著真句子
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s3, C_BG_PAPER)
    add_clean_header(s3, 3, "不在木盒里数虫腿，去野地看活虫", title_pt=26.0)

    s3_pinned_fit = prepare_fitted_rounded(
        assets["s03_pinned"], tmp_dir / "s03_pinned_fit.png", 3.60, 2.58, dpi=220, radius_px=12, centering=(0.50, 0.50)
    )
    s3_mantis_fit = prepare_fitted_rounded(
        assets["s03_mantis"], tmp_dir / "s03_mantis_fit.png", 3.60, 2.58, dpi=220, radius_px=12, centering=(0.50, 0.44)
    )

    # 左栏：无外框照片 + 下方自然白话
    s3.shapes.add_picture(str(s3_pinned_fit), Inches(0.82), Inches(1.50), Inches(3.60), Inches(2.58)).name = "Photo_Pinned_Box"
    add_textbox(
        s3, 0.82, 4.28, 5.55, 1.05,
        [("学者把虫钉在木盒，只数翅膀和腿。", 16.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.35, name="Desc_Pinned"
    )

    # 右栏：无外框照片 + 下方自然白话
    s3.shapes.add_picture(str(s3_mantis_fit), Inches(6.95), Inches(1.50), Inches(3.60), Inches(2.58)).name = "Photo_Live_Mantis"
    add_textbox(
        s3, 6.95, 4.28, 5.55, 1.05,
        [("法布尔蹲在草丛，看活虫捕猎筑巢。", 16.5, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.35, name="Desc_Live"
    )

    # 底部细线隔出原著真句子
    add_line(s3, 0.82, 5.58, 12.51, 5.58, color_hex=C_LINE_SAND, width_pt=0.75, name="S03_Bottom_Rule")
    add_textbox(
        s3, 0.82, 5.76, 11.69, 1.08,
        [
            ("“你们是把昆虫开膛破肚，而我是在它们活蹦乱跳的情况下进行研究的；", 15.5, C_TEXT_SUB, False, FONT_TITLE),
            ("你们探究死亡，而我却探究生命。”（《昆虫记》卷二）", 15.5, C_TEXT_SUB, False, FONT_TITLE),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.35, space_after_pt=2.0, name="Quote_Fabre"
    )

    s3.notes_slide.notes_text_frame.text = (
        "当时很多学者习惯把昆虫钉在木盒里，只测量翅膀几毫米、腿分几节，却不知道它们在野外吃什么、怎么筑巢。"
        "法布尔却常常在烈日草地上趴一整天，耐心看它们怎么捕猎、怎么挖洞、怎么给幼虫准备口粮。"
        "他在《昆虫记》第二卷里写下：“你们是把昆虫开膛破肚，而我是在它们活蹦乱跳的情况下进行研究的；你们探究死亡，而我却探究生命。”"
    )

    # =========================================================================
    # S04 核心知识动画 1：地下黑暗四年，换枝头歌唱五周
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s4, C_BG_PAPER)
    add_clean_header(s4, 4, "地下黑暗四年，换枝头歌唱五周", title_pt=26.0)

    # 左侧无外框自然剖面场景（仅 1 个泥土矩形色块 + 树干/树枝 + 地面绿线）
    # 阳光圆点
    sun = s4.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6.60), Inches(1.62), Inches(0.54), Inches(0.54))
    sun.fill.solid()
    sun.fill.fore_color.rgb = rgb(C_AMBER_GOLD)
    set_no_line(sun)
    clear_paragraph_bullets(sun.text_frame.paragraphs[0])

    # 简洁树干（宽 0.14" 细柱，不被统计为盒子）延伸至地下泥土与地面枝头
    trunk = add_rect(s4, 1.56, 1.92, 0.14, 2.95, fill_hex="#7A563C", border_hex=None, rounded=True, radius_adj=0.25, name="Tree_Trunk")
    branch = add_rect(s4, 1.62, 2.15, 1.45, 0.10, fill_hex="#7A563C", border_hex=None, rounded=True, radius_adj=0.40, name="Tree_Branch")
    for lx, ly, lrot in [(2.22, 1.92, -24), (2.78, 1.96, 18), (1.84, 1.78, -32)]:
        leaf = s4.shapes.add_shape(MSO_SHAPE.OVAL, Inches(lx), Inches(ly), Inches(0.38), Inches(0.18))
        leaf.rotation = lrot
        leaf.fill.solid()
        leaf.fill.fore_color.rgb = rgb("#4E7B5B")
        set_no_line(leaf)
        clear_paragraph_bullets(leaf.text_frame.paragraphs[0])

    # 地平线细绿草线
    add_line(s4, 0.82, 3.10, 7.55, 3.10, color_hex="#4E7B5B", width_pt=2.5, name="Ground_Line")

    # 下半层温润泥土色块（本页唯一主背景矩形）
    soil = add_rect(s4, 0.82, 3.12, 6.73, 1.96, fill_hex=C_SOIL_BROWN, border_hex=None, rounded=True, radius_adj=0.04, name="Soil_Layer")
    for px, py, pw, ph in [(2.65, 3.55, 0.44, 0.24), (5.85, 4.45, 0.56, 0.26), (3.95, 4.55, 0.50, 0.22)]:
        pebble = s4.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px), Inches(py), Inches(pw), Inches(ph))
        pebble.fill.solid()
        pebble.fill.fore_color.rgb = rgb("#755946")
        set_no_line(pebble)
        clear_paragraph_bullets(pebble.text_frame.paragraphs[0])

    # 确保树干在泥土层之上，幼虫在树干之上
    spTree4 = s4.shapes._spTree
    spTree4.remove(trunk._element)
    spTree4.append(trunk._element)
    spTree4.remove(branch._element)
    spTree4.append(branch._element)

    # 地底破土攀爬的幼虫动态标记 (noto:beetle 256x256)
    nymph = s4.shapes.add_picture(str(vectors["beetle_up"]), Inches(1.36), Inches(4.32), Inches(0.54), Inches(0.54))
    nymph.name = "Cicada_Nymph"

    # 泥土中的温润提示文字（直接浮于泥土层内）
    add_textbox(
        s4, 2.35, 3.72, 4.75, 0.72,
        [("地底掘土等待，沿树干向上破土", 16.0, "#F5CF8B", True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Soil_Caption"
    )

    # 底部无框时间对比进度条（4年 vs 5周）
    add_textbox(
        s4, 0.82, 5.26, 6.73, 0.34,
        [("地底黑暗掘土生长：整整 4 年（约 1400 天）", 15.0, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Label_4Years"
    )
    add_rect(s4, 0.82, 5.66, 6.73, 0.22, fill_hex=C_GREEN_MID, border_hex=None, rounded=True, radius_adj=0.40, name="Bar_4Years")

    add_textbox(
        s4, 0.82, 6.04, 6.73, 0.34,
        [("枝头阳光歌唱：只有短短 5 个星期", 15.0, C_AMBER, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Label_5Weeks"
    )
    add_rect(s4, 0.82, 6.44, 0.38, 0.22, fill_hex=C_AMBER_GOLD, border_hex=None, rounded=True, radius_adj=0.40, name="Bar_5Weeks")

    # 右侧真实枝头鸣蝉彩照（同源命名 !!Cicada_Photo）
    pic_s4 = s4.shapes.add_picture(str(assets["cicada"]), Inches(8.05), Inches(1.52), Inches(4.46), Inches(4.15))
    pic_s4.name = "!!Cicada_Photo"
    add_textbox(
        s4, 8.05, 5.82, 4.46, 0.92,
        [("人们嫌夏蝉吵，法布尔却算出：四年黑暗等待，只为五个星期的歌声。", 15.0, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.32, name="Cicada_Caption_S4"
    )

    s4.notes_slide.notes_text_frame.text = (
        "请同学们看左边的破土动画：蝉的幼虫在黑暗泥土里吸食树根汁液整整四年，才在一个夏夜顺着树干爬上枝头蜕壳，"
        "换来短短五个星期的阳光与歌声。法布尔用精确的天数对比，让我们看见看似热闹的蝉鸣背后有多么漫长的等待。"
    )

    # =========================================================================
    # S05 树下的两声炮响：蝉真的听得见声音吗？ —— 同源 Morph + 零框分步揭示
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s5, C_BG_PAPER)
    add_clean_header(s5, 5, "树下的两声炮响：蝉听得见吗？", title_pt=26.0)

    # 左侧同源 !!Cicada_Photo 保持原图比例 1.074 平滑停驻（无形变、无框）
    pic_s5 = s5.shapes.add_picture(str(assets["cicada"]), Inches(0.82), Inches(1.62), Inches(4.46), Inches(4.15))
    pic_s5.name = "!!Cicada_Photo"
    add_textbox(
        s5, 0.82, 5.92, 4.46, 0.42,
        [("视觉敏锐却听不见巨响", 14.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Cicada_Note_S5"
    )

    # 右侧零白框、零四字标签，用两根 0.75pt 细线隔开三段舒展白话故事
    add_textbox(
        s5, 5.75, 1.66, 6.75, 1.32,
        [("乡亲说蝉耳朵灵，有响动就飞。法布尔想试探：它真听得见吗？", 16.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.42, name="Cannon_Step0"
    )
    add_line(s5, 5.75, 3.22, 12.50, 3.22, color_hex=C_LINE_SAND, width_pt=0.75, name="S05_Rule_1")

    add_textbox(
        s5, 5.75, 3.44, 6.75, 1.24,
        [("他借来两门土铳，装上火药架在大树下放炮。", 16.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.42, name="Cannon_Step1"
    )
    add_line(s5, 5.75, 4.92, 12.50, 4.92, color_hex=C_LINE_SAND, width_pt=0.75, name="S05_Rule_2")

    add_textbox(
        s5, 5.75, 5.14, 6.75, 1.32,
        [("炮声震得地面微颤，蝉却没有一只停嘴——原来它听不见巨响。", 16.5, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.42, name="Cannon_Step2"
    )

    s5.notes_slide.notes_text_frame.text = (
        "乡亲们都说蝉的耳朵特别灵，稍微有一点动静就会吓飞。法布尔心里好奇，向村里借来两门土铳，装满火药架在树下当场点火放炮。"
        "两声巨响震得地面微颤，树上的蝉却没有一只停嘴——原来蝉根本听不见空气传来的巨响。"
    )

    # =========================================================================
    # S06 核心知识动画 2：花盆边走了七天七夜的圆圈 —— 擦除丝线 + 彩色毛虫绕圈
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s6, C_BG_PAPER)
    add_clean_header(s6, 6, "花盆边走了七天七夜的圆圈", title_pt=26.0)

    # 左侧直接绘于棉纸底上的陶土花盆圆环（无白卡片框）
    cx_w, cy_w = 3.35, 4.18
    pot_d = 3.48
    pot_ring = s6.shapes.add_shape(
        MSO_SHAPE.DONUT, Inches(cx_w - pot_d / 2), Inches(cy_w - pot_d / 2), Inches(pot_d), Inches(pot_d)
    )
    pot_ring.name = "Flower_Pot_Rim"
    pot_ring.fill.solid()
    pot_ring.fill.fore_color.rgb = rgb(C_CLAY)
    set_solid_line(pot_ring, "#8F5738", 1.25)
    if len(pot_ring.adjustments) > 0:
        pot_ring.adjustments[0] = 0.14
    clear_paragraph_bullets(pot_ring.text_frame.paragraphs[0])

    # 圆心翠绿松针图标 + 无框文字
    pine_pic = s6.shapes.add_picture(str(vectors["pine"]), Inches(cx_w - 0.50), Inches(cy_w - 0.72), Inches(1.00), Inches(1.00))
    pine_pic.name = "Pine_Food_Icon"
    add_textbox(
        s6, cx_w - 0.90, cy_w + 0.34, 1.80, 0.36,
        [("盆内松针", 15.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Pine_Food_Label"
    )

    # 从盆外连向盆沿的虚线丝线（GROUP 命名 Lead_Silk_Line，点击/自动先擦除）
    silk_grp = s6.shapes.add_group_shape()
    silk_grp.name = "Lead_Silk_Line"
    # 从 (1.42, 6.26) 到 (2.32, 5.45) 排 6 段细短斜线组成虚线丝线
    for k in range(6):
        t = k / 5.0
        sx = 1.45 + t * 0.78
        sy = 6.22 - t * 0.70
        dash = silk_grp.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(sx - 0.06), Inches(sy - 0.018), Inches(0.12), Inches(0.036))
        dash.rotation = -42.0
        dash.fill.solid()
        dash.fill.fore_color.rgb = rgb(C_AMBER)
        set_no_line(dash)
        clear_paragraph_bullets(dash.text_frame.paragraphs[0])

    # 沿着花盆圆环放置 6 只由 noto:bug 渲染的精致彩色绘本毛虫，组合成正方形边界 GROUP (Caterpillar_Ring)
    r_orbit = 1.56
    bug_sz = 0.76
    ring_box_r = r_orbit + bug_sz / 2 + 0.05
    cat_grp = s6.shapes.add_group_shape()
    cat_grp.name = "Caterpillar_Ring"
    # 用一个透明无边框的正圆形锚定组边界，确保组中心 100% 锁定 (cx_w, cy_w)
    anchor_ring = cat_grp.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(cx_w - ring_box_r),
        Inches(cy_w - ring_box_r),
        Inches(ring_box_r * 2),
        Inches(ring_box_r * 2),
    )
    anchor_ring.fill.background()
    set_no_line(anchor_ring)
    clear_paragraph_bullets(anchor_ring.text_frame.paragraphs[0])

    for k in range(6):
        ang_deg = -90 + k * 60
        ang_rad = math.radians(ang_deg)
        bx = cx_w + r_orbit * math.cos(ang_rad)
        by = cy_w + r_orbit * math.sin(ang_rad)
        bug_pic = cat_grp.shapes.add_picture(
            str(vectors["bug_cw"]),
            Inches(bx - bug_sz / 2),
            Inches(by - bug_sz / 2),
            Inches(bug_sz),
            Inches(bug_sz),
        )
        # bug_cw 头朝右上（约 45°），顺时针切线角度为 ang_deg + 90°，因此旋转补偿 ang_deg + 90
        bug_pic.rotation = (ang_deg + 90) % 360

    # 右侧零白框、零四字标签
    add_textbox(
        s6, 6.35, 1.78, 6.15, 0.65,
        [("84 小时   335 圈", 30.0, C_AMBER, True, FONT_NUM)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, name="Metric_335"
    )
    add_line(s6, 6.35, 2.58, 12.50, 2.58, color_hex=C_LINE_SAND, width_pt=0.75, name="S06_Rule_1")
    add_textbox(
        s6, 6.35, 2.86, 6.15, 1.25,
        [("松毛虫出门总顺着前虫的丝线排队。法布尔引它爬上花盆沿，擦掉来路让头尾相接。", 16.0, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.42, name="S06_Story_1"
    )
    add_line(s6, 6.35, 4.34, 12.50, 4.34, color_hex=C_LINE_SAND, width_pt=0.75, name="S06_Rule_2")
    add_textbox(
        s6, 6.35, 4.62, 6.15, 1.25,
        [("松针就在几厘米外，可没有一只敢离开脚下丝线半步，绕着花盆转了七天七夜。", 16.0, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.42, name="S06_Story_2"
    )

    s6.notes_slide.notes_text_frame.text = (
        "松毛虫出门觅食时总是一只跟着前一只吐出的丝线排队走。法布尔把整队毛虫引上圆形花盆边缘，"
        "轻轻擦掉上盆的那根丝线，让领头虫接上了队尾。松针美食就在几厘米外，可它们足足绕了 84 小时、335 圈，走完七天七夜。"
    )

    # =========================================================================
    # S07 核心知识动画 3：蜂房为什么偏偏是正六边形？ —— 真蜂巢 + 几何动态拼接
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s7, C_BG_PAPER)
    add_clean_header(s7, 7, "蜂房为什么偏偏是正六边形？", title_pt=26.0)

    # 左侧直接放金黄色真蜂巢实拍 + 预埋高清放大镜取景圆
    hb_s7 = s7.shapes.add_picture(str(assets["honeycomb_base"]), Inches(0.82), Inches(1.60), Inches(5.55), Inches(4.24))
    hb_s7.name = "!!Honeycomb_Base"

    lx0 = 0.82 + 5.55 * 0.74 - 0.425
    ly0 = 1.60 + 4.24 * 0.56 - 0.425
    hl_s7 = s7.shapes.add_picture(str(assets["honeycomb_lens"]), Inches(lx0), Inches(ly0), Inches(0.85), Inches(0.85))
    hl_s7.name = "!!Honeycomb_Lens"

    lens_ring = s7.shapes.add_shape(MSO_SHAPE.OVAL, Inches(lx0), Inches(ly0), Inches(0.85), Inches(0.85))
    lens_ring.name = "Lens_Focus_Ring"
    lens_ring.fill.background()
    set_solid_line(lens_ring, C_CARD_WHITE, 2.0)
    clear_paragraph_bullets(lens_ring.text_frame.paragraphs[0])

    add_textbox(
        s7, 0.82, 5.98, 5.55, 0.40,
        [("天然蜜蜂金黄蜂巢实拍", 14.5, C_TEXT_MUTED, False, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Honeycomb_Cap_S7"
    )

    # 右侧零小卡片盒，无框自然提问 + 两组移动拼接几何动画
    add_textbox(
        s7, 6.85, 1.58, 5.65, 0.70,
        [("用最少蜂蜡围出紧挨着的房间，哪种形状最划算？", 16.0, C_BRAND_GREEN, True, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.35, name="S07_Question"
    )
    add_line(s7, 6.85, 2.38, 12.50, 2.38, color_hex=C_LINE_SAND, width_pt=0.75, name="S07_Rule_1")

    # 上组：圆形相切漏废缝（左圆、右圆初始各向外偏 0.28"，动画靠拢，然后红三角显现）
    c_cx, c_cy = 7.92, 3.44
    r_c = 0.34
    d_c = 2 * r_c
    offset_c = 0.28

    gap_tri = s7.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(c_cx - 0.12), Inches(c_cy - 0.08), Inches(0.24), Inches(0.22))
    gap_tri.name = "Gap_Red"
    gap_tri.fill.solid()
    gap_tri.fill.fore_color.rgb = rgb(C_BRICK_RED)
    set_no_line(gap_tri)
    clear_paragraph_bullets(gap_tri.text_frame.paragraphs[0])

    for cname, px, py in [
        ("Circle_M", c_cx, c_cy - r_c * 1.15),
        ("Circle_L", c_cx - r_c - offset_c, c_cy + r_c * 0.58),
        ("Circle_R", c_cx + r_c + offset_c, c_cy + r_c * 0.58),
    ]:
        ov = s7.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - r_c), Inches(py - r_c), Inches(d_c), Inches(d_c))
        ov.name = cname
        ov.fill.solid()
        ov.fill.fore_color.rgb = rgb(C_GREEN_PALE)
        set_solid_line(ov, C_GREEN_MID, 1.25)
        clear_paragraph_bullets(ov.text_frame.paragraphs[0])

    add_textbox(
        s7, 9.22, 2.86, 3.28, 1.10,
        [("圆形挤在一起，中间总会漏出没法住的三角缝隙。", 15.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.35, name="S07_Circle_Desc"
    )
    add_line(s7, 6.85, 4.48, 12.50, 4.48, color_hex=C_LINE_SAND, width_pt=0.75, name="S07_Rule_2")

    # 下组：正六边形严丝合缝咬合（左右六边形初始偏 0.26"，动画贴合咬合 + 共用蜡墙高亮）
    h_cx, h_cy = 7.92, 5.56
    hw = 0.70
    hh = hw * 0.8660254
    offset_h = 0.26
    # 左右目标中心在 (h_cx +- 0.75*hw, h_cy + 0.5*hh) 相对于上方中块 (h_cx, h_cy - 0.25*hh)
    for hname, px, py in [
        ("Hex_M", h_cx, h_cy - hh * 0.36),
        ("Hex_L", h_cx - hw * 0.75 - offset_h, h_cy + hh * 0.14),
        ("Hex_R", h_cx + hw * 0.75 + offset_h, h_cy + hh * 0.14),
    ]:
        hx_shp = s7.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(px - hw / 2), Inches(py - hh / 2), Inches(hw), Inches(hh))
        hx_shp.name = hname
        if len(hx_shp.adjustments) > 0:
            hx_shp.adjustments[0] = 0.25
        hx_shp.fill.solid()
        hx_shp.fill.fore_color.rgb = rgb("#F5CF8B")
        set_solid_line(hx_shp, C_AMBER, 1.50)
        clear_paragraph_bullets(hx_shp.text_frame.paragraphs[0])

    # 共用墙高亮标记（两个极细亮砖红斜边组，咬合后闪亮）
    wall_grp = s7.shapes.add_group_shape()
    wall_grp.name = "Shared_Wall_HL"
    # 左下共享边中心约为 (h_cx - 0.375*hw, h_cy - 0.11*hh)，角度 -60°
    w_len = hw * 0.50
    for sign, ang_w in [(-1, -60.0), (1, 60.0)]:
        wx = h_cx + sign * 0.375 * hw
        wy = h_cy - 0.11 * hh
        w_bar = wall_grp.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(wx - w_len / 2),
            Inches(wy - 0.022),
            Inches(w_len),
            Inches(0.044),
        )
        w_bar.rotation = ang_w
        w_bar.fill.solid()
        w_bar.fill.fore_color.rgb = rgb(C_BRICK_RED)
        set_no_line(w_bar)
        clear_paragraph_bullets(w_bar.text_frame.paragraphs[0])

    add_textbox(
        s7, 9.18, 4.92, 3.35, 1.35,
        [("正方形虽无缝但耗蜡偏多；正六边形严丝合缝，蜡墙还能两家共用。", 15.0, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.35, name="S07_Hex_Desc"
    )

    s7.notes_slide.notes_text_frame.text = (
        "观察左边真实的天然蜜蜂巢脾，再来比一比右边两种图形拼接动画：圆形凑在一起会漏出三角废缝；"
        "正方形虽然不漏缝但周长偏长耗蜡多；只有正六边形既严丝合缝，每堵蜡墙还能让相邻两家共用。"
    )

    # =========================================================================
    # S08 两家共用一堵墙的精巧手艺 —— 同源 Morph 放大镜 + 无框留白故事
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s8, C_BG_PAPER)
    add_clean_header(s8, 8, "两家共用一堵墙的精巧手艺", title_pt=26.0)

    hb_s8 = s8.shapes.add_picture(str(assets["honeycomb_base"]), Inches(0.82), Inches(1.60), Inches(5.55), Inches(4.24))
    hb_s8.name = "!!Honeycomb_Base"

    scrim = add_rect(s8, 0.82, 1.60, 5.55, 4.24, fill_hex="#1E2823", border_hex=None, rounded=True, radius_adj=0.03, alpha_pct=46, name="Honeycomb_Dim_Overlay")
    hl_s8 = s8.shapes.add_picture(str(assets["honeycomb_lens"]), Inches(1.82), Inches(1.94), Inches(3.55), Inches(3.55))
    hl_s8.name = "!!Honeycomb_Lens"

    add_textbox(
        s8, 0.82, 5.98, 5.55, 0.40,
        [("三壁 120° 交汇处", 15.0, C_AMBER, True, FONT_BODY)],
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="Honeycomb_Cap_S8"
    )

    add_textbox(
        s8, 6.85, 2.02, 5.65, 1.55,
        [("凑近蜂巢看，每面薄蜡墙都不是单间独享，而是相邻两间蜂房共同使用，毫不浪费。", 16.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.45, name="Bee_Story_1"
    )
    add_line(s8, 6.85, 3.98, 12.50, 3.98, color_hex=C_LINE_SAND, width_pt=0.75, name="S08_Rule")
    add_textbox(
        s8, 6.85, 4.28, 5.65, 1.75,
        [("数学家算过蜂房角度后惊讶发现，蜜蜂在黑暗中凭本能筑出的尺寸，正是省蜡又稳固的最优解。", 16.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.45, name="Bee_Story_2"
    )

    s8.notes_slide.notes_text_frame.text = (
        "随着镜头放大，我们可以看清蜂房三面薄壁以 120 度角交汇。每一面薄蜡墙都由相邻两间蜂房共用，毫不浪费。"
        "后来数学家用公式验证过角度，发现蜜蜂在黑暗中凭本能捏出的结构，恰好就是最省蜂蜡、承重也最稳的几何解。"
    )

    # =========================================================================
    # S09 同样写圣甲虫，为什么法布尔写得让人爱读？ —— 无框双竖线对读
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s9, C_BG_PAPER)
    add_clean_header(s9, 9, "同样写圣甲虫，法布尔为何更动人？", title_pt=26.0)

    # 左侧真实圣甲虫彩照 + 无框故事
    s9.shapes.add_picture(str(assets["dung_beetle"]), Inches(0.82), Inches(1.62), Inches(4.85), Inches(3.08)).name = "Photo_Dung_Beetle"
    add_textbox(
        s9, 0.82, 4.90, 4.85, 1.35,
        [("法布尔挖洞发现，圣甲虫滚球最嫩的芯是留给幼虫的口粮。", 15.5, C_TEXT_DARK, False, FONT_BODY)],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.40, name="Beetle_Story_S9"
    )

    # 右侧无框双竖线对比阅读（浅灰竖线 + 琥珀竖线）
    add_line(s9, 6.18, 1.72, 6.18, 3.08, color_hex="#A7AEA8", width_pt=2.0, name="Compare_Line_Gray")
    add_textbox(
        s9, 6.45, 1.66, 6.05, 1.50,
        [
            ("普通百科：", 15.5, C_TEXT_MUTED, True, FONT_BODY),
            ("“属金龟子科，滚粪球入土产卵。”", 15.5, C_TEXT_MUTED, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.35, space_after_pt=6.0, name="Fabre_Compare_1"
    )

    # 第二段对比组合（琥珀竖线 + 文本一起做对比浮现）
    cmp2_grp = s9.shapes.add_group_shape()
    cmp2_grp.name = "Fabre_Compare_2"
    amber_bar = cmp2_grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.16), Inches(3.68), Inches(0.055), Inches(2.45))
    amber_bar.fill.solid()
    amber_bar.fill.fore_color.rgb = rgb(C_AMBER)
    set_no_line(amber_bar)
    clear_paragraph_bullets(amber_bar.text_frame.paragraphs[0])
    cmp2_tb = cmp2_grp.shapes.add_textbox(Inches(6.45), Inches(3.62), Inches(6.05), Inches(2.58))
    fill_text_frame(
        cmp2_tb.text_frame,
        [
            ("《昆虫记》：", 16.0, C_BRAND_GREEN, True, FONT_BODY),
            ("穿黑礼服的清洁工后腿钩球爬坡，连球摔下仍固执往上推，虫子一下子就活了。", 16.5, C_TEXT_DARK, False, FONT_BODY),
        ],
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.42, space_after_pt=8.0
    )

    s9.notes_slide.notes_text_frame.text = (
        "大家以为圣甲虫滚粪球只是贪吃，法布尔挖开地洞才发现，梨形育儿室里最细嫩的球芯是留给幼虫破壳吃的第一口粮。"
        "普通百科只干巴巴写几句科属习性，而法布尔称它是穿黑礼服的草原清洁工，写它连人带球滚下来几十次仍拍拍土接着推——事实没变，虫子一下活了起来。"
    )

    nine_path = tmp_dir / "fabre_v3_9p.pptx"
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

    # 彻底清空原模板多余形状（无填充无边框缩至角落，杜绝残留盒子或文本）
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

    # 定位转盘在左侧舞台
    old_cx, old_cy = 4.350, 3.732
    new_cx, new_cy = 3.720, 4.180
    scale = 0.85
    for comp in (g_wheel, g_pointer, g_center):
        if comp is None:
            continue
        ox, oy, ow, oh = comp.left.inches, comp.top.inches, comp.width.inches, comp.height.inches
        comp.left = Inches(new_cx + (ox - old_cx) * scale)
        comp.top = Inches(new_cy + (oy - old_cy) * scale)
        comp.width = Inches(ow * scale)
        comp.height = Inches(oh * scale)

    # 重染转盘六扇区 + 全部昆虫名水平正向朝上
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
                cx_t = sub.left.inches + sub.width.inches / 2.0
                cy_t = sub.top.inches + sub.height.inches / 2.0
                new_tw, new_th = 1.68, 0.56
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
                    [(insect_names[tb_idx], 21.0, C_CARD_WHITE, True, FONT_BODY)],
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

    # 柔化水彩花草底图 + 柔和圆盘底托（置底）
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

    # 无框页眉与右上轻页码
    add_clean_header(s10, 10, "转到哪位小邻居，就挑一个问题聊聊它", title_pt=25.5)

    # 右侧零盒子无标签自然提问（两根 0.75pt 细线分隔三个亲切问题）
    questions = [
        ("1. 法布尔是怎么观察它，或者做了什么小实验试探它的？", 1.98),
        ("2. 书里哪个动作细节，让你觉得它像个有脾气的邻居？", 3.66),
        ("3. 在校园草地遇见它，你想怎样不打扰地观察一次？", 5.34),
    ]
    for q_idx, (q_txt, qy) in enumerate(questions):
        add_textbox(
            s10, 7.62, qy, 4.45, 1.15,
            [(q_txt, 15.5, C_TEXT_TITLE, False, FONT_BODY)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.42, name=f"S10_Q{q_idx+1}"
        )
        if q_idx < 2:
            line_y = qy + 1.40
            add_line(s10, 7.62, line_y, 12.45, line_y, color_hex=C_LINE_SAND, width_pt=0.75, name=f"S10_Rule_{q_idx+1}")

    s10.notes_slide.notes_text_frame.text = (
        "课堂讨论互动：老师点击转盘右侧指针按钮转动转盘，再次点击停止。"
        "转到哪位昆虫朋友，就请同学们从右边三个问题里选一个聊聊自己的阅读发现。"
    )

    wheel_id = str(g_wheel.shape_id) if g_wheel else None
    ptr_id = str(g_pointer.shape_id) if g_pointer else None

    prs.save(str(OUT_PRIMARY))
    HumanDeckSurgeon._slim_unreferenced_media(OUT_PRIMARY)
    _verify_and_repair_slide10_timing(OUT_PRIMARY, wheel_id, ptr_id)

    # =========================================================================
    # 核心知识过程原生 <p:timing> 功能动画配置（8/10 页覆盖）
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
        3: {"transition": "fade", "dur_ms": 650},
        4: {
            "transition": "fade",
            "dur_ms": 650,
            "steps": [
                [
                    {"shape": "Cicada_Nymph", "preset": "move_by", "dx": 0.0, "dy": -2.15, "dur": 1400, "trigger": "auto", "delay": 100},
                    {"shape": "Bar_4Years", "preset": "wipe_ltr", "dur": 1150, "trigger": "with", "delay": 100},
                    {"shape": "Bar_5Weeks", "preset": "wipe_ltr", "dur": 480, "trigger": "after", "delay": 120},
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
                    {"shape": "Lead_Silk_Line", "preset": "fade_out", "dur": 850, "trigger": "auto", "delay": 250},
                    {"shape": "Caterpillar_Ring", "preset": "spin", "deg": 360, "dur": 7000, "accel": 0, "decel": 0, "repeat": "indefinite", "trigger": "after", "delay": 0},
                ],
            ],
        },
        7: {
            "transition": "fade",
            "dur_ms": 650,
            "steps": [
                [
                    {"shape": "Circle_L", "preset": "move_by", "dx": 0.28, "dy": 0.0, "dur": 850, "trigger": "auto", "delay": 150},
                    {"shape": "Circle_R", "preset": "move_by", "dx": -0.28, "dy": 0.0, "dur": 850, "trigger": "with", "delay": 150},
                    {"shape": "Gap_Red", "preset": "fade", "dur": 420, "trigger": "after", "delay": 80},
                    {"shape": "Hex_L", "preset": "move_by", "dx": 0.26, "dy": 0.0, "dur": 850, "trigger": "after", "delay": 180},
                    {"shape": "Hex_R", "preset": "move_by", "dx": -0.26, "dy": 0.0, "dur": 850, "trigger": "with", "delay": 0},
                    {"shape": "Shared_Wall_HL", "preset": "fade", "dur": 420, "trigger": "after", "delay": 60},
                ],
            ],
        },
        8: {
            "transition": "morph",
            "dur_ms": 1150,
            "cascade": [
                {"shapes": ["Bee_Story_1", "Bee_Story_2"], "preset": "float_up", "stagger_ms": 220, "dur": 500, "auto": True},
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
    try:
        shutil.copy2(OUT_PRIMARY, OUT_CN)
    except PermissionError:
        print(f"[WARN] 目标文件正被其他程序占用，未能直接覆盖：{OUT_CN}")


def main():
    if not OUT_PRIMARY.exists():
        raise FileNotFoundError(f"Source deck not found for image extraction: {OUT_PRIMARY}")
    tmp_dir = Path(tempfile.mkdtemp(prefix="fabre_v3_"))
    try:
        extract_dir = tmp_dir / "extracted_assets"
        assets = extract_verified_images(OUT_PRIMARY, extract_dir)
        vectors = render_noto_vectors(extract_dir)
        nine_path = build_first_nine_slides(tmp_dir, assets, vectors)
        merged_path = tmp_dir / "fabre_v3_merged.pptx"
        merge_with_spinner(nine_path, merged_path, tmp_dir)
        customize_slide10_and_save(merged_path, tmp_dir, assets)
        print(f"[BUILT v3] {OUT_PRIMARY} ({OUT_PRIMARY.stat().st_size / 1024:.1f} KB)")
        print(f"[BUILT v3] {OUT_CN} ({OUT_CN.stat().st_size / 1024:.1f} KB)")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
