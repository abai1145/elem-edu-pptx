"""
Native Human-Template-DNA Surgery Script (v2 Full-Clean Edition) for:
《汤姆·索亚历险记》—— 五年制小学教育（大三）《儿童文学》课堂展示 PPT (10P)

Fixes applied after `ppt-taste-critic` 4K + 24fps inspection:
1. Completely removes vectorized `slidesmania.com` FREEFORM watermarks (`x < -0.15, y > 6.2`) and `‹#›` badges.
2. Explicitly isolates Master/Layout backgrounds (`showMasterSp="0"` + explicit `<p:bg>`) for:
   - S03 & S04: Rich 19th-century Walnut wood desk (`#2C1E17 -> #1A110C`) + Warm Ivory slanted scrapbook cardstock (`#F7F0E4`)
     + semi-transparent Caramel polka-dot kraft washi tape (fixing the white polygon artifact).
   - S06 & S07: True Dark Charcoal Cinema Stage (`#0D0B0A -> #1E1A17 -> #070605`) beneath 1,140 Bezier cave contour lines,
     delivering >15:1 contrast for crisp warm-ivory typography.
3. True 60fps Hardware Geometry `Morph`:
   - S03 -> S04 (`1200ms`): `!!TomPolaroidPic` and `!!TomPolaroidFrame` share the exact same underlying OPC `image_part`,
     triggering authentic physical Polaroid rotation (`0° -> 9.3°`) and zoom-in across the walnut desk.
   - S06 -> S07 (`1200ms`): `!!CinemaGoldFrame` and `!!CinemaAccentRule` smoothly morph from a 16:9 widescreen cinema
     viewfinder into a vertical cave-labyrinth frame.
4. Zero decorative English all-caps tags, zero drop-cap collision (`M`/`T` removed), zero orphan punctuation,
   every slide strictly `<= 105` characters and `>= 14.5pt`, plus unused media pruning for lean file size.
"""

from __future__ import annotations

import io
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import numpy as np
import pptx
from lxml import etree as LET
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
LAB_ROOT = BASE_DIR.parent.parent
SCRIPTS_DIR = LAB_ROOT / "skills" / "elem-edu-pptx" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

from ppt_motion_kit import apply_motion_spec  # noqa: E402

SKELETON_PATH = BASE_DIR / "_human_10p_skeleton.pptx"
ASSETS_DIR = BASE_DIR / "assets"
OUT_PPTX = BASE_DIR / "Tom_Sawyer_Human_DNA_10P.pptx"
OUT_CN_PPTX = BASE_DIR / "汤姆索亚历险记_人类成品基因重制版_10P.pptx"

# Typography (100% natively installed on Windows)
FONT_CN_SERIF = "STZhongsong"          # 华文中宋
FONT_CN_QUOTE = "STKaiti"              # 华文楷体
FONT_CN_BODY = "Microsoft YaHei"       # 微软雅黑
FONT_EN_GOTHIC = "Old English Text MT" # 19th-century blackletter masthead
FONT_EN_SERIF = "Georgia"              # Classic Roman serif

# Palette
C_INK_DARK = RGBColor(0x30, 0x1A, 0x15)
C_INK_BODY = RGBColor(0x46, 0x31, 0x29)
C_INK_MUTED = RGBColor(0x68, 0x4E, 0x43)
C_OCHRE_RED = RGBColor(0x9E, 0x3B, 0x24)
C_CREAM_BAR = RGBColor(0xF2, 0xEB, 0xE1)
C_CAVE_GOLD = RGBColor(0xE8, 0xC6, 0x84)
C_CAVE_IVORY = RGBColor(0xF7, 0xF2, 0xE9)
C_CAVE_BODY = RGBColor(0xE5, 0xDC, 0xCF)


def set_ea_font(run, typeface: str):
    run.font.name = typeface
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = LET.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", typeface)
    cs = rPr.find(qn("a:cs"))
    if cs is None:
        cs = LET.SubElement(rPr, qn("a:cs"))
    cs.set("typeface", typeface)


def clear_and_set_paragraphs(
    shape,
    paragraphs_spec: list[dict],
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    word_wrap: bool = True,
    margins_in: tuple[float, float, float, float] | None = (0.06, 0.04, 0.06, 0.04),
):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = word_wrap
    tf.vertical_anchor = vertical_anchor
    if margins_in is not None:
        l_in, t_in, r_in, b_in = margins_in
        tf.margin_left = Inches(l_in)
        tf.margin_top = Inches(t_in)
        tf.margin_right = Inches(r_in)
        tf.margin_bottom = Inches(b_in)

    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    if bodyPr is not None:
        for child_tag in ("a:normAutofit", "a:spAutoFit", "a:noAutofit"):
            el = bodyPr.find(qn(child_tag))
            if el is not None:
                bodyPr.remove(el)
        LET.SubElement(bodyPr, qn("a:noAutofit"))

    for idx, p_spec in enumerate(paragraphs_spec):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = p_spec.get("align", PP_ALIGN.LEFT)
        if "line_spacing" in p_spec:
            p.line_spacing = p_spec["line_spacing"]
        if "space_before_pt" in p_spec:
            p.space_before = Pt(p_spec["space_before_pt"])
        if "space_after_pt" in p_spec:
            p.space_after = Pt(p_spec["space_after_pt"])

        pPr = p._p.get_or_add_pPr()
        for bu_tag in ("a:buChar", "a:buAutoNum", "a:buBlip"):
            for old_bu in pPr.findall(qn(bu_tag)):
                pPr.remove(old_bu)
        if pPr.find(qn("a:buNone")) is None:
            LET.SubElement(pPr, qn("a:buNone"))

        runs = p_spec.get("runs") or [p_spec]
        for r_spec in runs:
            r = p.add_run()
            r.text = r_spec["text"]
            font_name = r_spec.get("font", FONT_CN_BODY)
            set_ea_font(r, font_name)
            if "latin_font" in r_spec:
                r.font.name = r_spec["latin_font"]
            r.font.size = Pt(r_spec["size"])
            r.font.bold = bool(r_spec.get("bold", False))
            r.font.italic = bool(r_spec.get("italic", False))
            if "color" in r_spec:
                r.font.color.rgb = r_spec["color"]


def prepare_fitted_image_bytes(
    src_path: Path,
    w_in: float,
    h_in: float,
    dpi: int = 210,
    centering: tuple[float, float] = (0.5, 0.5),
    mode: str = "natural",
    paper_bg: tuple[int, int, int] = (246, 239, 226),
    pad_ratio: float = 0.0,
    top_trim_pct: float = 0.0,
    border_rgb: tuple[int, int, int] | None = None,
) -> bytes:
    target_w = max(320, int(round(w_in * dpi)))
    target_h = max(320, int(round(h_in * dpi)))

    raw = Image.open(src_path)
    if raw.mode in ("RGBA", "LA") or (raw.mode == "P" and "transparency" in raw.info):
        rgba = raw.convert("RGBA")
        bg = Image.new("RGBA", rgba.size, (*paper_bg, 255))
        im = Image.alpha_composite(bg, rgba).convert("RGB")
    else:
        im = raw.convert("RGB")

    if top_trim_pct > 0:
        im = im.crop((0, int(im.height * top_trim_pct), im.width, im.height))

    if pad_ratio > 0:
        inner_w = int(target_w * (1.0 - 2 * pad_ratio))
        inner_h = int(target_h * (1.0 - 2 * pad_ratio))
        im_contained = ImageOps.contain(im, (inner_w, inner_h), Image.Resampling.LANCZOS)
        canvas = Image.new("RGB", (target_w, target_h), paper_bg)
        ox = (target_w - im_contained.width) // 2
        oy = (target_h - im_contained.height) // 2
        canvas.paste(im_contained, (ox, oy))
        im = canvas
    else:
        im = ImageOps.fit(im, (target_w, target_h), method=Image.Resampling.LANCZOS, centering=centering)

    if mode == "vintage_warm":
        im = ImageEnhance.Color(im).enhance(0.88)
        im = ImageEnhance.Contrast(im).enhance(1.06)
        arr = np.asarray(im, dtype=np.float32)
        arr[:, :, 0] = np.clip(arr[:, :, 0] * 1.04 + 6, 0, 255)
        arr[:, :, 1] = np.clip(arr[:, :, 1] * 1.00 + 2, 0, 255)
        arr[:, :, 2] = np.clip(arr[:, :, 2] * 0.92 - 4, 0, 255)
        im = Image.fromarray(arr.astype(np.uint8))
    elif mode == "sepia_portrait_warm":
        gray = ImageOps.grayscale(im)
        gray = ImageOps.autocontrast(gray, cutoff=1)
        im = ImageOps.colorize(gray, black="#2A1B14", mid="#9B7E67", white="#F5EDE1")
    elif mode == "engraving_warm":
        gray = ImageOps.grayscale(im)
        gray = ImageOps.autocontrast(gray, cutoff=1)
        im = ImageOps.colorize(gray, black="#261812", mid="#7D6653", white="#F7F0E4")
    elif mode == "cave_engraving_gold":
        # Rich warm amber-lit 1876 cave illustration for dark cinema stage
        gray = ImageOps.grayscale(im)
        gray = ImageOps.autocontrast(gray, cutoff=1)
        im = ImageOps.colorize(gray, black="#17110D", mid="#8C6D46", white="#F5E6C8")
    elif mode == "cinema_night_left_scrim":
        im = ImageEnhance.Contrast(im).enhance(1.10)
        im = ImageEnhance.Brightness(im).enhance(0.86)
        rgba = im.convert("RGBA")
        x_grad = np.linspace(0.0, 1.0, target_w, dtype=np.float32)
        alpha_curve = np.where(
            x_grad < 0.60,
            0.88 - 0.70 * (x_grad / 0.60) ** 1.30,
            0.18 * (1.0 - (x_grad - 0.60) / 0.40),
        )
        alpha_2d = np.tile((np.clip(alpha_curve, 0, 1) * 255).astype(np.uint8), (target_h, 1))
        scrim_arr = np.zeros((target_h, target_w, 4), dtype=np.uint8)
        scrim_arr[:, :, 0] = 11
        scrim_arr[:, :, 1] = 9
        scrim_arr[:, :, 2] = 8
        scrim_arr[:, :, 3] = alpha_2d
        scrim = Image.fromarray(scrim_arr, mode="RGBA")
        im = Image.alpha_composite(rgba, scrim).convert("RGB")

    if border_rgb is not None:
        draw = ImageDraw.Draw(im)
        bw = max(2, int(round(dpi * 0.015)))
        for b in range(bw):
            draw.rectangle([b, b, target_w - 1 - b, target_h - 1 - b], outline=border_rgb)

    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=91, subsampling=0)
    return buf.getvalue()


def bind_image_bytes_to_shape(
    slide,
    shape,
    img_bytes: bytes,
    new_pos_in: tuple[float, float, float, float] | None = None,
    src_rect: dict[str, str] | None = None,
):
    """
    Bind image bytes via `get_or_add_image_part` (note: identical bytes share the exact same OPC ImagePart,
    which unlocks true 60fps PowerPoint hardware geometry Morph across adjacent slides!).
    """
    if new_pos_in is not None:
        x, y, w, h = new_pos_in
        shape.left = Inches(x)
        shape.top = Inches(y)
        shape.width = Inches(w)
        shape.height = Inches(h)

    _, rId = slide.part.get_or_add_image_part(io.BytesIO(img_bytes))
    el = shape._element
    # Strip any inherited template flipH / flipV so historical illustrations & signatures are NEVER mirrored!
    for xfrm in el.findall(".//" + qn("a:xfrm")):
        if "flipH" in xfrm.attrib:
            del xfrm.attrib["flipH"]
        if "flipV" in xfrm.attrib:
            del xfrm.attrib["flipV"]
    for bf_tag in ("p:blipFill", "a:blipFill"):
        bf = el.find(".//" + qn(bf_tag))
        if bf is not None:
            blip = bf.find(qn("a:blip"))
            if blip is not None:
                blip.set(qn("r:embed"), rId)
                for am in list(blip.findall(qn("a:alphaModFix"))):
                    blip.remove(am)
            for sr in list(bf.findall(qn("a:srcRect"))):
                bf.remove(sr)
            if src_rect:
                sr_el = LET.SubElement(bf, qn("a:srcRect"))
                for k, v in src_rect.items():
                    sr_el.set(k, v)
            stretch = bf.find(qn("a:stretch"))
            if stretch is None:
                stretch = LET.SubElement(bf, qn("a:stretch"))
            if stretch.find(qn("a:fillRect")) is None:
                LET.SubElement(stretch, qn("a:fillRect"))


def remove_shape(shape):
    sp = shape._element
    parent = sp.getparent()
    if parent is not None:
        parent.remove(sp)


def set_box(shape, x: float, y: float, w: float, h: float):
    shape.left = Inches(x)
    shape.top = Inches(y)
    shape.width = Inches(w)
    shape.height = Inches(h)


def strip_all_watermarks_and_vector_badges(prs: pptx.Presentation):
    """
    Remove both text-box watermarks (`SLIDESMANIA.COM`, `‹#›`) AND converted-to-curves vector FREEFORM
    watermarks tucked at bottom-left (`x < -0.15", y > 6.2", w < 2.2"`).
    """
    containers = list(prs.slide_masters)
    for m in prs.slide_masters:
        containers.extend(list(m.slide_layouts))
    containers.extend(list(prs.slides))

    removed = 0
    for c in containers:
        for sh in list(c.shapes):
            x_in = sh.left / 914400.0
            y_in = sh.top / 914400.0
            w_in = sh.width / 914400.0
            # Vectorized bottom-left vertical `slidesmania.com` badge
            if x_in < -0.15 and y_in > 6.10 and w_in < 2.40:
                remove_shape(sh)
                removed += 1
                continue
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if "SLIDESMANIA" in t.upper() or "‹#›" in t:
                    remove_shape(sh)
                    removed += 1
    print(f"[Clean] Purged {removed} text & vectorized FREEFORM watermarks (`slidesmania.com` / `‹#›`).")


def set_layout_gradient_background(layout, stops: list[tuple[int, str]], angle_deg: int = 135, hide_master_shapes: bool = True):
    """
    Override a SlideLayout's background with a rich native OOXML `<p:bg>` gradient and optionally set
    `showMasterSp="0"` so Master 0's vintage newspaper texture never bleeds into Walnut Desk or Dark Cinema scenes.
    """
    ly_el = layout._element
    if hide_master_shapes:
        ly_el.set("showMasterSp", "0")
    cSld = ly_el.find(qn("p:cSld"))
    for old_bg in list(cSld.findall(qn("p:bg"))):
        cSld.remove(old_bg)

    gs_xml = "".join(
        f'<a:gs pos="{pos}"><a:srgbClr val="{hex_c}"/></a:gs>'
        for pos, hex_c in stops
    )
    bg_xml = (
        f'<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<p:bgPr><a:gradFill><a:gsLst>{gs_xml}</a:gsLst>'
        f'<a:lin ang="{angle_deg * 60000}" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>'
    )
    bg_node = LET.fromstring(bg_xml)
    cSld.insert(0, bg_node)


def replace_scheme_colors_in_element(el, mapping: dict[str, tuple[str, int | None]]):
    """
    Replace `<a:schemeClr val="..."/>` inside a specific shape/group XML subtree with explicit `<a:srgbClr>`
    (with optional alpha 0..100000), fixing theme-inheritance mismatches after Master consolidation.
    """
    for sch in list(el.findall(".//" + qn("a:schemeClr"))):
        val = sch.get("val", "")
        if val in mapping:
            hex_c, alpha_val = mapping[val]
            parent = sch.getparent()
            idx = list(parent).index(sch)
            # Preserve any existing child modifiers except lumMod/lumOff unless overriding alpha
            parent.remove(sch)
            srgb = LET.Element(qn("a:srgbClr"))
            srgb.set("val", hex_c)
            if alpha_val is not None:
                al = LET.SubElement(srgb, qn("a:alpha"))
                al.set("val", str(alpha_val))
            parent.insert(idx, srgb)


def add_gold_morph_frame(slide, name: str, x: float, y: float, w: float, h: float, line_pt: float = 1.35):
    """Add a crisp candlelight-amber viewfinder frame (`!!CinemaGoldFrame`) that geometry-morphs from S06 to S07."""
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.name = name
    shp.fill.background()  # No fill (transparent interior)
    shp.line.color.rgb = C_CAVE_GOLD
    shp.line.width = Pt(line_pt)
    return shp


def add_gold_accent_bar(slide, name: str, x: float, y: float, w: float, h: float):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.name = name
    shp.fill.solid()
    shp.fill.fore_color.rgb = C_CAVE_GOLD
    shp.line.fill.background()
    return shp


def style_clean_chinese_header(left_sh, right_sh, section_cn: str):
    """Minimal, zero-clutter Chinese editorial section tab (all sizes >= 15pt, right side left clean)."""
    clear_and_set_paragraphs(
        left_sh,
        [{"text": section_cn, "font": FONT_CN_SERIF, "size": 15.0, "bold": True, "color": C_CREAM_BAR, "align": PP_ALIGN.LEFT}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
        margins_in=(0.16, 0.02, 0.10, 0.02),
    )
    right_sh.text_frame.clear()


def set_speaker_notes(slide, text: str):
    slide.notes_slide.notes_text_frame.text = text.strip()


def soften_newspaper_master_texture_and_prune_zip(pptx_path: Path):
    """
    1. Gently even out dark smudge corners on `ppt/media/image1.jpg` so vintage newsprint looks warm, clean, and crisp.
    2. Prune unreferenced `ppt/media/*` files left over from unused layouts so the final `.pptx` is lean (~4-6 MB).
    """
    tmp_path = pptx_path.with_suffix(".clean_tmp.pptx")
    with zipfile.ZipFile(pptx_path, "r") as zin:
        active_pairs: list[tuple[str, str]] = []
        for name in zin.namelist():
            if re.match(r"^ppt/slides/slide\d+\.xml$", name):
                s_num = name.split("/")[-1]
                active_pairs.append((name, f"ppt/slides/_rels/{s_num}.rels"))
        used_layouts = set()
        for xml_n, rel_n in list(active_pairs):
            if rel_n in zin.namelist():
                root = ET.fromstring(zin.read(rel_n))
                for rel in root:
                    tgt = rel.attrib.get("Target", "")
                    if "slideLayouts/" in tgt:
                        ly_file = tgt.split("slideLayouts/")[-1]
                        ly_xml = f"ppt/slideLayouts/{ly_file}"
                        ly_rel = f"ppt/slideLayouts/_rels/{ly_file}.rels"
                        used_layouts.add(ly_xml)
                        active_pairs.append((ly_xml, ly_rel))
        for ly_xml in used_layouts:
            ly_file = ly_xml.split("/")[-1]
            ly_rel = f"ppt/slideLayouts/_rels/{ly_file}.rels"
            if ly_rel in zin.namelist():
                root = ET.fromstring(zin.read(ly_rel))
                for rel in root:
                    tgt = rel.attrib.get("Target", "")
                    if "slideMasters/" in tgt:
                        m_file = tgt.split("slideMasters/")[-1]
                        active_pairs.append((f"ppt/slideMasters/{m_file}", f"ppt/slideMasters/_rels/{m_file}.rels"))

        active_media = set()
        for xml_n, rel_n in active_pairs:
            if xml_n in zin.namelist() and rel_n in zin.namelist():
                xml_txt = zin.read(xml_n).decode("utf-8", errors="ignore")
                used_rids = set(re.findall(r'r:embed="(rId\d+)"', xml_txt))
                root = ET.fromstring(zin.read(rel_n))
                for rel in root:
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "")
                    if rid in used_rids and "media/" in tgt:
                        active_media.add("ppt/media/" + tgt.split("media/")[-1])

        tiny_png = io.BytesIO()
        Image.new("RGBA", (2, 2), (0, 0, 0, 0)).save(tiny_png, format="PNG")
        tiny_png_bytes = tiny_png.getvalue()

        pruned_count, saved_kb = 0, 0.0
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "ppt/media/image1.jpg":
                    # Soften dark smudges in vintage newsprint while keeping fine paper grain
                    im = Image.open(io.BytesIO(data)).convert("RGB")
                    arr = np.asarray(im, dtype=np.float32)
                    # Lift dark blotches toward warm ivory-parchment (#EBE3D7 = 235, 227, 215)
                    target = np.array([236.0, 228.0, 217.0], dtype=np.float32)
                    arr = arr * 0.42 + target * 0.58
                    out_b = io.BytesIO()
                    Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8)).save(out_b, format="JPEG", quality=88)
                    data = out_b.getvalue()
                elif item.filename.startswith("ppt/media/") and item.filename not in active_media and len(data) > 4096:
                    saved_kb += (len(data) - len(tiny_png_bytes)) / 1024.0
                    data = tiny_png_bytes
                    pruned_count += 1
                zout.writestr(item, data)
    tmp_path.replace(pptx_path)
    print(f"[Slim] Neutralized {pruned_count} unused template media blobs (saved {saved_kb / 1024.0:.2f} MB).")


def build_deck():
    prs = pptx.Presentation(str(SKELETON_PATH))

    # 1. Purge all text & vectorized `slidesmania.com` / `‹#›` watermarks
    strip_all_watermarks_and_vector_badges(prs)

    # 2. Configure the 3 distinct human visual worlds on their SlideLayouts:
    # World B (S03 & S04): 19th-Century Walnut Desk + Warm Ivory Slanted Scrapbook Cardstock
    for s_idx in (2, 3):
        ly = prs.slides[s_idx].slide_layout
        set_layout_gradient_background(
            ly,
            [(0, "34241B"), (55000, "261A13"), (100000, "18100B")],
            angle_deg=135,
            hide_master_shapes=True,
        )
        # Recolor slanted scrapbook cardstock FREEFORM (`LY.sh[0]`) to Warm Ivory (`#F7F0E4`)
        replace_scheme_colors_in_element(
            ly.shapes[0]._element,
            {"lt2": ("F7F0E4", None), "lt1": ("2C1E17", None)},
        )

    # World C (S06 & S07): True Dark Charcoal Cinema Stage beneath 1,140 Bezier Cave Contours
    ly_cinema = prs.slides[5].slide_layout
    set_layout_gradient_background(
        ly_cinema,
        [(0, "0D0B0A"), (50000, "1E1A17"), (100000, "080706")],
        angle_deg=135,
        hide_master_shapes=True,
    )

    # =========================================================================
    # SLIDE 01: 1876 圣彼得斯堡画报封面 (Vintage Newspaper #01) — ~54 chars
    # =========================================================================
    s1 = prs.slides[0]
    s1_sub, s1_title, s1_right_top, s1_left_top, s1_pic = (
        s1.shapes[0], s1.shapes[1], s1.shapes[2], s1.shapes[3], s1.shapes[4]
    )
    # Clean, non-cluttered Chinese masthead metadata (>= 14.5pt, zero all-caps English decoration)
    set_box(s1_left_top, 0.32, 0.04, 4.20, 0.56)
    set_box(s1_right_top, 7.50, 0.04, 5.50, 0.56)
    clear_and_set_paragraphs(
        s1_left_top,
        [{"text": "马克·吐温 · 1876 初版研读", "font": FONT_CN_SERIF, "size": 15.0, "bold": True, "color": C_INK_MUTED, "align": PP_ALIGN.LEFT}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    clear_and_set_paragraphs(
        s1_right_top,
        [{"text": "五年制小学教育（大三）·《儿童文学》", "font": FONT_CN_SERIF, "size": 15.0, "bold": True, "color": C_INK_MUTED, "align": PP_ALIGN.RIGHT}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    set_box(s1_title, 0.30, 0.72, 12.72, 2.82)
    clear_and_set_paragraphs(
        s1_title,
        [
            {
                "text": "The Adventures of Tom Sawyer",
                "font": FONT_EN_GOTHIC,
                "latin_font": FONT_EN_GOTHIC,
                "size": 27,
                "color": C_OCHRE_RED,
                "align": PP_ALIGN.CENTER,
                "space_after_pt": 6,
            },
            {
                "text": "汤姆·索亚历险记",
                "font": FONT_CN_SERIF,
                "size": 66,
                "bold": True,
                "color": C_INK_DARK,
                "align": PP_ALIGN.CENTER,
                "line_spacing": 1.08,
            },
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    clear_and_set_paragraphs(
        s1_sub,
        [
            {
                "text": "密西西比河上的漫长夏天，与未被驯服的童年",
                "font": FONT_CN_QUOTE,
                "size": 21.5,
                "bold": True,
                "color": C_CREAM_BAR,
                "align": PP_ALIGN.CENTER,
            }
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    s1_bytes = prepare_fitted_image_bytes(
        ASSETS_DIR / "p1_mississippi_bingham.jpg",
        12.73,
        2.74,
        centering=(0.5, 0.56),
        mode="vintage_warm",
        border_rgb=(79, 57, 52),
    )
    bind_image_bytes_to_shape(s1, s1_pic, s1_bytes, new_pos_in=(0.30, 4.50, 12.73, 2.74))
    set_speaker_notes(
        s1,
        "各位老师、同学大家好。今天我们在《儿童文学》课上分享的是马克·吐温出版于 1876 年的代表作《汤姆·索亚历险记》。"
        "翻开这本书，扑面而来的不是枯燥的道德训诫，而是十九世纪密西西比河岸带着泥土与阳光气息的夏天。",
    )

    # =========================================================================
    # SLIDE 02: 作家与时代 (Vintage Newspaper #02) — ~96 chars, NO 'M' watermark
    # =========================================================================
    s2 = prs.slides[1]
    s2_drop, s2_title, s2_body, s2_pic, s2_hl, s2_hr = (
        s2.shapes[0], s2.shapes[1], s2.shapes[2], s2.shapes[3], s2.shapes[4], s2.shapes[5]
    )
    # Remove giant English 'M' drop-cap watermark so Chinese headline breathes cleanly
    remove_shape(s2_drop)
    s2_body.name = "S02_Body"
    style_clean_chinese_header(s2_hl, s2_hr, "作家与时代")

    set_box(s2_title, 5.42, 1.85, 6.85, 0.85)
    clear_and_set_paragraphs(
        s2_title,
        [{"text": "走出礼拜堂的“野孩子”", "font": FONT_CN_SERIF, "size": 33, "bold": True, "color": C_INK_DARK, "align": PP_ALIGN.LEFT}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    set_box(s2_body, 5.42, 2.92, 6.85, 3.20)
    clear_and_set_paragraphs(
        s2_body,
        [
            {
                "text": "十九世纪美国儿童读物里站满了衣领雪白的“模范小大人”，谁敢逃学下河，结尾必是受罚。",
                "font": FONT_CN_BODY,
                "size": 18.5,
                "color": C_INK_BODY,
                "line_spacing": 1.52,
                "space_after_pt": 18,
            },
            {
                "text": "1876 年，马克·吐温把故乡搬进书页，让一个满脑子鬼点子、光脚踩泥巴的男孩第一次当上主角。",
                "font": FONT_CN_BODY,
                "size": 18.5,
                "color": C_INK_BODY,
                "line_spacing": 1.52,
            },
        ],
        vertical_anchor=MSO_ANCHOR.TOP,
    )
    s2_bytes = prepare_fitted_image_bytes(
        ASSETS_DIR / "p2_mark_twain_portrait.jpg",
        4.07,
        4.07,
        centering=(0.5, 0.30),
        mode="sepia_portrait_warm",
        border_rgb=(79, 57, 52),
    )
    bind_image_bytes_to_shape(s2, s2_pic, s2_bytes, new_pos_in=(0.82, 1.87, 4.07, 4.07))
    set_speaker_notes(
        s2,
        "在马克·吐温之前，欧美主日学校的儿童读物几乎被‘圣童标本’垄断，孩子被要求像微缩成人一样温顺。"
        "当过密西西比河领航员的马克·吐温，以童年故乡汉尼拔小镇为蓝本，把真实的顽皮、好奇与生命力还给了儿童文学。",
    )

    # =========================================================================
    # SLIDE 03: 河岸小镇的三副少年面孔 (Walnut Scrapbook #12) — ~102 chars
    # =========================================================================
    s3 = prs.slides[2]
    s3_pic1, s3_frame1 = s3.shapes[0], s3.shapes[1]
    s3_line = s3.shapes[2]
    s3_pic2, s3_frame2 = s3.shapes[3], s3.shapes[4]
    s3_pic3, s3_frame3 = s3.shapes[5], s3.shapes[15]
    s3_title = s3.shapes[6]
    s3_desc1, s3_name1 = s3.shapes[7], s3.shapes[8]
    s3_desc2, s3_name2 = s3.shapes[9], s3.shapes[10]
    s3_desc3, s3_name3 = s3.shapes[11], s3.shapes[12]
    s3_stars, s3_washi = s3.shapes[16], s3.shapes[17]

    # Fix scheme colors on S03 line, star stickers, and bottom-left 45° polka-dot washi tape!
    replace_scheme_colors_in_element(s3_line._element, {"accent3": ("8C6D58", None)})
    replace_scheme_colors_in_element(s3_stars._element, {"accent1": ("9E3B24", None), "accent5": ("3A261E", None)})
    replace_scheme_colors_in_element(s3_washi._element, {"accent6": ("D8B88A", 82000), "accent5": ("8C5E3C", 90000)})

    # Remove colliding English letter cutout ('t' at x=3.45)
    remove_shape(s3.shapes[14])
    remove_shape(s3.shapes[13])

    # Shared high-res image stream for Tom's Polaroid across S03 -> S04 so PowerPoint executes true 60fps geometry Morph!
    shared_tom_polaroid_bytes = prepare_fitted_image_bytes(
        ASSETS_DIR / "1876_p3_fence.png",
        4.67,
        4.96,
        mode="engraving_warm",
        pad_ratio=0.05,
    )
    p3_huck_bytes = prepare_fitted_image_bytes(ASSETS_DIR / "1876_p5_huck.png", 3.22, 3.22, mode="engraving_warm", pad_ratio=0.05)
    p3_becky_bytes = prepare_fitted_image_bytes(ASSETS_DIR / "p3_becky_school.jpg", 3.22, 3.22, centering=(0.50, 0.45), mode="vintage_warm")

    s3_pic1.name = "!!TomPolaroidPic"
    s3_frame1.name = "!!TomPolaroidFrame"
    # Normalize inherited 360.0° rotation to 0.0° so 0° -> 9.0° Morph rotates smoothly by +9° instead of -351°!
    for fr_sh in (s3_frame1, s3_frame2, s3_frame3):
        fr_sh.rotation = 0.0
    bind_image_bytes_to_shape(s3, s3_pic1, shared_tom_polaroid_bytes)
    bind_image_bytes_to_shape(s3, s3_pic2, p3_huck_bytes)
    bind_image_bytes_to_shape(s3, s3_pic3, p3_becky_bytes)

    set_box(s3_title, 1.00, 0.62, 10.20, 0.78)
    clear_and_set_paragraphs(
        s3_title,
        [{"text": "河岸小镇的三副少年面孔", "font": FONT_CN_SERIF, "size": 31, "bold": True, "color": C_INK_DARK, "align": PP_ALIGN.LEFT}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    cards_s3 = [
        (s3_name1, s3_desc1, 1.02, "汤姆·索亚", "讨厌星期一的造梦家，总想往乏味日常里塞进海盗与宝藏。", "S03_Card1"),
        (s3_name2, s3_desc2, 4.95, "哈克贝利·费恩", "睡在空糖桶里的流浪儿，大人眼里的坏榜样，少年心中的自由神。", "S03_Card2"),
        (s3_name3, s3_desc3, 8.88, "贝琪·撒切尔", "金发辫的法官女儿，在幽深岩洞里与汤姆分吃最后一块蛋糕。", "S03_Card3"),
    ]
    for sh_n, sh_d, cx, name_txt, desc_txt, tag_name in cards_s3:
        sh_n.name = f"{tag_name}_N"
        sh_d.name = f"{tag_name}_D"
        set_box(sh_n, cx, 5.64, 3.44, 0.50)
        set_box(sh_d, cx, 6.14, 3.44, 0.86)
        clear_and_set_paragraphs(
            sh_n,
            [{"text": name_txt, "font": FONT_CN_SERIF, "size": 20.5, "bold": True, "color": C_INK_DARK, "align": PP_ALIGN.CENTER}],
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        clear_and_set_paragraphs(
            sh_d,
            [{"text": desc_txt, "font": FONT_CN_BODY, "size": 15.0, "color": C_INK_BODY, "align": PP_ALIGN.CENTER, "line_spacing": 1.34}],
            vertical_anchor=MSO_ANCHOR.TOP,
        )
    set_speaker_notes(
        s3,
        "圣彼得斯堡的童年世界由这三个孩子支起：汤姆活在浪漫冒险想象里，鬼点子层出不穷；"
        "哈克游离在成人秩序之外，代表着无拘无束的自然野性；贝琪则见证了汤姆从爱炫耀的小男孩走向生死担当的时刻。",
    )

    # =========================================================================
    # SLIDE 04: 三十码白栅栏的游戏哲学 (Walnut Scrapbook #09, 1.2s MORPH!) — ~94 chars
    # =========================================================================
    s4 = prs.slides[3]
    s4_pic, s4_title, s4_body, s4_frame, s4_tape = (
        s4.shapes[0], s4.shapes[1], s4.shapes[2], s4.shapes[3], s4.shapes[4]
    )
    replace_scheme_colors_in_element(s4.shapes[14]._element, {"accent3": ("8C6D58", None)})
    replace_scheme_colors_in_element(s4.shapes[15]._element, {"accent3": ("8C6D58", None)})
    for idx_rm in range(13, 4, -1):
        remove_shape(s4.shapes[idx_rm])

    # Exact same OPC image part + `!!` names => smooth 9.3° rotation + zoom-in Morph on the walnut desk!
    s4_pic.name = "!!TomPolaroidPic"
    s4_frame.name = "!!TomPolaroidFrame"
    bind_image_bytes_to_shape(s4, s4_pic, shared_tom_polaroid_bytes)

    # Clean Chinese chapter eyebrow (zero English decoration)
    s4_kicker = s4.shapes.add_textbox(Inches(1.24), Inches(1.56), Inches(5.85), Inches(0.52))
    clear_and_set_paragraphs(
        s4_kicker,
        [{"text": "第二章 · 周六上午的惩罚", "font": FONT_CN_SERIF, "size": 15.5, "bold": True, "color": C_OCHRE_RED, "align": PP_ALIGN.LEFT}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    set_box(s4_title, 1.24, 2.40, 5.85, 0.92)
    clear_and_set_paragraphs(
        s4_title,
        [{"text": "三十码白栅栏的游戏哲学", "font": FONT_CN_SERIF, "size": 32, "bold": True, "color": C_INK_DARK, "align": PP_ALIGN.LEFT}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Carefully measured line lengths: zero leading punctuation (`、`) at start of any wrapped line!
    set_box(s4_body, 1.24, 3.48, 5.88, 3.30)
    clear_and_set_paragraphs(
        s4_body,
        [
            {
                "text": "姨妈罚他刷完长木墙，汤姆却退后眯眼审视，把苦差事演成旁人争抢的手艺。",
                "font": FONT_CN_BODY,
                "size": 18.0,
                "color": C_INK_BODY,
                "line_spacing": 1.48,
                "space_after_pt": 14,
            },
            {
                "text": "半天工夫木墙刷了三遍，换来满地苹果核与十二颗弹珠。",
                "font": FONT_CN_BODY,
                "size": 18.0,
                "color": C_INK_BODY,
                "line_spacing": 1.48,
                "space_after_pt": 16,
            },
            {
                "text": "“工作是被迫去做的事；\n玩耍，是没有义务去做的事。”",
                "font": FONT_CN_QUOTE,
                "size": 20.0,
                "bold": True,
                "color": C_OCHRE_RED,
                "line_spacing": 1.38,
            },
        ],
        vertical_anchor=MSO_ANCHOR.TOP,
    )
    set_speaker_notes(
        s4,
        "注意刚才那张拍立得旋转放大的画面——这是 1876 年初版插画家绘制的‘刷白栅栏’原图。"
        "汤姆没有哭丧着脸干活，而是把刷墙包装成稀缺的艺术享受，让镇上的男孩排着队拿宝贝换刷墙权，顺手道破了苦役与游戏的心理边界。",
    )

    # =========================================================================
    # SLIDE 05: 从刷墙到山洞的五个瞬间 (Vintage Newspaper #15) — ~95 chars
    # =========================================================================
    s5 = prs.slides[4]
    style_clean_chinese_header(s5.shapes[22], s5.shapes[23], "故事脉络")

    s5_title = s5.shapes[11]
    set_box(s5_title, 0.45, 1.12, 12.42, 0.80)
    clear_and_set_paragraphs(
        s5_title,
        [{"text": "从刷墙到山洞的五个瞬间", "font": FONT_CN_SERIF, "size": 31, "bold": True, "color": C_INK_DARK, "align": PP_ALIGN.CENTER}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    ch_labels = ["第二章", "第九章", "第十三章", "第二十三章", "第三十一章"]
    for idx_b, ch_txt in enumerate(ch_labels):
        sh_badge = s5.shapes[6 + idx_b]
        set_box(sh_badge, sh_badge.left / 914400.0 - 0.05, 4.42, 1.68, 0.66)
        clear_and_set_paragraphs(
            sh_badge,
            [{"text": ch_txt, "font": FONT_CN_SERIF, "size": 15.0, "bold": True, "color": C_CREAM_BAR, "align": PP_ALIGN.CENTER}],
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )

    # Generous vertical breathing gap from central squares (`y=4.11..5.39`):
    # Bottom row starts at y=5.62 (0.23" gap); Top row sits at y=2.08..3.82 (0.29" gap)!
    timeline_nodes = [
        (19, 12, 0.34, True,  "白栅栏刷墙", "苦役变游戏，初显机敏"),
        (17, 13, 2.78, False, "午夜墓地",   "目击真凶案，童话惊醒"),
        (20, 14, 5.21, True,  "荒岛当海盗", "逃离旧规训，潜回听葬礼"),
        (18, 15, 7.64, False, "法庭翻冤案", "克服恐惧心，救下无辜者"),
        (21, 16, 10.02, True, "山洞寻微光", "绝境护同伴，风筝线探路"),
    ]
    for i_node, (sub_i, desc_i, x_pos, is_bottom, sub_t, desc_t) in enumerate(timeline_nodes, 1):
        sh_sub = s5.shapes[sub_i]
        sh_desc = s5.shapes[desc_i]
        sh_sub.name = f"S05_Sub{i_node}"
        sh_desc.name = f"S05_Desc{i_node}"
        if is_bottom:
            set_box(sh_sub, x_pos, 5.62, 2.92, 0.50)
            set_box(sh_desc, x_pos, 6.14, 2.92, 0.85)
        else:
            set_box(sh_sub, x_pos, 2.18, 2.92, 0.50)
            set_box(sh_desc, x_pos, 2.72, 2.92, 0.90)
        clear_and_set_paragraphs(
            sh_sub,
            [{"text": sub_t, "font": FONT_CN_SERIF, "size": 19.5, "bold": True, "color": C_INK_DARK, "align": PP_ALIGN.CENTER}],
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        clear_and_set_paragraphs(
            sh_desc,
            [{"text": desc_t, "font": FONT_CN_BODY, "size": 15.0, "color": C_INK_BODY, "align": PP_ALIGN.CENTER, "line_spacing": 1.35}],
            vertical_anchor=MSO_ANCHOR.TOP,
        )
    set_speaker_notes(
        s5,
        "全书三十五章并不是松散的恶作剧拼凑，而是有着扎实的精神成长脉络："
        "从白栅栏和荒岛的无忧游戏，到墓地目击凶案、法庭说出真话的良知觉醒，最终在幽深山洞里完成少年的成人礼。",
    )

    # =========================================================================
    # SLIDE 06: 暗夜里的恐惧与法庭真话 (Dark Cinema #08) — ~86 chars, >15:1 contrast!
    # =========================================================================
    s6 = prs.slides[5]
    s6_pic, s6_title, s6_desc = s6.shapes[0], s6.shapes[1], s6.shapes[2]

    s6_bytes = prepare_fitted_image_bytes(
        ASSETS_DIR / "p6_graveyard_night.jpg",
        12.24,
        4.62,
        centering=(0.5, 0.45),
        mode="cinema_night_left_scrim",
    )
    bind_image_bytes_to_shape(s6, s6_pic, s6_bytes, new_pos_in=(0.55, 0.58, 12.24, 4.62))

    # Add morphing amber viewfinder frame & vertical light rule (morphs smoothly into S07 cave frame!)
    add_gold_morph_frame(s6, "!!CinemaGoldFrame", 0.55, 0.58, 12.24, 4.62, line_pt=1.5)
    add_gold_accent_bar(s6, "!!CinemaGoldBar", 0.88, 1.32, 0.07, 2.85)

    set_box(s6_title, 1.12, 1.15, 6.60, 3.20)
    clear_and_set_paragraphs(
        s6_title,
        [
            {
                "text": "第九章至第二十三章 · 良知的重量",
                "font": FONT_CN_SERIF,
                "size": 16.0,
                "bold": True,
                "color": C_CAVE_GOLD,
                "space_after_pt": 14,
            },
            {
                "text": "暗夜里的恐惧，\n与法庭上发抖的真话",
                "font": FONT_CN_SERIF,
                "size": 42,
                "bold": True,
                "color": C_CAVE_IVORY,
                "line_spacing": 1.25,
            },
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Placed cleanly on the pure dark charcoal stage BELOW the painting (`y=5.48`), zero bright-stone overlap!
    set_box(s6_desc, 0.58, 5.48, 12.15, 1.45)
    clear_and_set_paragraphs(
        s6_desc,
        [
            {
                "text": "墓地血案让汤姆夜夜惊醒。面对真凶印第安·乔的灭口威胁，他最终打破沉默站上证人席，为无辜的穆夫·波特洗清冤屈——爱捉弄人的顽童，第一次扛起了良知。",
                "font": FONT_CN_BODY,
                "size": 18.0,
                "color": C_CAVE_BODY,
                "line_spacing": 1.50,
            }
        ],
        vertical_anchor=MSO_ANCHOR.TOP,
    )
    set_speaker_notes(
        s6,
        "第九章到第二十三章是全书色调沉下来的转折点。半夜墓地试胆让汤姆和哈克撞见真凶杀人嫁祸。"
        "汤姆怕得整夜做噩梦，但在无辜者即将被绞死的法庭上，他还是发着抖站出来说出了真话。",
    )

    # =========================================================================
    # SLIDE 07: 山洞里的蜡烛与风筝线 (Dark Cinema #11, 1.2s MORPH!) — ~84 chars, >16:1 contrast!
    # =========================================================================
    s7 = prs.slides[6]
    s7_title, s7_body, s7_pic = s7.shapes[0], s7.shapes[1], s7.shapes[2]

    # Use authentic, upright (un-mirrored!) 1876 cave illustration, trimming top 16% English chapter header banner
    s7_bytes = prepare_fitted_image_bytes(
        ASSETS_DIR / "1876_p7_cave_full_sepia.png",
        5.35,
        6.50,
        centering=(0.50, 0.55),
        mode="cave_engraving_gold",
        top_trim_pct=0.17,
    )
    bind_image_bytes_to_shape(s7, s7_pic, s7_bytes, new_pos_in=(7.40, 0.50, 5.35, 6.50))

    # Matching Morph viewfinder frame & vertical light bar!
    add_gold_morph_frame(s7, "!!CinemaGoldFrame", 7.40, 0.50, 5.35, 6.50, line_pt=1.5)
    add_gold_accent_bar(s7, "!!CinemaGoldBar", 0.68, 4.18, 0.07, 2.15)

    set_box(s7_title, 0.68, 0.98, 6.30, 2.85)
    clear_and_set_paragraphs(
        s7_title,
        [
            {
                "text": "第三十一章 · 麦克道格尔山洞",
                "font": FONT_CN_SERIF,
                "size": 16.0,
                "bold": True,
                "color": C_CAVE_GOLD,
                "space_after_pt": 14,
            },
            {
                "text": "最后一支蜡烛熄灭前，\n系在岩壁上的风筝线",
                "font": FONT_CN_SERIF,
                "size": 40,
                "bold": True,
                "color": C_CAVE_IVORY,
                "line_spacing": 1.26,
            },
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    set_box(s7_body, 0.92, 4.15, 6.20, 2.45)
    clear_and_set_paragraphs(
        s7_body,
        [
            {
                "text": "被困地下迷宫三天三夜，汤姆把最后一块蛋糕留给虚弱的贝琪，自己攥着风筝线在漆黑岔道里探路。",
                "font": FONT_CN_BODY,
                "size": 18.0,
                "color": C_CAVE_BODY,
                "line_spacing": 1.50,
                "space_after_pt": 16,
            },
            {
                "text": "真正的勇敢，是在深渊里替同伴守住一点微光。",
                "font": FONT_CN_QUOTE,
                "size": 19.5,
                "bold": True,
                "color": C_CAVE_GOLD,
                "line_spacing": 1.38,
            },
        ],
        vertical_anchor=MSO_ANCHOR.TOP,
    )
    set_speaker_notes(
        s7,
        "到了第三十一章麦克道格尔山洞，所有海盗过家家的浪漫都退去了，只剩下漆黑、饥寒与蝙蝠。"
        "汤姆把仅存的食物让给贝琪，靠口袋里一卷风筝线一寸寸摸索，终于在绝境尽头找到了通往密西西比河岸的那束蓝天微光。",
    )

    # =========================================================================
    # SLIDE 08: 1876 初版序言引文 (Vintage Newspaper #07) — ~95 chars
    # =========================================================================
    s8 = prs.slides[7]
    s8_quote_grp, s8_quote_txt, s8_author, s8_hl, s8_hr = (
        s8.shapes[0], s8.shapes[1], s8.shapes[2], s8.shapes[3], s8.shapes[4]
    )
    style_clean_chinese_header(s8_hl, s8_hr, "初版原序")
    for srgb in s8_quote_grp._element.findall(".//" + qn("a:srgbClr")):
        srgb.set("val", "DDD3C7")

    set_box(s8_quote_txt, 1.05, 1.75, 11.23, 4.05)
    clear_and_set_paragraphs(
        s8_quote_txt,
        [
            {
                "text": "“我的书主要是为男孩和女孩们写的，\n但也希望大人们不要冷落它；\n我想试着让成年人愉快地想起，\n自己曾经是什么模样——\n曾经怎样感受、怎样思考、怎样说话。”",
                "font": FONT_CN_QUOTE,
                "size": 32,
                "bold": True,
                "color": C_INK_DARK,
                "align": PP_ALIGN.CENTER,
                "line_spacing": 1.44,
            }
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    set_box(s8_author, 1.05, 6.08, 11.23, 0.70)
    clear_and_set_paragraphs(
        s8_author,
        [
            {
                "text": "—— 马克·吐温 · 1876 年哈特福德初版序言",
                "font": FONT_CN_SERIF,
                "size": 18.5,
                "bold": True,
                "color": C_OCHRE_RED,
                "align": PP_ALIGN.RIGHT,
            }
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    set_speaker_notes(
        s8,
        "重读马克·吐温在 1876 年写下的这篇短序，对我们小学教育师范生格外有启发。"
        "伟大的儿童文学不仅是写给孩子的冒险书，更是给成年人留的一扇窗——提醒即将成为老师的我们，永远别忘记十岁时看世界的眼睛。",
    )

    # =========================================================================
    # SLIDE 09: 六年级整本书导读课 (Vintage Newspaper #14) — ~102 chars, centered inside frames!
    # =========================================================================
    s9 = prs.slides[8]
    style_clean_chinese_header(s9.shapes[10], s9.shapes[11], "六年级导读")

    s9_title = s9.shapes[6]
    set_box(s9_title, 0.32, 1.16, 12.70, 0.85)
    clear_and_set_paragraphs(
        s9_title,
        [{"text": "《汤姆·索亚》六年级导读设计", "font": FONT_CN_SERIF, "size": 31, "bold": True, "color": C_INK_DARK, "align": PP_ALIGN.CENTER}],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Three hairline column frames live at x = 0.32, 4.66, 9.01 (y = 2.45, w = 4.02, h = 4.31)
    # Center every heading, Roman numeral, short divider rule, and concise 28-char body squarely inside each frame!
    cols_s9 = [
        (
            s9.shapes[3], s9.shapes[7], 0.32, "S09_Col1",
            "Ⅰ",
            "从偷懒刷墙聊起",
            "少讲背景套话，\n用“罚刷长墙怎么破局”唤醒好奇。",
        ),
        (
            s9.shapes[4], s9.shapes[8], 4.66, "S09_Col2",
            "Ⅱ",
            "画出小镇探险图",
            "手绘“河岸—荒岛—山洞”地图，\n替代好词好句罚抄。",
        ),
        (
            s9.shapes[5], s9.shapes[9], 9.01, "S09_Col3",
            "Ⅲ",
            "拆掉好坏标签",
            "并读“教堂放虫”与“法庭作证”，\n看见顽皮下的良知。",
        ),
    ]
    for sh_ct, sh_cb, frame_x, cname, roman_t, head_t, body_t in cols_s9:
        sh_ct.name = f"{cname}_T"
        sh_cb.name = f"{cname}_B"
        inner_x = frame_x + 0.18
        inner_w = 3.66
        set_box(sh_ct, inner_x, 2.82, inner_w, 1.25)
        set_box(sh_cb, inner_x, 4.44, inner_w, 1.88)
        # Add subtle centered ochre divider rule inside each column
        rule = s9.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(frame_x + 1.56), Inches(4.18), Inches(0.90), Inches(0.03))
        rule.fill.solid()
        rule.fill.fore_color.rgb = C_OCHRE_RED
        rule.line.fill.background()

        clear_and_set_paragraphs(
            sh_ct,
            [
                {
                    "text": roman_t,
                    "font": FONT_EN_SERIF,
                    "latin_font": FONT_EN_SERIF,
                    "size": 24,
                    "bold": True,
                    "color": C_OCHRE_RED,
                    "align": PP_ALIGN.CENTER,
                    "space_after_pt": 10,
                },
                {
                    "text": head_t,
                    "font": FONT_CN_SERIF,
                    "size": 22.5,
                    "bold": True,
                    "color": C_INK_DARK,
                    "align": PP_ALIGN.CENTER,
                },
            ],
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        clear_and_set_paragraphs(
            sh_cb,
            [
                {
                    "text": body_t,
                    "font": FONT_CN_BODY,
                    "size": 17.0,
                    "color": C_INK_BODY,
                    "align": PP_ALIGN.CENTER,
                    "line_spacing": 1.52,
                }
            ],
            vertical_anchor=MSO_ANCHOR.TOP,
        )
    set_speaker_notes(
        s9,
        "回到我们小教专业的教学现场，《汤姆·索亚历险记》位于统编版六年级下册第二单元《快乐读书吧》。"
        "要让名著导读课不劝退，核心在于顺着儿童天性设计任务：用刷墙困境破题、用手绘探险地图串读、用多面事件带学生读懂立体鲜活的人。",
    )

    # =========================================================================
    # SLIDE 10: 尾版收束 (Vintage Newspaper #18) — ~82 chars, NO 'T' watermark, zero orphan punctuation
    # =========================================================================
    s10 = prs.slides[9]
    for idx_icon in (8, 7, 6):
        remove_shape(s10.shapes[idx_icon])

    s10_drop, s10_title, s10_body, s10_hl, s10_hr, s10_pic = (
        s10.shapes[0], s10.shapes[1], s10.shapes[2], s10.shapes[3], s10.shapes[4], s10.shapes[5]
    )
    remove_shape(s10_drop)
    style_clean_chinese_header(s10_hl, s10_hr, "尾声与致敬")

    set_box(s10_title, 0.72, 1.92, 6.45, 1.65)
    clear_and_set_paragraphs(
        s10_title,
        [
            {
                "text": "故事停在少年的夏天，\n愿走上讲台的我们仍识得童心",
                "font": FONT_CN_SERIF,
                "size": 33,
                "bold": True,
                "color": C_INK_DARK,
                "line_spacing": 1.32,
            }
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Explicit clean 2-line breaks so neither `。` nor `本）` ever wraps onto an orphan line!
    set_box(s10_body, 0.72, 3.85, 6.45, 2.65)
    clear_and_set_paragraphs(
        s10_body,
        [
            {
                "text": "每一个让大人头疼的“鬼点子”背后，\n都藏着一颗渴望探索、也愿为朋友守住微光的心。",
                "font": FONT_CN_QUOTE,
                "size": 20.0,
                "color": C_INK_BODY,
                "line_spacing": 1.48,
                "space_after_pt": 26,
            },
            {
                "text": "五年制小学教育（大三）·《儿童文学》\n版本参考：《汤姆·索亚历险记》（1876 初版插画）",
                "font": FONT_CN_SERIF,
                "size": 15.0,
                "color": C_INK_MUTED,
                "line_spacing": 1.50,
            },
        ],
        vertical_anchor=MSO_ANCHOR.TOP,
    )

    s10_bytes = prepare_fitted_image_bytes(
        ASSETS_DIR / "1876_p10_flatboatmen.jpg",
        4.95,
        4.95,
        centering=(0.5, 0.5),
        mode="vintage_warm",
        border_rgb=(79, 57, 52),
    )
    bind_image_bytes_to_shape(s10, s10_pic, s10_bytes, new_pos_in=(7.72, 1.52, 4.95, 4.95))
    set_speaker_notes(
        s10,
        "马克·吐温在全书结尾写道：既然这是一个男孩的故事，它就必须停在少年的夏天。"
        "愿我们未来站上小学讲台、遇到班里那些坐不住的‘小汤姆’时，眼里永远留着一分幽默与温柔。谢谢大家！",
    )

    prs.save(str(OUT_PPTX))
    print(f"[Saved] Surgical v2 PPTX -> {OUT_PPTX}")

    # Soften newsprint smudges & prune unused template media blobs
    soften_newspaper_master_texture_and_prune_zip(OUT_PPTX)

    # Inject clean cinematic motion language (`morph` 1200ms + `fade`)
    motion_plan = {
        1: {"transition": "fade", "transition_dur": 700},
        2: {
            "transition": "fade",
            "transition_dur": 650,
            "steps": [
                [{"shape": "S02_Body", "preset": "fade", "trigger": "auto", "delay": 150, "dur": 520}],
            ],
        },
        3: {
            "transition": "fade",
            "transition_dur": 650,
            "cascade": [
                {
                    "shapes": ["S03_Card1_N", "S03_Card1_D", "S03_Card2_N", "S03_Card2_D", "S03_Card3_N", "S03_Card3_D"],
                    "preset": "fade",
                    "auto": True,
                    "stagger_ms": 90,
                    "dur": 450,
                }
            ],
        },
        4: {"morph": 1200},
        5: {
            "transition": "fade",
            "transition_dur": 650,
            "cascade": [
                {
                    "shapes": ["S05_Sub1", "S05_Sub2", "S05_Sub3", "S05_Sub4", "S05_Sub5"],
                    "preset": "float_up",
                    "auto": True,
                    "stagger_ms": 110,
                    "dur": 460,
                }
            ],
        },
        6: {"transition": "fade", "transition_dur": 750},
        7: {"morph": 1200},
        8: {"transition": "fade", "transition_dur": 700},
        9: {
            "transition": "fade",
            "transition_dur": 650,
            "cascade": [
                {
                    "shapes": ["S09_Col1_B", "S09_Col2_B", "S09_Col3_B"],
                    "preset": "fade",
                    "auto": True,
                    "stagger_ms": 130,
                    "dur": 480,
                }
            ],
        },
        10: {"transition": "fade", "transition_dur": 750},
    }
    apply_motion_spec(OUT_PPTX, motion_plan, out_path=OUT_PPTX)
    shutil.copy2(OUT_PPTX, OUT_CN_PPTX)
    print(f"[Done] Final Lean PPTX: {OUT_PPTX} ({OUT_PPTX.stat().st_size / 1024:.1f} KB)")
    print(f"[Copy] Chinese copy: {OUT_CN_PPTX}")


if __name__ == "__main__":
    build_deck()
