"""
Human Native PPTX Clean Capsule Distiller & Semantic Slot Indexer (`distill_clean_capsules.py`).

Transforms raw 5-30 MB external human-designed `.pptx` files (`06_human_template_bank/raw_pptx/*.pptx`)
into ultra-lean (`150-750 KB`), Git-ready, pitfall-free native `.pptx` design capsules
(`06_human_template_bank/capsules/*.pptx`) while preserving 100% of human artistic DNA:
  1. Preserves all SlideMaster/SlideLayout paper/wood/watercolor background textures, all custom Bezier
     vector paths (`<a:custGeom>` / `FREEFORM`), and all semi-transparent overlay PNGs (Polaroid frames,
     drop shadows, washi tapes, binder clips, watercolor splashes).
  2. Purges trailing template-credit/advertisement slides ("Credits", "SlidesMania", "SlidesCarnival",
     "Instructions for use", "Free resources").
  3. Strips both text-box AND vectorized converted-to-curves edge watermarks (`slidesmania.com`, `‹#›`).
  4. Strips hidden `<a:xfrm flipH="1" / flipV="1">` traps on `<p:pic>` elements so replaced illustrations
     never render mirrored backwards, and normalizes `rot="21600000"` (`360°`) to `0°` for smooth `Morph`.
  5. Pre-maps uninstalled Google Fonts to crisp native Windows/Office Latin + Chinese (`a:ea`) font pairs.
  6. Deflates opaque placeholder stock photos (cats/dogs/portraits on content slides) into 2 KB neutral
     slot placeholders while keeping master textures & transparent overlay PNGs intact — shrinking 15-26 MB
     raw files down to ~250-700 KB so the entire multi-genre human capsule vault lives cleanly in Git!
  7. Auto-classifies every slide's layout role (`cover`, `section`, `visual_story`, `multi_col`, `timeline`,
     `quote`, `data_matrix`, `closing`) and writes `CAPSULE_INDEX.json` + `CATALOG.md`.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import zipfile
from collections import Counter
from pathlib import Path
import xml.etree.ElementTree as ET

import numpy as np
import pptx
from lxml import etree as LET
from PIL import Image, ImageDraw

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"p": NS_P, "a": NS_A, "r": NS_R}

# Font harmonization table: uninstalled web fonts -> native Windows/Office high-taste fonts
GOTHIC_FONTS = {"unifrakturmaguntia", "pirata one", "unifrakturcook", "germania one", "medievalsharp"}
SERIF_FONTS = {
    "playfair display", "merriweather", "lora", "im fell english sc", "im fell english",
    "alice", "cinzel", "cormorant", "cormorant garamond", "libre baskerville", "pt serif",
    "abril fatface", "eb garamond", "crimson text", "bitter", "arvo", "zilla slab",
    "cardo", "prata", "rozha one", "vidaloka", "yeseva one", "dm serif display",
    "old standard tt", "spectral", "noto serif", "bodoni moda", "fraunces",
}
HAND_FONTS = {
    "homemade apple", "caveat", "amatic sc", "patrick hand", "indie flower",
    "architects daughter", "pacifico", "alex brush", "gloria hallelujah", "permanent marker",
    "shadows into light", "kalam", "satisfy", "courgette", "sacramento", "dancing script",
    "yellowtail", "Pangolin".lower(), "handlee", "neucha", "gochi hand", "schoolbell",
    "coming soon", "crafty girls", "reenie beanie", "rock salt",
}
CONDENSED_SANS = {
    "barlow condensed", "oswald", "anton", "bebas neue", "fjalla one", "teko",
    "yanone kaffeesatz", "pathway gothic one", "archivo narrow", "six caps", "league gothic",
}

WATERMARK_SUBSTRINGS = (
    "slidesmania",
    "slidescarnival",
    "slidesgo",
    "fppt.com",
    "free-powerpoint-templates",
    "showeet",
    "‹#›",
)

PROMO_COVER_PATTERNS = (
    "unique pptx slides",
    "easy to edit",
    "screen template",
)

CREDIT_SLIDE_PATTERNS = (
    "slidesmania.com",
    "slidescarnival.com",
    "slidesgo.com",
    "instructions for use",
    "credits & resources",
    "free themes and templates",
    "editable icons",
    "use our editable",
    "fonts & colors used",
    "this presentation template was created by",
    "special thanks to all the people who made and released these awesome resources",
)


def map_font_name(raw_font: str) -> tuple[str, str]:
    """Return (native_latin_font, native_east_asian_font)."""
    low = raw_font.strip().lower()
    for suffix in (" extrabold", " semibold", " medium", " light", " thin", " black", " bold"):
        if low.endswith(suffix):
            low = low[: -len(suffix)].strip()
    if low in GOTHIC_FONTS:
        return ("Old English Text MT", "STZhongsong")
    if low in SERIF_FONTS or "serif" in low or "garamond" in low or "baskerville" in low:
        return ("Georgia", "STZhongsong")
    if low in HAND_FONTS or "brush" in low or "hand" in low or "script" in low:
        return ("Segoe Print", "STKaiti")
    if low in CONDENSED_SANS or "condensed" in low or "narrow" in low:
        return ("Bahnschrift", "Microsoft YaHei")
    if low in {"old english text mt", "georgia", "book antiqua", "times new roman"}:
        return (raw_font, "STZhongsong")
    if low in {"stzhongsong", "stkaiti", "microsoft yahei", "simsun", "kaiti"}:
        return ("Georgia", raw_font)
    return ("Calibri", "Microsoft YaHei")


def make_neutral_slot_placeholder_jpg(w_px: int = 240, h_px: int = 180) -> bytes:
    """Tiny ~1.8 KB soft warm-gray placeholder image for replaceable content photo slots."""
    im = Image.new("RGB", (w_px, h_px), (222, 217, 210))
    draw = ImageDraw.Draw(im)
    draw.rectangle([4, 4, w_px - 5, h_px - 5], outline=(185, 178, 170), width=2)
    draw.line([4, 4, w_px - 5, h_px - 5], fill=(202, 196, 188), width=1)
    draw.line([w_px - 5, 4, 4, h_px - 5], fill=(202, 196, 188), width=1)
    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=72)
    return buf.getvalue()


def is_promo_cover_slide(slide) -> bool:
    """Detect leading mockup/marketing promo first slide (e.g. 'unique pptx slides', 'easy to edit', 'screen template')."""
    texts = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                texts.append(t)
    joined = " \n ".join(texts).lower()
    return any(pat in joined for pat in PROMO_COVER_PATTERNS)


def _quantize_rgba_png(rgba: Image.Image, target_max_dim: int, max_bytes: int = 350 * 1024) -> bytes | None:
    """Quantize RGBA image via FASTOCTREE; auto-downscale <= 1080px (or smaller) if > 380KB or exception."""
    def _try_save(im_rgba: Image.Image, colors: int = 256) -> bytes:
        q_png = im_rgba.quantize(colors=colors, method=Image.Quantize.FASTOCTREE)
        buf = io.BytesIO()
        q_png.save(buf, format="PNG", optimize=True)
        return buf.getvalue()

    w, h = rgba.width, rgba.height
    rgba_s = rgba
    if max(w, h) > target_max_dim:
        scale = float(target_max_dim) / max(w, h)
        rgba_s = rgba.resize((max(48, int(w * scale)), max(48, int(h * scale))), Image.Resampling.LANCZOS)

    best_bytes: bytes | None = None
    try:
        best_bytes = _try_save(rgba_s, 256)
    except Exception:
        best_bytes = None

    if best_bytes is None or len(best_bytes) > 380 * 1024 or len(best_bytes) > max_bytes:
        fallback_dims = [1080 if max(w, h) > 1150 else min(target_max_dim, 1080), 960, 820, 680, 540]
        for dim in fallback_dims:
            if max(w, h) > dim:
                scale = float(dim) / max(w, h)
                cand_im = rgba.resize((max(48, int(w * scale)), max(48, int(h * scale))), Image.Resampling.LANCZOS)
            else:
                cand_im = rgba
            for cols in (256, 160):
                try:
                    cand_bytes = _try_save(cand_im, cols)
                except Exception:
                    continue
                if best_bytes is None or len(cand_bytes) < len(best_bytes):
                    best_bytes = cand_bytes
                if len(cand_bytes) <= max_bytes:
                    return cand_bytes
    return best_bytes


def is_credit_or_junk_tail_slide(slide, idx_1based: int, total_slides: int) -> bool:
    """Detect trailing marketing/credits/icon-dump slides appended at the end of web templates."""
    if idx_1based <= max(6, int(total_slides * 0.60)):
        return False
    texts = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                texts.append(t)
    joined = " \n ".join(texts).lower()
    if any(pat in joined for pat in CREDIT_SLIDE_PATTERNS):
        return True
    if re.search(r"\bcredits\b", joined) and ("unsplash" in joined or "pexels" in joined or "flaticon" in joined or "freepik" in joined or "template" in joined):
        return True
    # Icon dump sheet (e.g., 40+ tiny freeform icons at the back)
    if len(slide.shapes) >= 38 and len(joined) < 80:
        return True
    return False


def delete_slide_from_prs(prs: pptx.Presentation, slide_index: int):
    xml_slides = prs.slides._sldIdLst
    slides = list(xml_slides)
    sldId = slides[slide_index]
    rId = sldId.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
    xml_slides.remove(sldId)
    if rId:
        prs.part.drop_rel(rId)


def classify_slide_role(slide_idx: int, total_slides: int, sw: float, sh: float, text_slots: list[dict], pic_slots: list[dict], cust_cnt: int, has_table_or_chart: bool) -> str:
    joined_txt = " ".join(t["sample"] for t in text_slots).lower()
    if slide_idx == 1:
        return "cover_hero"
    if "thank" in joined_txt or (slide_idx == total_slides and len(text_slots) <= 3):
        return "closing_epilogue"
    if has_table_or_chart:
        return "data_table_chart"
    if "“" in joined_txt or '"' in joined_txt or "―" in joined_txt or "quote" in joined_txt:
        if len(text_slots) <= 4:
            return "big_quote"
    if any(k in joined_txt for k in ("timeline", "step ", "phase", "1999", "2005", "2015", "2020", "process")):
        return "timeline_process"
    if len(pic_slots) >= 3:
        return "multi_visual_gallery"
    if len(pic_slots) in (1, 2):
        big_pic = any((p["w"] * p["h"]) >= 0.25 * (sw * sh) for p in pic_slots)
        if big_pic:
            return "visual_story_split"
        return "illustrated_card"
    if len(text_slots) <= 2 and any(t["max_pt"] >= 36 for t in text_slots):
        return "section_divider"
    if len(text_slots) >= 6:
        return "multi_column_grid"
    return "editorial_content"


def distill_single_pptx(raw_path: Path, out_capsule_path: Path, meta_override: dict | None = None) -> dict:
    prs = pptx.Presentation(str(raw_path))
    sw = round(prs.slide_width.inches, 3)
    sh = round(prs.slide_height.inches, 3)

    # 1. Remove trailing credit / icon-dump slides & leading promo cover slide
    total_orig = len(prs.slides)
    removed_slides = 0
    for idx in range(total_orig - 1, -1, -1):
        if is_credit_or_junk_tail_slide(prs.slides[idx], idx + 1, total_orig):
            delete_slide_from_prs(prs, idx)
            removed_slides += 1
    if len(prs.slides) > 1 and is_promo_cover_slide(prs.slides[0]):
        delete_slide_from_prs(prs, 0)
        removed_slides += 1
    if len(prs.slides) > 2:
        s0_txt = " ".join(sh.text_frame.text.lower() for sh in prs.slides[0].shapes if sh.has_text_frame)
        if "list of the marketing models" in s0_txt:
            delete_slide_from_prs(prs, 0)
            removed_slides += 1

    # 2. Clean watermarks, flipH/flipV traps, 360-deg pseudo rotations & harmonize fonts across Masters/Layouts/Slides
    containers = list(prs.slide_masters)
    for m in prs.slide_masters:
        containers.extend(list(m.slide_layouts))
    containers.extend(list(prs.slides))

    purged_wm = 0
    unflipped = 0
    for c in containers:
        for shape in list(c.shapes):
            x_in = (shape.left or 0) / 914400.0
            y_in = (shape.top or 0) / 914400.0
            w_in = (shape.width or 0) / 914400.0
            h_in = (shape.height or 0) / 914400.0
            el = shape._element
            is_strict_pic = el.tag.endswith("}pic")
            # Micro corner logo watermark PICTURE (e.g., showeet 1.78"x0.49" badge at x=11.16..11.47)
            if is_strict_pic and shape.left is not None and x_in > sw * 0.78 and (y_in < 0.80 or y_in > sh * 0.85) and w_in < 2.25 and h_in < 0.85:
                if el.getparent() is not None:
                    el.getparent().remove(el)
                    purged_wm += 1
                continue
            # Edge vectorized watermark badge (e.g., vertical slidesmania.com FREEFORM at x=-0.51, y=6.69)
            if shape.left is not None and ((x_in < -0.15 and y_in > sh * 0.78 and w_in < 2.5) or (x_in > sw - 0.1 and w_in < 1.5 and h_in < 0.5)):
                if el.getparent() is not None:
                    el.getparent().remove(el)
                    purged_wm += 1
                continue
            if shape.has_text_frame:
                t_low = shape.text_frame.text.strip().lower()
                if any(w in t_low for w in WATERMARK_SUBSTRINGS) and len(t_low) < 45:
                    if el.getparent() is not None:
                        el.getparent().remove(el)
                        purged_wm += 1
                    continue

            # Strip flipH/flipV on picture shapes & normalize 360° rotation
            is_pic = el.tag.endswith("}pic") or (el.find(".//" + pptx.oxml.ns.qn("p:blipFill")) is not None)
            for xfrm in el.findall(".//" + pptx.oxml.ns.qn("a:xfrm")):
                if is_pic:
                    for f_attr in ("flipH", "flipV"):
                        if f_attr in xfrm.attrib:
                            del xfrm.attrib[f_attr]
                            unflipped += 1
                if xfrm.get("rot") in ("21600000", "-21600000"):
                    del xfrm.attrib["rot"]

            # Pre-harmonize uninstalled web fonts in runs & defRPr
            for rpr in el.findall(".//" + pptx.oxml.ns.qn("a:rPr")) + el.findall(".//" + pptx.oxml.ns.qn("a:defRPr")):
                lat = rpr.find(pptx.oxml.ns.qn("a:latin"))
                if lat is not None and lat.get("typeface") and not lat.get("typeface").startswith("+"):
                    new_lat, new_ea = map_font_name(lat.get("typeface"))
                    lat.set("typeface", new_lat)
                    ea = rpr.find(pptx.oxml.ns.qn("a:ea"))
                    if ea is None:
                        ea = LET.SubElement(rpr, pptx.oxml.ns.qn("a:ea"))
                    if not ea.get("typeface") or ea.get("typeface") == lat.get("typeface"):
                        ea.set("typeface", new_ea)

    # 2b. Idempotent fixes for known template-specific text overlap / clipping quirks
    fname_low = raw_path.name.lower()
    if "elem_papercut_origami" in fname_low or "pro_gradient_aurora" in fname_low:
        for sl in prs.slides:
            for shape in sl.shapes:
                if not shape.has_text_frame:
                    continue
                txt_clean = shape.text_frame.text.strip()
                if not txt_clean:
                    continue
                x_in = (shape.left or 0) / 914400.0
                y_in = (shape.top or 0) / 914400.0
                w_in = (shape.width or 0) / 914400.0
                sizes = [r.font.size.pt for p in shape.text_frame.paragraphs for r in p.runs if r.font.size]
                max_pt = max(sizes) if sizes else 24.0

                if "elem_papercut_origami" in fname_low:
                    if "hello" in txt_clean.lower() and x_in < sw * 0.45 and y_in < sh * 0.35:
                        est_min_w = max(2.2, len(txt_clean) * max_pt * 0.58 / 72.0 + 0.25)
                        if y_in < 0.35 or w_in < est_min_w:
                            if y_in < 0.35:
                                shape.top = pptx.util.Inches(0.55)
                            shape.width = pptx.util.Inches(round(w_in + 0.8, 3))

                if "pro_gradient_aurora" in fname_low:
                    if x_in < 0.1 and y_in < sh * 0.45 and w_in < sw * 0.85:
                        shape.left = pptx.util.Inches(0.45)
                        x_in = 0.45
                    is_quote_decor = (
                        ("66" in txt_clean and len(txt_clean) <= 4)
                        or (len(txt_clean) <= 3 and any(q in txt_clean for q in ("“", "”", '"', "〝", "〞", "‘‘", "’’")))
                    )
                    if is_quote_decor:
                        el = shape._element
                        alphas = el.findall(".//" + pptx.oxml.ns.qn("a:alpha"))
                        already_faded = bool(alphas) and all(int(a.get("val", "100000")) <= 25000 for a in alphas)
                        if not already_faded:
                            fills = el.findall(".//" + pptx.oxml.ns.qn("a:solidFill"))
                            if fills:
                                for sf in fills:
                                    for clr in list(sf):
                                        alpha_el = clr.find(pptx.oxml.ns.qn("a:alpha"))
                                        if alpha_el is None:
                                            alpha_el = LET.SubElement(clr, pptx.oxml.ns.qn("a:alpha"))
                                        alpha_el.set("val", "20000")
                            else:
                                for rpr in el.findall(".//" + pptx.oxml.ns.qn("a:rPr")):
                                    sf = LET.Element(pptx.oxml.ns.qn("a:solidFill"))
                                    sc = LET.SubElement(sf, pptx.oxml.ns.qn("a:schemeClr"), val="tx1")
                                    LET.SubElement(sc, pptx.oxml.ns.qn("a:alpha"), val="20000")
                                    ln_el = rpr.find(pptx.oxml.ns.qn("a:ln"))
                                    if ln_el is not None:
                                        rpr.insert(list(rpr).index(ln_el) + 1, sf)
                                    else:
                                        rpr.insert(0, sf)
                            if y_in > 0.35:
                                shape.top = pptx.util.Inches(round(max(0.1, y_in - 0.35), 3))

    # 3. Inspect every slide's semantic slots before saving
    slides_catalog: list[dict] = []
    total_clean_slides = len(prs.slides)
    total_cust_geom = 0
    for m in prs.slide_masters:
        total_cust_geom += len(m._element.findall(".//" + pptx.oxml.ns.qn("a:custGeom")))
        for ly in m.slide_layouts:
            total_cust_geom += len(ly._element.findall(".//" + pptx.oxml.ns.qn("a:custGeom")))

    for s_idx, sl in enumerate(prs.slides, 1):
        text_slots = []
        pic_slots = []
        has_tc = False
        cust_cnt = len(sl._element.findall(".//" + pptx.oxml.ns.qn("a:custGeom")))
        total_cust_geom += cust_cnt

        for sh_i, shape in enumerate(sl.shapes):
            x = round((shape.left or 0) / 914400.0, 2)
            y = round((shape.top or 0) / 914400.0, 2)
            w = round((shape.width or 0) / 914400.0, 2)
            h = round((shape.height or 0) / 914400.0, 2)
            try:
                rot = round(shape.rotation, 1)
            except Exception:
                rot = 0.0
            el = shape._element
            if shape.has_table or shape.has_chart:
                has_tc = True
            bf = el.find(".//" + pptx.oxml.ns.qn("p:blipFill"))
            if bf is None:
                bf = el.find(".//" + pptx.oxml.ns.qn("a:blipFill"))
            if bf is not None:
                pic_slots.append({"idx": sh_i, "name": shape.name, "x": x, "y": y, "w": w, "h": h, "rot": rot})
            elif shape.has_text_frame:
                txt = re.sub(r"\s+", " ", shape.text_frame.text.strip())
                sizes = [
                    round(r.font.size.pt, 1)
                    for p in shape.text_frame.paragraphs
                    for r in p.runs
                    if r.font.size
                ]
                max_pt = max(sizes) if sizes else 18.0
                if w >= 0.4 and h >= 0.25:
                    text_slots.append({
                        "idx": sh_i,
                        "name": shape.name,
                        "x": x, "y": y, "w": w, "h": h,
                        "max_pt": max_pt,
                        "sample": txt[:48],
                    })

        role = classify_slide_role(s_idx, total_clean_slides, sw, sh, text_slots, pic_slots, cust_cnt, has_tc)
        slides_catalog.append({
            "slide": s_idx,
            "layout": sl.slide_layout.name,
            "role": role,
            "text_slot_count": len(text_slots),
            "pic_slot_count": len(pic_slots),
            "custom_bezier": cust_cnt,
            "text_slots": text_slots[:8],
            "pic_slots": pic_slots[:8],
        })

    out_capsule_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_saved = out_capsule_path.with_suffix(".pre_slim.pptx")
    prs.save(str(tmp_saved))

    # 4. Smart ZIP Media Distillation:
    #    - Keep Master/Layout textures (lightly web-optimized <= 1600px JPEG q=82 if > 350KB opaque)
    #    - Keep ALL semi-transparent decorative overlay PNGs (Polaroid frames, washi tape, watercolor splashes, shadows!)
    #    - Deflate opaque slide-only stock photos (> 25KB, >= 98% opaque) to 2 KB neutral slot placeholder JPEGs!
    #    - Neutralize completely unreferenced orphan media blobs!
    slot_jpg_bytes = make_neutral_slot_placeholder_jpg()
    tiny_png_buf = io.BytesIO()
    Image.new("RGBA", (2, 2), (0, 0, 0, 0)).save(tiny_png_buf, format="PNG")
    tiny_png_bytes = tiny_png_buf.getvalue()

    with zipfile.ZipFile(tmp_saved, "r") as zin:
        # Update theme font schemes too
        master_layout_media: set[str] = set()
        slide_media: set[str] = set()

        for name in zin.namelist():
            if (name.startswith("ppt/slideMasters/") or name.startswith("ppt/slideLayouts/")) and name.endswith(".xml"):
                part_dir = "ppt/slideMasters" if "slideMasters" in name else "ppt/slideLayouts"
                fname = name.split("/")[-1]
                rel_path = f"{part_dir}/_rels/{fname}.rels"
                if rel_path in zin.namelist():
                    used_rids = set(re.findall(r'r:embed="(rId\d+)"', zin.read(name).decode("utf-8", errors="ignore")))
                    r_root = ET.fromstring(zin.read(rel_path))
                    for rel in r_root:
                        if rel.attrib.get("Id") in used_rids and "media/" in rel.attrib.get("Target", ""):
                            master_layout_media.add("ppt/media/" + rel.attrib["Target"].split("media/")[-1])

            elif re.match(r"^ppt/slides/slide\d+\.xml$", name):
                fname = name.split("/")[-1]
                rel_path = f"ppt/slides/_rels/{fname}.rels"
                if rel_path in zin.namelist():
                    used_rids = set(re.findall(r'r:embed="(rId\d+)"', zin.read(name).decode("utf-8", errors="ignore")))
                    r_root = ET.fromstring(zin.read(rel_path))
                    for rel in r_root:
                        if rel.attrib.get("Id") in used_rids and "media/" in rel.attrib.get("Target", ""):
                            slide_media.add("ppt/media/" + rel.attrib["Target"].split("media/")[-1])

        all_active_media = master_layout_media | slide_media

        # Extract theme color palette for index
        theme_palette = {}
        if "ppt/theme/theme1.xml" in zin.namelist():
            t_root = ET.fromstring(zin.read("ppt/theme/theme1.xml"))
            cs = t_root.find(".//a:clrScheme", NS)
            if cs is not None:
                for ch in cs:
                    tag = ch.tag.split("}")[-1]
                    srgb = ch.find(".//a:srgbClr", NS)
                    sysc = ch.find(".//a:sysClr", NS)
                    if srgb is not None and "val" in srgb.attrib:
                        theme_palette[tag] = "#" + srgb.attrib["val"].upper()
                    elif sysc is not None and "lastClr" in sysc.attrib:
                        theme_palette[tag] = "#" + sysc.attrib["lastClr"].upper()

        with zipfile.ZipFile(out_capsule_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("ppt/theme/theme") and item.filename.endswith(".xml"):
                    t_root = ET.fromstring(data)
                    fs = t_root.find(f".//{{{NS_A}}}fontScheme")
                    if fs is not None:
                        for lat in fs.findall(f".//{{{NS_A}}}latin"):
                            tf = lat.attrib.get("typeface", "")
                            if tf:
                                nl, _ = map_font_name(tf)
                                lat.set("typeface", nl)
                        for ea in fs.findall(f".//{{{NS_A}}}ea"):
                            ea.set("typeface", "STZhongsong")
                    ET.register_namespace("a", NS_A)
                    data = ET.tostring(t_root, encoding="utf-8", xml_declaration=True)

                elif item.filename.startswith("ppt/media/") and not item.filename.endswith("/"):
                    ext_low = Path(item.filename).suffix.lower()
                    if item.filename not in all_active_media:
                        if ext_low in (".png", ".jpg", ".jpeg") and len(data) > 2048:
                            data = tiny_png_bytes if ext_low == ".png" else slot_jpg_bytes
                    elif ext_low in (".png", ".jpg", ".jpeg") and len(data) > 22 * 1024:
                        try:
                            im = Image.open(io.BytesIO(data))
                            rgba = im.convert("RGBA")
                            alpha = np.asarray(rgba)[:, :, 3]
                            opaque_ratio = float((alpha > 245).mean())
                            has_transparency = opaque_ratio < 0.975

                            if item.filename in master_layout_media:
                                # Preserve master/layout textures! Cap huge >1440px scans & quantize RGBA overlays cleanly
                                if not has_transparency and (im.width > 1440 or len(data) > 220 * 1024):
                                    im_rgb = im.convert("RGB")
                                    if im_rgb.width > 1440:
                                        nh = max(160, int(round(im_rgb.height * (1440.0 / im_rgb.width))))
                                        im_rgb = im_rgb.resize((1440, nh), Image.Resampling.LANCZOS)
                                    b_out = io.BytesIO()
                                    if ext_low in (".jpg", ".jpeg"):
                                        im_rgb.save(b_out, format="JPEG", optimize=True, quality=80)
                                    else:
                                        im_q = im_rgb.quantize(colors=256, method=Image.Quantize.MEDIANCUT)
                                        im_q.save(b_out, format="PNG", optimize=True)
                                    if len(b_out.getvalue()) < len(data):
                                        data = b_out.getvalue()
                                elif has_transparency and len(data) > 70 * 1024:
                                    cand = _quantize_rgba_png(rgba, 1280, max_bytes=350 * 1024)
                                    if cand is not None and (len(cand) < len(data) or len(data) > 350 * 1024):
                                        data = cand
                            else:
                                # Slide-level media:
                                # If semi-transparent PNG (Polaroid frame, shadow, washi tape, watercolor sticker, brush mask) -> KEEP with visually lossless 8-bit RGBA quantization!
                                # If opaque rectangular stock photo -> deflate to 2KB neutral slot placeholder!
                                if not has_transparency:
                                    if ext_low == ".png":
                                        b_png = io.BytesIO()
                                        Image.open(io.BytesIO(slot_jpg_bytes)).save(b_png, format="PNG", optimize=True)
                                        data = b_png.getvalue()
                                    else:
                                        data = slot_jpg_bytes
                                elif len(data) > 45 * 1024:
                                    cand = _quantize_rgba_png(rgba, 920, max_bytes=350 * 1024)
                                    if cand is not None and (len(cand) < len(data) or len(data) > 350 * 1024):
                                        data = cand
                        except Exception:
                            pass

                zout.writestr(item, data)

    tmp_saved.unlink(missing_ok=True)
    raw_kb = round(raw_path.stat().st_size / 1024.0, 1)
    cap_kb = round(out_capsule_path.stat().st_size / 1024.0, 1)

    role_counts = Counter(s["role"] for s in slides_catalog)
    meta = meta_override or {}
    return {
        "capsule_id": out_capsule_path.stem,
        "capsule_file": f"capsules/{out_capsule_path.name}",
        "raw_size_kb": raw_kb,
        "capsule_size_kb": cap_kb,
        "title": meta.get("title", out_capsule_path.stem.replace("_", " ").title()),
        "style_genre": meta.get("style_genre", ""),
        "best_for_scenarios": meta.get("best_for_scenarios", []),
        "visual_highlights": meta.get("visual_highlights", []),
        "source_page": meta.get("source_page", ""),
        "download_url": meta.get("download_url", ""),
        "canvas_in": {"w": sw, "h": sh},
        "slide_count": total_clean_slides,
        "removed_credit_slides": removed_slides,
        "purged_watermarks": purged_wm,
        "unflipped_pics": unflipped,
        "custom_bezier_total": total_cust_geom,
        "theme_palette": theme_palette,
        "role_distribution": dict(role_counts),
        "slides": slides_catalog,
    }


def build_catalog_markdown(index_entries: list[dict], out_md: Path):
    total_kb = sum(e["capsule_size_kb"] for e in index_entries)
    total_slides = sum(e["slide_count"] for e in index_entries)
    total_bezier = sum(e["custom_bezier_total"] for e in index_entries)

    lines = [
        "# 人类顶级设计师原生 `.pptx` 净版母版胶囊军火库 (`CATALOG.md`)",
        "",
        f"> **全库规模**：**{len(index_entries)} 套跨流派人类原生母版胶囊** · 共 **{total_slides} 页精修版式** · **{total_bezier:,} 条手绘 `<a:custGeom>` 贝塞尔矢量路径** · 全库脱脂总大小仅 **{total_kb / 1024.0:.2f} MB**（随 Git 仓库离线秒用！）",
        "> **五大净版保证**：① 已物理拔除所有边缘转曲 `FREEFORM` 与文本版权水印；② 已清除所有照片框 `flipH/flipV` 镜像陷阱与 `360°` 伪旋转；③ 已预映射中西文原生高颜值字体；④ 100% 原损保留纸纹底材与半透明拍立得相框/和纸胶带/水彩贴纸 PNG；⑤ 已标注每页语义角色与槽位坐标，直接供 `human_deck_surgeon.py` 克隆换血。",
        "",
        "## 一、按课题世界观快速选型总表",
        "",
        "| 胶囊 ID (`capsule_id`) | 流派与视觉质感 | 最佳适用课题（小学 / 大学双赛道） | 页数 | 矢量数 | 体积 | 核心可用版式页码速查 |",
        "| :--- | :--- | :--- | :---: | :---: | :---: | :--- |",
    ]
    for e in index_entries:
        cid = f"`{e['capsule_id']}`"
        genre = e.get("style_genre") or e["title"]
        best = "、".join(e.get("best_for_scenarios") or []) or "通用高审美展示"
        role_map: dict[str, list[str]] = {}
        for s in e["slides"]:
            role_map.setdefault(s["role"], []).append(f"S{s['slide']:02d}")
        role_str = "；".join(f"`{r}`({','.join(v[:3])})" for r, v in list(role_map.items())[:4])
        lines.append(
            f"| {cid} | {genre} | {best} | {e['slide_count']}P | {e['custom_bezier_total']} | {e['capsule_size_kb']:.0f}KB | {role_str} |"
        )

    lines.extend([
        "",
        "## 二、一键克隆组装与 OOXML 换血标准范式 (`human_deck_surgeon.py`)",
        "",
        "```bash",
        "# 1. 查看任意胶囊（或跨流派混编骨架）每一页的精确文本槽位与照片槽位坐标：",
        "python skills/elem-edu-pptx/scripts/human_deck_surgeon.py inspect 06_human_template_bank/capsules/vintage_newspaper.pptx",
        "",
        "# 2. 从 1~3 套人类净版胶囊无损克隆指定页码组装为 13.333x7.5 新课题骨架（自动隔离跨母版背景与主题色）：",
        "python skills/elem-edu-pptx/scripts/human_deck_surgeon.py clone --out _skeleton.pptx \\",
        "    vintage_newspaper:1,2,15,7,14,18 collage_magazine:12,9 cinema_dark_hendrix:8,11",
        "```",
        "",
    ])
    out_md.write_text("\n".join(lines), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="Distill raw human .pptx files into lean, watermark-free Git capsules.")
    ap.add_argument("--bank-dir", type=Path, default=Path(__file__).resolve().parents[3] / "06_human_template_bank")
    args = ap.parse_args()

    bank_dir: Path = args.bank_dir
    raw_dir = bank_dir / "raw_pptx"
    cap_dir = bank_dir / "capsules"
    cap_dir.mkdir(parents=True, exist_ok=True)

    # Merge metadata from MANIFEST.json and _hunt_*.json
    meta_by_file: dict[str, dict] = {}
    manifest_p = bank_dir / "MANIFEST.json"
    if manifest_p.exists():
        try:
            m_data = json.loads(manifest_p.read_text(encoding="utf-8"))
            for t in m_data.get("templates", []):
                meta_by_file[t["filename"]] = t
        except Exception:
            pass
    for hf in sorted(bank_dir.glob("_hunt_*.json")):
        try:
            h_list = json.loads(hf.read_text(encoding="utf-8"))
            if isinstance(h_list, list):
                for item in h_list:
                    if isinstance(item, dict) and "filename" in item:
                        meta_by_file[item["filename"]] = item
        except Exception:
            pass

    entries = []
    for raw_pptx in sorted(raw_dir.glob("*.pptx")):
        out_cap = cap_dir / raw_pptx.name
        meta = meta_by_file.get(raw_pptx.name, {})
        info = distill_single_pptx(raw_pptx, out_cap, meta_override=meta)
        entries.append(info)
        print(
            f"[Capsule] {raw_pptx.name:34s} | {info['raw_size_kb']:8.1f}KB -> {info['capsule_size_kb']:6.1f}KB "
            f"| {info['slide_count']:2d}P | bezier={info['custom_bezier_total']:4d} | wm_purged={info['purged_watermarks']}"
        )

    idx_path = bank_dir / "CAPSULE_INDEX.json"
    idx_path.write_text(json.dumps({"total_capsules": len(entries), "capsules": entries}, ensure_ascii=False, indent=2), encoding="utf-8")
    build_catalog_markdown(entries, bank_dir / "CATALOG.md")
    total_mb = sum(e["capsule_size_kb"] for e in entries) / 1024.0
    print(f"\n[DONE] Distilled {len(entries)} human capsules -> {cap_dir} (Total vault size: {total_mb:.2f} MB)")


if __name__ == "__main__":
    main()
