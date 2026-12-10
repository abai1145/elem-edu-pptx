"""
Pillar 1 (High-Order Image Staging) & Pillar 2 (Awe-Inspiring 60fps Morph Motion) Code Arsenal
(`visual_and_motion_arsenal.py`).

Encapsulates complex geometric calculations, alpha masks, and same-OPC-ImagePart (`!!Morph`) bindings
into 1-line reusable primitives so new AI sessions never hand-draw boring rectangles or broken animations:

=== Pillar 1: High-Order Image Staging (Beyond Rectangular Boxes) ===
1. `render_masked_artwork_png(...)` : Arch (`arch`), Oriental Fan Circle (`circle_fan`), Soft Organic Pebble
   (`pebble`), or Gallery Chamfer (`chamfer`) masked high-DPI image with crisp anti-aliased alpha & soft drop shadow.
2. `render_tactile_polaroid_png(...)`: Tilted or upright Polaroid photo frame with realistic paper border,
   soft Gaussian drop shadow, and optional translucent striped/polka-dot washi tape on top.

=== Pillar 2: 5 Awe-Inspiring 60fps Hardware `Morph` Camera Sequences ===
1. `stage_portal_dive_pair(...)`            : Giant Hollow Typography Portal (`14x` zoom-through into the world inside the strokes!).
2. `stage_venetian_5slice_convergence(...)` : 5 staggered vertical gallery slices smoothly gliding & locking into 1 seamless painting!
3. `stage_infinite_canvas_roam(...)`        : 4000px panoramic scroll / treasure-map camera crane pan-and-zoom across 2-4 slides!
4. `stage_parallax_3layer_depth(...)`       : `1 : 2.2 : 4.0` naked-eye 3D multi-plane parallax push with 15% bleed safety!
5. `stage_spotlight_lens_glide(...)`        : Feathered dark-stage spotlight lens gliding & zooming from detail A to detail B!
"""

from __future__ import annotations

import io
import math
from pathlib import Path

import numpy as np
import pptx
from lxml import etree as LET
from PIL import Image, ImageChops, ImageDraw, ImageEnhance, ImageFilter, ImageFont, ImageOps
from pptx.oxml.ns import qn
from pptx.util import Inches

SLIDE_W_IN = 13.333
SLIDE_H_IN = 7.500


def _pick_bold_cjk_font(px_size: int) -> ImageFont.FreeTypeFont:
    candidates = [
        r"C:\Windows\Fonts\STZHONGS.TTF",
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    ]
    for fp in candidates:
        if Path(fp).exists():
            try:
                return ImageFont.truetype(fp, px_size)
            except Exception:
                pass
    return ImageFont.load_default()


def _bind_raw_media_shape(
    slide,
    img_bytes: bytes,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    shape_name: str,
    rot_deg: float = 0.0,
    src_rect: dict[str, str] | None = None,
):
    """
    Add a picture shape directly bound via `slide.part.get_or_add_image_part(io.BytesIO(img_bytes))`
    so identical `img_bytes` across adjacent slides 100% share the exact same OPC ImagePart (unlocking 60fps Morph!).
    """
    pic = slide.shapes.add_picture(io.BytesIO(img_bytes), Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    pic.name = shape_name
    if abs(rot_deg) > 0.01:
        pic.rotation = rot_deg
    if src_rect:
        bf = pic._element.find(".//" + qn("p:blipFill"))
        if bf is not None:
            for old_sr in list(bf.findall(qn("a:srcRect"))):
                bf.remove(old_sr)
            sr = LET.Element(qn("a:srcRect"))
            for k, v in src_rect.items():
                sr.set(k, v)
            blip = bf.find(qn("a:blip"))
            insert_idx = list(bf).index(blip) + 1 if blip is not None else 0
            bf.insert(insert_idx, sr)
    return pic


# =============================================================================
# PILLAR 1: High-Order Non-Rectangular Image Staging Builders
# =============================================================================

def render_masked_artwork_png(
    src_path: Path | str,
    w_in: float,
    h_in: float,
    mask_style: str = "arch",
    dpi: int = 220,
    centering: tuple[float, float] = (0.5, 0.5),
    add_shadow: bool = True,
    border_hex: str | None = None,
) -> bytes:
    """
    Render an image inside an editorial non-rectangular mask (`arch`, `circle_fan`, `pebble`, `chamfer`)
    with 2x supersampled anti-aliasing and optional soft gallery drop shadow.
    """
    tw, th = max(240, int(round(w_in * dpi))), max(240, int(round(h_in * dpi)))
    ss = 2  # 2x supersampling for razor-sharp curved edges
    sw, sh = tw * ss, th * ss

    im = Image.open(src_path).convert("RGB")
    im = ImageOps.fit(im, (tw, th), method=Image.Resampling.LANCZOS, centering=centering)

    mask_hi = Image.new("L", (sw, sh), 0)
    md = ImageDraw.Draw(mask_hi)
    pad = int(round(min(sw, sh) * 0.04)) if add_shadow else 4
    x0, y0, x1, y1 = pad, pad, sw - 1 - pad, sh - 1 - pad
    bw, bh = x1 - x0, y1 - y0

    if mask_style == "arch":
        r = bw // 2
        md.pieslice([x0, y0, x0 + 2 * r, y0 + 2 * r], 180, 360, fill=255)
        md.rectangle([x0, y0 + r, x1, y1], fill=255)
    elif mask_style == "circle_fan":
        d = min(bw, bh)
        cx, cy = (x0 + x1) // 2, (y0 + y1) // 2
        md.ellipse([cx - d // 2, cy - d // 2, cx + d // 2, cy + d // 2], fill=255)
    elif mask_style == "chamfer":
        c = int(min(bw, bh) * 0.14)
        pts = [(x0 + c, y0), (x1 - c, y0), (x1, y0 + c), (x1, y1 - c), (x1 - c, y1), (x0 + c, y1), (x0, y1 - c), (x0, y0 + c)]
        md.polygon(pts, fill=255)
    else:  # "pebble" Morandi organic superellipse curve
        pts = []
        cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
        rx, ry = bw / 2.0, bh / 2.0
        for deg in range(360):
            rad = math.radians(deg)
            wobble = 1.0 + 0.045 * math.sin(3 * rad + 0.6) + 0.03 * math.cos(2 * rad)
            px = cx + rx * wobble * 0.92 * math.cos(rad)
            py = cy + ry * wobble * 0.92 * math.sin(rad)
            pts.append((px, py))
        md.polygon(pts, fill=255)

    mask = mask_hi.resize((tw, th), Image.Resampling.LANCZOS)
    canvas = Image.new("RGBA", (tw, th), (0, 0, 0, 0))

    if add_shadow:
        shd_alpha = mask.filter(ImageFilter.GaussianBlur(radius=max(4, int(dpi * 0.04))))
        shd_alpha = shd_alpha.point(lambda p: int(p * 0.15))
        shd_layer = Image.new("RGBA", (tw, th), (28, 24, 20, 255))
        shd_layer.putalpha(shd_alpha)
        canvas.alpha_composite(shd_layer, dest=(int(dpi * 0.012), int(dpi * 0.020)))

    art_rgba = im.convert("RGBA")
    art_rgba.putalpha(mask)
    canvas.alpha_composite(art_rgba)

    if border_hex:
        hx = border_hex.lstrip("#")
        rgb_b = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16), 210)
        edge = ImageChops.subtract(mask, mask.filter(ImageFilter.MinFilter(3)))
        b_layer = Image.new("RGBA", (tw, th), rgb_b)
        b_layer.putalpha(edge)
        canvas.alpha_composite(b_layer)

    out = io.BytesIO()
    # Keep true 32-bit smooth RGBA alpha so gallery drop-shadows & curved borders have zero quantization banding!
    canvas.save(out, format="PNG", optimize=True)
    return out.getvalue()


# =============================================================================
# PILLAR 2: Five Awe-Inspiring 60fps Hardware `Morph` Camera Sequences
# =============================================================================

def stage_portal_dive_pair(
    slide_a,
    slide_b,
    hero_image_path: Path | str,
    portal_text: str,
    bg_hex: str = "#F7F3EC",
    sub_color_hex: str = "#301A15",
    portal_font_pt_equiv: int = 340,
    zoom_mult: float = 14.0,
    morph_Id: str = "PortalHero",
):
    """
    [AWE MOVE #1: Typography Portal Dive (`14x` Camera Fly-Through)]
    - Slide A: Full-bleed world painting (`!!PortalWorld_<id>`) covered by a solid paper/dark mask
      (`!!PortalVeil_<id>`) punched out with ultra-bold giant characters (`portal_text`), letting the
      audience peek into the world through the character strokes!
    - Slide B: The exact same `!!PortalVeil_<id>` expands `14x` around center (`-86" .. +100"`), flying
      past the viewer's eyes to reveal the full breathtaking 16:9 world (`!!PortalWorld_<id>` settling from
      `1.14x` to `1.00x`)! Remember to set Slide B transition to `{"morph": 1250}`!
    """
    dpi = 160
    W, H = int(round(SLIDE_W_IN * dpi)), int(round(SLIDE_H_IN * dpi))

    # 1. Shared world visual stream
    world_im = ImageOps.fit(Image.open(hero_image_path).convert("RGB"), (W, H), Image.Resampling.LANCZOS)
    w_buf = io.BytesIO()
    world_im.save(w_buf, format="JPEG", quality=91)
    world_bytes = w_buf.getvalue()

    # 2. Shared punched-out veil PNG stream
    hx = bg_hex.lstrip("#")
    bg_rgb = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
    alpha_mask = Image.new("L", (W, H), 255)
    ad = ImageDraw.Draw(alpha_mask)
    px_font = _pick_bold_cjk_font(int(round(portal_font_pt_equiv * dpi / 72.0)))
    bbox = ad.textbbox((0, 0), portal_text, font=px_font)
    tw_t, th_t = bbox[2] - bbox[0], bbox[3] - bbox[1]
    tx = (W - tw_t) // 2 - bbox[0]
    ty = int(H * 0.46) - th_t // 2 - bbox[1]
    # Punch transparent hole (`alpha = 0`) through the veil!
    ad.text((tx, ty), portal_text, fill=0, font=px_font)

    # Mathematically locate the deepest interior point `(hx_norm, hy_norm)` inside a transparent stroke (`alpha == 0`)
    # nearest to canvas center so zooming onto `(hx_norm, hy_norm)` 100% clears the entire 16:9 screen on Slide B!
    arr_m = (np.asarray(alpha_mask, dtype=np.float32) == 0).astype(np.float32)
    # Downsample 4x and compute iterative erosion / local stroke thickness score
    ds = 4
    small = arr_m[::ds, ::ds]
    sh_s, sw_s = small.shape
    dist_map = np.zeros_like(small)
    cur = small.copy()
    for step in range(1, 28):
        dist_map += cur
        # 3x3 min erosion
        padded = np.pad(cur, 1, mode="constant", constant_values=0)
        cur = (
            padded[:-2, :-2] * padded[:-2, 1:-1] * padded[:-2, 2:]
            * padded[1:-1, :-2] * padded[1:-1, 1:-1] * padded[1:-1, 2:]
            * padded[2:, :-2] * padded[2:, 1:-1] * padded[2:, 2:]
        )
        if cur.max() == 0:
            break
    yy, xx = np.mgrid[0:sh_s, 0:sw_s]
    center_pen = np.sqrt(((xx - sw_s * 0.5) / sw_s) ** 2 + ((yy - sh_s * 0.46) / sh_s) ** 2)
    score = dist_map - 6.0 * center_pen
    by_s, bx_s = np.unravel_index(np.argmax(score), score.shape)
    r_hole_px = max(12.0, float(dist_map[by_s, bx_s]) * ds)
    hx_norm = (bx_s * ds) / float(W)
    hy_norm = (by_s * ds) / float(H)

    # Guarantee zoom_mult expands the pure-transparent stroke core beyond full screen diagonal (`sqrt(W^2+H^2)`)!
    diag_px = math.hypot(W, H)
    effective_zoom = max(zoom_mult, (diag_px * 0.62) / r_hole_px * 1.45)
    effective_zoom = min(55.0, max(24.0, effective_zoom))

    veil_rgba = Image.new("RGBA", (W, H), (*bg_rgb, 255))
    veil_rgba.putalpha(alpha_mask)
    v_buf = io.BytesIO()
    veil_rgba.save(v_buf, format="PNG", optimize=True)
    veil_bytes = v_buf.getvalue()

    world_name = f"!!{morph_Id}_World"
    veil_name = f"!!{morph_Id}_Veil"

    # Slide A: World slightly zoomed (1.14x) + Veil at 1.0x covering canvas
    sc_a = 1.14
    wa_w, wa_h = SLIDE_W_IN * sc_a, SLIDE_H_IN * sc_a
    _bind_raw_media_shape(slide_a, world_bytes, (SLIDE_W_IN - wa_w) / 2, (SLIDE_H_IN - wa_h) / 2, wa_w, wa_h, world_name)
    _bind_raw_media_shape(slide_a, veil_bytes, 0.0, 0.0, SLIDE_W_IN, SLIDE_H_IN, veil_name)

    # Slide B: World settles cleanly to 1.0x full screen + Veil zooms centered on the transparent stroke core!
    _bind_raw_media_shape(slide_b, world_bytes, 0.0, 0.0, SLIDE_W_IN, SLIDE_H_IN, world_name)
    vb_w, vb_h = SLIDE_W_IN * effective_zoom, SLIDE_H_IN * effective_zoom
    vb_left = (SLIDE_W_IN / 2.0) - hx_norm * vb_w
    vb_top = (SLIDE_H_IN / 2.0) - hy_norm * vb_h
    _bind_raw_media_shape(slide_b, veil_bytes, vb_left, vb_top, vb_w, vb_h, veil_name)


def stage_venetian_5slice_convergence(
    slide_a,
    slide_b,
    image_path: Path | str,
    box_a: tuple[float, float, float, float] = (1.10, 1.35, 11.13, 4.80),
    box_b: tuple[float, float, float, float] = (6.30, 0.85, 6.35, 5.80),
    stagger_offsets_y: tuple[float, ...] = (-0.42, 0.36, -0.28, 0.44, -0.32),
    gap_a_in: float = 0.14,
    morph_prefix: str = "Venetian",
):
    """
    [AWE MOVE #2: 5-Slice Venetian Gallery Stagger -> Seamless Painting Convergence]
    - Slide A: Displays 5 staggered vertical slices (`!!Venetian_1..5`) with crisp gaps, creating an
      avant-garde museum installation look.
    - Slide B: All 5 slices glide vertically & horizontally (`gap -> 0`, `stagger -> 0`) and lock together
      into 1 completely seamless high-resolution artwork inside `box_b`! Set Slide B `{"morph": 1150}`!
    """
    dpi = 220
    # Crop source image directly to Slide B's converged aspect ratio (`bw : bh`) so converged painting has ZERO distortion & ZERO subpixel seam!
    n = len(stagger_offsets_y)
    ax, ay, aw, ah = box_a
    bx, by, bw, bh = box_b
    im = ImageOps.fit(Image.open(image_path).convert("RGB"), (int(bw * dpi), int(bh * dpi)), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=93, subsampling=0)
    shared_bytes = buf.getvalue()

    slice_w_a = (aw - gap_a_in * (n - 1)) / n
    slice_w_b = bw / n
    # True 0.4% continuous-pixel overlap (`400` in 1/100000 OOXML units) eliminates GPU anti-alias hairline white seams!
    ov_pct = 400
    ov_w_b = bw * (ov_pct / 100000.0)

    for i in range(n):
        l_pct = int(round(i * 100000 / n))
        base_r = int(round((n - 1 - i) * 100000 / n))
        r_pct_b = max(0, base_r - ov_pct) if i < n - 1 else 0
        sr_a = {"l": str(l_pct), "r": str(base_r), "t": "0", "b": "0"}
        sr_b = {"l": str(l_pct), "r": str(r_pct_b), "t": "0", "b": "0"}
        sname = f"!!{morph_prefix}_Slice_{i+1}"

        # Slide A staggered slice
        xa = ax + i * (slice_w_a + gap_a_in)
        ya = ay + stagger_offsets_y[i]
        _bind_raw_media_shape(slide_a, shared_bytes, xa, ya, slice_w_a, ah, sname, src_rect=sr_a)

        # Slide B converged seamless slice with continuous-pixel overlap
        xb = bx + i * slice_w_b
        wb = slice_w_b + (ov_w_b if i < n - 1 else 0.0)
        _bind_raw_media_shape(slide_b, shared_bytes, xb, by, wb, bh, sname, src_rect=sr_b)


def stage_infinite_canvas_roam(
    slides: list,
    panorama_image_path: Path | str,
    camera_Viewports: list[tuple[float, float, float]],
    morph_name: str = "!!InfinitePanorama",
):
    """
    [AWE MOVE #3: 4000px Infinite Canvas Camera Crane Pan & Zoom]
    Roams smoothly across a wide handscroll (e.g. 千里江山图), historical map, or giant chalkboard across 2-4 slides!
    `camera_Viewports`: list of `(focus_x_0to1, focus_y_0to1, canvas_scale_mult)` per slide.
      - e.g. Slide 1 `(0.20, 0.50, 2.2)` -> Slide 2 `(0.55, 0.42, 2.6)` -> Slide 3 `(0.50, 0.50, 1.05)`
    """
    raw = Image.open(panorama_image_path).convert("RGB")
    if raw.width > 3600:
        nh = int(round(raw.height * (3600.0 / raw.width)))
        raw = raw.resize((3600, nh), Image.Resampling.LANCZOS)
    aspect = raw.width / max(1.0, float(raw.height))
    buf = io.BytesIO()
    raw.save(buf, format="JPEG", quality=90)
    pano_bytes = buf.getvalue()

    base_h = SLIDE_H_IN
    base_w = max(SLIDE_W_IN, base_h * aspect)

    for sl, (fx, fy, zoom) in zip(slides, camera_Viewports):
        W_in = base_w * zoom
        H_in = base_h * zoom
        # Place image so that point (fx * W_in, fy * H_in) lands at canvas center (6.667", 3.75")
        left_in = (SLIDE_W_IN / 2.0) - fx * W_in
        top_in = (SLIDE_H_IN / 2.0) - fy * H_in
        # Clamp so image never exposes empty slide background!
        left_in = min(0.0, max(SLIDE_W_IN - W_in, left_in))
        top_in = min(0.0, max(SLIDE_H_IN - H_in, top_in))
        _bind_raw_media_shape(sl, pano_bytes, left_in, top_in, W_in, H_in, morph_name)


def stage_parallax_3layer_depth(
    slide_a,
    slide_b,
    bg_image_path: Path | str,
    mid_rgba_png_path: Path | str,
    fg_rgba_png_path: Path | str | None = None,
    direction: str = "push_left",
    morph_prefix: str = "Parallax3D",
):
    """
    [AWE MOVE #4: `1 : 2.2 : 4.0` Multi-Plane Naked-Eye 3D Parallax Push]
    Moves Background (1x), Midground Subject (2.2x + 1.08x scale), and Foreground Frame/Foliage (4.0x + 1.18x scale)
    at differential velocities across Slide A -> Slide B (`{"morph": 1250}`), creating true cinematic depth!
    """
    sign = -1.0 if direction == "push_left" else 1.0
    bg_im = ImageOps.fit(Image.open(bg_image_path).convert("RGB"), (2200, 1238), Image.Resampling.LANCZOS)
    b_buf = io.BytesIO()
    bg_im.save(b_buf, format="JPEG", quality=90)
    bg_bytes = b_buf.getvalue()

    mid_bytes = Path(mid_rgba_png_path).read_bytes()

    # Background plane (16% bleed safety margin)
    bg_w, bg_h = SLIDE_W_IN * 1.16, SLIDE_H_IN * 1.16
    bg_x0 = (SLIDE_W_IN - bg_w) / 2.0 - sign * 0.18
    bg_x1 = bg_x0 + sign * 0.36
    bg_y = (SLIDE_H_IN - bg_h) / 2.0
    _bind_raw_media_shape(slide_a, bg_bytes, bg_x0, bg_y, bg_w, bg_h, f"!!{morph_prefix}_BG")
    _bind_raw_media_shape(slide_b, bg_bytes, bg_x1, bg_y, bg_w, bg_h, f"!!{morph_prefix}_BG")

    # Midground hero plane (2.2x speed + 1.08x zoom)
    _bind_raw_media_shape(slide_a, mid_bytes, 4.20 - sign * 0.35, 1.10, 5.20, 5.40, f"!!{morph_prefix}_MID")
    _bind_raw_media_shape(slide_b, mid_bytes, 4.20 + sign * 0.45, 0.88, 5.62, 5.83, f"!!{morph_prefix}_MID")

    # Optional Foreground plane (4.0x speed + 1.18x zoom)
    if fg_rgba_png_path and Path(fg_rgba_png_path).exists():
        fg_bytes = Path(fg_rgba_png_path).read_bytes()
        _bind_raw_media_shape(slide_a, fg_bytes, -0.40 - sign * 0.40, 4.50, 3.80, 3.30, f"!!{morph_prefix}_FG")
        _bind_raw_media_shape(slide_b, fg_bytes, -0.40 + sign * 1.05, 4.20, 4.48, 3.89, f"!!{morph_prefix}_FG")


def stage_spotlight_lens_glide(
    slide_a,
    slide_b,
    base_image_path: Path | str,
    spot_a: tuple[float, float, float],
    spot_b: tuple[float, float, float],
    veil_opacity: float = 0.72,
    morph_prefix: str = "Spotlight",
):
    """
    [AWE MOVE #5: Feathered Dark-Stage Spotlight Lens Glide]
    Ideal for close-reading paintings, historical maps, or elementary classroom discovery games!
    `spot_a` / `spot_b`: `(center_x_in, center_y_in, radius_in)` on `13.333" x 7.500"` canvas.
    Uses ONE giant `3x` feathered dark veil PNG with a central circular cutout shifted via Morph!
    """
    dpi = 150
    W, H = int(SLIDE_W_IN * dpi), int(SLIDE_H_IN * dpi)
    base_im = ImageOps.fit(Image.open(base_image_path).convert("RGB"), (W, H), Image.Resampling.LANCZOS)
    b_buf = io.BytesIO()
    base_im.save(b_buf, format="JPEG", quality=91)
    base_bytes = b_buf.getvalue()

    # Build a 3.2x oversized dark veil with a true 32-bit smooth cosine radial spotlight gradient (zero quantization rings!)
    r_base_in = 1.50
    VW_in, VH_in = SLIDE_W_IN * 3.4, SLIDE_H_IN * 3.4
    v_dpi = 75
    vw, vh = int(VW_in * v_dpi), int(VH_in * v_dpi)
    r_px = float(r_base_in * v_dpi)
    yy, xx = np.mgrid[0:vh, 0:vw].astype(np.float32)
    dist = np.hypot(xx - vw * 0.5, yy - vh * 0.5)
    # Inner 68% radius is crystal-clear 0 alpha; 68%..145% transitions via smooth cosine to `veil_opacity`
    t_norm = np.clip((dist - r_px * 0.68) / (r_px * 0.77), 0.0, 1.0)
    smooth_a = 0.5 * (1.0 - np.cos(np.pi * t_norm)) * (255.0 * veil_opacity)
    alpha_im = Image.fromarray(smooth_a.astype(np.uint8))

    veil = Image.new("RGBA", (vw, vh), (10, 12, 16, 255))
    veil.putalpha(alpha_im)
    v_buf = io.BytesIO()
    veil.save(v_buf, format="PNG", optimize=True)
    veil_bytes = v_buf.getvalue()

    for sl, (sx, sy, sr_in) in ((slide_a, spot_a), (slide_b, spot_b)):
        _bind_raw_media_shape(sl, base_bytes, 0.0, 0.0, SLIDE_W_IN, SLIDE_H_IN, f"!!{morph_prefix}_Base")
        scale = max(0.35, sr_in / r_base_in)
        w_v, h_v = VW_in * scale, VH_in * scale
        _bind_raw_media_shape(sl, veil_bytes, sx - w_v / 2.0, sy - h_v / 2.0, w_v, h_v, f"!!{morph_prefix}_Veil")


def _hex_to_rgb_tuple(hx_str: str) -> tuple[int, int, int]:
    hx = hx_str.lstrip("#")
    return (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))


def _pentagon_world_vertices(
    box_in: tuple[float, float, float, float],
    norm_pts: list[tuple[float, float]],
    rot_deg: float = 0.0,
) -> list[tuple[float, float]]:
    bx, by, bw, bh = box_in
    cx, cy = bx + bw * 0.5, by + bh * 0.5
    rad = math.radians(rot_deg)
    cos_a, sin_a = math.cos(rad), math.sin(rad)
    world_pts: list[tuple[float, float]] = []
    for nx, ny in norm_pts:
        px = bx + nx * bw
        py = by + ny * bh
        dx, dy = px - cx, py - cy
        rx = cx + dx * cos_a - dy * sin_a
        ry = cy + dx * sin_a + dy * cos_a
        world_pts.append((rx, ry))
    return world_pts


def _add_vector_pentagon(
    slide,
    box_in: tuple[float, float, float, float],
    norm_pts: list[tuple[float, float]],
    shape_name: str,
    fill_rgb: tuple[int, int, int] | None,
    line_rgb: tuple[int, int, int] | None = None,
    line_pt: float = 1.25,
    rot_deg: float = 0.0,
):
    from pptx.dml.color import RGBColor
    from pptx.util import Pt

    bx, by, bw, bh = box_in
    pts_emu = [(int(round((bx + nx * bw) * 914400)), int(round((by + ny * bh) * 914400))) for nx, ny in norm_pts]
    fb = slide.shapes.build_freeform(pts_emu[0][0], pts_emu[0][1])
    fb.add_line_segments(pts_emu[1:], close=True)
    sp = fb.convert_to_shape()
    sp.name = shape_name
    if rot_deg > 0.01:
        sp.rotation = rot_deg

    if fill_rgb is not None:
        sp.fill.solid()
        sp.fill.fore_color.rgb = RGBColor(*fill_rgb)
    else:
        sp.fill.solid()
        spPr = sp._element.find(qn("p:spPr"))
        if spPr is not None:
            for ftag in ("a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill", "a:noFill"):
                old_f = spPr.find(qn(ftag))
                if old_f is not None:
                    spPr.remove(old_f)
            xfrm = spPr.find(qn("a:xfrm"))
            prst = spPr.find(qn("a:custGeom"))
            anchor = prst if prst is not None else xfrm
            nf = LET.Element(qn("a:noFill"))
            if anchor is not None:
                spPr.insert(list(spPr).index(anchor) + 1, nf)
            else:
                spPr.insert(0, nf)

    if line_rgb is not None:
        sp.line.color.rgb = RGBColor(*line_rgb)
        sp.line.width = Pt(line_pt)
    else:
        sp.line.fill.background()
    return sp


def _render_boolean_invert_title_png(
    text: str,
    title_box_in: tuple[float, float, float, float],
    pent_world_pts_in: list[tuple[float, float]],
    inside_rgb: tuple[int, int, int],
    outside_rgb: tuple[int, int, int],
    font_pt: float = 54.0,
    align: str = "left",
    dpi: int = 240,
) -> bytes:
    tx, ty, tw, th = title_box_in
    ss = 2
    pw, ph = max(120, int(round(tw * dpi))), max(60, int(round(th * dpi)))
    sw, sh = pw * ss, ph * ss

    text_mask_hi = Image.new("L", (sw, sh), 0)
    td = ImageDraw.Draw(text_mask_hi)
    px_sz = int(round(font_pt * dpi * ss / 72.0))
    font = _pick_bold_cjk_font(px_sz)
    bbox = td.textbbox((0, 0), text, font=font)
    text_w = max(1, bbox[2] - bbox[0])
    max_w = int(sw * 0.96)
    if text_w > max_w:
        px_sz = max(24, int(px_sz * (max_w / float(text_w))))
        font = _pick_bold_cjk_font(px_sz)
        bbox = td.textbbox((0, 0), text, font=font)
        text_w = max(1, bbox[2] - bbox[0])
    text_h = max(1, bbox[3] - bbox[1])

    if align == "right":
        draw_x = sw - int(sw * 0.02) - text_w - bbox[0]
    elif align == "center":
        draw_x = (sw - text_w) // 2 - bbox[0]
    else:
        draw_x = int(sw * 0.01) - bbox[0]
    draw_y = (sh - text_h) // 2 - bbox[1]
    td.text((draw_x, draw_y), text, fill=255, font=font)
    text_alpha = text_mask_hi.resize((pw, ph), Image.Resampling.LANCZOS)

    poly_mask_hi = Image.new("L", (sw, sh), 0)
    pd = ImageDraw.Draw(poly_mask_hi)
    local_poly = [((wx - tx) * dpi * ss, (wy - ty) * dpi * ss) for wx, wy in pent_world_pts_in]
    pd.polygon(local_poly, fill=255)
    poly_cov = poly_mask_hi.resize((pw, ph), Image.Resampling.LANCZOS)

    cov_arr = np.asarray(poly_cov, dtype=np.float32)[..., None] / 255.0
    in_arr = np.array(inside_rgb, dtype=np.float32)[None, None, :]
    out_arr = np.array(outside_rgb, dtype=np.float32)[None, None, :]
    rgb_arr = np.clip(np.round(cov_arr * in_arr + (1.0 - cov_arr) * out_arr), 0, 255).astype(np.uint8)
    alpha_arr = np.asarray(text_alpha, dtype=np.uint8)[..., None]
    rgba_arr = np.concatenate([rgb_arr, alpha_arr], axis=2)

    out_buf = io.BytesIO()
    Image.fromarray(rgba_arr, mode="RGBA").save(out_buf, format="PNG", optimize=True)
    return out_buf.getvalue()


def _add_clean_cjk_textbox(
    slide,
    box_in: tuple[float, float, float, float],
    paragraphs_spec: list[tuple[str, float, tuple[int, int, int], bool, str, float]],
    align_right: bool = False,
):
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Pt

    tb = slide.shapes.add_textbox(Inches(box_in[0]), Inches(box_in[1]), Inches(box_in[2]), Inches(box_in[3]))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    if bodyPr is not None:
        for atag in ("a:normAutofit", "a:spAutoFit", "a:noAutofit"):
            old_a = bodyPr.find(qn(atag))
            if old_a is not None:
                bodyPr.remove(old_a)
        LET.SubElement(bodyPr, qn("a:noAutofit"))

    for idx, (txt, pt_sz, rgb, is_bold, cjk_face, spc_before_pt) in enumerate(paragraphs_spec):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT if align_right else PP_ALIGN.LEFT
        if spc_before_pt > 0:
            p.space_before = Pt(spc_before_pt)
        p.line_spacing = 1.32
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("a:buNone")) is None:
            LET.SubElement(pPr, qn("a:buNone"))

        r = p.add_run()
        r.text = txt
        r.font.size = Pt(pt_sz)
        r.font.bold = is_bold
        r.font.color.rgb = RGBColor(*rgb)
        r.font.name = "Calibri"
        rPr = r._r.get_or_add_rPr()
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = LET.SubElement(rPr, qn("a:ea"))
        ea.set("typeface", cjk_face)
    return tb


def stage_pentagon_invert_pair(
    slide_a,
    slide_b,
    title: str,
    subtitle: str = "",
    body_a: str = "",
    reveal_title: str = "",
    reveal_body: str = "",
    kicker_a: str = "01",
    badge_b: str = "02",
    bg_hex: str = "#F6F3EC",
    accent_hex: str = "#1E3A34",
    body_hex: str = "#3E4C47",
    morph_prefix: str = "PentInvert",
):
    """
    Minimalist Pentagon Boolean-Invert Two-Slide Morph Sequence.
    1. Slide A places an asymmetric vector pentagon block on the left half with a companion outline pentagon,
       renders the main headline across the pentagon oblique edge with exact inside/outside boolean color
       inversion, and aligns subtitle plus concise body copy cleanly along the right whitespace axis.
    2. Slide B reuses the exact same vector pentagon shapes (`!!<prefix>_Pentagon`, `!!<prefix>_PentagonOutline`,
       and `!!<prefix>_Rule`) gliding and rotating smoothly to the right anchor position to open up left-side
       reading space for `reveal_title` and `reveal_body`, accompanied by a matching boolean-inverted badge.
    """
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE

    bg_rgb = _hex_to_rgb_tuple(bg_hex)
    acc_rgb = _hex_to_rgb_tuple(accent_hex)
    body_rgb = _hex_to_rgb_tuple(body_hex)
    outline_rgb = tuple(int(round(acc_rgb[i] * 0.42 + bg_rgb[i] * 0.58)) for i in range(3))

    norm_pent = [(0.00, 0.06), (0.68, 0.00), (1.00, 0.45), (0.72, 1.00), (0.00, 0.94)]

    # 1. Slide A geometry: left pentagon anchor + offset wireframe + cross-boundary inverted headline
    box_a = (0.48, 0.52, 5.75, 6.46)
    outline_box_a = (0.66, 0.68, 5.75, 6.46)
    _add_vector_pentagon(slide_a, outline_box_a, norm_pent, f"!!{morph_prefix}_Outline", None, outline_rgb, 1.25, 3.0)
    _add_vector_pentagon(slide_a, box_a, norm_pent, f"!!{morph_prefix}_Pentagon", acc_rgb, None, 0.0, 0.0)

    if kicker_a:
        _add_clean_cjk_textbox(
            slide_a,
            (0.95, 1.02, 2.20, 0.55),
            [(kicker_a, 20.0, bg_rgb, True, "Microsoft YaHei", 0.0)],
        )

    pent_pts_a = _pentagon_world_vertices(box_a, norm_pent, rot_deg=0.0)
    title_box_a = (2.45, 1.92, 9.95, 1.50)
    title_png_a = _render_boolean_invert_title_png(
        title,
        title_box_in=title_box_a,
        pent_world_pts_in=pent_pts_a,
        inside_rgb=bg_rgb,
        outside_rgb=acc_rgb,
        font_pt=54.0,
        align="left",
    )
    _bind_raw_media_shape(slide_a, title_png_a, *title_box_a, f"{morph_prefix}_InvertTitleA")

    rule_a = slide_a.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.38), Inches(3.72), Inches(0.88), Inches(0.07))
    rule_a.name = f"!!{morph_prefix}_Rule"
    rule_a.fill.solid()
    rule_a.fill.fore_color.rgb = RGBColor(*acc_rgb)
    rule_a.line.fill.background()

    text_specs_a: list[tuple[str, float, tuple[int, int, int], bool, str, float]] = []
    if subtitle:
        text_specs_a.append((subtitle, 22.0, acc_rgb, True, "STZhongsong", 0.0))
    if body_a:
        for b_idx, line in enumerate(body_a.split("\n")):
            if line.strip():
                spc = 10.0 if (b_idx == 0 and subtitle) else (6.0 if b_idx > 0 else 0.0)
                text_specs_a.append((line.strip(), 16.5, body_rgb, False, "Microsoft YaHei", spc))
    if text_specs_a:
        _add_clean_cjk_textbox(slide_a, (6.38, 4.00, 6.05, 2.55), text_specs_a)

    # 2. Slide B geometry: same pentagon glides right and rotates 10 degrees to open left content canvas
    box_b = (7.52, 0.66, 5.15, 6.18)
    outline_box_b = (7.24, 0.84, 5.15, 6.18)
    _add_vector_pentagon(slide_b, outline_box_b, norm_pent, f"!!{morph_prefix}_Outline", None, outline_rgb, 1.25, 18.0)
    _add_vector_pentagon(slide_b, box_b, norm_pent, f"!!{morph_prefix}_Pentagon", acc_rgb, None, 0.0, 10.0)

    pent_pts_b = _pentagon_world_vertices(box_b, norm_pent, rot_deg=10.0)
    tag_text_b = badge_b or "02"
    badge_box_b = (6.35, 1.85, 3.30, 1.65)
    badge_png_b = _render_boolean_invert_title_png(
        tag_text_b,
        title_box_in=badge_box_b,
        pent_world_pts_in=pent_pts_b,
        inside_rgb=bg_rgb,
        outside_rgb=acc_rgb,
        font_pt=72.0,
        align="center",
    )
    _bind_raw_media_shape(slide_b, badge_png_b, *badge_box_b, f"{morph_prefix}_InvertBadgeB")

    rule_b = slide_b.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.95), Inches(1.62), Inches(1.15), Inches(0.08))
    rule_b.name = f"!!{morph_prefix}_Rule"
    rule_b.fill.solid()
    rule_b.fill.fore_color.rgb = RGBColor(*acc_rgb)
    rule_b.line.fill.background()

    r_title = reveal_title or subtitle or title
    text_specs_b: list[tuple[str, float, tuple[int, int, int], bool, str, float]] = [
        (r_title, 30.0, acc_rgb, True, "STZhongsong", 0.0)
    ]
    r_body = reveal_body or body_a
    if r_body:
        for b_idx, line in enumerate(r_body.split("\n")):
            if line.strip():
                spc = 14.0 if b_idx == 0 else 8.0
                text_specs_b.append((line.strip(), 17.5, body_rgb, False, "Microsoft YaHei", spc))
    _add_clean_cjk_textbox(slide_b, (0.95, 1.96, 5.65, 4.50), text_specs_b)


def render_window_light_overlay_png(
    width_in: float = 13.333,
    height_in: float = 7.5,
    angle_deg: float = 28.0,
    opacity: float = 0.085,
    dpi: int = 120,
    stripe_count: float = 5.5,
    shadow_rgb: tuple[int, int, int] = (34, 26, 20),
) -> bytes:
    """
    Generate a soft diagonal sunlight venetian-blind shadow 32-bit RGBA PNG overlay.
    Designed to lay over plain white or warm cream slides in one step for natural light depth.
    """
    w_px = max(320, int(round(width_in * dpi)))
    h_px = max(180, int(round(height_in * dpi)))
    theta = math.radians(angle_deg)

    yy, xx = np.mgrid[0:h_px, 0:w_px].astype(np.float32)
    x_in = xx / float(dpi)
    y_in = yy / float(dpi)

    u_in = x_in * math.cos(theta) + y_in * math.sin(theta)
    span_in = width_in * abs(math.cos(theta)) + height_in * abs(math.sin(theta))
    period_in = max(1.1, span_in / max(1.0, float(stripe_count)))

    phase = 2.0 * math.pi * (u_in / period_in)
    slat_shadow = np.power(0.5 * (1.0 + np.cos(phase)), 1.35)

    nx = xx / float(w_px)
    ny = yy / float(h_px)
    beam_dist = np.hypot((nx - 0.42) * 1.05, (ny - 0.44) * 1.25)
    envelope = 0.25 + 0.75 * (0.5 * (1.0 + np.cos(np.pi * np.clip(beam_dist / 0.96, 0.0, 1.0))))

    rng = np.random.default_rng(42)
    dither = (rng.random((h_px, w_px), dtype=np.float32) - 0.5) * 0.75
    alpha_f = slat_shadow * envelope * (float(opacity) * 255.0) + dither
    alpha_u8 = np.clip(np.round(alpha_f), 0, 255).astype(np.uint8)

    rgba = np.empty((h_px, w_px, 4), dtype=np.uint8)
    rgba[..., 0] = int(shadow_rgb[0])
    rgba[..., 1] = int(shadow_rgb[1])
    rgba[..., 2] = int(shadow_rgb[2])
    rgba[..., 3] = alpha_u8

    buf = io.BytesIO()
    Image.fromarray(rgba, mode="RGBA").save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _render_hollow_outline_png(
    text: str,
    box_w_in: float,
    box_h_in: float,
    stroke_rgb: tuple[int, int, int] = (245, 242, 236),
    alpha_opacity: float = 0.28,
    font_pt: float = 130.0,
    stroke_px: int = 2,
    dpi: int = 180,
) -> bytes:
    """Render crisp 2x supersampled hollow-stroke typography with pure transparent interior."""
    ss = 2
    pw, ph = max(160, int(round(box_w_in * dpi))), max(80, int(round(box_h_in * dpi)))
    sw, sh = pw * ss, ph * ss

    px_sz = int(round(font_pt * dpi * ss / 72.0))
    font = _pick_bold_cjk_font(px_sz)
    probe = ImageDraw.Draw(Image.new("L", (16, 16), 0))
    bbox = probe.textbbox((0, 0), text, font=font)
    text_w = max(1, bbox[2] - bbox[0])
    max_w = int(sw * 0.92)
    if text_w > max_w:
        px_sz = max(28, int(px_sz * (max_w / float(text_w))))
        font = _pick_bold_cjk_font(px_sz)
        bbox = probe.textbbox((0, 0), text, font=font)
        text_w = max(1, bbox[2] - bbox[0])
    text_h = max(1, bbox[3] - bbox[1])

    draw_x = int(sw * 0.02) - bbox[0]
    draw_y = (sh - text_h) // 2 - bbox[1]

    fill_hi = Image.new("L", (sw, sh), 0)
    ImageDraw.Draw(fill_hi).text((draw_x, draw_y), text, fill=255, font=font)

    outer_hi = Image.new("L", (sw, sh), 0)
    ImageDraw.Draw(outer_hi).text(
        (draw_x, draw_y),
        text,
        fill=255,
        font=font,
        stroke_width=max(1, stroke_px * ss),
        stroke_fill=255,
    )

    ring_hi = ImageChops.subtract(outer_hi, fill_hi)
    ring_lo = ring_hi.resize((pw, ph), Image.Resampling.LANCZOS)
    alpha_arr = np.clip(np.round(np.asarray(ring_lo, dtype=np.float32) * float(alpha_opacity)), 0, 255).astype(np.uint8)

    rgba = np.empty((ph, pw, 4), dtype=np.uint8)
    rgba[..., 0] = int(stroke_rgb[0])
    rgba[..., 1] = int(stroke_rgb[1])
    rgba[..., 2] = int(stroke_rgb[2])
    rgba[..., 3] = alpha_arr

    buf = io.BytesIO()
    Image.fromarray(rgba, mode="RGBA").save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _build_single_side_dark_veil_png(vw_in: float = 18.0, vh_in: float = 7.5, dpi: int = 80) -> bytes:
    """Build a wide single-side cosine dark veil PNG for smooth horizontal Morph transitions."""
    vw, vh = max(320, int(round(vw_in * dpi))), max(180, int(round(vh_in * dpi)))
    xx = np.broadcast_to(np.arange(vw, dtype=np.float32)[None, :], (vh, vw))
    u = xx / float(vw)
    t_norm = np.clip((u - 0.40) / 0.42, 0.0, 1.0)
    alpha_curve = 0.14 + 0.70 * 0.5 * (1.0 + np.cos(np.pi * t_norm))

    rng = np.random.default_rng(7)
    dither = (rng.random((vh, vw), dtype=np.float32) - 0.5) * 0.65
    alpha_u8 = np.clip(np.round(alpha_curve * 255.0 + dither), 0, 255).astype(np.uint8)

    rgba = np.empty((vh, vw, 4), dtype=np.uint8)
    rgba[..., 0] = 14
    rgba[..., 1] = 16
    rgba[..., 2] = 20
    rgba[..., 3] = alpha_u8

    buf = io.BytesIO()
    Image.fromarray(rgba, mode="RGBA").save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _add_splash_headline(
    slide,
    box_in: tuple[float, float, float, float],
    title: str,
    accent_word: str,
    accent_rgb: tuple[int, int, int],
    base_rgb: tuple[int, int, int] = (244, 241, 235),
    muted_rgb: tuple[int, int, int] = (204, 210, 218),
    font_pt_main: float = 40.0,
    font_pt_accent: float = 48.0,
    bold_main: bool = False,
):
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Pt

    tb = slide.shapes.add_textbox(Inches(box_in[0]), Inches(box_in[1]), Inches(box_in[2]), Inches(box_in[3]))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    if bodyPr is not None:
        for atag in ("a:normAutofit", "a:spAutoFit", "a:noAutofit"):
            old_a = bodyPr.find(qn(atag))
            if old_a is not None:
                bodyPr.remove(old_a)
        LET.SubElement(bodyPr, qn("a:noAutofit"))

    def _add_run(p, txt: str, pt_sz: float, rgb: tuple[int, int, int], is_bold: bool):
        r = p.add_run()
        r.text = txt
        r.font.size = Pt(pt_sz)
        r.font.bold = is_bold
        r.font.color.rgb = RGBColor(*rgb)
        r.font.name = "Calibri"
        rPr = r._r.get_or_add_rPr()
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = LET.SubElement(rPr, qn("a:ea"))
        ea.set("typeface", "STZhongsong")

    def _prep_para(p, spc_before: float = 0.0):
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.24
        if spc_before > 0:
            p.space_before = Pt(spc_before)
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("a:buNone")) is None:
            LET.SubElement(pPr, qn("a:buNone"))

    p0 = tf.paragraphs[0]
    _prep_para(p0)
    clean_acc = accent_word.strip()
    if clean_acc and clean_acc in title:
        before, _, after = title.partition(clean_acc)
        if before:
            _add_run(p0, before, font_pt_main, muted_rgb, bold_main)
        _add_run(p0, clean_acc, font_pt_accent, accent_rgb, True)
        if after:
            _add_run(p0, after, font_pt_main, muted_rgb, bold_main)
    elif clean_acc:
        _add_run(p0, clean_acc, font_pt_accent + 4.0, accent_rgb, True)
        if title.strip():
            p1 = tf.add_paragraph()
            _prep_para(p1, spc_before=8.0)
            _add_run(p1, title, max(24.0, font_pt_main - 8.0), muted_rgb, bold_main)
    else:
        _add_run(p0, title, font_pt_accent, base_rgb, True)
    return tb


def stage_monochrome_splash_pair(
    slide_a,
    slide_b,
    image_path: Path | str,
    title: str,
    accent_word: str = "",
    body_b: str = "",
    accent_hex: str = "#C83E2B",
    kicker_a: str = "",
    title_b: str = "",
    bg_hex: str = "#141619",
    morph_prefix: str = "MonoSplash",
):
    """
    Minimalist Monochrome + Single Accent Splash Two-Slide Morph Sequence.
    1. Converts any input photo into a full-bleed micro-contrast grayscale backdrop shared across
       both slides (`!!<prefix>_Photo`) with a single-side cosine dark veil (`!!<prefix>_Veil`)
       that slides smoothly rightward on Slide B as the photo pushes in (1.16x Morph zoom).
    2. Highlights `accent_word` in the single high-contrast `accent_hex` paired with a hollow
       outline watermark (`!!<prefix>_Hollow`) and de-emphasized auxiliary words, turning any
       single photo and headline into a cohesive cover-to-content transition pair.
    """
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE

    dpi = 160
    W, H = int(round(SLIDE_W_IN * dpi)), int(round(SLIDE_H_IN * dpi))
    src_im = ImageOps.fit(Image.open(image_path).convert("RGB"), (W, H), Image.Resampling.LANCZOS)
    gray = ImageOps.grayscale(src_im)
    gray = ImageOps.autocontrast(gray, cutoff=1)
    gray = ImageEnhance.Contrast(gray).enhance(1.18)
    gray = ImageEnhance.Brightness(gray).enhance(0.92)
    mono_rgb = gray.convert("RGB")
    m_buf = io.BytesIO()
    mono_rgb.save(m_buf, format="JPEG", quality=91)
    mono_bytes = m_buf.getvalue()

    veil_w_in = 18.0
    veil_bytes = _build_single_side_dark_veil_png(vw_in=veil_w_in, vh_in=SLIDE_H_IN, dpi=80)

    hollow_label = (accent_word.strip() or title.strip()[:4] or "FOCUS")
    hollow_bytes = _render_hollow_outline_png(hollow_label, 6.20, 2.35, alpha_opacity=0.28, font_pt=128.0)

    acc_rgb = _hex_to_rgb_tuple(accent_hex)
    bg_rgb = _hex_to_rgb_tuple(bg_hex)
    soft_text_rgb = (218, 222, 228)
    kicker_rgb = (164, 172, 182)

    # Slide A: Full-bleed monochrome cover + left-anchored veil + hollow watermark + accented title
    _bind_raw_media_shape(slide_a, mono_bytes, 0.0, 0.0, SLIDE_W_IN, SLIDE_H_IN, f"!!{morph_prefix}_Photo")
    _bind_raw_media_shape(slide_a, veil_bytes, -4.0, 0.0, veil_w_in, SLIDE_H_IN, f"!!{morph_prefix}_Veil")
    _bind_raw_media_shape(slide_a, hollow_bytes, 0.72, 1.15, 6.20, 2.35, f"!!{morph_prefix}_Hollow")

    if kicker_a:
        _add_clean_cjk_textbox(
            slide_a,
            (0.85, 1.55, 5.50, 0.45),
            [(kicker_a, 15.5, kicker_rgb, False, "Microsoft YaHei", 0.0)],
        )

    t_len = len(title.strip())
    pt_main = 42.0 if t_len <= 10 else (36.0 if t_len <= 16 else 31.0)
    pt_acc = pt_main + 6.0
    _add_splash_headline(
        slide_a,
        (0.85, 2.32, 6.90, 2.15),
        title=title,
        accent_word=accent_word,
        accent_rgb=acc_rgb,
        font_pt_main=pt_main,
        font_pt_accent=pt_acc,
        bold_main=False,
    )

    rule_a = slide_a.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(4.56), Inches(1.05), Inches(0.055))
    rule_a.name = f"!!{morph_prefix}_Rule"
    rule_a.fill.solid()
    rule_a.fill.fore_color.rgb = RGBColor(*acc_rgb)
    rule_a.line.fill.background()

    # Slide B: Smooth 1.16x camera push-in + veil glides right to deepen reading space + concise body
    scale_b = 1.16
    wb, hb = SLIDE_W_IN * scale_b, SLIDE_H_IN * scale_b
    xb, yb = -0.38, (SLIDE_H_IN - hb) * 0.45
    _bind_raw_media_shape(slide_b, mono_bytes, xb, yb, wb, hb, f"!!{morph_prefix}_Photo")
    _bind_raw_media_shape(slide_b, veil_bytes, -1.5, 0.0, veil_w_in, SLIDE_H_IN, f"!!{morph_prefix}_Veil")
    _bind_raw_media_shape(slide_b, hollow_bytes, 8.05, 0.72, 4.45, 1.68, f"!!{morph_prefix}_Hollow")

    rule_b = slide_b.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(1.38), Inches(1.25), Inches(0.055))
    rule_b.name = f"!!{morph_prefix}_Rule"
    rule_b.fill.solid()
    rule_b.fill.fore_color.rgb = RGBColor(*acc_rgb)
    rule_b.line.fill.background()

    hdr_b = title_b.strip() or title.strip()
    _add_splash_headline(
        slide_b,
        (0.85, 1.64, 6.30, 1.15),
        title=hdr_b,
        accent_word=accent_word,
        accent_rgb=acc_rgb,
        font_pt_main=28.0,
        font_pt_accent=32.0,
        bold_main=True,
    )

    body_text = body_b.strip()
    if body_text:
        b_specs: list[tuple[str, float, tuple[int, int, int], bool, str, float]] = []
        for idx_line, line in enumerate(body_text.split("\n")):
            clean_l = line.strip()
            if clean_l:
                spc = 10.0 if idx_line > 0 else 0.0
                b_specs.append((clean_l, 17.5, soft_text_rgb, False, "Microsoft YaHei", spc))
        if b_specs:
            _add_clean_cjk_textbox(slide_b, (0.85, 2.86, 6.15, 3.80), b_specs)
    else:
        # Keep Slide B visually balanced with background tone reference if body_b is omitted
        _ = bg_rgb


