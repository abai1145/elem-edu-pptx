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
