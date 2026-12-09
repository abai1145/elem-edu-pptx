"""Slide Visual Reverse-Engineering & Rapid Reproduction Engine (`blueprint_extractor.py`).

Given ANY reference slide screenshot or tutorial video keyframe (.png / .jpg), automatically extracts
deterministic reproduction parameters in <0.3s without LLM coordinate guessing:
  1. Exact 60-30-10 Palette (`bgHex`, `inkHex`, `mutedInkHex`, `accentHex`, `accentPct`, `themeMode`:
     `minimal_light` | `dark_stage` | `tinted_branch`).
  2. Authentic Margins & Whitespace Ratio mapped directly onto a `13.333" x 7.500"` 16:9 canvas.
  3. X/Y Projection-Profile Gutter Detection -> Major Layout Zones (`{id, role_hint, x, y, w, h}` in inches!)
     and Layout Topology classification (`split_hero`, `asymmetric_35_65`, `three_column`, `four_column`,
     `top_bottom_bands`, `minimal_focus`, `multi_zone_bento`).
  4. Optional `--emit-js <path>`: emits a ready-to-customize `PptxGenJS` reproduction starter script
     with the measured palette & exact inch zones pre-wired!
"""
import argparse
import json
import math
from pathlib import Path
from PIL import Image

SLIDE_W_IN = 13.333
SLIDE_H_IN = 7.500


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    return "{:02X}{:02X}{:02X}".format(
        max(0, min(255, int(round(rgb[0])))),
        max(0, min(255, int(round(rgb[1])))),
        max(0, min(255, int(round(rgb[2])))),
    )


def _color_dist(c1: tuple[float, float, float], c2: tuple[float, float, float]) -> float:
    return math.sqrt((c1[0] - c2[0]) ** 2 + (c1[1] - c2[1]) ** 2 + (c1[2] - c2[2]) ** 2)


def _saturation_lum(r: float, g: float, b: float) -> tuple[float, float]:
    mx = max(r, g, b) / 255.0
    mn = min(r, g, b) / 255.0
    lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    sat = 0.0 if mx <= 1e-5 else (mx - mn) / mx
    return sat, lum


def _find_1d_runs(proj: list[float], min_density: float, min_run_px: int, merge_gap_px: int) -> list[tuple[int, int]]:
    runs: list[tuple[int, int]] = []
    n = len(proj)
    i = 0
    while i < n:
        if proj[i] >= min_density:
            j = i
            while j < n and proj[j] >= min_density:
                j += 1
            runs.append((i, j))
            i = j
        else:
            i += 1
    if not runs:
        return []
    merged = [runs[0]]
    for st, ed in runs[1:]:
        prev_st, prev_ed = merged[-1]
        if st - prev_ed <= merge_gap_px:
            merged[-1] = (prev_st, ed)
        else:
            merged.append((st, ed))
    return [(s, e) for s, e in merged if (e - s) >= min_run_px]


def extract_slide_blueprint(image_path: Path) -> dict:
    W, H = 480, 270
    im = Image.open(image_path).convert("RGB").resize((W, H), Image.Resampling.BILINEAR)
    px = list(im.get_flattened_data()) if hasattr(im, "get_flattened_data") else list(im.getdata())

    # 1. Estimate background color from outer border + quantized mode
    border_bins: dict[tuple[int, int, int], list[tuple[int, int, int]]] = {}
    for y in range(H):
        for x in range(W):
            if x < 10 or x >= W - 10 or y < 8 or y >= H - 8:
                r, g, b = px[y * W + x]
                q = (r >> 3, g >> 3, b >> 3)
                border_bins.setdefault(q, []).append((r, g, b))
    best_bin = max(border_bins.values(), key=len)
    bg_rgb = (
        sum(c[0] for c in best_bin) / len(best_bin),
        sum(c[1] for c in best_bin) / len(best_bin),
        sum(c[2] for c in best_bin) / len(best_bin),
    )
    bg_sat, bg_lum = _saturation_lum(*bg_rgb)
    if bg_lum >= 0.90 and bg_sat <= 0.06:
        theme_mode = "minimal_light"
    elif bg_lum < 0.32:
        theme_mode = "dark_stage"
    else:
        theme_mode = "tinted_branch"

    # 2. Foreground mask, ink tones & accent cluster
    fg_mask = [[0] * W for _ in range(H)]
    fg_count = 0
    ink_candidates = []
    accent_bins: dict[tuple[int, int, int], list[tuple[int, int, int]]] = {}
    total_px = W * H

    for y in range(H):
        for x in range(W):
            r, g, b = px[y * W + x]
            dist = _color_dist((r, g, b), bg_rgb)
            if dist > 22.0:
                fg_mask[y][x] = 1
                fg_count += 1
                sat, lum = _saturation_lum(r, g, b)
                chroma = (max(r, g, b) - min(r, g, b)) / 255.0
                if sat >= 0.25 and chroma >= 0.18 and 0.10 <= lum <= 0.88:
                    hq = (r >> 4, g >> 4, b >> 4)
                    accent_bins.setdefault(hq, []).append((r, g, b))
                elif dist > 65.0 and chroma < 0.18:
                    ink_candidates.append((lum, r, g, b))

    whitespace_pct = round(100.0 * (1.0 - fg_count / total_px), 1)

    if ink_candidates:
        # Darkest 25% for light themes, brightest 25% for dark themes
        ink_candidates.sort(key=lambda t: t[0], reverse=(theme_mode == "dark_stage"))
        top_k = ink_candidates[: max(1, len(ink_candidates) // 4)]
        ink_rgb = (
            sum(c[1] for c in top_k) / len(top_k),
            sum(c[2] for c in top_k) / len(top_k),
            sum(c[3] for c in top_k) / len(top_k),
        )
    else:
        ink_rgb = (242, 245, 248) if theme_mode == "dark_stage" else (24, 30, 38)

    muted_rgb = (
        ink_rgb[0] * 0.52 + bg_rgb[0] * 0.48,
        ink_rgb[1] * 0.52 + bg_rgb[1] * 0.48,
        ink_rgb[2] * 0.52 + bg_rgb[2] * 0.48,
    )
    line_rgb = (
        ink_rgb[0] * 0.16 + bg_rgb[0] * 0.84,
        ink_rgb[1] * 0.16 + bg_rgb[1] * 0.84,
        ink_rgb[2] * 0.16 + bg_rgb[2] * 0.84,
    )

    if accent_bins:
        best_acc = max(
            accent_bins.values(),
            key=lambda arr: len(arr) * (0.4 + _saturation_lum(*(arr[0]))[0]),
        )
        best_acc.sort(key=lambda c: max(c) - min(c), reverse=True)
        core_acc = best_acc[: max(1, (len(best_acc) + 2) // 3)]
        accent_rgb = (
            sum(c[0] for c in core_acc) / len(core_acc),
            sum(c[1] for c in core_acc) / len(core_acc),
            sum(c[2] for c in core_acc) / len(core_acc),
        )
        accent_pct = round(100.0 * sum(len(v) for v in accent_bins.values()) / total_px, 1)
    else:
        accent_rgb = (30, 78, 140) if theme_mode != "dark_stage" else (110, 180, 255)
        accent_pct = 0.0

    # 3. Bounding margins & 2-level recursive X/Y projection zone decomposition
    ys_active = [y for y in range(H) if sum(fg_mask[y]) >= 3]
    xs_active = [x for x in range(W) if sum(fg_mask[y][x] for y in range(H)) >= 3]

    x_min = xs_active[0] if xs_active else 24
    x_max = xs_active[-1] if xs_active else W - 24
    y_min = ys_active[0] if ys_active else 20
    y_max = ys_active[-1] if ys_active else H - 20

    def px_to_x(p: float) -> float:
        return round((p / W) * SLIDE_W_IN, 3)

    def px_to_y(p: float) -> float:
        return round((p / H) * SLIDE_H_IN, 3)

    # Split vertically into horizontal bands (e.g. Title Header Band vs Content Body Band)
    y_proj = [sum(fg_mask[y][x_min : x_max + 1]) / max(1, (x_max - x_min + 1)) for y in range(H)]
    y_bands = _find_1d_runs(y_proj, min_density=0.015, min_run_px=10, merge_gap_px=10)
    if not y_bands:
        y_bands = [(y_min, y_max)]

    zones = []
    col_counts = []
    for b_idx, (by0, by1) in enumerate(y_bands):
        band_h = max(1, by1 - by0)
        x_proj = [sum(fg_mask[y][x] for y in range(by0, by1)) / band_h for x in range(W)]
        x_cols = _find_1d_runs(x_proj, min_density=0.02, min_run_px=18, merge_gap_px=14)
        if not x_cols:
            continue
        col_counts.append(len(x_cols))
        for c_idx, (cx0, cx1) in enumerate(x_cols):
            zx = px_to_x(cx0)
            zy = px_to_y(by0)
            zw = round(px_to_x(cx1) - zx, 3)
            zh = round(px_to_y(by1) - zy, 3)
            if zw < 0.35 or zh < 0.22:
                continue
            role = "header_or_title" if (b_idx == 0 and zy < 1.5 and zh < 1.65 and len(y_bands) >= 2) else f"band{b_idx+1}_col{c_idx+1}"
            zones.append({
                "id": f"Z{len(zones)+1}",
                "role_hint": role,
                "x": zx,
                "y": zy,
                "w": zw,
                "h": zh,
            })

    # Classify archetype topology
    max_cols = max(col_counts) if col_counts else 1
    if len(y_bands) == 1 and max_cols == 2:
        z_a, z_b = zones[0]["w"], zones[-1]["w"]
        ratio = min(z_a, z_b) / max(0.1, z_a + z_b)
        topology = "split_hero_50_50" if ratio > 0.42 else "asymmetric_anchor_35_65"
    elif max_cols == 3:
        topology = "three_column_matrix"
    elif max_cols >= 4:
        topology = "four_column_matrix"
    elif max_cols == 2 and len(y_bands) >= 2:
        topology = "header_plus_two_column"
    elif len(zones) <= 2 and whitespace_pct >= 72.0:
        topology = "minimal_focus_poster"
    else:
        topology = "editorial_bands_or_bento"

    return {
        "source": image_path.name,
        "canvas_in": {"w": SLIDE_W_IN, "h": SLIDE_H_IN},
        "theme_mode": theme_mode,
        "whitespace_pct": whitespace_pct,
        "palette": {
            "bg": _rgb_to_hex(bg_rgb),
            "ink": _rgb_to_hex(ink_rgb),
            "muted": _rgb_to_hex(muted_rgb),
            "line": _rgb_to_hex(line_rgb),
            "accent": _rgb_to_hex(accent_rgb),
            "accent_area_pct": accent_pct,
        },
        "margins_in": {
            "left": px_to_x(x_min),
            "right": round(SLIDE_W_IN - px_to_x(x_max), 3),
            "top": px_to_y(y_min),
            "bottom": round(SLIDE_H_IN - px_to_y(y_max), 3),
        },
        "topology": topology,
        "zones": zones,
    }


def emit_pptxgen_starter(bp: dict, out_js: Path) -> None:
    pal = bp["palette"]
    zones_code = []
    for z in bp["zones"]:
        zones_code.append(
            f'  // {z["id"]} ({z["role_hint"]}): x={z["x"]}, y={z["y"]}, w={z["w"]}, h={z["h"]}\n'
            f'  slide.addText("{z["id"]} · 替换为新主题对应内容", {{\n'
            f'    x: {z["x"]}, y: {z["y"]}, w: {z["w"]}, h: {z["h"]},\n'
            f'    fontFace: "Microsoft YaHei", fontSize: {28 if "header" in z["role_hint"] else 18},\n'
            f'    bold: {"true" if "header" in z["role_hint"] else "false"},\n'
            f'    color: C.{"INK" if "header" in z["role_hint"] else "MUTED"}, valign: "top", margin: 0,\n'
            f'  }});'
        )
    js = f"""/**
 * Auto-Reverse-Engineered PptxGenJS Reproduction Blueprint
 * Reference Source : {bp["source"]}
 * Detected Mode    : {bp["theme_mode"]} | Topology: {bp["topology"]} | Whitespace: {bp["whitespace_pct"]}%
 */
const PptxGenJS = require("pptxgenjs");

const C = {{
  BG: "{pal["bg"]}",
  INK: "{pal["ink"]}",
  MUTED: "{pal["muted"]}",
  LINE: "{pal["line"]}",
  ACCENT: "{pal["accent"]}",
}};

async function reproduceSlide() {{
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.500 inches
  const slide = pres.addSlide();
  slide.background = {{ color: C.BG }};

{chr(10).join(zones_code)}

  await pres.writeFile({{ fileName: "Reproduced_Slide.pptx" }});
}}

reproduceSlide().catch(console.error);
"""
    out_js.parent.mkdir(parents=True, exist_ok=True)
    out_js.write_text(js, encoding="utf-8")


def main() -> None:
    ap = argparse.ArgumentParser(description="Reverse-engineer palette, margins & 13.333x7.5 inch zones from any reference slide image.")
    ap.add_argument("image", type=Path, help="Reference slide PNG/JPG screenshot or video keyframe")
    ap.add_argument("--out-json", type=Path, default=None, help="Optional JSON output path")
    ap.add_argument("--emit-js", type=Path, default=None, help="Optional PptxGenJS starter script output path")
    args = ap.parse_args()

    bp = extract_slide_blueprint(args.image)
    out_txt = json.dumps(bp, ensure_ascii=False, indent=2)
    if args.out_json:
        args.out_json.parent.mkdir(parents=True, exist_ok=True)
        args.out_json.write_text(out_txt, encoding="utf-8")
    if args.emit_js:
        emit_pptxgen_starter(bp, args.emit_js)
    print(out_txt)


if __name__ == "__main__":
    main()
