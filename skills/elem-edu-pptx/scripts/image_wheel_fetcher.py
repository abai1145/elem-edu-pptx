"""Zero-key, plug-and-play image & transparent color sticker fetcher (`image_wheel_fetcher.py`).

Single Source of Truth in `skills/elem-edu-pptx/scripts/image_wheel_fetcher.py`.
Supports unified URI specs:
  - `openverse:<query>`      : Openverse wide CC/public-domain photography (>12KB, real image/*)
  - `openverse_png:<query>`  : Openverse Wikimedia PNG illustrations (auto-skips rawpixel fake PNGs)
  - `cleveland:<query>`      : Cleveland Museum of Art CC0 (prefers 3400px `print.url`, fallback `web.url`)
  - `iconify:<query>`        : Iconify search (fluent-emoji-flat/noto/twemoji -> full fallback) + Node `sharp` 512x512 RGBA PNG
  - `artic:<query>`          : Art Institute of Chicago CC0 IIIF (`full/1400,/0/default.jpg`)
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

DEFAULT_TIMEOUT = 8.0
MIN_IMAGE_BYTES = 12 * 1024  # 12KB threshold for photos/artworks/PNG illustrations
BROWSER_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

EDU_ICON_SYNONYMS: dict[str, str] = {
    "beaker": "test-tube",
    "flask": "test-tube",
    "experiment": "test-tube",
    "chalkboard": "blackboard",
    "blackboard": "blackboard",
    "math": "abacus",
    "calculate": "abacus",
    "book": "open-book",
    "reading": "open-book",
    "science": "microscope",
    "planet": "ringed-planet",
    "earth": "globe-showing-asia-australia",
    "idea": "light-bulb",
    "music": "musical-notes",
    "art": "artist-palette",
    "paint": "artist-palette",
    "clock": "alarm-clock",
    "time": "hourglass-done",
}


def resolve_lab_root() -> Path:
    env_ws = os.environ.get("ELEM_PPTX_WORKSPACE")
    if env_ws and Path(env_ws).exists():
        return Path(env_ws).resolve()
    here = Path(__file__).resolve()
    for parent in here.parents:
        if (parent / "node_modules" / "sharp").exists() or (parent / "03_asset_vault").exists():
            return parent
    return here.parents[3] if len(here.parents) > 3 else here.parent


LAB_ROOT = resolve_lab_root()
DEFAULT_CACHE_DIR = LAB_ROOT / "03_asset_vault" / "wheel_cache"


def _http_get(
    url: str,
    *,
    timeout: float = DEFAULT_TIMEOUT,
    headers: dict[str, str] | None = None,
) -> tuple[bytes, str]:
    req_headers = {"User-Agent": BROWSER_UA, "Accept": "*/*"}
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, headers=req_headers)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        ctype = (resp.headers.get("Content-Type") or "").split(";")[0].strip().lower()
        data = resp.read()
    return data, ctype


def _http_get_json(
    url: str,
    *,
    timeout: float = DEFAULT_TIMEOUT,
    headers: dict[str, str] | None = None,
) -> dict:
    hdrs = {"Accept": "application/json"}
    if headers:
        hdrs.update(headers)
    raw, _ = _http_get(url, timeout=timeout, headers=hdrs)
    return json.loads(raw.decode("utf-8"))


def _is_valid_image_bytes(data: bytes, ctype: str, min_bytes: int = MIN_IMAGE_BYTES) -> bool:
    if len(data) <= min_bytes:
        return False
    if ctype and not ctype.startswith("image/"):
        return False
    if data.startswith(b"\x89PNG\r\n\x1a\n") or data.startswith(b"\xff\xd8\xff") or data[:4] == b"RIFF":
        return True
    return ctype.startswith("image/")


def _find_node_sharp_cwd() -> Path:
    for cand in [LAB_ROOT, Path(__file__).resolve().parents[3], Path.cwd()]:
        if (cand / "node_modules" / "sharp").exists():
            return cand
    raise RuntimeError("node_modules/sharp not found in workspace; run `npm install` in repo root.")


def _render_svg_with_sharp(svg_bytes: bytes, out_png: Path, size_px: int = 512) -> Path:
    out_png.parent.mkdir(parents=True, exist_ok=True)
    cwd = _find_node_sharp_cwd()
    js_script = (
        "const sharp = require('sharp');"
        "const chunks = [];"
        "process.stdin.on('data', c => chunks.push(c));"
        "process.stdin.on('end', async () => {"
        "  try {"
        "    const buf = Buffer.concat(chunks);"
        f"   await sharp(buf, {{ density: 300 }})"
        f"     .resize({size_px}, {size_px}, {{ fit: 'contain', background: {{ r: 0, g: 0, b: 0, alpha: 0 }} }})"
        "      .ensureAlpha()"
        "      .png({ compressionLevel: 9 })"
        "      .toFile(process.argv[1]);"
        "  } catch (e) { console.error(e.message || e); process.exit(2); }"
        "});"
    )
    proc = subprocess.run(
        ["node", "-e", js_script, str(out_png)],
        input=svg_bytes,
        cwd=str(cwd),
        capture_output=True,
        timeout=15,
    )
    if proc.returncode != 0 or not out_png.exists():
        err = proc.stderr.decode("utf-8", errors="replace").strip()
        raise RuntimeError(f"sharp SVG->PNG failed: {err}")
    return out_png


def _fetch_openverse(query: str, is_png: bool, timeout: float) -> tuple[bytes, str]:
    q = urllib.parse.quote(query)
    if is_png:
        urls = [
            f"https://api.openverse.org/v1/images/?q={q}&extension=png&category=illustration&source=wikimedia&page_size=10",
            f"https://api.openverse.org/v1/images/?q={q}&extension=png&page_size=10",
        ]
    else:
        urls = [
            f"https://api.openverse.org/v1/images/?q={q}&aspect_ratio=wide&category=photograph&page_size=10",
            f"https://api.openverse.org/v1/images/?q={q}&category=photograph&page_size=10",
        ]

    last_err: Exception | None = None
    for api_url in urls:
        try:
            payload = _http_get_json(api_url, timeout=timeout)
        except Exception as exc:
            last_err = exc
            continue
        for item in payload.get("results") or []:
            img_url = (item.get("url") or "").strip()
            landing = (item.get("foreign_landing_url") or "").lower()
            source = (item.get("source") or "").lower()
            if not img_url:
                continue
            if "rawpixel" in img_url.lower() or "rawpixel" in landing or "rawpixel" in source:
                continue
            try:
                data, ctype = _http_get(img_url, timeout=timeout)
                if _is_valid_image_bytes(data, ctype):
                    ext = ".png" if ("png" in ctype or img_url.lower().endswith(".png")) else ".jpg"
                    return data, ext
            except Exception as exc:
                last_err = exc
                continue
    raise RuntimeError(f"Openverse returned no valid image for '{query}': {last_err}")


def _fetch_cleveland(query: str, timeout: float) -> tuple[bytes, str]:
    q = urllib.parse.quote(query)
    api_url = f"https://openaccess-api.clevelandart.org/api/artworks/?q={q}&has_image=1&cc0=1&limit=8"
    payload = _http_get_json(api_url, timeout=timeout)
    last_err: Exception | None = None
    for item in payload.get("data") or []:
        images = item.get("images") or {}
        print_url = (images.get("print") or {}).get("url")
        web_url = (images.get("web") or {}).get("url")
        candidates = [u for u in (print_url, web_url) if u and not u.lower().endswith((".tif", ".tiff"))]
        for img_url in candidates:
            try:
                data, ctype = _http_get(img_url, timeout=timeout)
                if _is_valid_image_bytes(data, ctype):
                    ext = ".png" if "png" in ctype else ".jpg"
                    return data, ext
            except Exception as exc:
                last_err = exc
                continue
    raise RuntimeError(f"Cleveland Museum returned no valid CC0 image for '{query}': {last_err}")


def _fetch_artic(query: str, timeout: float) -> tuple[bytes, str]:
    q = urllib.parse.quote(query)
    api_url = (
        f"https://api.artic.edu/api/v1/artworks/search?q={q}"
        "&query[term][is_public_domain]=true&fields=id,title,image_id&limit=5"
    )
    payload = _http_get_json(api_url, timeout=timeout)
    iiif_base = (payload.get("config") or {}).get("iiif_url") or "https://www.artic.edu/iiif/2"
    last_err: Exception | None = None
    for item in payload.get("data") or []:
        img_id = item.get("image_id")
        if not img_id:
            continue
        for width in (1400, 843):
            img_url = f"{iiif_base.rstrip('/')}/{img_id}/full/{width},/0/default.jpg"
            try:
                data, ctype = _http_get(
                    img_url,
                    timeout=timeout,
                    headers={"Referer": "https://www.artic.edu/"},
                )
                if _is_valid_image_bytes(data, ctype):
                    return data, ".jpg"
            except Exception as exc:
                last_err = exc
                continue
    raise RuntimeError(f"Art Institute of Chicago returned no valid CC0 image for '{query}': {last_err}")


def _resolve_iconify_id(query: str, timeout: float) -> tuple[str, str]:
    cleaned = query.strip()
    if ":" in cleaned:
        prefix, name = cleaned.split(":", 1)
        return prefix.strip(), name.strip()
    if "/" in cleaned:
        prefix, name = cleaned.split("/", 1)
        return prefix.strip(), name.strip()

    mapped = EDU_ICON_SYNONYMS.get(cleaned.lower(), cleaned)
    q = urllib.parse.quote(mapped)
    color_url = f"https://api.iconify.design/search?query={q}&prefixes=fluent-emoji-flat,noto,twemoji&limit=8"
    data = _http_get_json(color_url, timeout=timeout)
    icons = data.get("icons") or []
    if not icons:
        fallback_url = f"https://api.iconify.design/search?query={q}&limit=8"
        data = _http_get_json(fallback_url, timeout=timeout)
        icons = data.get("icons") or []
    if not icons:
        raise RuntimeError(f"Iconify returned no icon for '{query}' (mapped: '{mapped}')")

    pref_order = {"fluent-emoji-flat": 0, "noto": 1, "twemoji": 2}
    icons_sorted = sorted(
        icons,
        key=lambda ic: (
            pref_order.get(ic.split(":", 1)[0], 99),
            len(ic.split(":", 1)[1]) if ":" in ic else 999,
        ),
    )
    chosen = icons_sorted[0]
    prefix, name = chosen.split(":", 1)
    return prefix, name


def _fetch_iconify_svg(query: str, timeout: float) -> bytes:
    prefix, name = _resolve_iconify_id(query, timeout)
    svg_url = f"https://api.iconify.design/{urllib.parse.quote(prefix)}/{urllib.parse.quote(name)}.svg?height=512"
    svg_bytes, ctype = _http_get(svg_url, timeout=timeout)
    if b"<svg" not in svg_bytes[:512].lower():
        raise RuntimeError(f"Iconify did not return valid SVG ({ctype}): {svg_url}")
    return svg_bytes


def _default_cache_path(spec: str, ext: str, cache_dir: Path) -> Path:
    slug = re.sub(r"[^a-zA-Z0-9\u4e00-\u9fff_-]+", "_", spec).strip("_")[:48]
    digest = hashlib.sha256(spec.encode("utf-8")).hexdigest()[:12]
    return cache_dir / f"{slug}_{digest}{ext}"


def fetch_by_spec(
    spec: str,
    out_path: Path | str | None = None,
    *,
    cache_dir: Path | str | None = None,
    timeout: float = DEFAULT_TIMEOUT,
    use_cache: bool = True,
) -> Path:
    """Fetch an image or 512x512 transparent RGBA PNG sticker by unified URI spec.

    Supported schemes:
      - `openverse:<query>`
      - `openverse_png:<query>`
      - `cleveland:<query>`
      - `iconify:<query>` (or `iconify:<prefix>:<name>`)
      - `artic:<query>`
    """
    if ":" not in spec:
        raise ValueError(
            f"Invalid spec '{spec}'. Expected '<scheme>:<query>' "
            "(openverse|openverse_png|cleveland|iconify|artic)."
        )
    scheme, query = spec.split(":", 1)
    scheme = scheme.strip().lower()
    query = query.strip()
    if not query:
        raise ValueError(f"Empty query in spec '{spec}'.")

    cdir = Path(cache_dir) if cache_dir else DEFAULT_CACHE_DIR
    cdir.mkdir(parents=True, exist_ok=True)

    target: Path | None = Path(out_path) if out_path is not None else None
    if target is not None and target.exists() and target.is_file() and target.stat().st_size > 512 and use_cache:
        return target

    # Check cache by scheme default extensions
    possible_exts = (".png",) if scheme in ("iconify", "openverse_png") else (".jpg", ".png")
    if use_cache:
        for ext in possible_exts:
            cached = _default_cache_path(spec, ext, cdir)
            if cached.exists() and cached.stat().st_size > 512:
                if target is None:
                    return cached
                final_target = (target / cached.name) if target.is_dir() else target
                final_target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(cached, final_target)
                return final_target

    if scheme == "iconify":
        svg_bytes = _fetch_iconify_svg(query, timeout=timeout)
        cached = _default_cache_path(spec, ".png", cdir)
        _render_svg_with_sharp(svg_bytes, cached, size_px=512)
        if target is None:
            return cached
        final_target = (target / cached.name) if target.is_dir() else target
        final_target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(cached, final_target)
        return final_target

    if scheme == "openverse":
        data, ext = _fetch_openverse(query, is_png=False, timeout=timeout)
    elif scheme == "openverse_png":
        data, ext = _fetch_openverse(query, is_png=True, timeout=timeout)
    elif scheme == "cleveland":
        data, ext = _fetch_cleveland(query, timeout=timeout)
    elif scheme == "artic":
        data, ext = _fetch_artic(query, timeout=timeout)
    else:
        raise ValueError(f"Unsupported URI scheme '{scheme}' in spec '{spec}'.")

    cached = _default_cache_path(spec, ext, cdir)
    cached.write_bytes(data)

    if target is None:
        return cached
    final_target = (target / cached.name) if target.is_dir() else target
    final_target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(cached, final_target)
    return final_target


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Zero-key unified image & sticker fetcher.")
    parser.add_argument("spec", help="URI spec e.g. 'openverse:forest', 'cleveland:monet', 'iconify:apple', 'artic:monet'")
    parser.add_argument("out_path", nargs="?", default=None, help="Optional output file path or directory")
    parser.add_argument("-o", "--out", dest="out_flag", default=None, help="Output file path (overrides positional)")
    parser.add_argument("--timeout", type=float, default=DEFAULT_TIMEOUT, help="HTTP timeout in seconds (default: 8.0)")
    parser.add_argument("--no-cache", action="store_true", help="Bypass local cache")
    args = parser.parse_args(argv)

    out_arg = args.out_flag or args.out_path
    res = fetch_by_spec(args.spec, out_arg, timeout=args.timeout, use_cache=not args.no_cache)
    print(str(res))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
