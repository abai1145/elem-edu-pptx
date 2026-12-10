"""Verification & Anti-Clutter Audit Engine v3.2 for elem-edu-pptx:
1. Renders any .pptx to 1:1 authentic 1920x1080 PNGs via local Microsoft PowerPoint COM,
   or cross-platform LibreOffice + pdftoppm fallback (`--renderer auto|com|soffice`).
2. Stacks rendered slides onto ONE 4K Contact Sheet (`contact_sheet.jpg`, 3840px wide)
   so a subagent can inspect every detail in a single image read.
3. Supports `--audit-only` (fast OOXML check without rendering) and `--slides 1,3,5`
   (partial slide export and contact sheet composition).
4. Anti-clutter, typography, box-farm, and motion coverage checks:
   1) MICRO_TEXT_CLUTTER: catches tiny decorative text (< 20pt in classroom, < 13.5pt in defense).
   2) DECORATIVE_ENGLISH_TAG: catches pointless all-caps UI tags in non-English decks.
   3) UI_PROMPT_NOISE: catches on-screen click prompts that belong in speaker notes.
   4) AI_META_OR_JARGON: catches meta-phrases and template jargon unsuitable for slides.
   5) BULLET_OR_EMOJI_NOISE: catches leading bullet symbols, residual `<a:buChar>`, and emoji characters.
   6) COVER_BOX_CLUTTER / BOX_FARM_CLUTTER: catches excessive bordered/filled small boxes on cover (>= 2) or content slides (>= 5).
   7) OBJECT_MOTION_COVERAGE: parses `<p:timing>` per slide to report `anim=YES(types)` / `anim=NONE` and total coverage.
5. Optional `--check-motion`: drives PowerPoint COM `CreateVideo()` at 24fps to render animations and
   slide transitions and packs a single composite `motion_filmstrip.jpg`.
"""
import argparse
import hashlib
import io
import json
import math
import os
import re
import shutil
import statistics
import subprocess
import sys
import time
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE


def _find_ffmpeg() -> str:
    env_p = os.environ.get("FFMPEG_PATH")
    if env_p and os.path.exists(env_p):
        return env_p
    w = shutil.which("ffmpeg")
    if w:
        return w
    apps_dir = Path.home() / "Apps" / "ffmpeg"
    if apps_dir.exists():
        for exe in apps_dir.rglob("ffmpeg.exe" if os.name == "nt" else "ffmpeg"):
            return str(exe)
    return "ffmpeg"


FFMPEG = _find_ffmpeg()

PS_EXPORT_SCRIPT = r"""
param(
    [string]$PptxPath,
    [string]$OutDir,
    [int]$Width = 1920,
    [int]$Height = 1080,
    [string]$VideoPath = "",
    [string]$SlideIndices = ""
)
$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$targetSet = @{}
if ($SlideIndices -ne "") {
    foreach ($tok in $SlideIndices.Split(",")) {
        $trimmed = $tok.Trim()
        if ($trimmed -match '^\d+$') {
            $targetSet[[int]$trimmed] = $true
        }
    }
}
$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $ppt.Presentations.Open($PptxPath, -1, 0, 0)
    $idx = 1
    $exported = 0
    foreach ($slide in $pres.Slides) {
        if ($targetSet.Count -eq 0 -or $targetSet.ContainsKey($idx)) {
            $outFile = Join-Path $OutDir ("slide_{0:D2}.png" -f $idx)
            $slide.Export($outFile, "PNG", $Width, $Height)
            $exported++
        }
        $idx++
    }
    Write-Output ("EXPORTED_SLIDES=" + $exported)

    if ($VideoPath -ne "") {
        if (Test-Path $VideoPath) { Remove-Item $VideoPath -Force }
        # CreateVideo(FileName, UseTimingsAndNarrations=$true, DefaultSlideDuration=2, VertResolution=720, FramesPerSecond=24, Quality=85)
        $pres.CreateVideo($VideoPath, $true, 2, 720, 24, 85)
        $maxWait = 90
        $t = 0
        # PpMediaTaskStatus: 1=InProgress, 2=Queued, 3=Done, 4=Failed
        while ($pres.CreateVideoStatus -eq 1 -or $pres.CreateVideoStatus -eq 2) {
            Start-Sleep -Milliseconds 500
            $t++
            if ($t -gt ($maxWait * 2)) { break }
        }
        Write-Output ("VIDEO_STATUS=" + $pres.CreateVideoStatus)
    }
} finally {
    if ($pres -ne $null) { try { $pres.Close() } catch {} }
    if ($ppt -ne $null) {
        try {
            if ($ppt.Presentations.Count -eq 0) { $ppt.Quit() }
        } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
}
"""

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
RE_ALLCAPS_TAG = re.compile(r"^[A-Z][A-Z0-9\s·/\-&\.]{3,42}$")
RE_UI_PROMPT = re.compile(r"(点我|点击揭晓|点击查看|点击上方|点击下方|点击卡片|点击色卡|点击按钮|请点击|翻牌揭晓|点按揭晓)")
RE_AI_META_BRAG = re.compile(r"(极简汇报范式|汇报范式|轻松写意|配套真机|课件实景|真机实景|视觉减负双实证|原生触发|某小学\s*\d|XX小学|高密度稳态页|低密度钩子)")
RE_AI_JARGON_SMELL = re.compile(r"(破冰诊断|多维赋能|闭环赋能|核心抓手|底层抓手|时间切片展|文本编码对照|生态赋能|场域赋能|心智赋能)")
# 仅匹配行首项目符号；普通汉字或译名中间单个间隔号不会命中
RE_LEADING_BULLET = re.compile(
    r"^[\u2022\u25CF\u25CB\u25AA\u25AB\u25A0\u25A1\u25C6\u25C7\u25C8\u2023\u2043\u2219\u25E6\u27A4\u27A2\u27A3\u25B8\u25B9\u25BA\u00B7\u30FB]"
)
RE_EMOJI_CHAR = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF\u2B50\u2B55\u23F0\u23F3\u231A\u231B]")


def _photo_color_hist(data: bytes) -> tuple[str, list[float] | None]:
    """Return (md5_10, combined autocontrasted 64-bin RGB + 16-bin 4x4 spatial luminance descriptor)."""
    md5_10 = hashlib.md5(data).hexdigest()[:10]
    try:
        from PIL import ImageOps
        im_raw = Image.open(io.BytesIO(data)).convert("RGBA").resize((120, 120), Image.Resampling.BILINEAR)
        px = _pixels(im_raw)
        opaque = [(r, g, b) for r, g, b, a in px if a > 220]
        # Skip tiny icons/text cutouts or flat low-variance paper/gradient backgrounds
        if len(opaque) < 2500:
            return md5_10, None
        lum = [0.299 * r + 0.587 * g + 0.114 * b for r, g, b in opaque]
        if statistics.pstdev(lum) < 11.5:
            return md5_10, None
        # Autocontrast RGB so two unrelated dark paintings don't collapse into bin (0,0,0)
        im_ac = ImageOps.autocontrast(im_raw.convert("RGB"), cutoff=1)
        ac_px = _pixels(im_ac)
        hist = [0.0] * 64
        for idx_p, (r, g, b, a) in enumerate(px):
            if a > 220:
                ar, ag, ab = ac_px[idx_p]
                b_idx = ((ar >> 6) << 4) | ((ag >> 6) << 2) | (ab >> 6)
                hist[b_idx] += 1.0
        norm_h = math.sqrt(sum(v * v for v in hist)) or 1.0
        vec_h = [v / norm_h for v in hist]
        # Add 4x4 spatial luminance grid (weighted 0.45) to distinguish distinct compositions
        im_g = im_ac.convert("L").resize((4, 4), Image.Resampling.BILINEAR)
        g_px = [float(v) for v in _pixels(im_g)]
        g_mean = sum(g_px) / 16.0
        g_cent = [v - g_mean for v in g_px]
        norm_g = math.sqrt(sum(v * v for v in g_cent)) or 1.0
        vec_g = [0.45 * (v / norm_g) for v in g_cent]
        comb = vec_h + vec_g
        norm_c = math.sqrt(sum(v * v for v in comb)) or 1.0
        return md5_10, [v / norm_c for v in comb]
    except Exception:
        return md5_10, None


def detect_lazy_image_reuse(pptx_path: Path) -> dict[int, list[str]]:
    """Detect non-background content images lazily reused/recropped across >= 3 slides ('全文就一两张图嚼多遍')."""
    hash_to_slides: dict[str, set[int]] = {}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            media_clusters: dict[str, str] = {}
            cluster_Exemplars: list[tuple[str, list[float]]] = []
            for name in sorted(zf.namelist()):
                if name.startswith("ppt/media/") and not name.endswith("/"):
                    data = zf.read(name)
                    if len(data) <= 25 * 1024:
                        continue
                    md5_10, hist = _photo_color_hist(data)
                    assigned = md5_10
                    if hist is not None:
                        for cid, ex_hist in cluster_Exemplars:
                            cos = sum(a * b for a, b in zip(hist, ex_hist))
                            if cos >= 0.965:
                                assigned = cid
                                break
                        else:
                            cluster_Exemplars.append((md5_10, hist))
                    media_clusters[name] = assigned

            slide_files = sorted(
                [n for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
                key=lambda s: int(re.search(r"slide(\d+)\.xml", s).group(1)),
            )
            for s_name in slide_files:
                s_idx = int(re.search(r"slide(\d+)\.xml", s_name).group(1))
                rels_name = f"ppt/slides/_rels/slide{s_idx}.xml.rels"
                if rels_name not in zf.namelist():
                    continue
                s_xml = zf.read(s_name).decode("utf-8", errors="ignore")
                bg_rids = set(re.findall(r"<p:bg>.*?r:embed=\"(rId\d+)\".*?</p:bg>", s_xml, flags=re.S))
                rels_root = ET.fromstring(zf.read(rels_name))
                for rel in rels_root:
                    rid = rel.attrib.get("Id", "")
                    target = rel.attrib.get("Target", "")
                    if rid in bg_rids or "media/" not in target:
                        continue
                    m_key = "ppt/media/" + target.split("media/")[-1]
                    if m_key in media_clusters:
                        hash_to_slides.setdefault(media_clusters[m_key], set()).add(s_idx)
    except Exception:
        return {}

    offenders_by_slide: dict[int, list[str]] = {}
    for cid, s_set in hash_to_slides.items():
        if len(s_set) >= 3:
            for s_idx in sorted(s_set):
                offenders_by_slide.setdefault(s_idx, []).append(f"visual#{cid[:6]}x{len(s_set)}slides")
    return offenders_by_slide


def _load_cjk_font(size: int = 20):
    candidates = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    ]
    for fp in candidates:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _find_libreoffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    candidates = [
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files")) / "LibreOffice" / "program" / "soffice.exe",
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")) / "LibreOffice" / "program" / "soffice.exe",
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]
    for cand in candidates:
        if cand.exists():
            return str(cand)
    return None


def _slide_num_from_png(p: Path) -> int | None:
    m = re.search(r"slide[_-](\d+)\.png$", p.name)
    return int(m.group(1)) if m else None


def _sort_slide_pngs(paths: list[Path]) -> list[Path]:
    return sorted(paths, key=lambda p: (_slide_num_from_png(p) or 0, p.name))


def _export_via_libreoffice(
    pptx_path: Path,
    out_dir: Path,
    target_slides: list[int] | None = None,
) -> list[Path]:
    """Cross-platform headless fallback via LibreOffice + pdftoppm."""
    soffice = _find_libreoffice()
    pdftoppm = shutil.which("pdftoppm")
    if not soffice:
        print("[WARN] LibreOffice (soffice/libreoffice) not found.")
        return []
    if not pdftoppm:
        print("[WARN] pdftoppm not found; install poppler-utils / poppler to render PDF pages to PNG.")
        return []

    out_dir.mkdir(parents=True, exist_ok=True)
    for old in list(out_dir.glob("slide_*.png")) + list(out_dir.glob("slide-*.png")):
        old.unlink(missing_ok=True)
    pdf_file = out_dir / f"{pptx_path.stem}.pdf"
    pdf_file.unlink(missing_ok=True)

    conv_proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path.resolve())],
        check=False,
        capture_output=True,
        text=True,
        timeout=180,
    )
    if not pdf_file.exists():
        err_msg = (conv_proc.stderr or conv_proc.stdout or "").strip()
        print(f"[WARN] LibreOffice PDF conversion failed: {err_msg[:200]}")
        return []

    try:
        if target_slides:
            for s_num in target_slides:
                subprocess.run(
                    [pdftoppm, "-png", "-r", "150", "-f", str(s_num), "-l", str(s_num), str(pdf_file), str(out_dir / "slide")],
                    check=False,
                    capture_output=True,
                    text=True,
                    timeout=120,
                )
        else:
            subprocess.run(
                [pdftoppm, "-png", "-r", "150", str(pdf_file), str(out_dir / "slide")],
                check=False,
                capture_output=True,
                text=True,
                timeout=180,
            )
    finally:
        pdf_file.unlink(missing_ok=True)

    target_set = set(target_slides) if target_slides else None
    exported: list[Path] = []
    for p in _sort_slide_pngs(list(out_dir.glob("slide-*.png"))):
        s_num = _slide_num_from_png(p)
        if s_num is None:
            p.unlink(missing_ok=True)
            continue
        if target_set is not None and s_num not in target_set:
            p.unlink(missing_ok=True)
            continue
        dest = out_dir / f"slide_{s_num:02d}.png"
        if dest.exists():
            dest.unlink()
        p.rename(dest)
        exported.append(dest)
    return _sort_slide_pngs(exported)


def _acquire_ppt_lock(timeout_s: float = 240.0) -> Path:
    lock_file = Path(os.environ.get("TEMP", r"C:\Temp")) / "elem_edu_pptx_com.lock"
    t0 = time.time()
    while True:
        try:
            fd = os.open(str(lock_file), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, str(os.getpid()).encode())
            os.close(fd)
            return lock_file
        except FileExistsError:
            try:
                if time.time() - lock_file.stat().st_mtime > 180:
                    lock_file.unlink(missing_ok=True)
                    continue
            except OSError:
                pass
            if time.time() - t0 > timeout_s:
                return lock_file
            time.sleep(1.0)


def export_via_powerpoint(
    pptx_path: Path,
    out_dir: Path,
    video_path: Path | None = None,
    target_slides: list[int] | None = None,
    renderer: str = "auto",
) -> list[Path]:
    if renderer == "soffice":
        if video_path is not None:
            print("[WARN] --check-motion requires PowerPoint COM and is skipped under --renderer soffice.")
        return _export_via_libreoffice(pptx_path, out_dir, target_slides=target_slides)

    if sys.platform != "win32":
        if renderer == "com":
            print("[WARN] PowerPoint COM is only supported on Windows; skipping render under --renderer com.")
            return []
        return _export_via_libreoffice(pptx_path, out_dir, target_slides=target_slides)

    lock_file = _acquire_ppt_lock()
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        for old in out_dir.glob("slide_*.png"):
            old.unlink()
        ps1 = out_dir / "_export_com.ps1"
        ps1.write_text(PS_EXPORT_SCRIPT, encoding="utf-8")
        cmd = [
            "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
            "-File", str(ps1),
            "-PptxPath", str(pptx_path.resolve()),
            "-OutDir", str(out_dir.resolve()),
            "-Width", "1920", "-Height", "1080",
        ]
        if video_path is not None:
            cmd.extend(["-VideoPath", str(video_path.resolve())])
        if target_slides:
            cmd.extend(["-SlideIndices", ",".join(str(i) for i in target_slides)])
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        ps1.unlink(missing_ok=True)
        pngs = _sort_slide_pngs(list(out_dir.glob("slide_*.png")))
        if proc.returncode != 0 or not pngs:
            if renderer == "com":
                err_msg = (proc.stderr or proc.stdout or "").strip()
                print(f"[WARN] PowerPoint COM export failed under --renderer com: {err_msg[:200]}")
                return []
            fallback = _export_via_libreoffice(pptx_path, out_dir, target_slides=target_slides)
            if fallback:
                return fallback
            print("[WARN] Neither MS PowerPoint COM nor LibreOffice+pdftoppm succeeded; running pure OOXML audit only.")
            return []
        return pngs
    finally:
        try:
            lock_file.unlink(missing_ok=True)
        except OSError:
            pass


def build_motion_filmstrip(video_path: Path, out_jpg: Path, max_frames: int = 20):
    """Extract chronological frames from rendered PowerPoint MP4 into ONE single filmstrip sheet."""
    if not os.path.exists(FFMPEG) and not shutil.which(FFMPEG):
        return False
    if not video_path.exists():
        return False
    tmp_f = video_path.parent / "_motion_frames"
    tmp_f.mkdir(parents=True, exist_ok=True)
    # Sample at 8 fps across the rendered presentation video so fast 0.8s-1.2s Morph transitions are captured mid-flight
    proc = subprocess.run(
        [FFMPEG, "-y", "-loglevel", "error", "-i", str(video_path), "-vf", "fps=8", "-q:v", "2",
         str(tmp_f / "mf_%04d.jpg")],
        capture_output=True, text=True,
    )
    raw = sorted(tmp_f.glob("mf_*.jpg"))
    if proc.returncode != 0 or not raw:
        shutil.rmtree(tmp_f, ignore_errors=True)
        return False

    if len(raw) > max_frames:
        # Hybrid motion-aware + uniform sampling: guarantee capturing active Morph/animation mid-frames!
        thumbs = [Image.open(fp).convert("L").resize((96, 54), Image.Resampling.BILINEAR) for fp in raw]
        t_px = [_pixels(t) for t in thumbs]
        diffs = [0.0]
        for k in range(1, len(t_px)):
            mad = sum(abs(a - b) for a, b in zip(t_px[k], t_px[k - 1])) / len(t_px[k])
            diffs.append(mad)
        # Windowed motion-aware + uniform sampling: guarantee EVERY transition window across the timeline gets its peak mid-motion frame captured!
        n_uni = max_frames // 2
        chosen = {round(i * (len(raw) - 1) / max(1, n_uni - 1)) for i in range(n_uni)}
        n_buckets = max(4, max_frames - len(chosen))
        bucket_w = max(1, (len(raw) - 2) / n_buckets)
        for b_i in range(n_buckets):
            lo = max(1, int(round(b_i * bucket_w)))
            hi = min(len(raw) - 1, int(round((b_i + 1) * bucket_w)))
            cands = [k for k in range(lo, hi) if all(abs(k - c) >= 1 for c in chosen)]
            if cands:
                best_k = max(cands, key=lambda k: diffs[k])
                if diffs[best_k] >= 0.35:
                    chosen.add(best_k)
        # Fill any remaining slots with global top motion peaks
        for idx_m in sorted(range(1, len(raw) - 1), key=lambda k: diffs[k], reverse=True):
            if len(chosen) >= max_frames:
                break
            if all(abs(idx_m - c) >= 2 for c in chosen):
                chosen.add(idx_m)
        # Fill any remaining slots uniformly
        if len(chosen) < max_frames:
            for i in range(max_frames * 2):
                cand = round(i * (len(raw) - 1) / (max_frames * 2 - 1))
                chosen.add(cand)
                if len(chosen) >= max_frames:
                    break
        selected = [(idx * 0.125, raw[idx]) for idx in sorted(chosen)[:max_frames]]
    else:
        selected = [(i * 0.125, fp) for i, fp in enumerate(raw)]

    cols = 4
    tw, th = 880, 495
    pad = 18
    cap_h = 38
    rows = (len(selected) + cols - 1) // cols
    canvas = Image.new("RGB", (cols * tw + (cols + 1) * pad, 54 + rows * (th + cap_h + pad) + pad), (18, 22, 28))
    draw = ImageDraw.Draw(canvas)
    font_h = _load_cjk_font(22)
    font_c = _load_cjk_font(16)
    draw.text((pad, 14), f"MOTION FILMSTRIP (24fps Native PowerPoint Engine) — {len(selected)} Chronological Snapshots", fill=(235, 242, 250), font=font_h)

    for i, (t_sec, fp) in enumerate(selected):
        r, c = divmod(i, cols)
        im = Image.open(fp).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
        x = pad + c * (tw + pad)
        y = 54 + r * (th + cap_h + pad)
        canvas.paste(im, (x, y))
        draw.rectangle([x, y, x + tw - 1, y + th + cap_h - 1], outline=(76, 92, 115), width=2)
        draw.rectangle([x + 1, y + th, x + tw - 2, y + th + cap_h - 2], fill=(28, 34, 44))
        draw.text((x + 10, y + th + 8), f"Frame #{i+1:02d}  |  t = {t_sec:.2f}s", fill=(180, 220, 255), font=font_c)

    canvas.save(out_jpg, quality=90)
    shutil.rmtree(tmp_f, ignore_errors=True)
    return True


def _pixels(im: Image.Image):
    return list(im.get_flattened_data()) if hasattr(im, "get_flattened_data") else list(im.getdata())


def analyze_slide_image(img_path: Path) -> dict:
    im = Image.open(img_path).convert("RGB").resize((320, 180), Image.Resampling.BILINEAR)
    w, h = im.size
    px = _pixels(im)

    border_r, border_g, border_b = [], [], []
    for y in range(h):
        for x in range(w):
            if y < 6 or y >= h - 6 or x < 6 or x >= w - 6:
                r, g, b = px[y * w + x]
                border_r.append(r)
                border_g.append(g)
                border_b.append(b)
    bg_r, bg_g, bg_b = statistics.median(border_r), statistics.median(border_g), statistics.median(border_b)

    mx, my = int(w * 0.035), int(h * 0.035)
    bg_like, margin_total, margin_non_bg = 0, 0, 0
    for y in range(h):
        row_off = y * w
        in_y = my <= y < h - my
        for x in range(w):
            r, g, b = px[row_off + x]
            dist = math.sqrt((r - bg_r) ** 2 + (g - bg_g) ** 2 + (b - bg_b) ** 2)
            if dist < 18.0:
                bg_like += 1
            if not (in_y and mx <= x < w - mx):
                margin_total += 1
                if dist > 35.0:
                    margin_non_bg += 1

    hsv_px = _pixels(im.convert("HSV"))
    garish = sum(1 for _, s, v in hsv_px if s > 202 and v > 140)
    total = w * h

    return {
        "whitespace_pct": round(100.0 * bg_like / total, 1),
        "margin_intrusion_pct": round(100.0 * margin_non_bg / max(1, margin_total), 1),
        "garish_color_pct": round(100.0 * garish / total, 2),
        "bg_rgb": [int(bg_r), int(bg_g), int(bg_b)],
    }


def _check_paragraph_bullet_and_emoji(p, bullet_emoji_offenders: list[str]):
    """检测段落中的段首项目圆点、残留 a:buChar 属性与装饰 Emoji。"""
    p_raw = p.text or ""
    p_txt = p_raw.strip()
    if p_txt:
        p_pr = getattr(p._p, "pPr", None)
        if p_pr is not None:
            bu_el = p_pr.find(f"{A_NS}buChar")
            if bu_el is not None:
                bu_ch = bu_el.attrib.get("char", "")
                bullet_emoji_offenders.append(f"buChar({bu_ch}):'{p_txt[:14]}'")
        for line in p_raw.splitlines():
            s_line = line.lstrip()
            if s_line and RE_LEADING_BULLET.match(s_line):
                bullet_emoji_offenders.append(f"bullet:'{s_line[:16]}'")
        m_emoji = RE_EMOJI_CHAR.search(p_raw)
        if m_emoji:
            bullet_emoji_offenders.append(f"emoji:'{m_emoji.group(0)}'")


_BOX_AUTO_SHAPES = {
    MSO_SHAPE.RECTANGLE,
    MSO_SHAPE.ROUNDED_RECTANGLE,
    MSO_SHAPE.ROUND_1_RECTANGLE,
    MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
    MSO_SHAPE.ROUND_2_DIAG_RECTANGLE,
    MSO_SHAPE.SNIP_1_RECTANGLE,
    MSO_SHAPE.SNIP_2_SAME_RECTANGLE,
    MSO_SHAPE.SNIP_2_DIAG_RECTANGLE,
    MSO_SHAPE.SNIP_ROUND_RECTANGLE,
    MSO_SHAPE.FLOWCHART_PROCESS,
    MSO_SHAPE.FLOWCHART_ALTERNATE_PROCESS,
    MSO_SHAPE.FLOWCHART_TERMINATOR,
}


def _fill_elem_is_visible(fill_el) -> bool:
    if fill_el is None:
        return False
    tag = fill_el.tag
    if tag == f"{A_NS}solidFill":
        for alpha_el in fill_el.findall(f".//{A_NS}alpha"):
            if alpha_el.attrib.get("val") == "0":
                return False
        return True
    if tag in (f"{A_NS}gradFill", f"{A_NS}pattFill", f"{A_NS}blipFill"):
        return True
    return False


def _shape_has_visible_fill_or_border(sh) -> bool:
    el = getattr(sh, "_element", None)
    if el is None:
        return False
    sp_pr = getattr(el, "spPr", None)
    if sp_pr is None:
        sp_pr = el.find(f"{P_NS}spPr")
    style_el = el.find(f"{P_NS}style")

    has_fill = False
    if sp_pr is not None:
        if sp_pr.find(f"{A_NS}noFill") is None:
            for f_tag in (f"{A_NS}solidFill", f"{A_NS}gradFill", f"{A_NS}pattFill", f"{A_NS}blipFill"):
                f_el = sp_pr.find(f_tag)
                if _fill_elem_is_visible(f_el):
                    has_fill = True
                    break
            else:
                if style_el is not None:
                    fill_ref = style_el.find(f"{A_NS}fillRef")
                    if fill_ref is not None and fill_ref.attrib.get("idx", "0") not in ("", "0"):
                        alpha_el = fill_ref.find(f".//{A_NS}alpha")
                        if alpha_el is None or alpha_el.attrib.get("val") != "0":
                            has_fill = True

    has_border = False
    ln_el = sp_pr.find(f"{A_NS}ln") if sp_pr is not None else None
    if ln_el is not None:
        if ln_el.find(f"{A_NS}noFill") is None and ln_el.attrib.get("w") != "0":
            for f_tag in (f"{A_NS}solidFill", f"{A_NS}gradFill", f"{A_NS}pattFill"):
                if _fill_elem_is_visible(ln_el.find(f_tag)):
                    has_border = True
                    break
            else:
                if style_el is not None:
                    ln_ref = style_el.find(f"{A_NS}lnRef")
                    if ln_ref is not None and ln_ref.attrib.get("idx", "0") not in ("", "0"):
                        has_border = True
    elif style_el is not None:
        ln_ref = style_el.find(f"{A_NS}lnRef")
        if ln_ref is not None and ln_ref.attrib.get("idx", "0") not in ("", "0"):
            if ln_ref.find(f"{A_NS}noFill") is None:
                has_border = True

    return has_fill or has_border


def _classify_visible_box(sh, slide_w: int, slide_h: int) -> tuple[bool, bool]:
    """Return (is_independent_box, is_cover_small_box) excluding full/half-slide backgrounds, thin lines, and tables."""
    if getattr(sh, "has_table", False):
        return False, False
    st = getattr(sh, "shape_type", None)
    if st == MSO_SHAPE_TYPE.TEXT_BOX:
        pass
    elif st == MSO_SHAPE_TYPE.AUTO_SHAPE:
        ast = getattr(sh, "auto_shape_type", None)
        if ast not in _BOX_AUTO_SHAPES:
            return False, False
    elif st == MSO_SHAPE_TYPE.PLACEHOLDER:
        pass
    else:
        return False, False

    w = getattr(sh, "width", 0) or 0
    h = getattr(sh, "height", 0) or 0
    left = getattr(sh, "left", 0) or 0
    top = getattr(sh, "top", 0) or 0
    if w <= 0 or h <= 0:
        return False, False
    if left >= slide_w or top >= slide_h or (left + w) <= 0 or (top + h) <= 0:
        return False, False
    # Exclude thin divider rules / narrow decorative bars (< 0.15 in)
    if w < 137160 or h < 137160:
        return False, False
    if not _shape_has_visible_fill_or_border(sh):
        return False, False

    area_ratio = (w * h) / max(1, slide_w * slide_h)
    is_large_bg = (
        area_ratio >= 0.45
        or (w >= slide_w * 0.85 and h >= slide_h * 0.48)
        or (h >= slide_h * 0.85 and w >= slide_w * 0.48)
    )
    if is_large_bg:
        return False, False

    is_cover_small = (w < slide_w * 0.5) and (h < slide_h * 0.5)
    return True, is_cover_small


def analyze_object_motion_coverage(pptx_path: Path) -> dict[int, dict]:
    """Check each slide's <p:timing> for object-level animation nodes inside mainSeq or interactiveSeq."""
    motion_tags = {
        f"{P_NS}animMotion": "motion",
        f"{P_NS}animRot": "rot",
        f"{P_NS}animScale": "scale",
        f"{P_NS}animEffect": "effect",
        f"{P_NS}set": "set",
    }
    coverage: dict[int, dict] = {}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            slide_files = sorted(
                [n for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
                key=lambda s: int(re.search(r"slide(\d+)\.xml", s).group(1)),
            )
            for s_name in slide_files:
                s_idx = int(re.search(r"slide(\d+)\.xml", s_name).group(1))
                root = ET.fromstring(zf.read(s_name))
                found_types: list[str] = []
                timing_el = root.find(f"{P_NS}timing")
                if timing_el is not None:
                    for seq_el in timing_el.findall(f".//{P_NS}seq"):
                        ctn = seq_el.find(f"{P_NS}cTn")
                        if ctn is None:
                            continue
                        if ctn.attrib.get("nodeType") not in ("mainSeq", "interactiveSeq"):
                            continue
                        for node in seq_el.iter():
                            t_label = motion_tags.get(node.tag)
                            if t_label and t_label not in found_types:
                                found_types.append(t_label)
                has_anim = len(found_types) > 0
                coverage[s_idx] = {
                    "has_anim": has_anim,
                    "anim_types": found_types,
                    "anim_label": f"YES({','.join(found_types)})" if has_anim else "NONE",
                }
    except Exception:
        return {}
    return coverage


def extract_text_and_clutter_metrics(pptx_path: Path, mode: str, subject: str = "general") -> list[dict]:
    prs = Presentation(str(pptx_path))
    slide_w = int(prs.slide_width or 12192000)
    slide_h = int(prs.slide_height or 6858000)
    min_allowed_pt = 20.0 if mode == "classroom" else 13.5
    rows = []

    def inspect_shapes(
        shapes,
        texts,
        micro_offenders,
        eng_tag_offenders,
        prompt_offenders,
        meta_offenders,
        bullet_emoji_offenders,
        pt_bounds,
        box_counts,
    ):
        for sh in shapes:
            if sh.shape_type == 6 and hasattr(sh, "shapes"):  # GroupShape
                inspect_shapes(
                    sh.shapes,
                    texts,
                    micro_offenders,
                    eng_tag_offenders,
                    prompt_offenders,
                    meta_offenders,
                    bullet_emoji_offenders,
                    pt_bounds,
                    box_counts,
                )
                continue
            is_box, is_cover_small = _classify_visible_box(sh, slide_w, slide_h)
            if is_box:
                box_counts[0] += 1
                if is_cover_small:
                    box_counts[1] += 1
            if sh.has_text_frame:
                full_t = sh.text_frame.text.strip()
                if full_t:
                    texts.append(full_t)
                    if subject != "english" and RE_ALLCAPS_TAG.match(full_t):
                        # Ignore pure math/roman/pinyin or 1-3 char codes
                        alpha_only = re.sub(r"[^A-Z]", "", full_t)
                        if len(alpha_only) >= 4:
                            eng_tag_offenders.append(full_t[:28])
                    if RE_UI_PROMPT.search(full_t):
                        prompt_offenders.append(full_t[:24])
                    if RE_AI_META_BRAG.search(full_t):
                        meta_offenders.append(full_t[:28])
                    if RE_AI_JARGON_SMELL.search(full_t):
                        meta_offenders.append("AI腔:" + full_t[:22])

                for p in sh.text_frame.paragraphs:
                    _check_paragraph_bullet_and_emoji(p, bullet_emoji_offenders)
                    p_txt = p.text.strip()
                    for r in p.runs:
                        r_txt = r.text.strip()
                        if r.font.size and r_txt:
                            pt = round(r.font.size.pt, 1)
                            pt_bounds[0] = min(pt_bounds[0], pt)
                            pt_bounds[1] = max(pt_bounds[1], pt)
                            if pt < min_allowed_pt:
                                snippet = (r_txt or p_txt)[:18]
                                micro_offenders.append(f"{pt}pt:'{snippet}'")
            elif sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        t = cell.text.strip()
                        if t:
                            texts.append(t)
                            if RE_AI_META_BRAG.search(t):
                                meta_offenders.append(t[:28])
                        for p in cell.text_frame.paragraphs:
                            _check_paragraph_bullet_and_emoji(p, bullet_emoji_offenders)
                            for r in p.runs:
                                if r.font.size and r.text.strip():
                                    pt = round(r.font.size.pt, 1)
                                    pt_bounds[0] = min(pt_bounds[0], pt)
                                    pt_bounds[1] = max(pt_bounds[1], pt)
                                    if pt < min_allowed_pt:
                                        micro_offenders.append(f"{pt}pt:'{r.text.strip()[:15]}'")

    for i, slide in enumerate(prs.slides, 1):
        texts = []
        micro_offenders, eng_tag_offenders, prompt_offenders, meta_offenders, bullet_emoji_offenders = [], [], [], [], []
        pt_bounds = [999.0, 0.0]
        box_counts = [0, 0]
        inspect_shapes(
            slide.shapes,
            texts,
            micro_offenders,
            eng_tag_offenders,
            prompt_offenders,
            meta_offenders,
            bullet_emoji_offenders,
            pt_bounds,
            box_counts,
        )

        joined = " ".join(texts)
        # Count full-width CJK characters as 1.0 and half-width ASCII digits/letters/symbols as 0.45 visual char width
        eff_chars = sum(0.0 if c.isspace() else (0.45 if ord(c) < 128 else 1.0) for c in joined)
        non_ws_chars = int(round(eff_chars))
        notes_text = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_text = slide.notes_slide.notes_text_frame.text.strip()

        rows.append({
            "slide": i,
            "visible_chars": non_ws_chars,
            "notes_chars": sum(1 for c in notes_text if not c.isspace()),
            "shape_count": len(slide.shapes),
            "box_count": box_counts[0],
            "cover_small_box_count": box_counts[1],
            "min_font_pt": pt_bounds[0] if pt_bounds[0] < 900 else None,
            "max_font_pt": pt_bounds[1] if pt_bounds[1] > 0 else None,
            "micro_offenders": list(dict.fromkeys(micro_offenders)),
            "eng_tag_offenders": list(dict.fromkeys(eng_tag_offenders)),
            "prompt_offenders": list(dict.fromkeys(prompt_offenders)),
            "meta_offenders": list(dict.fromkeys(meta_offenders)),
            "bullet_emoji_offenders": list(dict.fromkeys(bullet_emoji_offenders)),
            "preview_text": joined[:95],
        })
    return rows


def build_4k_contact_sheet(pngs: list[Path], report: list[dict], out_path: Path, cols: int = 3):
    """Build a 3840px-wide 4K Contact Sheet with audit status bars so 1 image read suffices."""
    if not pngs:
        return
    tw, th = 1232, 693
    bar_h = 46
    pad = 22
    rows = (len(pngs) + cols - 1) // cols
    canvas = Image.new("RGB", (cols * tw + (cols + 1) * pad, rows * (th + bar_h + pad) + pad), (22, 25, 32))
    draw = ImageDraw.Draw(canvas)
    font = _load_cjk_font(18)

    for idx, p in enumerate(pngs):
        r, c = divmod(idx, cols)
        im = Image.open(p).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
        x = pad + c * (tw + pad)
        y = pad + r * (th + bar_h + pad)
        canvas.paste(im, (x, y))
        info = report[idx] if idx < len(report) else {}
        flags = info.get("flags", [])
        ok = len(flags) == 0
        border_col = (72, 187, 120) if ok else (239, 68, 68)
        draw.rectangle([x, y, x + tw - 1, y + th + bar_h - 1], outline=border_col, width=3 if not ok else 1)
        draw.rectangle([x + 1, y + th, x + tw - 2, y + th + bar_h - 2], fill=(30, 35, 44) if ok else (68, 24, 28))
        status_txt = "PASS" if ok else ("FAIL: " + " | ".join(flags)[:62])
        slide_no = info.get("slide") or _slide_num_from_png(p) or (idx + 1)
        label = f"Slide {slide_no:02d}  |  字数:{info.get('visible_chars', 0)}  留白:{info.get('whitespace_pct', 0)}%  字号:{info.get('min_font_pt')}~{info.get('max_font_pt')}pt  |  {status_txt}"
        draw.text((x + 12, y + th + 11), label, fill=(230, 240, 245) if ok else (255, 195, 195), font=font)

    canvas.save(out_path, quality=92)


def _parse_slides_arg(slides_arg: str | None, total_slides: int) -> list[int] | None:
    if not slides_arg or not slides_arg.strip():
        return None
    parsed: list[int] = []
    seen: set[int] = set()
    for raw_tok in slides_arg.split(","):
        tok = raw_tok.strip()
        if not tok:
            continue
        if not tok.isdigit():
            raise SystemExit(f"[ERROR] Invalid --slides value '{tok}'. Expected comma-separated 1-based integers like '1,3,5'.")
        num = int(tok)
        if num < 1 or num > total_slides:
            print(f"[WARN] Slide {num} out of range (1..{total_slides}), skipped.")
            continue
        if num not in seen:
            seen.add(num)
            parsed.append(num)
    if not parsed:
        raise SystemExit(f"[ERROR] No valid slide indices in --slides '{slides_arg}' (total slides: {total_slides}).")
    return sorted(parsed)


def main():
    t_start = time.perf_counter()
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--mode", choices=["classroom", "defense", "dense_report"], default="classroom",
                    help="classroom (<=55 chars, >=20pt), defense (<=95 chars, >=14pt), dense_report (<=180 chars, >=14pt)")
    ap.add_argument("--subject", default="general", help="Set 'english' to allow all-caps English words")
    ap.add_argument("--check-motion", action="store_true", help="Render 24fps video via PowerPoint COM and build motion_filmstrip.jpg")
    ap.add_argument("--audit-only", action="store_true", help="Skip rendering and run fast OOXML text, typography and clutter audit only")
    ap.add_argument("--slides", type=str, default=None, help="Comma-separated 1-based slide indices to render (e.g. '1,3,5')")
    ap.add_argument("--renderer", choices=["auto", "com", "soffice"], default="auto",
                    help="Rendering backend: auto (COM then LibreOffice fallback), com (PowerPoint COM only), soffice (LibreOffice + pdftoppm)")
    ap.add_argument("--out", type=Path, default=None)
    args = ap.parse_args()

    out_dir = args.out or (args.pptx.parent / f"{args.pptx.stem}_audit")
    out_dir.mkdir(parents=True, exist_ok=True)
    tmp_video = (out_dir / "_motion_preview.mp4") if (args.check_motion and not args.audit_only) else None

    audit_mode = "classroom" if args.mode == "classroom" else "defense"
    text_rows = extract_text_and_clutter_metrics(args.pptx, mode=audit_mode, subject=args.subject)
    lazy_reuse_map = detect_lazy_image_reuse(args.pptx)
    motion_coverage_map = analyze_object_motion_coverage(args.pptx)
    target_slides = _parse_slides_arg(args.slides, len(text_rows))

    pngs: list[Path] = []
    if not args.audit_only:
        export_indices = target_slides if (target_slides and not args.check_motion) else None
        pngs = export_via_powerpoint(
            args.pptx,
            out_dir,
            video_path=tmp_video,
            target_slides=export_indices,
            renderer=args.renderer,
        )

    png_by_slide: dict[int, Path] = {}
    for p in pngs:
        s_num = _slide_num_from_png(p)
        if s_num is not None:
            png_by_slide[s_num] = p

    char_limits = {"classroom": 58, "defense": 115, "dense_report": 290}
    char_limit = char_limits[args.mode]

    report = []
    total_clutter_fails = 0
    for t_row in text_rows:
        s_num = t_row["slide"]
        png = png_by_slide.get(s_num)
        v_row = analyze_slide_image(png) if png else {"whitespace_pct": 0.0, "margin_intrusion_pct": 0.0, "garish_color_pct": 0.0, "bg_rgb": [255, 255, 255]}
        anim_info = motion_coverage_map.get(s_num, {"has_anim": False, "anim_types": [], "anim_label": "NONE"})
        merged = {
            **t_row,
            **v_row,
            "has_object_anim": anim_info["has_anim"],
            "object_anim_types": anim_info["anim_types"],
            "anim_label": anim_info["anim_label"],
            "png": png.name if png else None,
            "rendered": bool(png),
        }
        flags = []
        if merged["visible_chars"] > char_limit:
            flags.append(f"TEXT_OVERLOAD({merged['visible_chars']}>{char_limit})")
        if merged["micro_offenders"]:
            flags.append(f"MICRO_TEXT_CLUTTER({','.join(merged['micro_offenders'][:2])})")
            total_clutter_fails += 1
        if merged["eng_tag_offenders"]:
            flags.append(f"DECORATIVE_ENGLISH_TAG({','.join(merged['eng_tag_offenders'][:2])})")
            total_clutter_fails += 1
        if merged["prompt_offenders"]:
            flags.append(f"UI_PROMPT_NOISE({','.join(merged['prompt_offenders'][:2])})")
            total_clutter_fails += 1
        if merged["meta_offenders"]:
            flags.append(f"AI_META_OR_JARGON({','.join(merged['meta_offenders'][:2])})")
            total_clutter_fails += 1
        if merged["bullet_emoji_offenders"]:
            flags.append(f"BULLET_OR_EMOJI_NOISE({','.join(merged['bullet_emoji_offenders'][:2])})")
            total_clutter_fails += 1
        if s_num == 1 and merged["cover_small_box_count"] >= 2:
            flags.append(f"COVER_BOX_CLUTTER({merged['cover_small_box_count']})")
            total_clutter_fails += 1
        elif s_num > 1 and merged["box_count"] >= 5:
            flags.append(f"BOX_FARM_CLUTTER({merged['box_count']})")
            total_clutter_fails += 1
        if merged["slide"] in lazy_reuse_map:
            flags.append(f"IMAGE_LAZY_REUSE({','.join(lazy_reuse_map[merged['slide']][:1])})")
        if png and merged["garish_color_pct"] > 14.0:
            flags.append(f"GARISH_SAT({merged['garish_color_pct']}%)")
        if merged["notes_chars"] == 0 and merged["slide"] > 1:
            flags.append("NO_SPEAKER_NOTES")
        merged["flags"] = flags
        report.append(merged)

    grid_path = out_dir / "contact_sheet.jpg"
    target_set = set(target_slides) if target_slides else None
    if not args.audit_only and png_by_slide:
        selected_pngs = []
        selected_report = []
        for r in report:
            s_num = r["slide"]
            if target_set is not None and s_num not in target_set:
                continue
            if s_num in png_by_slide:
                selected_pngs.append(png_by_slide[s_num])
                selected_report.append(r)
        build_4k_contact_sheet(selected_pngs, selected_report, grid_path)

    filmstrip_path = None
    if tmp_video is not None and tmp_video.exists():
        fs_cand = out_dir / "motion_filmstrip.jpg"
        if build_motion_filmstrip(tmp_video, fs_cand):
            filmstrip_path = fs_cand
        tmp_video.unlink(missing_ok=True)

    rep_path = out_dir / "audit_report.json"
    rep_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    elapsed = time.perf_counter() - t_start
    mode_tag = "AUDIT-ONLY" if args.audit_only else "FULL"
    animated_slides = sum(1 for r in report if r["has_object_anim"])
    total_slides = len(report)
    anim_pct = int(round(100.0 * animated_slides / total_slides)) if total_slides else 0
    print(f"=== AUDIT v3.2 COMPLETE ({args.mode}, {mode_tag}, {elapsed:.2f}s): {args.pptx.name} ===")
    if args.audit_only:
        print(f"Slides audited: {total_slides} | Clutter fails: {total_clutter_fails} | Report: {rep_path}")
    else:
        rendered_cnt = len(selected_pngs) if png_by_slide else 0
        atlas_info = str(grid_path) if (png_by_slide and grid_path.exists()) else "N/A"
        print(f"Slides rendered: {rendered_cnt}/{total_slides} | Clutter fails: {total_clutter_fails} | 4K Static Atlas: {atlas_info}")
    print(f"Object-Animated Slides: {animated_slides}/{total_slides} ({anim_pct}%)")
    if filmstrip_path:
        print(f"Motion Filmstrip (24fps): {filmstrip_path}")
    for r in report:
        f_str = " | ".join(r["flags"]) if r["flags"] else "CLEAN"
        ws_str = f"{r['whitespace_pct']:4.1f}%" if r["rendered"] else "  -- "
        sat_str = f"{r['garish_color_pct']:4.1f}%" if r["rendered"] else "  -- "
        print(f"  S{r['slide']:02d} | chars={r['visible_chars']:3d} | notes={r['notes_chars']:3d} | "
              f"ws={ws_str} | sat={sat_str} | "
              f"pt={r['min_font_pt']}~{r['max_font_pt']} | anim={r['anim_label']} | {f_str}")


if __name__ == "__main__":
    main()
