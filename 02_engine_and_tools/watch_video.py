"""Video Deep Learner v2.0 — Fast Multimodal Video Study Pipeline with 4K Single-Image Atlas.
Upgrades:
  1. Fast Subtitle Express Lane: tries `fetch-media.mjs` public/CC subtitles first (0s GPU cost if available).
  2. Multi-fragment high-speed download (`--concurrent-fragments 8`) via `yt-dlp`.
  3. Speech-Anchored Keyframe Pairing: pairs every deduplicated slide/UI keyframe with the exact
     spoken sentence at that timestamp.
  4. 4K Single-Image Contact Atlas (`atlas_4k.jpg`): stacks up to 16 crisp HD frames + Chinese speech
     captions onto ONE single composite image so a subagent only reads ONE image instead of 20+ files!
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import time
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

def _find_tool(name: str, env_key: str, subdir_hint: str) -> str:
    env_v = os.environ.get(env_key)
    if env_v and os.path.exists(env_v):
        return env_v
    w = shutil.which(name)
    if w:
        return w
    apps_dir = Path.home() / "Apps" / subdir_hint
    exe_name = f"{name}.exe" if os.name == "nt" else name
    if apps_dir.exists():
        for p in apps_dir.rglob(exe_name):
            return str(p)
    return name


def _find_link_reader() -> str:
    env_v = os.environ.get("CHINESE_LINK_READER_SCRIPT")
    if env_v and os.path.exists(env_v):
        return env_v
    cand = Path.home() / ".gemini/config/plugins/chinese-link-reader/skills/chinese-link-reader/scripts/fetch-media.mjs"
    return str(cand) if cand.exists() else ""


FFMPEG = _find_tool("ffmpeg", "FFMPEG_PATH", "ffmpeg")
FFPROBE = _find_tool("ffprobe", "FFPROBE_PATH", "ffmpeg")
YT_DLP = _find_tool("yt-dlp", "YT_DLP_PATH", "yt-dlp")
LINK_READER = _find_link_reader()
LOCAL_PARAFORMER = Path(
    os.environ.get(
        "FUNASR_PARAFORMER_DIR",
        str(Path.home() / ".gemini/antigravity/scratch/jingwei-ai-mv/tools/SoulX-Singer/pretrained_models/SoulX-Singer-Preprocess/speech_seaco_paraformer_large_asr_nat-zh-cn-16k-common-vocab8404-pytorch"),
    )
)
LOCAL_VAD = Path(os.environ.get("FUNASR_VAD_DIR", str(Path.home() / ".cache/modelscope/models/iic--speech_fsmn_vad_zh-cn-16k-common-pytorch/snapshots/master")))
LOCAL_PUNC = Path(os.environ.get("FUNASR_PUNC_DIR", str(Path.home() / ".cache/modelscope/models/iic--punc_ct-transformer_cn-en-common-vocab471067-large/snapshots/master")))


def _load_cjk_font(size: int = 20):
    for fp in (
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    ):
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def fmt_ts(sec: float) -> str:
    sec = max(0, int(round(sec)))
    m, s = divmod(sec, 60)
    h, m = divmod(m, 60)
    return f"{h:02d}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def parse_ts(ts_str: str) -> float:
    parts = [int(p) for p in ts_str.strip().split(":")]
    if len(parts) == 3:
        return parts[0] * 3600 + parts[1] * 60 + parts[2]
    if len(parts) == 2:
        return parts[0] * 60 + parts[1]
    return 0.0


def get_duration(video_path: Path) -> float:
    r = subprocess.run(
        [FFPROBE, "-v", "error", "-show_entries", "format=duration", "-of", "default=nk=1:nw=1", str(video_path)],
        capture_output=True, text=True, check=True,
    )
    return float(r.stdout.strip())


def fetch_metadata_and_fast_subs(url: str) -> tuple[str, list[dict]]:
    """Try instant subtitle extraction via fetch-media.mjs before touching GPU ASR."""
    if not LINK_READER or not os.path.exists(LINK_READER):
        return "", []
    try:
        r = subprocess.run(
            ["node", LINK_READER, url, "--no-comments", "--max-chars", "45000"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=25,
        )
        if r.returncode == 0 and r.stdout.strip():
            out = r.stdout.strip()
            segs = []
            if "subtitles_status: ok" in out and "## 视频字幕" in out:
                sub_part = out.split("## 视频字幕", 1)[1].split("## ", 1)[0]
                for m in re.finditer(r"\[(\d{1,2}:\d{2}(?::\d{2})?)\]\s*(.+)", sub_part):
                    t0 = parse_ts(m.group(1))
                    txt = m.group(2).strip()
                    if txt:
                        segs.append({"start": t0, "end": t0 + 15.0, "text": txt})
            return out, segs
    except Exception:
        pass
    return "", []


def download_public_video(url: str, tmp_dir: Path, max_height: int = 720) -> Path:
    tmp_dir.mkdir(parents=True, exist_ok=True)
    out_tpl = str(tmp_dir / "source_video.%(ext)s")
    fmt = f"bestvideo[height<={max_height}]+bestaudio/best[height<={max_height}]/best"
    cmd = [
        YT_DLP, "-f", fmt, "--no-playlist", "--merge-output-format", "mp4",
        "--concurrent-fragments", "8",
        "--retries", "3", "--ffmpeg-location", str(Path(FFMPEG).parent),
        "-o", out_tpl, url,
    ]
    print(f"[1/4] Fast 8-thread downloading stream (<= {max_height}p)...", flush=True)
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        raise RuntimeError(f"yt-dlp failed:\n{proc.stderr[-600:]}")
    vids = sorted([p for p in tmp_dir.glob("source_video.*") if p.suffix.lower() in (".mp4", ".mkv", ".webm", ".flv")],
                  key=lambda p: p.stat().st_size, reverse=True)
    if not vids:
        raise RuntimeError("No video downloaded.")
    return vids[0]


def extract_audio_16k(video_path: Path, wav_path: Path):
    subprocess.run(
        [FFMPEG, "-y", "-loglevel", "error", "-i", str(video_path),
         "-vn", "-ac", "1", "-ar", "16000", "-c:a", "pcm_s16le", str(wav_path)],
        check=True,
    )


def _acquire_gpu_lock(timeout_s: float = 600.0) -> Path:
    lock_file = Path(os.environ.get("TEMP", r"C:\Temp")) / "video_deep_learner_gpu_asr.lock"
    t0 = time.time()
    while True:
        try:
            fd = os.open(str(lock_file), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, str(os.getpid()).encode())
            os.close(fd)
            return lock_file
        except FileExistsError:
            try:
                if time.time() - lock_file.stat().st_mtime > 600:
                    lock_file.unlink(missing_ok=True)
                    continue
            except OSError:
                pass
            if time.time() - t0 > timeout_s:
                return lock_file
            time.sleep(1.2)


def transcribe_gpu_funasr(wav_path: Path, language: str = "zh") -> list[dict]:
    import torch
    lock_file = _acquire_gpu_lock()
    try:
        return _transcribe_gpu_funasr_locked(wav_path, language, torch)
    finally:
        try:
            lock_file.unlink(missing_ok=True)
        except OSError:
            pass


def _transcribe_gpu_funasr_locked(wav_path: Path, language: str, torch) -> list[dict]:
    t0 = time.time()
    print(f"[2/4] Running local RTX 4090 GPU ASR ({language})...", flush=True)
    if language == "zh":
        from funasr import AutoModel
        asr_model_id = str(LOCAL_PARAFORMER) if LOCAL_PARAFORMER.exists() else "paraformer-zh"
        vad_model_id = str(LOCAL_VAD) if LOCAL_VAD.exists() else "fsmn-vad"
        punc_model_id = str(LOCAL_PUNC) if LOCAL_PUNC.exists() else "ct-punc"
        device = "cuda:0" if torch.cuda.is_available() else "cpu"
        model = AutoModel(
            model=asr_model_id,
            vad_model=vad_model_id,
            vad_kwargs={"max_single_segment_time": 30000},
            punc_model=punc_model_id,
            device=device,
            disable_update=True,
            disable_pbar=True,
        )
        res = model.generate(input=str(wav_path), batch_size_s=300, sentence_timestamp=True)
        segs = []
        if res and isinstance(res, list):
            item = res[0]
            if "sentence_info" in item and item["sentence_info"]:
                for s in item["sentence_info"]:
                    txt = (s.get("text") or "").strip()
                    if txt:
                        segs.append({
                            "start": round(float(s.get("start", 0)) / 1000.0, 2),
                            "end": round(float(s.get("end", 0)) / 1000.0, 2),
                            "text": txt,
                        })
            elif item.get("text"):
                segs.append({"start": 0.0, "end": 0.0, "text": item["text"].strip()})
        del model
        if torch.cuda.is_available():
            torch.cuda.empty_cache()
        print(f"      FunASR done in {time.time()-t0:.1f}s ({len(segs)} sentences).", flush=True)
        return segs
    else:
        from faster_whisper import WhisperModel
        device = "cuda" if torch.cuda.is_available() else "cpu"
        wm = WhisperModel("small", device=device, compute_type="float16" if device == "cuda" else "int8")
        segments, _ = wm.transcribe(str(wav_path), vad_filter=True)
        segs = [{"start": round(s.start, 2), "end": round(s.end, 2), "text": s.text.strip()} for s in segments if s.text.strip()]
        print(f"      faster-whisper done in {time.time()-t0:.1f}s ({len(segs)} sentences).", flush=True)
        return segs


def _img_sig(im: Image.Image) -> list[int]:
    small = im.convert("L").resize((64, 36), Image.Resampling.BILINEAR)
    return list(small.get_flattened_data()) if hasattr(small, "get_flattened_data") else list(small.getdata())


def _img_diff(sig_a: list[int], sig_b: list[int]) -> float:
    return sum(abs(a - b) for a, b in zip(sig_a, sig_b)) / (len(sig_a) * 255.0)


def _nearest_speech(t_sec: float, segs: list[dict], window: float = 8.0) -> str:
    hits = [s["text"] for s in segs if (s["start"] - 3.0) <= t_sec <= (s.get("end", s["start"]) + window)]
    if not hits and segs:
        closest = min(segs, key=lambda s: abs(s["start"] - t_sec))
        hits = [closest["text"]]
    joined = " ".join(hits).strip()
    return joined[:58] + ("…" if len(joined) > 58 else "")


def extract_smart_keyframes(
    video_path: Path,
    frames_dir: Path,
    segs: list[dict],
    scene_thresh: float = 0.22,
    min_gap_sec: float = 3.0,
    dedup_diff: float = 0.068,
    max_frames: int = 16,
) -> list[dict]:
    print(f"[3/4] Extracting & deduplicating slide transitions (max={max_frames})...", flush=True)
    frames_dir.mkdir(parents=True, exist_ok=True)
    raw_dir = frames_dir / "_raw_scene"
    raw_dir.mkdir(parents=True, exist_ok=True)

    dur = get_duration(video_path)
    fallback_interval = max(14.0, min(40.0, dur / max(8, max_frames)))
    vf = (
        f"select='eq(n\\,0)+gt(scene\\,{scene_thresh})+isnan(prev_selected_t)+gte(t-prev_selected_t\\,{fallback_interval:.1f})',"
        f"showinfo"
    )
    proc = subprocess.run(
        [FFMPEG, "-y", "-i", str(video_path), "-vf", vf, "-fps_mode", "vfr", "-q:v", "2",
         str(raw_dir / "raw_%04d.jpg")],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    if proc.returncode != 0:
        raise RuntimeError(f"FFmpeg keyframe extraction failed:\n{proc.stderr[-600:]}")

    pts_list = [float(m.group(1)) for m in re.finditer(r"pts_time:([0-9.]+)", proc.stderr)]
    raw_files = sorted(raw_dir.glob("raw_*.jpg"))
    pairs = list(zip(raw_files, pts_list)) if len(pts_list) >= len(raw_files) else [
        (f, i * (dur / max(1, len(raw_files)))) for i, f in enumerate(raw_files)
    ]

    kept = []
    last_sig = None
    last_t = -999.0
    for fp, t_sec in pairs:
        if t_sec - last_t < min_gap_sec and last_sig is not None:
            continue
        im = Image.open(fp)
        sig = _img_sig(im)
        if last_sig is not None and _img_diff(sig, last_sig) < dedup_diff:
            continue
        kept.append((fp, t_sec, sig))
        last_sig = sig
        last_t = t_sec

    if len(kept) > max_frames:
        idxs = [round(i * (len(kept) - 1) / (max_frames - 1)) for i in range(max_frames)]
        kept = [kept[i] for i in sorted(set(idxs))]

    final_frames = []
    for i, (fp, t_sec, _) in enumerate(kept, 1):
        ts_tag = fmt_ts(t_sec).replace(":", "m") + "s"
        dst = frames_dir / f"kf_{i:02d}_{ts_tag}.jpg"
        shutil.copy2(fp, dst)
        caption = _nearest_speech(t_sec, segs)
        final_frames.append({
            "idx": i, "time": round(t_sec, 2), "ts": fmt_ts(t_sec),
            "path": str(dst), "name": dst.name, "caption": caption,
        })

    shutil.rmtree(raw_dir, ignore_errors=True)
    print(f"      Selected {len(final_frames)} distinct keyframes (from {len(raw_files)} raw candidates).", flush=True)
    return final_frames


def build_4k_atlas(frames: list[dict], out_jpg: Path, title: str = ""):
    """Stack all keyframes + spoken captions onto ONE ultra-crisp 4K composite sheet (3840px wide)."""
    if not frames:
        return
    cols = 3 if len(frames) <= 9 else 4
    tw = 1232 if cols == 3 else 924
    th = round(tw * 9 / 16)
    cap_h = 54
    pad = 22
    header_h = 58 if title else 16
    rows = (len(frames) + cols - 1) // cols
    W = cols * tw + (cols + 1) * pad
    H = header_h + rows * (th + cap_h + pad) + pad

    canvas = Image.new("RGB", (W, H), (20, 23, 30))
    draw = ImageDraw.Draw(canvas)
    font_title = _load_cjk_font(24)
    font_cap = _load_cjk_font(17)

    if title:
        draw.text((pad, 16), f"4K VIDEO ATLAS  |  {title[:95]}", fill=(235, 240, 248), font=font_title)

    for idx, f in enumerate(frames):
        r, c = divmod(idx, cols)
        im = Image.open(f["path"]).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
        x = pad + c * (tw + pad)
        y = header_h + r * (th + cap_h + pad)
        canvas.paste(im, (x, y))
        draw.rectangle([x, y, x + tw - 1, y + th + cap_h - 1], outline=(78, 88, 106), width=2)
        draw.rectangle([x + 1, y + th, x + tw - 2, y + th + cap_h - 2], fill=(30, 35, 46))
        label = f"#{f['idx']:02d} [{f['ts']}]  {f.get('caption', '')}"
        draw.text((x + 10, y + th + 14), label, fill=(230, 236, 245), font=font_cap)

    canvas.save(out_jpg, quality=91)


def write_study_pack(out_dir: Path, source: str, dur: float, meta_text: str, segs: list[dict], frames: list[dict]):
    lines = [
        "# 视频音画同步深度学习包 (`VIDEO_STUDY_PACK.md`)",
        "",
        f"- **来源**：`{source}`",
        f"- **时长**：`{fmt_ts(dur)}` ({dur:.1f}s) | **识别句数**：`{len(segs)}` | **精选帧数**：`{len(frames)}`",
        "- **单图总览（必读，1 张图看全片，勿逐张读散图）**：`atlas_4k.jpg`",
        "",
    ]
    if meta_text:
        meta_head = meta_text.split("## 视频字幕")[0].strip()
        lines.extend(["## 元数据与简介", "```text", meta_head[:1200], "```", ""])

    lines.append("## 音画同步时间轴（口播逐字稿 × 画面编号）")
    lines.append("")

    events = []
    for f in frames:
        events.append((f["time"], 0, "FRAME", f))
    for s in segs:
        events.append((s["start"], 1, "SPEECH", s))
    events.sort(key=lambda e: (e[0], e[1]))

    speech_buf = []
    buf_start = None

    def flush_speech():
        nonlocal speech_buf, buf_start
        if speech_buf:
            joined = "".join(speech_buf)
            lines.append(f"- **`[{fmt_ts(buf_start)}]`** {joined}")
            speech_buf = []
            buf_start = None

    for _, _, kind, obj in events:
        if kind == "FRAME":
            flush_speech()
            lines.append(f"\n> 🖼️ **画面 #{obj['idx']:02d} `[{obj['ts']}]`**（见 `atlas_4k.jpg` 对应格）\n")
        else:
            if buf_start is None:
                buf_start = obj["start"]
            speech_buf.append(obj["text"])
            if sum(len(x) for x in speech_buf) >= 150:
                flush_speech()
    flush_speech()

    pack_md = out_dir / "VIDEO_STUDY_PACK.md"
    pack_md.write_text("\n".join(lines) + "\n", encoding="utf-8")
    (out_dir / "study_index.json").write_text(
        json.dumps({"source": source, "duration_s": round(dur, 2), "frames": frames, "segments": segs},
                   ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"[4/4] Study pack + 4K single-image atlas ready -> {out_dir / 'atlas_4k.jpg'}", flush=True)


def main():
    ap = argparse.ArgumentParser(description="Fast Multimodal Video Learner with 4K Single-Image Contact Atlas")
    ap.add_argument("source", help="Bilibili/YouTube URL or local video file path")
    ap.add_argument("--out", type=Path, required=True, help="Output study directory")
    ap.add_argument("--lang", choices=["zh", "en", "auto"], default="zh")
    ap.add_argument("--hd", type=int, default=720, help="Max download height (720 or 1080)")
    ap.add_argument("--scene", type=float, default=0.20, help="FFmpeg scene change threshold")
    ap.add_argument("--max-frames", type=int, default=16, help="Max keyframes stacked onto atlas_4k.jpg")
    ap.add_argument("--keep-frames", action="store_true", help="Keep individual keyframe files (default cleans them after building atlas_4k.jpg)")
    ap.add_argument("--keep-video", action="store_true", help="Keep downloaded raw video")
    args = ap.parse_args()

    out_dir = args.out
    out_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir = out_dir / "_tmp_media"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    is_url = args.source.startswith(("http://", "https://"))
    meta_text, fast_segs = fetch_metadata_and_fast_subs(args.source) if is_url else ("", [])

    if is_url:
        video_path = download_public_video(args.source, tmp_dir, max_height=args.hd)
    else:
        video_path = Path(args.source)
        if not video_path.exists():
            raise FileNotFoundError(video_path)

    dur = get_duration(video_path)
    if fast_segs:
        print(f"[2/4] Express Lane hit! Reusing {len(fast_segs)} instant online subtitle blocks (0s GPU time).", flush=True)
        segs = fast_segs
    else:
        wav_path = tmp_dir / "audio_16k.wav"
        extract_audio_16k(video_path, wav_path)
        segs = transcribe_gpu_funasr(wav_path, language="zh" if args.lang == "zh" else "en")

    frames_dir = out_dir / "keyframes"
    frames = extract_smart_keyframes(
        video_path, frames_dir, segs=segs,
        scene_thresh=args.scene, max_frames=args.max_frames,
    )

    title_line = ""
    if meta_text:
        for ln in meta_text.splitlines():
            if "标题" in ln or ln.startswith("# "):
                title_line = ln.lstrip("# ").strip()
                break
    atlas_path = out_dir / "atlas_4k.jpg"
    build_4k_atlas(frames, atlas_path, title=title_line or args.source)
    # Also write storyboard_grid.jpg alias for backwards compatibility
    shutil.copy2(atlas_path, out_dir / "storyboard_grid.jpg")
    write_study_pack(out_dir, args.source, dur, meta_text, segs, frames)

    if not args.keep_frames:
        shutil.rmtree(frames_dir, ignore_errors=True)
    if is_url and not args.keep_video:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    elif not is_url:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
