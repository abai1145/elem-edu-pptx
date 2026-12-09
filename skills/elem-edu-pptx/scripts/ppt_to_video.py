"""High-End PPTX -> 1080p Smooth MP4 Video Converter (`ppt_to_video.py`).

Drives authentic Microsoft PowerPoint COM `CreateVideo()` on Windows so 100% of native transitions
(Morph, 3D Page Curl, Parallax Push, Curtains, Ripple) and damped animations render at full fidelity,
with optional background music (`--bgm`) muxing via ffmpeg.

Usage:
  python ppt_to_video.py input.pptx -o output.mp4 --res 1080 --fps 30 --slide-sec 3
"""
import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


PS_VIDEO_SCRIPT = r"""
param(
    [string]$PptxPath,
    [string]$VideoPath,
    [int]$VertRes = 1080,
    [int]$Fps = 30,
    [int]$SlideSec = 3,
    [int]$Quality = 92
)
$ErrorActionPreference = "Stop"
$outDir = Split-Path -Parent $VideoPath
if ($outDir -and -not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
if (Test-Path $VideoPath) { Remove-Item $VideoPath -Force }

$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $ppt.Presentations.Open($PptxPath, -1, 0, 0)
    $pres.CreateVideo($VideoPath, $true, $SlideSec, $VertRes, $Fps, $Quality)
    $maxTicks = 360
    $tick = 0
    while ($pres.CreateVideoStatus -eq 1 -or $pres.CreateVideoStatus -eq 2) {
        Start-Sleep -Milliseconds 500
        $tick++
        if ($tick -gt $maxTicks) { throw "PowerPoint CreateVideo timed out." }
    }
    if ($pres.CreateVideoStatus -ne 3) {
        throw ("PowerPoint CreateVideo failed with status=" + $pres.CreateVideoStatus)
    }
    Write-Output ("VIDEO_EXPORTED_OK=" + $VideoPath)
} finally {
    if ($pres -ne $null) { try { $pres.Close() } catch {} }
    if ($ppt -ne $null) {
        try { if ($ppt.Presentations.Count -eq 0) { $ppt.Quit() } } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
}
"""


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


def convert_pptx_to_mp4(pptx_path: Path, out_mp4: Path, res: int = 1080, fps: int = 30, slide_sec: int = 3, bgm: Path | None = None):
    if os.name != "nt":
        raise RuntimeError("Native PowerPoint COM video rendering requires Windows with Microsoft PowerPoint installed.")
    pptx_abs = str(pptx_path.resolve())
    raw_mp4 = out_mp4.resolve() if not bgm else out_mp4.resolve().with_suffix(".silent_tmp.mp4")

    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8") as tf:
        tf.write(PS_VIDEO_SCRIPT)
        ps_file = tf.name

    try:
        subprocess.run(
            [
                "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_file,
                "-PptxPath", pptx_abs,
                "-VideoPath", str(raw_mp4),
                "-VertRes", str(res),
                "-Fps", str(fps),
                "-SlideSec", str(slide_sec),
            ],
            check=True,
        )
    finally:
        Path(ps_file).unlink(missing_ok=True)

    if bgm and bgm.exists():
        ffmpeg = _find_ffmpeg()
        subprocess.run(
            [
                ffmpeg, "-y",
                "-i", str(raw_mp4),
                "-stream_loop", "-1", "-i", str(bgm.resolve()),
                "-c:v", "copy", "-c:a", "aac", "-b:a", "192k",
                "-shortest", str(out_mp4.resolve()),
            ],
            check=True,
        )
        raw_mp4.unlink(missing_ok=True)
    return out_mp4.resolve()


def main():
    ap = argparse.ArgumentParser(description="Convert high-end PPTX with Morph/animations into 1080p MP4 video.")
    ap.add_argument("pptx", type=Path, help="Input .pptx file")
    ap.add_argument("-o", "--out", type=Path, default=None, help="Output .mp4 path (defaults to <input>.mp4)")
    ap.add_argument("--res", type=int, default=1080, choices=[720, 1080, 2160], help="Vertical resolution (default 1080)")
    ap.add_argument("--fps", type=int, default=30, help="Frames per second (default 30)")
    ap.add_argument("--slide-sec", type=int, default=3, help="Default dwell seconds per slide (default 3)")
    ap.add_argument("--bgm", type=Path, default=None, help="Optional background music audio file to loop and mix")
    args = ap.parse_args()

    out = args.out or args.pptx.with_suffix(".mp4")
    final_path = convert_pptx_to_mp4(args.pptx, out, res=args.res, fps=args.fps, slide_sec=args.slide_sec, bgm=args.bgm)
    print(f"MP4_READY -> {final_path} ({final_path.stat().st_size / 1024 / 1024:.2f} MB)")


if __name__ == "__main__":
    main()
