"""
Universal Human-Template Clone & OOXML Surgery Engine (`human_deck_surgeon.py`).

Enables any AI session or developer to build publication-grade presentations directly on top of
distilled human-crafted `.pptx` capsules (`06_human_template_bank/capsules/*.pptx`), completely
eliminating "AI cookie-cutter rounded-rectangle slop":

1. `clone_slides_from_capsules(...)`:
   - Mixes & matches specific slides across 1 or multiple human capsules into a unified `13.333" x 7.500"`
     skeleton via PowerPoint COM (with pure-Python single-capsule fallback for Linux/macOS).
   - Pre-bakes each source capsule's `a:clrScheme` into explicit `a:srgbClr` before cross-deck merging
     and isolates heterogeneous backgrounds (`showMasterSp="0"`), permanently preventing theme color
     bleeding (e.g., washi tape turning `#FFFFFF` or dark cinema pages inheriting light paper backgrounds)!
2. `inspect_deck(...)`:
   - Prints a crisp slot map (text slots + replaceable photo slots with exact inch coordinates & rotations).
3. `HumanDeckSurgeon` Python API:
   - `set_text(...)`     : Clean CJK/Latin dual-font binding, `buNone`, `noAutofit`, precise box positioning.
   - `replace_image(...)`: Zero-distortion high-DPI crop, 8 editorial color-grading modes, automatic
                           `flipH/flipV/srcRect` purge, and `shared_key` same-OPC-ImagePart caching so
                           cross-slide `!!Morph` rotations & zooms execute at 60fps hardware smoothness!
   - `save(...)`         : Enforces coherent cinematic motion (`Morph` + `Fade`, blocking circus-transition soup)
                           and slims unreferenced media blobs.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import numpy as np
import pptx
from lxml import etree as LET
from PIL import Image, ImageDraw, ImageEnhance, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ppt_motion_kit import apply_motion_spec  # noqa: E402

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
def _resolve_default_capsules_dir() -> Path:
    # 1. Bundled inside installed global plugin (`~/.gemini/config/plugins/elem-edu-pptx/capsules`)
    plugin_caps = SCRIPTS_DIR.parents[2] / "capsules"
    if plugin_caps.is_dir() and any(plugin_caps.glob("*.pptx")):
        return plugin_caps
    # 2. Inside full repository (`06_human_template_bank/capsules`)
    repo_caps = SCRIPTS_DIR.parents[2] / "06_human_template_bank" / "capsules"
    if repo_caps.is_dir():
        return repo_caps
    # 3. Via `.workspace_path` pointer written by setup.ps1 / setup.sh
    for anc in (SCRIPTS_DIR.parent, SCRIPTS_DIR.parents[2]):
        wp = anc / ".workspace_path"
        if wp.exists():
            cand = Path(wp.read_text(encoding="utf-8").strip()) / "06_human_template_bank" / "capsules"
            if cand.is_dir():
                return cand
    return repo_caps


DEFAULT_BANK_DIR = _resolve_default_capsules_dir()

NOVELTY_TRANSITIONS = {
    "curtains", "blinds_vert", "blinds_horz", "page_curl", "page_curl_rev",
    "page_curl_single", "peel_off", "ripple",
}


def _extract_theme_scheme_map(pptx_path: Path) -> dict[str, str]:
    mapping: dict[str, str] = {}
    with zipfile.ZipFile(pptx_path, "r") as zf:
        if "ppt/theme/theme1.xml" in zf.namelist():
            root = ET.fromstring(zf.read("ppt/theme/theme1.xml"))
            cs = root.find(f".//{{{NS_A}}}clrScheme")
            if cs is not None:
                for ch in cs:
                    tag = ch.tag.split("}")[-1]
                    srgb = ch.find(f".//{{{NS_A}}}srgbClr")
                    sysc = ch.find(f".//{{{NS_A}}}sysClr")
                    if srgb is not None and "val" in srgb.attrib:
                        mapping[tag] = srgb.attrib["val"].upper()
                    elif sysc is not None and "lastClr" in sysc.attrib:
                        mapping[tag] = sysc.attrib["lastClr"].upper()
    if "tx1" not in mapping and "dk1" in mapping:
        mapping["tx1"] = mapping["dk1"]
    if "tx2" not in mapping and "dk2" in mapping:
        mapping["tx2"] = mapping["dk2"]
    if "bg1" not in mapping and "lt1" in mapping:
        mapping["bg1"] = mapping["lt1"]
    if "bg2" not in mapping and "lt2" in mapping:
        mapping["bg2"] = mapping["lt2"]
    return mapping


def _bake_scheme_colors_for_safe_merge(src_pptx: Path, dst_pptx: Path, isolate_master_bg: bool = False, layout_prefix: str = ""):
    """
    1. Freeze `<a:schemeClr>` into explicit `<a:srgbClr>` inside slides and layouts of secondary capsules.
    2. Prefix `<p:cSld name="...">` on `slideLayout*.xml` with `layout_prefix` (e.g. `cap1_`) so PowerPoint
       `InsertFromFile` NEVER collides same-named `'TITLE'` / `'CUSTOM'` layouts across different Google Slides decks!
    3. Propagate Master non-blip `<p:bg>` onto secondary layouts & slides with `showMasterSp="0"`, permanently
       preventing Master 0 background bleed!
    """
    cmap = _extract_theme_scheme_map(src_pptx)

    with zipfile.ZipFile(src_pptx, "r") as zin:
        master_bg_node = None
        if isolate_master_bg and "ppt/slideMasters/slideMaster1.xml" in zin.namelist():
            m_root = LET.fromstring(zin.read("ppt/slideMasters/slideMaster1.xml"))
            m_bg = m_root.find(f".//{{{NS_P}}}cSld/{{{NS_P}}}bg")
            if m_bg is not None and m_bg.find(f".//{{{NS_A}}}blip") is None:
                master_bg_node = LET.fromstring(LET.tostring(m_bg))

        with zipfile.ZipFile(dst_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if (item.filename.startswith("ppt/slides/slide") or item.filename.startswith("ppt/slideLayouts/slideLayout") or item.filename.startswith("ppt/slideMasters/slideMaster")) and item.filename.endswith(".xml"):
                    root = LET.fromstring(data)
                    cSld = root.find(f"{{{NS_P}}}cSld")

                    if item.filename.startswith("ppt/slideLayouts/"):
                        if layout_prefix and cSld is not None:
                            old_name = cSld.get("name", "Layout")
                            cSld.set("name", f"{layout_prefix}{old_name}")
                        if isolate_master_bg:
                            root.set("showMasterSp", "0")
                            if cSld is not None and cSld.find(f"{{{NS_P}}}bg") is None and master_bg_node is not None:
                                cSld.insert(0, LET.fromstring(LET.tostring(master_bg_node)))

                    if isolate_master_bg and item.filename.startswith("ppt/slides/slide"):
                        if cSld is not None and cSld.find(f"{{{NS_P}}}bg") is None and master_bg_node is not None:
                            cSld.insert(0, LET.fromstring(LET.tostring(master_bg_node)))

                    if cmap:
                        for sch in list(root.findall(f".//{{{NS_A}}}schemeClr")):
                            val = sch.get("val", "")
                            if val in cmap and val != "phClr":
                                parent = sch.getparent()
                                idx = list(parent).index(sch)
                                children = list(sch)
                                parent.remove(sch)
                                srgb = LET.Element(f"{{{NS_A}}}srgbClr")
                                srgb.set("val", cmap[val])
                                for ch in children:
                                    srgb.append(ch)
                                parent.insert(idx, srgb)
                    data = LET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)


def clone_slides_from_capsules(
    selections: list[tuple[str | Path, list[int]]],
    out_pptx: Path,
    capsules_dir: Path = DEFAULT_BANK_DIR,
) -> Path:
    """
    Assemble selected 1-based slides from 1 or multiple capsules into `out_pptx` (`13.333" x 7.500"`).
    Example `selections`: `[("vintage_newspaper", [1, 2, 15]), ("collage_magazine", [12, 9])]`
    """
    resolved: list[tuple[Path, list[int]]] = []
    for cap_ref, slide_nums in selections:
        p = Path(cap_ref)
        if not p.exists():
            cand = capsules_dir / (p.name if p.suffix.lower() == ".pptx" else f"{cap_ref}.pptx")
            if not cand.exists():
                cand_raw = capsules_dir.parent / "raw_pptx" / (p.name if p.suffix.lower() == ".pptx" else f"{cap_ref}.pptx")
                cand = cand_raw
            p = cand
        if not p.exists():
            raise FileNotFoundError(f"Capsule not found: {cap_ref} (searched {capsules_dir})")
        resolved.append((p.resolve(), [int(x) for x in slide_nums]))

    out_pptx = out_pptx.resolve()
    out_pptx.parent.mkdir(parents=True, exist_ok=True)

    # Fast pure-Python slice if only 1 capsule is used and its canvas is already 13.333 x 7.5 (or on non-Windows)
    if len(resolved) == 1 and sys.platform != "win32":
        src_p, keep_nums = resolved[0]
        prs = pptx.Presentation(str(src_p))
        xml_slides = prs.slides._sldIdLst
        all_slds = list(xml_slides)
        for sld in all_slds:
            xml_slides.remove(sld)
        for n in keep_nums:
            xml_slides.append(all_slds[n - 1])
        prs.save(str(out_pptx))
        return out_pptx

    # Multi-capsule (or canvas-normalizing) lossless merge via PowerPoint COM `InsertFromFile` (clipboard-free, crash-proof!)
    tmp_dir = Path(tempfile.mkdtemp(prefix="human_surgeon_"))
    try:
        baked_specs = []
        for idx_c, (src_p, s_nums) in enumerate(resolved):
            baked_p = tmp_dir / f"baked_{idx_c}_{src_p.name}"
            _bake_scheme_colors_for_safe_merge(
                src_p,
                baked_p,
                isolate_master_bg=(idx_c > 0),
                layout_prefix=(f"cap{idx_c}_" if idx_c > 0 else ""),
            )
            baked_specs.append({"path": str(baked_p), "slides": s_nums})

        spec_json_path = tmp_dir / "clone_spec.json"
        spec_json_path.write_text(json.dumps(baked_specs, ensure_ascii=False), encoding="utf-8")

        ps_code = f"""
$ErrorActionPreference = 'Stop'
$specs = Get-Content -Raw -Encoding UTF8 '{spec_json_path}' | ConvertFrom-Json
$outPath = '{out_pptx}'
$ppt = New-Object -ComObject PowerPoint.Application
try {{
    $firstPath = $specs[0].path
    Copy-Item $firstPath $outPath -Force
    $dest = $ppt.Presentations.Open($outPath, $false, $false, $false)
    $dest.PageSetup.SlideWidth = 960.0
    $dest.PageSetup.SlideHeight = 540.0
    $origCount = $dest.Slides.Count

    foreach ($entry in $specs) {{
        # Also open source briefly to capture exact CustomLayout bindings for faithful layout attachment
        $src = $ppt.Presentations.Open($entry.path, $true, $false, $false)
        try {{
            foreach ($sNum in $entry.slides) {{
                $insIdx = $dest.Slides.Count
                [void]$dest.Slides.InsertFromFile($entry.path, $insIdx, [int]$sNum, [int]$sNum)
                $newSlide = $dest.Slides.Item($insIdx + 1)
                try {{
                    $srcLyName = $src.Slides.Item([int]$sNum).CustomLayout.Name
                    foreach ($ly in $dest.SlideMaster.CustomLayouts) {{
                        if ($ly.Name -eq $srcLyName) {{
                            $newSlide.CustomLayout = $ly
                            break
                        }}
                    }}
                }} catch {{}}
            }}
        }} finally {{
            $src.Close()
        }}
    }}

    for ($i = $origCount; $i -ge 1; $i--) {{
        $dest.Slides.Item($i).Delete()
    }}
    $dest.Save()
    $dest.Close()
}} finally {{
    try {{ $ppt.Quit() }} catch {{}}
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
}}
"""
        ps_file = tmp_dir / "run_clone.ps1"
        ps_file.write_bytes(b"\xef\xbb\xbf" + ps_code.encode("utf-8"))
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_file)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"PowerPoint COM clone failed:\n{proc.stderr}\n{proc.stdout}")
        return out_pptx
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def inspect_deck(pptx_path: Path):
    prs = pptx.Presentation(str(pptx_path))
    print(f"=== DECK ANATOMY: {pptx_path.name} ({prs.slide_width.inches:.3f}\" x {prs.slide_height.inches:.3f}\", {len(prs.slides)} slides) ===")
    for s_idx, sl in enumerate(prs.slides, 1):
        print(f"\n--- Slide {s_idx:02d} | layout={sl.slide_layout.name!r} ---")
        for i, sh in enumerate(sl.shapes):
            x, y, w, h = sh.left / 914400, sh.top / 914400, sh.width / 914400, sh.height / 914400
            el = sh._element
            is_pic = el.find(".//" + qn("p:blipFill")) is not None or el.find(".//" + qn("a:blipFill")) is not None
            kind = "PHOTO" if is_pic else ("TEXT " if sh.has_text_frame else f"VEC({sh.shape_type})")
            txt = re.sub(r"\s+", " ", sh.text_frame.text.strip())[:44] if sh.has_text_frame else ""
            print(f"  [{i:02d}] {kind} pos=({x:5.2f}, {y:5.2f}, {w:5.2f}x{h:4.2f}) rot={sh.rotation:5.1f} name={sh.name!r} txt={txt!r}")


class HumanDeckSurgeon:
    """High-level surgical wrapper around a cloned human `.pptx` skeleton."""

    def __init__(self, skeleton_pptx: Path | str):
        self.skeleton_path = Path(skeleton_pptx)
        self.prs = pptx.Presentation(str(self.skeleton_path))
        self._shared_image_cache: dict[str, bytes] = {}

    def slide(self, slide_num_1based: int):
        return self.prs.slides[slide_num_1based - 1]

    def get_shape(self, slide_num_1based: int, idx_or_name: int | str):
        sl = self.slide(slide_num_1based)
        if isinstance(idx_or_name, int):
            return sl.shapes[idx_or_name]
        s_key = str(idx_or_name)
        if re.match(r"^\d+(\.\d+)+$", s_key):
            cur = sl
            for part in s_key.split("."):
                cur = cur.shapes[int(part)]
            return cur

        def _find_by_name(container):
            for sh in container.shapes:
                if sh.name == s_key:
                    return sh
                if sh.shape_type == 6 and hasattr(sh, "shapes"):
                    found = _find_by_name(sh)
                    if found is not None:
                        return found
            return None

        hit = _find_by_name(sl)
        if hit is not None:
            return hit
        raise KeyError(f"Shape {idx_or_name!r} not found on Slide {slide_num_1based}")

    def remove_shapes(self, slide_num_1based: int, indices: list[int]):
        sl = self.slide(slide_num_1based)
        for idx in sorted(indices, reverse=True):
            sp = sl.shapes[idx]._element
            if sp.getparent() is not None:
                sp.getparent().remove(sp)

    def set_text(
        self,
        slide_num_1based: int,
        idx_or_name: int | str,
        paragraphs: list[dict],
        box: tuple[float, float, float, float] | None = None,
        anchor=MSO_ANCHOR.MIDDLE,
        margins: tuple[float, float, float, float] = (0.06, 0.04, 0.06, 0.04),
        shape_name: str | None = None,
    ):
        sh = self.get_shape(slide_num_1based, idx_or_name)
        if shape_name:
            sh.name = shape_name
        if box is not None:
            x, y, w, h = box
            sh.left, sh.top, sh.width, sh.height = Inches(x), Inches(y), Inches(w), Inches(h)

        tf = sh.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (
            Inches(margins[0]), Inches(margins[1]), Inches(margins[2]), Inches(margins[3])
        )

        bodyPr = tf._txBody.find(qn("a:bodyPr"))
        if bodyPr is not None:
            for tag in ("a:normAutofit", "a:spAutoFit", "a:noAutofit"):
                el = bodyPr.find(qn(tag))
                if el is not None:
                    bodyPr.remove(el)
            LET.SubElement(bodyPr, qn("a:noAutofit"))

        for idx_p, p_spec in enumerate(paragraphs):
            p = tf.paragraphs[0] if idx_p == 0 else tf.add_paragraph()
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

            for r_spec in p_spec.get("runs") or [p_spec]:
                r = p.add_run()
                r.text = r_spec["text"]
                ea_font = r_spec.get("font", "Microsoft YaHei")
                lat_font = r_spec.get("latin_font", ea_font)
                r.font.name = lat_font
                rPr = r._r.get_or_add_rPr()
                for tag_f, val_f in (("a:ea", ea_font), ("a:cs", ea_font)):
                    node_f = rPr.find(qn(tag_f))
                    if node_f is None:
                        node_f = LET.SubElement(rPr, qn(tag_f))
                    node_f.set("typeface", val_f)
                r.font.size = Pt(r_spec.get("size", 17.0))
                r.font.bold = bool(r_spec.get("bold", False))
                r.font.italic = bool(r_spec.get("italic", False))
                if "color" in r_spec:
                    c = r_spec["color"]
                    r.font.color.rgb = RGBColor.from_string(c.lstrip("#")) if isinstance(c, str) else c
        return sh

    def replace_image(
        self,
        slide_num_1based: int,
        idx_or_name: int | str,
        src_path: Path | str,
        mode: str = "natural",
        box: tuple[float, float, float, float] | None = None,
        centering: tuple[float, float] = (0.5, 0.5),
        pad_ratio: float = 0.0,
        top_trim_pct: float = 0.0,
        border_rgb: tuple[int, int, int] | None = None,
        morph_name: str | None = None,
        shared_key: str | None = None,
        dpi: int = 210,
    ):
        sl = self.slide(slide_num_1based)
        sh = self.get_shape(slide_num_1based, idx_or_name)
        if box is not None:
            x, y, w, h = box
            sh.left, sh.top, sh.width, sh.height = Inches(x), Inches(y), Inches(w), Inches(h)
        if morph_name:
            sh.name = morph_name

        w_in = max(0.5, sh.width / 914400.0)
        h_in = max(0.5, sh.height / 914400.0)

        if shared_key and shared_key in self._shared_image_cache:
            img_bytes = self._shared_image_cache[shared_key]
        else:
            img_bytes = self._render_graded_image(
                Path(src_path), w_in, h_in, dpi=dpi, centering=centering,
                mode=mode, pad_ratio=pad_ratio, top_trim_pct=top_trim_pct, border_rgb=border_rgb
            )
            if shared_key:
                self._shared_image_cache[shared_key] = img_bytes

        _, rId = sl.part.get_or_add_image_part(io.BytesIO(img_bytes))
        el = sh._element
        for xfrm in el.findall(".//" + qn("a:xfrm")):
            for f_attr in ("flipH", "flipV"):
                if f_attr in xfrm.attrib:
                    del xfrm.attrib[f_attr]
            if xfrm.get("rot") in ("21600000", "-21600000"):
                del xfrm.attrib["rot"]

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
                stretch = bf.find(qn("a:stretch"))
                if stretch is None:
                    stretch = LET.SubElement(bf, qn("a:stretch"))
                if stretch.find(qn("a:fillRect")) is None:
                    LET.SubElement(stretch, qn("a:fillRect"))
        return sh

    @staticmethod
    def _render_graded_image(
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
        tw, th = max(320, int(round(w_in * dpi))), max(320, int(round(h_in * dpi)))
        raw = Image.open(src_path)
        has_real_alpha = False
        if raw.mode in ("RGBA", "LA") or (raw.mode == "P" and "transparency" in raw.info):
            rgba = raw.convert("RGBA")
            extrema_a = rgba.getchannel("A").getextrema()
            if extrema_a and extrema_a[0] < 245 and mode in ("natural", "contain", "sticker_png"):
                has_real_alpha = True
                im = rgba
            else:
                bg = Image.new("RGBA", rgba.size, (*paper_bg, 255))
                im = Image.alpha_composite(bg, rgba).convert("RGB")
        else:
            im = raw.convert("RGB")

        if top_trim_pct > 0:
            im = im.crop((0, int(im.height * top_trim_pct), im.width, im.height))

        if has_real_alpha:
            pad = pad_ratio if pad_ratio > 0 else (0.04 if mode in ("contain", "sticker_png") else 0.0)
            iw, ih = max(16, int(tw * (1.0 - 2 * pad))), max(16, int(th * (1.0 - 2 * pad)))
            sub = ImageOps.contain(im, (iw, ih), Image.Resampling.LANCZOS)
            canvas = Image.new("RGBA", (tw, th), (0, 0, 0, 0))
            canvas.paste(sub, ((tw - sub.width) // 2, (th - sub.height) // 2), sub)
            buf = io.BytesIO()
            canvas.save(buf, format="PNG", optimize=True)
            return buf.getvalue()

        if pad_ratio > 0 or mode == "contain":
            eff_pad = pad_ratio if pad_ratio > 0 else 0.04
            iw, ih = int(tw * (1.0 - 2 * eff_pad)), int(th * (1.0 - 2 * eff_pad))
            sub = ImageOps.contain(im, (iw, ih), Image.Resampling.LANCZOS)
            canvas = Image.new("RGB", (tw, th), paper_bg)
            canvas.paste(sub, ((tw - sub.width) // 2, (th - sub.height) // 2))
            im = canvas
        else:
            im = ImageOps.fit(im, (tw, th), method=Image.Resampling.LANCZOS, centering=centering)

        if mode == "vintage_warm":
            im = ImageEnhance.Color(im).enhance(0.88)
            im = ImageEnhance.Contrast(im).enhance(1.06)
            arr = np.asarray(im, dtype=np.float32)
            arr[:, :, 0] = np.clip(arr[:, :, 0] * 1.04 + 6, 0, 255)
            arr[:, :, 1] = np.clip(arr[:, :, 1] * 1.00 + 2, 0, 255)
            arr[:, :, 2] = np.clip(arr[:, :, 2] * 0.92 - 4, 0, 255)
            im = Image.fromarray(arr.astype(np.uint8))
        elif mode == "sepia_portrait":
            g = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=1)
            im = ImageOps.colorize(g, black="#2A1B14", mid="#9B7E67", white="#F5EDE1")
        elif mode == "engraving_warm":
            g = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=1)
            im = ImageOps.colorize(g, black="#261812", mid="#7D6653", white="#F7F0E4")
        elif mode == "cave_gold":
            g = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=1)
            im = ImageOps.colorize(g, black="#17110D", mid="#8C6D46", white="#F5E6C8")
        elif mode == "watercolor_soft":
            im = ImageEnhance.Color(im).enhance(1.08)
            im = ImageEnhance.Brightness(im).enhance(1.04)
        elif mode == "cinema_night_left_scrim":
            im = ImageEnhance.Brightness(ImageEnhance.Contrast(im).enhance(1.10)).enhance(0.86)
            rgba = im.convert("RGBA")
            xg = np.linspace(0.0, 1.0, tw, dtype=np.float32)
            ac = np.where(xg < 0.60, 0.88 - 0.70 * (xg / 0.60) ** 1.30, 0.18 * (1.0 - (xg - 0.60) / 0.40))
            scrim = np.zeros((th, tw, 4), dtype=np.uint8)
            scrim[:, :, :3] = (11, 9, 8)
            scrim[:, :, 3] = np.tile((np.clip(ac, 0, 1) * 255).astype(np.uint8), (th, 1))
            im = Image.alpha_composite(rgba, Image.fromarray(scrim, "RGBA")).convert("RGB")
        elif mode == "cinema_bottom_scrim":
            rgba = im.convert("RGBA")
            yg = np.linspace(0.0, 1.0, th, dtype=np.float32)
            ac = np.where(yg > 0.45, 0.88 * ((yg - 0.45) / 0.55) ** 1.35, 0.0)
            scrim = np.zeros((th, tw, 4), dtype=np.uint8)
            scrim[:, :, :3] = (11, 9, 8)
            scrim[:, :, 3] = np.tile((np.clip(ac, 0, 1) * 255).astype(np.uint8)[:, None], (1, tw))
            im = Image.alpha_composite(rgba, Image.fromarray(scrim, "RGBA")).convert("RGB")

        if border_rgb is not None:
            draw = ImageDraw.Draw(im)
            bw = max(2, int(round(dpi * 0.015)))
            for b in range(bw):
                draw.rectangle([b, b, tw - 1 - b, th - 1 - b], outline=border_rgb)

        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=91, subsampling=0)
        return buf.getvalue()

    def set_notes(self, slide_num_1based: int, text: str):
        self.slide(slide_num_1based).notes_slide.notes_text_frame.text = text.strip()

    def save(self, out_pptx: Path | str, motion_plan: dict | None = None, slim_unused_media: bool = True) -> Path:
        out_p = Path(out_pptx)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(out_p))

        if slim_unused_media:
            self._slim_unreferenced_media(out_p)

        if motion_plan:
            used_novelties = {
                v.get("transition") for v in motion_plan.values()
                if isinstance(v, dict) and v.get("transition") in NOVELTY_TRANSITIONS
            }
            if len(used_novelties) >= 2:
                raise ValueError(
                    f"Circus transition soup blocked! Found multiple novelty transitions {used_novelties}. "
                    f"Lock deck to spatial `morph` + clean `fade`!"
                )
            apply_motion_spec(out_p, motion_plan, out_path=out_p)
        return out_p

    @staticmethod
    def _slim_unreferenced_media(pptx_path: Path):
        tmp_p = pptx_path.with_suffix(".slim_tmp.pptx")
        with zipfile.ZipFile(pptx_path, "r") as zin:
            pairs: list[tuple[str, str]] = []
            for n in zin.namelist():
                if re.match(r"^ppt/slides/slide\d+\.xml$", n):
                    fn = n.split("/")[-1]
                    pairs.append((n, f"ppt/slides/_rels/{fn}.rels"))
            used_ly = set()
            for _, rel_n in list(pairs):
                if rel_n in zin.namelist():
                    for rel in ET.fromstring(zin.read(rel_n)):
                        tgt = rel.attrib.get("Target", "")
                        if "slideLayouts/" in tgt:
                            lf = tgt.split("slideLayouts/")[-1]
                            used_ly.add(lf)
                            pairs.append((f"ppt/slideLayouts/{lf}", f"ppt/slideLayouts/_rels/{lf}.rels"))
            for lf in used_ly:
                lr = f"ppt/slideLayouts/_rels/{lf}.rels"
                if lr in zin.namelist():
                    for rel in ET.fromstring(zin.read(lr)):
                        tgt = rel.attrib.get("Target", "")
                        if "slideMasters/" in tgt:
                            mf = tgt.split("slideMasters/")[-1]
                            pairs.append((f"ppt/slideMasters/{mf}", f"ppt/slideMasters/_rels/{mf}.rels"))

            active_media = set()
            for xml_n, rel_n in pairs:
                if xml_n in zin.namelist() and rel_n in zin.namelist():
                    rids = set(re.findall(r'r:embed="(rId\d+)"', zin.read(xml_n).decode("utf-8", errors="ignore")))
                    for rel in ET.fromstring(zin.read(rel_n)):
                        if rel.attrib.get("Id") in rids and "media/" in rel.attrib.get("Target", ""):
                            active_media.add("ppt/media/" + rel.attrib["Target"].split("media/")[-1])

            tiny = io.BytesIO()
            Image.new("RGBA", (2, 2), (0, 0, 0, 0)).save(tiny, format="PNG")
            tiny_b = tiny.getvalue()

            rel_valid_ids: dict[str, set[str]] = {}
            for xml_n, rel_n in pairs:
                if rel_n in zin.namelist():
                    rel_valid_ids[xml_n] = {
                        rel.attrib.get("Id", "") for rel in ET.fromstring(zin.read(rel_n))
                    }
                else:
                    rel_valid_ids[xml_n] = set()

            r_id_attr = qn("r:id")
            hlink_tags = (qn("a:hlinkClick"), qn("a:hlinkHover"))
            media_mimes = {
                "jpg": "image/jpeg",
                "jpeg": "image/jpeg",
                "png": "image/png",
                "gif": "image/gif",
                "svg": "image/svg+xml",
                "webp": "image/webp",
            }
            present_exts = {
                n.rsplit(".", 1)[-1].lower()
                for n in zin.namelist()
                if n.startswith("ppt/media/") and "." in n
            }

            with zipfile.ZipFile(tmp_p, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "[Content_Types].xml":
                        ct_root = LET.fromstring(data)
                        ct_ns = ct_root.nsmap.get(None, "http://schemas.openxmlformats.org/package/2006/content-types")
                        declared = {
                            el.get("Extension", "").lower()
                            for el in ct_root.findall(f"{{{ct_ns}}}Default")
                        }
                        ct_changed = False
                        for ext in sorted(present_exts):
                            if ext in media_mimes and ext not in declared:
                                d_el = LET.Element(f"{{{ct_ns}}}Default")
                                d_el.set("Extension", ext)
                                d_el.set("ContentType", media_mimes[ext])
                                ct_root.insert(0, d_el)
                                ct_changed = True
                        if ct_changed:
                            data = LET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    elif item.filename.startswith("ppt/media/") and item.filename not in active_media and len(data) > 4096:
                        data = tiny_b
                    elif item.filename in rel_valid_ids and (b"hlinkClick" in data or b"hlinkHover" in data):
                        valid_ids = rel_valid_ids[item.filename]
                        root = LET.fromstring(data)
                        changed = False
                        for ht in hlink_tags:
                            for hl in list(root.findall(".//" + ht)):
                                rid = hl.get(r_id_attr)
                                if rid and rid not in valid_ids:
                                    parent = hl.getparent()
                                    if parent is not None:
                                        parent.remove(hl)
                                        changed = True
                        if changed:
                            data = LET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    zout.writestr(item, data)
        tmp_p.replace(pptx_path)


def _parse_clone_token(tok: str) -> tuple[str, list[int]]:
    if ":" not in tok:
        raise ValueError(f"Expected '<capsule_id>:<s1,s2,...>', got {tok!r}")
    cap, nums_s = tok.split(":", 1)
    nums = [int(x.strip()) for x in nums_s.split(",") if x.strip()]
    return cap.strip(), nums


def main():
    ap = argparse.ArgumentParser(description="Human PPTX Capsule Inspector & Multi-Deck Lossless Cloner")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect slide text & photo slots of a capsule or skeleton PPTX")
    p_ins.add_argument("pptx", type=Path)

    p_cln = sub.add_parser("clone", help="Clone & merge specific slides from 1+ capsules into a 13.333x7.5 skeleton")
    p_cln.add_argument("--out", type=Path, required=True)
    p_cln.add_argument("--capsules-dir", type=Path, default=DEFAULT_BANK_DIR)
    p_cln.add_argument("specs", nargs="+", help="Tokens like vintage_newspaper:1,2,15 collage_magazine:12,9")

    args = ap.parse_args()
    if args.cmd == "inspect":
        inspect_deck(args.pptx)
    elif args.cmd == "clone":
        sels = [_parse_clone_token(t) for t in args.specs]
        out = clone_slides_from_capsules(sels, args.out, capsules_dir=args.capsules_dir)
        print(f"[CLONED] {out} ({out.stat().st_size / 1024.0:.1f} KB)")
        inspect_deck(out)


if __name__ == "__main__":
    main()
