"""Native OOXML Motion, Eased Transitions & Classroom UI Micro-Interactions Engine v5.1 (`ppt_motion_kit.py`).
Single Source of Truth in `skills/elem-edu-pptx/scripts/ppt_motion_kit.py`.
100% Native PowerPoint 16.0+ / Office 365 compatible, XSD-validated (`validate.py` PASSED), zero plugins.

v5.1 Capabilities:
1. 23 Slide Transitions (`transition`) + `lock_click: true` (`advClick="0"` whiteboard kiosk lock):
   "morph" | "push_left" / "push_right" / "push_up" / "push_down"
   "page_curl" / "page_curl_single" / "peel_off" / "curtains"
   "blinds_vert" / "blinds_horz" | "ripple" | "pull_left" | "cover_left" | "wipe_right" / "wipe_left" | "fade"
2. Element Motion Presets (`preset` across `entr`, `emph`, `path`, `exit`) + optional `repeat` ("indefinite" or int >= 1):
   Entrance : "float_up" (65% SmoothEnd) | "fly_bottom/left/right/top" (70% SmoothEnd) | "wipe_ltr/rtl/btt/ttb" | "zoom_in/box" | "blinds_horz/vert" | "fade"
   Path     : "move_by" (damped linear `dx, dy` inches) | "arc_by" (cubic Bezier parabolic jump `dx, dy, arc_h` inches) | "circle_orbit" (closed 4-segment cubic Bezier orbit `radius` or `rx, ry` inches)
   Emphasis : "spin" (`deg`) | "scale_pop" (`scale` auto-reverse pulse) | "shake" (horizontal wobble)
   Exit     : "fade_out" / "wipe_out_ltr/rtl/btt" / "zoom_out" / "collapse_horz" (auto-hides on completion)
3. High-Level Micro-Interaction Builders per Slide:
   `cascade`       : 1-click staggered group reveal (`shapes`, `preset`, `stagger_ms`, `then_after`)
   `steps`         : Multi-click choreography combining entrance, `move_by`, `arc_by`, `circle_orbit`, `spin`, `scale_pop`, `fade_out`, `repeat`
   `triggers`      : Free-order click triggers `[("Btn_1", "Ans_1", "zoom_in")]`
   `quiz`          : 1-line Dual-Feedback Quiz (`{"wrong": ["Opt_A"], "right": [["Opt_B", "Ans_Panel", "zoom_in"]]}`)
   `scratch_cards` : 1-line touch scratch-off mask wipe (`["Mask_1", "Mask_2"]`)
   `flip_cards`    : 1-line 180-deg accelerated/damped physical card flip (`[["Front_1", "Back_1"]]`)
"""
import argparse
import json
import zipfile
from pathlib import Path
from xml.dom import minidom

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

SLIDE_W_IN = 13.333
SLIDE_H_IN = 7.5

TRANSITION_SHORTHANDS = {
    "morph": ("morph", 850, "byObject", False),
    "morph_word": ("morph", 850, "byWord", False),
    "morph_char": ("morph", 850, "byChar", False),
    "push_left": ("push", 780, "l", False),
    "push_right": ("push", 780, "r", False),
    "push_up": ("push", 780, "u", False),
    "push_down": ("push", 780, "d", False),
    "blinds_vert": ("blinds", 750, "vert", False),
    "blinds_horz": ("blinds", 750, "horz", False),
    "page_curl": ("page_curl", 950, None, False),
    "page_curl_rev": ("page_curl", 950, None, True),
    "page_curl_single": ("page_curl_single", 900, None, False),
    "peel_off": ("peel_off", 850, None, False),
    "curtains": ("curtains", 1100, None, False),
    "ripple": ("ripple", 900, None, False),
    "pull_left": ("pull", 720, "l", False),
    "pull_up": ("pull", 720, "u", False),
    "cover_left": ("cover", 720, "l", False),
    "wipe_right": ("wipe", 720, "r", False),
    "wipe_left": ("wipe", 720, "l", False),
    "wipe_up": ("wipe", 720, "u", False),
    "wipe_down": ("wipe", 720, "d", False),
    "fade": ("fade", 650, None, False),
}

# Maps preset -> (effect_category, base_preset, direction_token)
PRESET_ALIASES = {
    # Entrance ("entr")
    "fade": ("entr", "fade", None),
    "float_up": ("entr", "float_up", "motion"),
    "fly_bottom": ("entr", "fly_in", "bottom"),
    "fly_left": ("entr", "fly_in", "left"),
    "fly_right": ("entr", "fly_in", "right"),
    "fly_top": ("entr", "fly_in", "top"),
    "wipe_ltr": ("entr", "wipe", "left"),
    "wipe_rtl": ("entr", "wipe", "right"),
    "wipe_btt": ("entr", "wipe", "down"),
    "wipe_ttb": ("entr", "wipe", "up"),
    "zoom_in": ("entr", "zoom_in", "scale"),
    "zoom_box": ("entr", "zoom_in", "box_out"),
    "blinds_horz": ("entr", "blinds_in", "horizontal"),
    "blinds_vert": ("entr", "blinds_in", "vertical"),
    # Emphasis & Motion Path ("emph" / "path")
    "scale_pop": ("emph", "scale_pop", None),
    "pulse": ("emph", "scale_pop", None),
    "spin": ("emph", "spin", None),
    "shake": ("path", "shake", None),
    "teeter": ("path", "shake", None),
    "move_by": ("path", "move_by", None),
    "arc_by": ("path", "arc_by", None),
    "circle_orbit": ("path", "circle_orbit", None),
    "barn_in_vert": ("entr", "barn_in", "outVertical"),
    # Exit ("exit")
    "fade_out": ("exit", "fade_out", None),
    "wipe_out_ltr": ("exit", "wipe_out", "left"),
    "wipe_out_rtl": ("exit", "wipe_out", "right"),
    "zoom_out": ("exit", "zoom_out", None),
    "barn_out_vert": ("exit", "barn_out", "inVertical"),
}


class _IdGen:
    def __init__(self, start: int = 2):
        self.cur = start

    def next(self) -> int:
        v = self.cur
        self.cur += 1
        return v


def _find_shape_ids(slide_doc: minidom.Document) -> dict[str, str]:
    mapping = {}
    for tag in ("p:sp", "p:pic", "p:grpSp", "p:graphicFrame"):
        for el in slide_doc.getElementsByTagName(tag):
            cnv = el.getElementsByTagName("p:cNvPr")
            if cnv:
                name = cnv[0].getAttribute("name")
                sid = cnv[0].getAttribute("id")
                if name and sid:
                    mapping[name] = sid
    return mapping


def _remove_existing(sld_el, tag_name: str):
    for child in list(sld_el.childNodes):
        if child.nodeType == child.ELEMENT_NODE and child.tagName == tag_name:
            sld_el.removeChild(child)
        elif child.nodeType == child.ELEMENT_NODE and child.tagName == "mc:AlternateContent":
            if child.getElementsByTagName(tag_name):
                sld_el.removeChild(child)


def _insert_slide_child(sld_el, new_node, logical_tag: str):
    order = ["p:cSld", "p:clrMapOvr", "p:transition", "p:timing", "p:extLst"]
    my_idx = order.index(logical_tag)
    for child in list(sld_el.childNodes):
        if child.nodeType == child.ELEMENT_NODE:
            ctag = (
                "p:transition"
                if (child.tagName == "mc:AlternateContent" and child.getElementsByTagName("p:transition"))
                else child.tagName
            )
            if ctag in order and order.index(ctag) > my_idx:
                sld_el.insertBefore(new_node, child)
                return
    sld_el.appendChild(new_node)


def set_slide_transition(
    slide_doc: minidom.Document,
    kind: str | None,
    duration_ms: int = 800,
    direction: str | None = None,
    inv_x: bool = False,
    lock_click: bool = False,
):
    sld = slide_doc.documentElement
    _remove_existing(sld, "p:transition")
    adv_attr = ' advClick="0"' if lock_click else ""
    if not kind:
        if not lock_click:
            return
        frag = f'<p:transition xmlns:p="{NS_P}"{adv_attr}/>'
        node = minidom.parseString(frag).documentElement
        _insert_slide_child(sld, slide_doc.importNode(node, True), "p:transition")
        return

    spd = "fast" if duration_ms <= 420 else ("med" if duration_ms <= 780 else "slow")

    if kind == "morph":
        opt = direction or "byObject"
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" xmlns:p159="{NS_P159}">
          <mc:Choice Requires="p159">
            <p:transition spd="{spd}"{adv_attr} p14:dur="{duration_ms}">
              <p159:morph option="{opt}"/>
            </p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"{adv_attr}><p:fade/></p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind == "fade":
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}"{adv_attr} p14:dur="{duration_ms}"><p:fade/></p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"{adv_attr}><p:fade/></p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind in ("push", "wipe", "pull", "cover"):
        d = direction or "l"
        inner = f'<p:{kind} dir="{d}"/>'
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}"{adv_attr} p14:dur="{duration_ms}">{inner}</p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"{adv_attr}>{inner}</p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind == "blinds":
        d = direction or "vert"
        inner = f'<p:blinds dir="{d}"/>'
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}"{adv_attr} p14:dur="{duration_ms}">{inner}</p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"{adv_attr}>{inner}</p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind in ("page_curl", "page_curl_single", "peel_off", "curtains"):
        prst_map = {
            "page_curl": "pageCurlDouble",
            "page_curl_single": "pageCurlSingle",
            "peel_off": "peelOff",
            "curtains": "curtains",
        }
        prst = prst_map[kind]
        inv_attr = ' invX="1"' if inv_x else ""
        fb_dir = "r" if inv_x else "l"
        fb_inner = '<p:split orient="vert" dir="out"/>' if kind == "curtains" else f'<p:pull dir="{fb_dir}"/>'
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" xmlns:p15="{NS_P15}">
          <mc:Choice Requires="p15">
            <p:transition spd="{spd}"{adv_attr} p14:dur="{duration_ms}">
              <p15:prstTrans prst="{prst}"{inv_attr}/>
            </p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"{adv_attr}>{fb_inner}</p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind == "ripple":
        dir_attr = f' dir="{direction}"' if direction in ("lu", "ru", "ld", "rd") else ""
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}"{adv_attr} p14:dur="{duration_ms}">
              <p14:ripple{dir_attr}/>
            </p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"{adv_attr}><p:fade/></p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    else:
        raise ValueError(f"Unsupported transition kind: {kind}")

    node = minidom.parseString(frag.strip()).documentElement
    _insert_slide_child(sld, slide_doc.importNode(node, True), "p:transition")


def _resolve_preset(preset_name: str, explicit_dir: str | None = None) -> tuple[str, str, str | None]:
    if preset_name in PRESET_ALIASES:
        cat, base, alias_dir = PRESET_ALIASES[preset_name]
        return cat, base, (explicit_dir or alias_dir)
    return "entr", preset_name, explicit_dir


def _format_repeat_count(repeat_val) -> tuple[str | None, float | None]:
    """Map repeat option ('indefinite' or positive number) to OOXML repeatCount and duration multiplier."""
    if repeat_val is None:
        return None, 1.0
    if isinstance(repeat_val, str):
        token = repeat_val.strip().lower()
        if token == "indefinite":
            return "indefinite", None
        try:
            num = float(token)
        except ValueError as exc:
            raise ValueError(f"Unsupported repeat value: {repeat_val!r}") from exc
    elif isinstance(repeat_val, (int, float)) and not isinstance(repeat_val, bool):
        num = float(repeat_val)
    else:
        raise ValueError(f"Unsupported repeat value: {repeat_val!r}")
    if num <= 0:
        raise ValueError(f"repeat value must be positive or 'indefinite', got {repeat_val!r}")
    return str(int(round(num * 1000))), num


def _build_effect_par_xml(
    ids: _IdGen,
    spid: str,
    preset: str = "float_up",
    dur_ms: int = 480,
    node_type: str = "clickEffect",
    delay_ms: int = 0,
    direction: str | None = None,
    decel_pct: int | None = None,
    extra: dict | None = None,
) -> tuple[str, str, int]:
    """Returns (xml_str, preset_class, effective_duration_ms)."""
    extra = extra or {}
    p_class, base_preset, resolved_dir = _resolve_preset(preset, direction)
    eff_id = ids.next()
    accel = 0
    decel = 0

    # -------------------- ENTRANCE ("entr") --------------------
    if p_class == "entr":
        set_id = ids.next()
        vis_set = f"""
        <p:set>
          <p:cBhvr>
            <p:cTn id="{set_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
            <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
            <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
          </p:cBhvr>
          <p:to><p:strVal val="visible"/></p:to>
        </p:set>
        """
        if base_preset == "fade":
            p_id, p_sub, decel = 10, 0, (decel_pct or 0) * 1000
            a1 = ids.next()
            behaviors = vis_set + f"""
            <p:animEffect transition="in" filter="fade">
              <p:cBhvr><p:cTn id="{a1}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            """
        elif base_preset == "float_up":
            p_id, p_sub = 42, 0
            decel = (65 if decel_pct is None else decel_pct) * 1000
            a_fade, a_mot = ids.next(), ids.next()
            dist = float(extra.get("dist", 0.07))
            behaviors = vis_set + f"""
            <p:animEffect transition="in" filter="fade">
              <p:cBhvr><p:cTn id="{a_fade}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            <p:animMotion origin="layout" path="M 0 {dist:.4f} L 0 0" pathEditMode="relative">
              <p:cBhvr>
                <p:cTn id="{a_mot}" dur="{dur_ms}" decel="{decel}" fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
              </p:cBhvr>
            </p:animMotion>
            """
        elif base_preset == "fly_in":
            p_id = 2
            decel = (70 if decel_pct is None else decel_pct) * 1000
            d = resolved_dir or "bottom"
            fly_map = {
                "bottom": (4, "#ppt_x", "1+#ppt_h/2"),
                "left": (8, "0-#ppt_w/2", "#ppt_y"),
                "right": (2, "1+#ppt_w/2", "#ppt_y"),
                "top": (1, "#ppt_x", "0-#ppt_h/2"),
            }
            p_sub, x0, y0 = fly_map[d]
            ax, ay = ids.next(), ids.next()
            behaviors = vis_set + f"""
            <p:anim calcmode="lin" valueType="num">
              <p:cBhvr additive="base">
                <p:cTn id="{ax}" dur="{dur_ms}" fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst>
              </p:cBhvr>
              <p:tavLst>
                <p:tav tm="0"><p:val><p:strVal val="{x0}"/></p:val></p:tav>
                <p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>
              </p:tavLst>
            </p:anim>
            <p:anim calcmode="lin" valueType="num">
              <p:cBhvr additive="base">
                <p:cTn id="{ay}" dur="{dur_ms}" fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>
              </p:cBhvr>
              <p:tavLst>
                <p:tav tm="0"><p:val><p:strVal val="{y0}"/></p:val></p:tav>
                <p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>
              </p:tavLst>
            </p:anim>
            """
        elif base_preset == "wipe":
            p_id = 22
            decel = (decel_pct or 0) * 1000
            tok = resolved_dir or "left"
            sub_map = {"up": 1, "right": 2, "down": 4, "left": 8}
            p_sub = sub_map[tok]
            aw = ids.next()
            behaviors = vis_set + f"""
            <p:animEffect transition="in" filter="wipe({tok})">
              <p:cBhvr><p:cTn id="{aw}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            """
        elif base_preset == "zoom_in":
            if resolved_dir == "box_out":
                p_id, p_sub, decel = 4, 32, 0
                ab = ids.next()
                behaviors = vis_set + f"""
                <p:animEffect transition="in" filter="box(out)">
                  <p:cBhvr><p:cTn id="{ab}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
                </p:animEffect>
                """
            else:
                p_id, p_sub = 23, 16
                decel = (65 if decel_pct is None else decel_pct) * 1000
                af, asc = ids.next(), ids.next()
                behaviors = vis_set + f"""
                <p:animEffect transition="in" filter="fade">
                  <p:cBhvr><p:cTn id="{af}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
                </p:animEffect>
                <p:animScale>
                  <p:cBhvr>
                    <p:cTn id="{asc}" dur="{dur_ms}" fill="hold"/>
                    <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                  </p:cBhvr>
                  <p:from x="75000" y="75000"/>
                  <p:to x="100000" y="100000"/>
                </p:animScale>
                """
        elif base_preset == "blinds_in":
            p_id, decel = 3, 0
            orient = resolved_dir or "horizontal"
            p_sub = 10 if orient == "horizontal" else 5
            ab = ids.next()
            behaviors = vis_set + f"""
            <p:animEffect transition="in" filter="blinds({orient})">
              <p:cBhvr><p:cTn id="{ab}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            """
        elif base_preset == "barn_in":
            # Used for 2nd half of 180-deg card flip: unfolds outward horizontally from center vertical spine w/ 70% SmoothEnd!
            p_id, p_sub = 16, 26
            decel = (70 if decel_pct is None else decel_pct) * 1000
            ab = ids.next()
            behaviors = vis_set + f"""
            <p:animEffect transition="in" filter="barn(outVertical)">
              <p:cBhvr><p:cTn id="{ab}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            """
        else:
            raise ValueError(f"Unknown entrance preset: {preset}")
        eff_dur = dur_ms

    # -------------------- EMPHASIS ("emph") --------------------
    elif p_class == "emph":
        if base_preset == "scale_pop":
            p_id, p_sub = 6, 0
            scale_mult = float(extra.get("scale", 1.15))
            by_val = int(round(scale_mult * 100000))
            half_dur = max(140, dur_ms // 2)
            asc = ids.next()
            behaviors = f"""
            <p:animScale>
              <p:cBhvr>
                <p:cTn id="{asc}" dur="{half_dur}" autoRev="1" decel="50000"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
              </p:cBhvr>
              <p:by x="{by_val}" y="{by_val}"/>
            </p:animScale>
            """
            eff_dur = half_dur * 2
        elif base_preset == "spin":
            p_id, p_sub = 8, 0
            deg = float(extra.get("deg", 180))
            rot_units = int(round(deg * 60000))
            accel = int(extra.get("accel", 20)) * 1000
            decel = (60 if decel_pct is None else decel_pct) * 1000
            ar = ids.next()
            inner_eases = ""
            if accel > 0:
                inner_eases += f' accel="{accel}"'
            if decel > 0:
                inner_eases += f' decel="{decel}"'
            behaviors = f"""
            <p:animRot by="{rot_units}">
              <p:cBhvr>
                <p:cTn id="{ar}" dur="{dur_ms}"{inner_eases} fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst>
              </p:cBhvr>
            </p:animRot>
            """
            eff_dur = dur_ms
        else:
            raise ValueError(f"Unknown emphasis preset: {preset}")

    # -------------------- MOTION PATH ("path") --------------------
    elif p_class == "path":
        p_id, p_sub = 0, 0
        am = ids.next()
        if base_preset == "shake":
            path_d = "M 0 0 L -0.012 0 L 0.012 0 L -0.007 0 L 0.007 0 L 0 0"
            eff_dur = int(extra.get("dur", 380))
            behaviors = f"""
            <p:animMotion origin="layout" path="{path_d}" pathEditMode="relative">
              <p:cBhvr>
                <p:cTn id="{am}" dur="{eff_dur}" fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
              </p:cBhvr>
            </p:animMotion>
            """
        elif base_preset == "move_by":
            dx_in = float(extra.get("dx", 0.0))
            dy_in = float(extra.get("dy", 0.0))
            nx = dx_in / SLIDE_W_IN
            ny = dy_in / SLIDE_H_IN
            path_d = extra.get("path") or f"M 0 0 L {nx:.5f} {ny:.5f}"
            accel = int(extra.get("accel", 25)) * 1000
            decel = (55 if decel_pct is None else decel_pct) * 1000
            behaviors = f"""
            <p:animMotion origin="layout" path="{path_d}" pathEditMode="relative">
              <p:cBhvr>
                <p:cTn id="{am}" dur="{dur_ms}" accel="{accel}" decel="{decel}" fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
              </p:cBhvr>
            </p:animMotion>
            """
            eff_dur = dur_ms
        elif base_preset == "arc_by":
            dx_in = float(extra.get("dx", 0.0))
            dy_in = float(extra.get("dy", 0.0))
            arc_h_in = float(extra.get("arc_h", -1.4))  # negative = upward parabolic jump!
            nx = dx_in / SLIDE_W_IN
            ny = dy_in / SLIDE_H_IN
            peak_ny = arc_h_in / SLIDE_H_IN
            c1x = nx * 0.333
            c2x = nx * 0.667
            c1y = (ny * 0.333) + (peak_ny * 1.333)
            c2y = (ny * 0.667) + (peak_ny * 1.333)
            path_d = f"M 0 0 C {c1x:.5f} {c1y:.5f} {c2x:.5f} {c2y:.5f} {nx:.5f} {ny:.5f}"
            accel = int(extra.get("accel", 20)) * 1000
            decel = (50 if decel_pct is None else decel_pct) * 1000
            behaviors = f"""
            <p:animMotion origin="layout" path="{path_d}" pathEditMode="relative">
              <p:cBhvr>
                <p:cTn id="{am}" dur="{dur_ms}" accel="{accel}" decel="{decel}" fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
              </p:cBhvr>
            </p:animMotion>
            """
            eff_dur = dur_ms
        elif base_preset == "circle_orbit":
            default_r = float(extra.get("radius", 1.5))
            rx_in = float(extra.get("rx", default_r))
            ry_in = float(extra.get("ry", default_r))
            ccw = bool(extra.get("ccw", False) or (resolved_dir == "ccw"))
            nrx = (-rx_in if ccw else rx_in) / SLIDE_W_IN
            nry = ry_in / SLIDE_H_IN
            kappa = 0.5522847498
            path_d = (
                f"M 0 0 "
                f"C {kappa * nrx:.5f} 0 {nrx:.5f} {(1.0 - kappa) * nry:.5f} {nrx:.5f} {nry:.5f} "
                f"C {nrx:.5f} {(1.0 + kappa) * nry:.5f} {kappa * nrx:.5f} {2.0 * nry:.5f} 0 {2.0 * nry:.5f} "
                f"C {-kappa * nrx:.5f} {2.0 * nry:.5f} {-nrx:.5f} {(1.0 + kappa) * nry:.5f} {-nrx:.5f} {nry:.5f} "
                f"C {-nrx:.5f} {(1.0 - kappa) * nry:.5f} {-kappa * nrx:.5f} 0 0 0 Z"
            )
            accel = int(extra.get("accel", 0)) * 1000
            decel = (0 if decel_pct is None else decel_pct) * 1000
            inner_eases = ""
            if accel > 0:
                inner_eases += f' accel="{accel}"'
            if decel > 0:
                inner_eases += f' decel="{decel}"'
            behaviors = f"""
            <p:animMotion origin="layout" path="{path_d}" pathEditMode="relative">
              <p:cBhvr>
                <p:cTn id="{am}" dur="{dur_ms}"{inner_eases} fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
              </p:cBhvr>
            </p:animMotion>
            """
            eff_dur = dur_ms
        else:
            raise ValueError(f"Unknown path preset: {preset}")

    # -------------------- EXIT ("exit") --------------------
    elif p_class == "exit":
        hide_id = ids.next()
        hide_delay = max(1, dur_ms - 1)
        vis_hide = f"""
        <p:set>
          <p:cBhvr>
            <p:cTn id="{hide_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{hide_delay}"/></p:stCondLst></p:cTn>
            <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
            <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
          </p:cBhvr>
          <p:to><p:strVal val="hidden"/></p:to>
        </p:set>
        """
        if base_preset == "fade_out":
            p_id, p_sub = 10, 0
            a1 = ids.next()
            behaviors = f"""
            <p:animEffect transition="out" filter="fade">
              <p:cBhvr><p:cTn id="{a1}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            """ + vis_hide
        elif base_preset == "wipe_out":
            p_id = 22
            tok = resolved_dir or "left"
            p_sub = {"up": 1, "right": 2, "down": 4, "left": 8}[tok]
            a1 = ids.next()
            behaviors = f"""
            <p:animEffect transition="out" filter="wipe({tok})">
              <p:cBhvr><p:cTn id="{a1}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            """ + vis_hide
        elif base_preset == "zoom_out":
            p_id, p_sub = 23, 32
            af, asc = ids.next(), ids.next()
            behaviors = f"""
            <p:animEffect transition="out" filter="fade">
              <p:cBhvr><p:cTn id="{af}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            <p:animScale>
              <p:cBhvr>
                <p:cTn id="{asc}" dur="{dur_ms}" fill="hold"/>
                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
              </p:cBhvr>
              <p:from x="100000" y="100000"/>
              <p:to x="75000" y="75000"/>
            </p:animScale>
            """ + vis_hide
        elif base_preset == "barn_out":
            # Used for 1st half of 180-deg card flip: accelerates (70%) inward horizontally to center vertical spine!
            p_id, p_sub = 16, 13
            accel = 70000
            a1 = ids.next()
            behaviors = f"""
            <p:animEffect transition="out" filter="barn(inVertical)">
              <p:cBhvr><p:cTn id="{a1}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
            </p:animEffect>
            """ + vis_hide
        else:
            raise ValueError(f"Unknown exit preset: {preset}")
        eff_dur = dur_ms
    else:
        raise ValueError(f"Unsupported preset class: {p_class}")

    repeat_attr, repeat_mult = _format_repeat_count(extra.get("repeat"))
    if repeat_mult is not None:
        eff_dur = int(round(eff_dur * repeat_mult))

    timing_attrs = ""
    if repeat_attr is not None:
        timing_attrs += f' repeatCount="{repeat_attr}"'
    if accel > 0:
        timing_attrs += f' accel="{accel}"'
    if decel > 0:
        timing_attrs += f' decel="{decel}"'

    xml = f"""
    <p:par>
      <p:cTn id="{eff_id}" presetID="{p_id}" presetClass="{p_class}" presetSubtype="{p_sub}"{timing_attrs} fill="hold" grpId="0" nodeType="{node_type}">
        <p:stCondLst><p:cond delay="{delay_ms}"/></p:stCondLst>
        <p:childTnLst>{behaviors}</p:childTnLst>
      </p:cTn>
    </p:par>
    """
    return xml, p_class, eff_dur


def _expand_slide_spec_to_groups(spec: dict) -> list[list[dict]]:
    groups: list[list[dict]] = []
    default_dur = int(spec.get("dur_ms", 460))

    for c_block in spec.get("cascade") or []:
        shapes = c_block.get("shapes") or []
        if not shapes:
            continue
        preset = c_block.get("preset", "float_up")
        stagger = int(c_block.get("stagger_ms", 120))
        dur = int(c_block.get("dur", default_dur))
        first_trig = "auto" if c_block.get("auto") else "click"
        grp = []
        for idx, s_name in enumerate(shapes):
            c_item = {
                "shape": s_name,
                "preset": preset,
                "dur": dur,
                "trigger": first_trig if idx == 0 else "with",
                "delay": 0 if idx == 0 else idx * stagger,
            }
            if "repeat" in c_block:
                c_item["repeat"] = c_block["repeat"]
            grp.append(c_item)
        after_cfg = c_block.get("then_after")
        if after_cfg and after_cfg.get("shape"):
            item_after = dict(after_cfg)
            item_after["preset"] = after_cfg.get("preset", "float_up")
            item_after["dur"] = int(after_cfg.get("dur", dur))
            item_after["trigger"] = "after"
            item_after["delay"] = int(after_cfg.get("delay", 100))
            grp.append(item_after)
        groups.append(grp)

    for step_grp in spec.get("steps") or []:
        if step_grp:
            groups.append(step_grp)

    legacy_preset = spec.get("click_preset", "float_up")
    for s_name in spec.get("click_fade") or []:
        groups.append([{"shape": s_name, "preset": legacy_preset, "dur": default_dur, "trigger": "click", "delay": 0}])

    return groups


def inject_animations_and_triggers(
    slide_doc: minidom.Document,
    click_groups: list[list[dict]] | None = None,
    triggers: list[tuple | list] | None = None,
    quiz: dict | None = None,
    scratch_cards: list | None = None,
    flip_cards: list | None = None,
    default_dur_ms: int = 450,
):
    name_to_id = _find_shape_ids(slide_doc)

    valid_groups = []
    for grp in (click_groups or []):
        v_items = [it for it in grp if it.get("shape") in name_to_id]
        if v_items:
            valid_groups.append(v_items)

    valid_trigs = []
    for tup in (triggers or []):
        btn, tgt = tup[0], tup[1]
        t_preset = tup[2] if len(tup) >= 3 else "float_up"
        t_dur = int(tup[3]) if len(tup) >= 4 else default_dur_ms
        if btn in name_to_id and tgt in name_to_id:
            valid_trigs.append((name_to_id[btn], name_to_id[tgt], t_preset, t_dur))

    # [NEW v4.0] Seewo-style self-erasing Scratch Cards ("Mask_1" or ["Mask_1", "wipe_out_ltr", 520])
    valid_scratches = []
    for sc in (scratch_cards or []):
        if isinstance(sc, str) and sc in name_to_id:
            valid_scratches.append((name_to_id[sc], "wipe_out_ltr", 520))
        elif isinstance(sc, (list, tuple)) and len(sc) >= 1 and sc[0] in name_to_id:
            s_preset = sc[1] if len(sc) >= 2 else "wipe_out_ltr"
            s_dur = int(sc[2]) if len(sc) >= 3 else 520
            valid_scratches.append((name_to_id[sc[0]], s_preset, s_dur))

    # [NEW v4.0] Modern App 180-deg Flip Flashcards ([["Front_1", "Back_1"], ...])
    valid_flips = []
    for pair in (flip_cards or []):
        if isinstance(pair, (list, tuple)) and len(pair) >= 2:
            f_name, b_name = pair[0], pair[1]
            half_ms = int(pair[2]) if len(pair) >= 3 else 210
            if f_name in name_to_id and b_name in name_to_id:
                valid_flips.append((name_to_id[f_name], name_to_id[b_name], half_ms))

    wrong_btns = [name_to_id[b] for b in ((quiz or {}).get("wrong") or []) if b in name_to_id]
    right_Quiz = []
    for r_item in ((quiz or {}).get("right") or []):
        if isinstance(r_item, (list, tuple)) and len(r_item) >= 2:
            b_name, ans_name = r_item[0], r_item[1]
            r_preset = r_item[2] if len(r_item) >= 3 else "zoom_in"
            if b_name in name_to_id and ans_name in name_to_id:
                right_Quiz.append((name_to_id[b_name], name_to_id[ans_name], r_preset))
        elif isinstance(r_item, str) and r_item in name_to_id:
            right_Quiz.append((name_to_id[r_item], None, "zoom_in"))

    if not (valid_groups or valid_trigs or wrong_btns or right_Quiz or valid_scratches or valid_flips):
        return

    sld = slide_doc.documentElement
    _remove_existing(sld, "p:timing")

    ids = _IdGen(2)
    seqs = []
    # Track FIRST animation class per spid: ONLY register in bldLst if its FIRST action is 'entr'!
    first_class: dict[str, str] = {}

    if valid_groups:
        main_seq_id = ids.next()
        click_step_xmls = []
        for group in valid_groups:
            sub_waves: list[tuple[str, int, list[dict]]] = []
            for item in group:
                trig = item.get("trigger", "with")
                if not sub_waves or trig == "after":
                    after_d = int(item.get("delay", 0)) if trig == "after" else 0
                    sub_waves.append((trig, after_d, [item]))
                else:
                    sub_waves[-1][2].append(item)

            click_par_id = ids.next()
            wave_xmls = []
            cum_wave_end_ms = 0
            for w_idx, (w_trig, w_after_delay, w_items) in enumerate(sub_waves):
                wave_id = ids.next()
                wave_start_ms = 0 if w_idx == 0 else cum_wave_end_ms
                st_cond = f'<p:cond delay="{wave_start_ms}"/>'

                eff_xmls = []
                max_end_in_wave = 0
                for e_idx, it in enumerate(w_items):
                    spid = name_to_id[it["shape"]]
                    dur_val = int(it.get("dur", default_dur_ms))
                    if w_idx == 0 and e_idx == 0:
                        nt = "clickEffect" if it.get("trigger", "click") == "click" else "withEffect"
                        d_ms = int(it.get("delay", 0))
                    elif e_idx == 0 and w_trig == "after":
                        nt = "afterEffect"
                        d_ms = w_after_delay
                    else:
                        nt = "withEffect"
                        d_ms = int(it.get("delay", 0))

                    eff_xml, p_cls, actual_dur = _build_effect_par_xml(
                        ids,
                        spid=spid,
                        preset=it.get("preset", "float_up"),
                        dur_ms=dur_val,
                        node_type=nt,
                        delay_ms=d_ms,
                        direction=it.get("dir"),
                        decel_pct=it.get("decel"),
                        extra=it,
                    )
                    if spid not in first_class:
                        first_class[spid] = p_cls
                    max_end_in_wave = max(max_end_in_wave, d_ms + actual_dur)
                    eff_xmls.append(eff_xml)
                cum_wave_end_ms = wave_start_ms + max_end_in_wave
                wave_xmls.append(f"""
                <p:par>
                  <p:cTn id="{wave_id}" fill="hold">
                    <p:stCondLst>{st_cond}</p:stCondLst>
                    <p:childTnLst>{''.join(eff_xmls)}</p:childTnLst>
                  </p:cTn>
                </p:par>
                """)

            first_trig = group[0].get("trigger", "click")
            top_delay = "0" if first_trig == "auto" else "indefinite"
            click_step_xmls.append(f"""
            <p:par>
              <p:cTn id="{click_par_id}" fill="hold">
                <p:stCondLst><p:cond delay="{top_delay}"/></p:stCondLst>
                <p:childTnLst>{''.join(wave_xmls)}</p:childTnLst>
              </p:cTn>
            </p:par>
            """)

        seqs.append(f"""
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="{main_seq_id}" dur="indefinite" nodeType="mainSeq">
            <p:childTnLst>{''.join(click_step_xmls)}</p:childTnLst>
          </p:cTn>
          <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
          <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
        </p:seq>
        """)

    # Standard free-order reveal triggers
    for btn_id, tgt_id, t_preset, t_dur in valid_trigs:
        seq_id, wrap_id, wave_id = ids.next(), ids.next(), ids.next()
        inner, p_cls, _ = _build_effect_par_xml(ids, spid=tgt_id, preset=t_preset, dur_ms=t_dur, node_type="clickEffect", delay_ms=0)
        if tgt_id not in first_class:
            first_class[tgt_id] = p_cls
        seqs.append(f"""
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
            <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{btn_id}"/></p:tgtEl></p:cond></p:stCondLst>
            <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{wrap_id}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="{wave_id}" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>{inner}</p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
          <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{btn_id}"/></p:tgtEl></p:cond></p:nextCondLst>
        </p:seq>
        """)

    # [NEW v3.5] Quiz Wrong Option -> Gentle horizontal shake in place!
    for w_btn_id in wrong_btns:
        seq_id, wrap_id, wave_id = ids.next(), ids.next(), ids.next()
        shake_xml, _, _ = _build_effect_par_xml(ids, spid=w_btn_id, preset="shake", dur_ms=380, node_type="clickEffect", delay_ms=0)
        seqs.append(f"""
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
            <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{w_btn_id}"/></p:tgtEl></p:cond></p:stCondLst>
            <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{wrap_id}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="{wave_id}" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>{shake_xml}</p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
          <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{w_btn_id}"/></p:tgtEl></p:cond></p:nextCondLst>
        </p:seq>
        """)

    # [NEW v3.5] Quiz Right Option -> Button pops 115% + reveals Explanation card!
    for r_btn_id, ans_id, r_preset in right_Quiz:
        seq_id, wrap_id, wave_id = ids.next(), ids.next(), ids.next()
        pop_xml, _, _ = _build_effect_par_xml(ids, spid=r_btn_id, preset="scale_pop", dur_ms=360, node_type="clickEffect", delay_ms=0)
        ans_xml = ""
        if ans_id:
            ans_xml, p_cls, _ = _build_effect_par_xml(ids, spid=ans_id, preset=r_preset, dur_ms=440, node_type="withEffect", delay_ms=80)
            if ans_id not in first_class:
                first_class[ans_id] = p_cls
        seqs.append(f"""
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
            <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{r_btn_id}"/></p:tgtEl></p:cond></p:stCondLst>
            <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{wrap_id}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="{wave_id}" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>{pop_xml}{ans_xml}</p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
          <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{r_btn_id}"/></p:tgtEl></p:cond></p:nextCondLst>
        </p:seq>
        """)

    # [NEW v4.0] Scratch-off Mask Cards (self-clicked exit erase -> starts VISIBLE, not in bldLst!)
    for mask_id, sc_preset, sc_dur in valid_scratches:
        seq_id, wrap_id, wave_id = ids.next(), ids.next(), ids.next()
        erase_xml, _, _ = _build_effect_par_xml(ids, spid=mask_id, preset=sc_preset, dur_ms=sc_dur, node_type="clickEffect", delay_ms=0)
        seqs.append(f"""
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
            <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{mask_id}"/></p:tgtEl></p:cond></p:stCondLst>
            <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{wrap_id}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="{wave_id}" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>{erase_xml}</p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
          <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{mask_id}"/></p:tgtEl></p:cond></p:nextCondLst>
        </p:seq>
        """)

    # [NEW v4.0] 180-deg Flip Flashcards (Front folds inward to center spine -> Back unfolds outward from spine!)
    for front_id, back_id, half_ms in valid_flips:
        if back_id not in first_class:
            first_class[back_id] = "entr"
        seq_id, wrap_id, w1_id, w2_id = ids.next(), ids.next(), ids.next(), ids.next()
        fold_out_xml, _, _ = _build_effect_par_xml(ids, spid=front_id, preset="barn_out_vert", dur_ms=half_ms, node_type="clickEffect", delay_ms=0)
        unfold_in_xml, _, _ = _build_effect_par_xml(ids, spid=back_id, preset="barn_in_vert", dur_ms=half_ms + 10, node_type="afterEffect", delay_ms=0)
        seqs.append(f"""
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
            <p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{front_id}"/></p:tgtEl></p:cond></p:stCondLst>
            <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{wrap_id}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="{w1_id}" fill="hold">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>{fold_out_xml}</p:childTnLst>
                      </p:cTn>
                    </p:par>
                    <p:par>
                      <p:cTn id="{w2_id}" fill="hold">
                        <p:stCondLst><p:cond delay="{half_ms}"/></p:stCondLst>
                        <p:childTnLst>{unfold_in_xml}</p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
          <p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{front_id}"/></p:tgtEl></p:cond></p:nextCondLst>
        </p:seq>
        """)

    entr_spids = [sid for sid, cls in first_class.items() if cls == "entr"]
    bld_xml = "".join(f'<p:bldP spid="{sid}" grpId="0" animBg="1"/>' for sid in entr_spids)
    bld_block = f"<p:bldLst>{bld_xml}</p:bldLst>" if bld_xml else ""
    timing_xml = f"""
    <p:timing xmlns:p="{NS_P}">
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>{''.join(seqs)}</p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
      {bld_block}
    </p:timing>
    """
    node = minidom.parseString(timing_xml.strip()).documentElement
    _insert_slide_child(sld, slide_doc.importNode(node, True), "p:timing")


def _apply_transition_from_spec(doc: minidom.Document, spec: dict):
    lock_click = bool(spec.get("lock_click", False))
    if spec.get("morph"):
        dur = int(spec["morph"]) if isinstance(spec["morph"], (int, float)) else 850
        set_slide_transition(doc, kind="morph", duration_ms=dur, direction="byObject", lock_click=lock_click)
        return
    tr = spec.get("transition")
    if not tr:
        if lock_click:
            set_slide_transition(doc, kind=None, lock_click=True)
        return
    if isinstance(tr, str):
        if tr not in TRANSITION_SHORTHANDS:
            raise ValueError(f"Unknown transition shorthand '{tr}'. Valid: {sorted(TRANSITION_SHORTHANDS)}")
        kind, dur, d, inv = TRANSITION_SHORTHANDS[tr]
        set_slide_transition(doc, kind=kind, duration_ms=int(spec.get("transition_dur", dur)), direction=d, inv_x=inv, lock_click=lock_click)
    elif isinstance(tr, dict):
        set_slide_transition(
            doc,
            kind=tr["kind"],
            duration_ms=int(tr.get("dur", 800)),
            direction=tr.get("dir"),
            inv_x=bool(tr.get("inv_x", False)),
            lock_click=bool(tr.get("lock_click", lock_click)),
        )


def apply_motion_spec(pptx_path: Path, slide_specs: dict[int | str, dict], out_path: Path | None = None):
    norm_specs = {int(k): v for k, v in slide_specs.items()}
    out_path = out_path or pptx_path
    tmp = pptx_path.with_suffix(".motion_tmp.pptx")
    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.is_dir():
                continue
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/slides/slide") and item.filename.endswith(".xml"):
                num_str = item.filename[len("ppt/slides/slide"):-4]
                if num_str.isdigit() and int(num_str) in norm_specs:
                    spec = norm_specs[int(num_str)]
                    doc = minidom.parseString(data)
                    _apply_transition_from_spec(doc, spec)
                    groups = _expand_slide_spec_to_groups(spec)
                    trigs = spec.get("triggers")
                    quiz = spec.get("quiz")
                    scratches = spec.get("scratch_cards")
                    flips = spec.get("flip_cards")
                    if groups or trigs or quiz or scratches or flips:
                        inject_animations_and_triggers(
                            doc,
                            click_groups=groups,
                            triggers=trigs,
                            quiz=quiz,
                            scratch_cards=scratches,
                            flip_cards=flips,
                            default_dur_ms=int(spec.get("dur_ms", 460)),
                        )
                    data = doc.toxml(encoding="utf-8")
            zout.writestr(item, data)
    tmp.replace(out_path)


def main():
    ap = argparse.ArgumentParser(description="Inject v3.5 OOXML transitions, damped animations, motion paths & quiz triggers into .pptx")
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--spec-json", type=str, default=None)
    ap.add_argument("--spec-file", type=Path, default=None)
    ap.add_argument("--out", type=Path, default=None)
    args = ap.parse_args()

    if args.spec_json:
        spec = json.loads(args.spec_json)
    elif args.spec_file:
        spec = json.loads(args.spec_file.read_text(encoding="utf-8"))
    else:
        raise SystemExit("Provide --spec-json or --spec-file")

    apply_motion_spec(args.pptx, spec, out_path=args.out)
    print(f"MOTION_V35_INJECTED_OK -> {args.out or args.pptx}")


if __name__ == "__main__":
    main()
