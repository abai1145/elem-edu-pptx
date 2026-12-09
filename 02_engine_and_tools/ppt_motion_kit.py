"""Native OOXML Motion, Eased Transitions & Classroom Interactivity Engine v3.0 (`ppt_motion_kit.py`).
100% Native PowerPoint 16.0+ / Office 365 compatible, XSD-validated (`validate.py` PASSED), zero plugins!

Supported 1-Line Slide Transitions (`transition`):
  - "morph" (800ms byObject) | {"kind": "morph", "dur": 900, "dir": "byObject"}
  - "push_left" / "push_right" / "push_up" / "push_down" (panoramic scroll push! `push_left` advances scroll rightwards)
  - "page_curl" / "page_curl_single" / "peel_off" / "curtains" (authentic 3D book page curl & theater curtains w/ fallback)
  - "blinds_vert" / "blinds_horz" (clean architectural blinds)
  - "ripple" (water ripple) | "pull_left" / "cover_left" | "wipe_right" / "wipe_left" | "fade"

Supported 1-Line Eased Entrance Presets (`preset`):
  - "float_up"    : Gentle 7% upward rise + fade + 65% SmoothEnd damping (`decel=65000`) — #1 recommended default!
  - "fly_bottom" / "fly_left" / "fly_right" / "fly_top" : Smooth 70% damped deceleration fly-in (`decel=70000`)
  - "wipe_ltr" (Left->Right) / "wipe_rtl" (Right->Left) / "wipe_btt" (Bottom->Top) / "wipe_ttb" (Top->Bottom)
  - "zoom_in"     : Soft 75%->100% center scale + fade + 65% damping | "zoom_box" : crisp geometric box(out)
  - "blinds_horz" / "blinds_vert" : Element-level blinds reveal
  - "fade"        : Clean opacity dissolve

High-Level Ergonomic Spec per Slide:
  - `transition`: str | dict
  - `cascade`: list of 1-click staggered groups:
       `{"shapes": ["C1", "C2", "C3"], "preset": "float_up", "stagger_ms": 120, "dur": 480, "auto": False,
         "then_after": {"shape": "Summary", "preset": "wipe_ltr", "delay": 100, "dur": 500}}`
  - `steps`: fine-grained list of click-groups (`[[{"shape": ..., "preset": ..., "trigger": "click"|"with"|"after"|"auto", "delay": 0, "dur": 480}]]`)
  - `click_fade`: legacy shorthand `["S1", "S2"]` (auto-upgraded to sequential `float_up` clicks!)
  - `triggers`: interactive classroom triggers `[("Btn_A", "Ans_A"), ("Btn_B", "Ans_B", "zoom_in")]` (clickable in ANY order!)

Can be imported in Python (`apply_motion_spec`) OR called directly from Node.js / CLI:
  `python ppt_motion_kit.py deck.pptx --spec-json "{\"2\":{\"transition\":\"push_left\"}}"`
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

# Maps intuitive preset names -> (base_preset, direction_token)
# Recall calibrated OOXML rule: wipe(left) grows Left->Right; wipe(down) grows Bottom->Top!
PRESET_ALIASES = {
    "fade": ("fade", None),
    "float_up": ("float_up", "motion"),
    "fly_bottom": ("fly_in", "bottom"),
    "fly_left": ("fly_in", "left"),
    "fly_right": ("fly_in", "right"),
    "fly_top": ("fly_in", "top"),
    "wipe_ltr": ("wipe", "left"),
    "wipe_rtl": ("wipe", "right"),
    "wipe_btt": ("wipe", "down"),
    "wipe_ttb": ("wipe", "up"),
    "zoom_in": ("zoom_in", "scale"),
    "zoom_box": ("zoom_in", "box_out"),
    "blinds_horz": ("blinds_in", "horizontal"),
    "blinds_vert": ("blinds_in", "vertical"),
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
    kind: str,
    duration_ms: int = 800,
    direction: str | None = None,
    inv_x: bool = False,
):
    sld = slide_doc.documentElement
    _remove_existing(sld, "p:transition")
    spd = "fast" if duration_ms <= 420 else ("med" if duration_ms <= 780 else "slow")

    if kind == "morph":
        opt = direction or "byObject"
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" xmlns:p159="{NS_P159}">
          <mc:Choice Requires="p159">
            <p:transition spd="{spd}" p14:dur="{duration_ms}">
              <p159:morph option="{opt}"/>
            </p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"><p:fade/></p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind == "fade":
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}" p14:dur="{duration_ms}"><p:fade/></p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"><p:fade/></p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind in ("push", "wipe", "pull", "cover"):
        d = direction or "l"
        inner = f'<p:{kind} dir="{d}"/>'
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}" p14:dur="{duration_ms}">{inner}</p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}">{inner}</p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind == "blinds":
        d = direction or "vert"
        inner = f'<p:blinds dir="{d}"/>'
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}" p14:dur="{duration_ms}">{inner}</p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}">{inner}</p:transition>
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
            <p:transition spd="{spd}" p14:dur="{duration_ms}">
              <p15:prstTrans prst="{prst}"{inv_attr}/>
            </p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}">{fb_inner}</p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    elif kind == "ripple":
        dir_attr = f' dir="{direction}"' if direction in ("lu", "ru", "ld", "rd") else ""
        frag = f"""
        <mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}">
          <mc:Choice Requires="p14">
            <p:transition spd="{spd}" p14:dur="{duration_ms}">
              <p14:ripple{dir_attr}/>
            </p:transition>
          </mc:Choice>
          <mc:Fallback>
            <p:transition spd="{spd}"><p:fade/></p:transition>
          </mc:Fallback>
        </mc:AlternateContent>
        """
    else:
        raise ValueError(f"Unsupported transition kind: {kind}")

    node = minidom.parseString(frag.strip()).documentElement
    _insert_slide_child(sld, slide_doc.importNode(node, True), "p:transition")


def _resolve_preset(preset_name: str, explicit_dir: str | None = None) -> tuple[str, str | None]:
    if preset_name in PRESET_ALIASES:
        base, alias_dir = PRESET_ALIASES[preset_name]
        return base, (explicit_dir or alias_dir)
    return preset_name, explicit_dir


def _build_effect_par_xml(
    ids: _IdGen,
    spid: str,
    preset: str = "float_up",
    dur_ms: int = 480,
    node_type: str = "clickEffect",
    delay_ms: int = 0,
    direction: str | None = None,
    decel_pct: int | None = None,
) -> str:
    base_preset, resolved_dir = _resolve_preset(preset, direction)
    eff_id = ids.next()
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
        dist = 0.07
        behaviors = vis_set + f"""
        <p:animEffect transition="in" filter="fade">
          <p:cBhvr><p:cTn id="{a_fade}" dur="{dur_ms}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>
        </p:animEffect>
        <p:animMotion origin="layout" path="M 0 {dist} L 0 0" pathEditMode="relative">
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
    else:
        raise ValueError(f"Unknown entrance preset: {preset}")

    decel_attr = f' decel="{decel}"' if decel > 0 else ""
    return f"""
    <p:par>
      <p:cTn id="{eff_id}" presetID="{p_id}" presetClass="entr" presetSubtype="{p_sub}"{decel_attr} fill="hold" grpId="0" nodeType="{node_type}">
        <p:stCondLst><p:cond delay="{delay_ms}"/></p:stCondLst>
        <p:childTnLst>{behaviors}</p:childTnLst>
      </p:cTn>
    </p:par>
    """


def _expand_slide_spec_to_groups(spec: dict) -> list[list[dict]]:
    groups: list[list[dict]] = []
    default_dur = int(spec.get("dur_ms", 460))

    # 1. Ergonomic `cascade` blocks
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
            grp.append({
                "shape": s_name,
                "preset": preset,
                "dur": dur,
                "trigger": first_trig if idx == 0 else "with",
                "delay": 0 if idx == 0 else idx * stagger,
            })
        after_cfg = c_block.get("then_after")
        if after_cfg and after_cfg.get("shape"):
            grp.append({
                "shape": after_cfg["shape"],
                "preset": after_cfg.get("preset", "float_up"),
                "dur": int(after_cfg.get("dur", dur)),
                "trigger": "after",
                "delay": int(after_cfg.get("delay", 100)),
            })
        groups.append(grp)

    # 2. Fine-grained `steps`
    for step_grp in spec.get("steps") or []:
        if step_grp:
            groups.append(step_grp)

    # 3. Legacy `click_fade` shorthand (upgraded to damped float_up or specified preset)
    legacy_preset = spec.get("click_preset", "float_up")
    for s_name in spec.get("click_fade") or []:
        groups.append([{"shape": s_name, "preset": legacy_preset, "dur": default_dur, "trigger": "click", "delay": 0}])

    return groups


def inject_animations_and_triggers(
    slide_doc: minidom.Document,
    click_groups: list[list[dict]] | None = None,
    triggers: list[tuple | list] | None = None,
    default_dur_ms: int = 450,
):
    name_to_id = _find_shape_ids(slide_doc)

    # Filter click_groups to existing shapes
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

    if not valid_groups and not valid_trigs:
        return

    sld = slide_doc.documentElement
    _remove_existing(sld, "p:timing")

    ids = _IdGen(2)
    seqs = []
    bld_spids = []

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
                    bld_spids.append(spid)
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

                    max_end_in_wave = max(max_end_in_wave, d_ms + dur_val)
                    eff_xmls.append(
                        _build_effect_par_xml(
                            ids,
                            spid=spid,
                            preset=it.get("preset", "float_up"),
                            dur_ms=dur_val,
                            node_type=nt,
                            delay_ms=d_ms,
                            direction=it.get("dir"),
                            decel_pct=it.get("decel"),
                        )
                    )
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

    for btn_id, tgt_id, t_preset, t_dur in valid_trigs:
        bld_spids.append(tgt_id)
        seq_id = ids.next()
        wrap_id = ids.next()
        wave_id = ids.next()
        inner = _build_effect_par_xml(ids, spid=tgt_id, preset=t_preset, dur_ms=t_dur, node_type="clickEffect", delay_ms=0)
        seqs.append(f"""
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
            <p:stCondLst>
              <p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{btn_id}"/></p:tgtEl></p:cond>
            </p:stCondLst>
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
          <p:nextCondLst>
            <p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{btn_id}"/></p:tgtEl></p:cond>
          </p:nextCondLst>
        </p:seq>
        """)

    bld_xml = "".join(f'<p:bldP spid="{sid}" grpId="0" animBg="1"/>' for sid in dict.fromkeys(bld_spids))
    timing_xml = f"""
    <p:timing xmlns:p="{NS_P}">
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>{''.join(seqs)}</p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
      <p:bldLst>{bld_xml}</p:bldLst>
    </p:timing>
    """
    node = minidom.parseString(timing_xml.strip()).documentElement
    _insert_slide_child(sld, slide_doc.importNode(node, True), "p:timing")


def _apply_transition_from_spec(doc: minidom.Document, spec: dict):
    if spec.get("morph"):
        dur = int(spec["morph"]) if isinstance(spec["morph"], (int, float)) else 850
        set_slide_transition(doc, kind="morph", duration_ms=dur, direction="byObject")
        return
    tr = spec.get("transition")
    if not tr:
        return
    if isinstance(tr, str):
        if tr not in TRANSITION_SHORTHANDS:
            raise ValueError(f"Unknown transition shorthand '{tr}'. Valid: {sorted(TRANSITION_SHORTHANDS)}")
        kind, dur, d, inv = TRANSITION_SHORTHANDS[tr]
        set_slide_transition(doc, kind=kind, duration_ms=int(spec.get("transition_dur", dur)), direction=d, inv_x=inv)
    elif isinstance(tr, dict):
        set_slide_transition(
            doc,
            kind=tr["kind"],
            duration_ms=int(tr.get("dur", 800)),
            direction=tr.get("dir"),
            inv_x=bool(tr.get("inv_x", False)),
        )


def apply_motion_spec(pptx_path: Path, slide_specs: dict[int | str, dict], out_path: Path | None = None):
    """Apply rich transitions, staggered cascades, multi-step animations & triggers cleanly."""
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
                    if groups or trigs:
                        inject_animations_and_triggers(
                            doc,
                            click_groups=groups,
                            triggers=trigs,
                            default_dur_ms=int(spec.get("dur_ms", 460)),
                        )
                    data = doc.toxml(encoding="utf-8")
            zout.writestr(item, data)
    tmp.replace(out_path)


def main():
    ap = argparse.ArgumentParser(description="Inject 1-line rich OOXML transitions, damped animations & triggers into .pptx")
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--spec-json", type=str, default=None, help="Inline JSON string mapping slide number -> motion spec")
    ap.add_argument("--spec-file", type=Path, default=None, help="Path to JSON file mapping slide number -> motion spec")
    ap.add_argument("--out", type=Path, default=None)
    args = ap.parse_args()

    if args.spec_json:
        spec = json.loads(args.spec_json)
    elif args.spec_file:
        spec = json.loads(args.spec_file.read_text(encoding="utf-8"))
    else:
        raise SystemExit("Provide --spec-json or --spec-file")

    apply_motion_spec(args.pptx, spec, out_path=args.out)
    print(f"MOTION_INJECTED_OK -> {args.out or args.pptx}")


if __name__ == "__main__":
    main()
