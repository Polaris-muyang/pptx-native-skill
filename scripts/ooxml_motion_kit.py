"""
ooxml_motion_kit.py — Native PowerPoint OOXML Animation & Slide Transition Engine
==================================================================================
Generates 100% native ISO/IEC 29500 PresentationML <p:timing> animations and
<p:transition> slide transitions for python-pptx decks:
  - Visible and editable directly in PowerPoint's Animation Pane & Transitions tab
  - Zero pre-rendered video, GIF, or rasterized tricks
  - Passes strict XSD schema validation (scripts/office/validate.py)

Supported Native Element Animations:
  Entrance : fade_in, fly_in (bottom/top/left/right), float_in (up/down),
             wipe_in (left/right/up/down), zoom_in
  Exit     : fade_out
  Emphasis : pulse, grow_shrink
  Path     : motion_path (linear or cubic Bezier relative slide path)
  Text     : animate_by_paragraph (paragraph-by-paragraph <p:pRg> reveal)
  Triggers : on_click, with_previous, after_previous (with exact delay_ms & dur_ms)

Supported Native Slide Transitions:
  fade, push (l/r/u/d), wipe (l/r/u/d), morph (byObject / byWord / byChar)
  plus exact duration_ms control & !!name Morph pairing helper.
"""

import re
from numbers import Integral
from typing import Optional, Sequence, Tuple
from lxml import etree

P_NS    = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS    = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC_NS   = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14_NS  = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def _p(tag: str) -> str:
    return f"{{{P_NS}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


# ==============================================================================
# 1. NATIVE SLIDE TRANSITIONS (<p:transition> + <mc:AlternateContent>)
# ==============================================================================

def tag_morph_pair(shape, key: str):
    """
    Tag shapes across consecutive slides with identical '!!<key>' names so
    PowerPoint's Morph transition smoothly interpolates them even when their
    position, size, rotation, or geometry changes.
    """
    clean = key.lstrip("!")
    shape.name = f"!!{clean}"
    return shape


def _morph_shape_kind(shape) -> str:
    """
    Classify a shape into its PowerPoint Morph compatibility family based on its OOXML element tag.
    Per Microsoft PowerPoint Morph rules, shapes (<p:sp>) can morph into other shapes, pictures (<p:pic>)
    into pictures, groups (<p:grpSp>) into groups, connectors (<p:cxnSp>) into connectors — but mismatched
    object types (e.g. rectangle <p:sp> vs picture <p:pic>) will NOT morph and instead cross-fade.
    """
    tag = etree.QName(shape._element).localname
    if tag == "sp":
        return "shape"
    if tag == "pic":
        return "picture"
    if tag == "grpSp":
        return "group"
    if tag == "cxnSp":
        return "connector"
    if tag == "graphicFrame":
        return "graphic_frame"
    return tag


def _collect_morph_objects(slide) -> dict:
    """Return {name: [kind, ...]} for all '!!*' shapes on `slide` (top-level & group children)."""
    objs = {}

    def _walk(shapes):
        for sh in shapes:
            nm = getattr(sh, "name", "") or ""
            if nm.startswith("!!"):
                objs.setdefault(nm, []).append(_morph_shape_kind(sh))
            if hasattr(sh, "shapes"):
                _walk(sh.shapes)

    _walk(slide.shapes)
    return objs


def _slide_has_morph_transition(slide) -> bool:
    """Return True if `slide` declares a native <p159:morph> transition."""
    return slide._element.find(f".//{{{P159_NS}}}morph") is not None


def validate_morph_pairs(
    prs,
    declared_pairs: Sequence[Tuple[int, int, str]],
    strict: bool = True,
) -> dict:
    """
    Validate author-declared Morph pairs on a Presentation before saving/exporting.

    Args:
        prs: python-pptx Presentation instance.
        declared_pairs: sequence of (src_slide_num, dst_slide_num, key) using 1-based slide numbers,
                        e.g. [(3, 4, "LumenOrb")]. `key` may omit or include leading '!!'.
        strict: if True (default), raise ValueError when any declared pair fails validation.

    Rules:
        - Every declared pair must exist on both src and dst slides with exact `!!<key>` name.
        - Duplicate `!!<key>` names on the same slide are errors.
        - Source and destination objects must share a Morph-compatible object type (e.g. shape<->shape,
          picture<->picture; rectangle<->picture fails).
        - Destination slide must have a native Morph transition enabled (`set_slide_transition(..., "morph")`).
        - Undeclared `!!*` objects are classified cleanly into:
            * `undeclared_adjacent_pairs`: undeclared matching `!!*` names present on adjacent slides
              where the destination has Morph enabled.
            * `undeclared_single_sided`: truly single-sided `!!*` objects (e.g. intentional fade-in/out).
          Neither raises an error.
    """
    slides = list(prs.slides)
    n_slides = len(slides)
    per_slide_objs = {i: _collect_morph_objects(s) for i, s in enumerate(slides, 1)}
    morph_enabled = {i: _slide_has_morph_transition(s) for i, s in enumerate(slides, 1)}
    errors = []
    checked = []

    declared_edges = set()
    for src_num, dst_num, raw_key in declared_pairs:
        norm_name = f"!!{raw_key.lstrip('!')}"
        pair_label = f"Slide {src_num}->{dst_num} '{norm_name}'"
        pair_errs = []

        if not (1 <= src_num <= n_slides):
            pair_errs.append(f"{pair_label}: source slide {src_num} out of range (1..{n_slides})")
        if not (1 <= dst_num <= n_slides):
            pair_errs.append(f"{pair_label}: destination slide {dst_num} out of range (1..{n_slides})")
        if pair_errs:
            errors.extend(pair_errs)
            continue

        declared_edges.add((src_num, dst_num, norm_name))

        if dst_num != src_num + 1:
            pair_errs.append(
                f"{pair_label}: PowerPoint Morph only interpolates adjacent slides (expected dst={src_num + 1})"
            )

        if not morph_enabled[dst_num]:
            pair_errs.append(f"{pair_label}: destination slide {dst_num} does not have Morph transition enabled")

        src_objs = per_slide_objs[src_num]
        dst_objs = per_slide_objs[dst_num]

        src_kinds = src_objs.get(norm_name, [])
        dst_kinds = dst_objs.get(norm_name, [])

        if len(src_kinds) == 0:
            avail = sorted(src_objs.keys())
            pair_errs.append(f"{pair_label}: missing on source slide {src_num} (found: {avail})")
        elif len(src_kinds) > 1:
            pair_errs.append(f"{pair_label}: duplicate '{norm_name}' ({len(src_kinds)}x) on source slide {src_num}")

        if len(dst_kinds) == 0:
            avail = sorted(dst_objs.keys())
            pair_errs.append(f"{pair_label}: missing on destination slide {dst_num} (found: {avail})")
        elif len(dst_kinds) > 1:
            pair_errs.append(f"{pair_label}: duplicate '{norm_name}' ({len(dst_kinds)}x) on destination slide {dst_num}")

        if len(src_kinds) == 1 and len(dst_kinds) == 1 and src_kinds[0] != dst_kinds[0]:
            pair_errs.append(
                f"{pair_label}: incompatible Morph object types (src={src_kinds[0]}, dst={dst_kinds[0]})"
            )

        errors.extend(pair_errs)
        checked.append({
            "src": src_num, "dst": dst_num, "name": norm_name,
            "src_kind": src_kinds[0] if len(src_kinds) == 1 else None,
            "dst_kind": dst_kinds[0] if len(dst_kinds) == 1 else None,
            "ok": len(pair_errs) == 0, "errors": pair_errs,
        })

    # Classify undeclared `!!*` objects accurately: adjacent undeclared pairs vs truly single-sided
    declared_nodes = set()
    for s_num, d_num, nm in declared_edges:
        declared_nodes.add((s_num, nm))
        declared_nodes.add((d_num, nm))

    undeclared_adjacent_pairs = []
    undeclared_paired_nodes = set()
    for s_num in range(1, n_slides):
        d_num = s_num + 1
        shared = set(per_slide_objs[s_num].keys()) & set(per_slide_objs[d_num].keys())
        for nm in sorted(shared):
            if (s_num, d_num, nm) not in declared_edges:
                if morph_enabled[d_num]:
                    undeclared_adjacent_pairs.append((s_num, d_num, nm))
                undeclared_paired_nodes.add((s_num, nm))
                undeclared_paired_nodes.add((d_num, nm))

    undeclared_single_sided = []
    for s_num, omap in per_slide_objs.items():
        for nm in sorted(omap.keys()):
            if (s_num, nm) not in declared_nodes and (s_num, nm) not in undeclared_paired_nodes:
                undeclared_single_sided.append((s_num, nm))

    report = {
        "ok": len(errors) == 0,
        "checked_count": len(checked),
        "errors": errors,
        "checked": checked,
        "undeclared_adjacent_pairs": undeclared_adjacent_pairs,
        "undeclared_single_sided": undeclared_single_sided,
    }
    if strict and errors:
        raise ValueError("Morph pair validation failed:\n  - " + "\n  - ".join(errors))
    return report


class MorphManifest:
    """Convenience collector to declare Morph pairs while building slides and validate before save."""

    def __init__(self):
        self._pairs = []

    def declare(self, src_slide_num: int, dst_slide_num: int, key: str):
        self._pairs.append((int(src_slide_num), int(dst_slide_num), key))
        return self

    def validate(self, prs, strict: bool = True) -> dict:
        return validate_morph_pairs(prs, self._pairs, strict=strict)


def set_slide_transition(slide, kind: str = "fade", duration_ms: int = 700,
                         direction: str = "l", morph_option: str = "byObject",
                         advance_after_ms: Optional[int] = None):
    """
    Attach a native PowerPoint slide transition to `slide`.
    kind: 'fade' | 'push' | 'wipe' | 'morph'
    direction: for 'push' & 'wipe' -> 'l', 'r', 'u', 'd'
    morph_option: for 'morph' -> 'byObject', 'byWord', 'byChar'
    """
    sld = slide._element
    # Remove any existing transition or AlternateContent transition
    for ex in list(sld):
        if ex.tag == _p("transition"):
            sld.remove(ex)
        elif ex.tag == f"{{{MC_NS}}}AlternateContent":
            if ex.find(f".//{_p('transition')}") is not None:
                sld.remove(ex)

    spd = "fast" if duration_ms <= 500 else ("med" if duration_ms <= 900 else "slow")
    extra_attrs = {"spd": spd}
    if advance_after_ms is not None:
        extra_attrs["advTm"] = str(int(advance_after_ms))

    def _add_transition_child(trans_el, k: str):
        if k == "fade":
            etree.SubElement(trans_el, _p("fade"))
        elif k == "push":
            etree.SubElement(trans_el, _p("push"), dir=direction)
        elif k == "wipe":
            etree.SubElement(trans_el, _p("wipe"), dir=direction)
        elif k == "morph":
            etree.SubElement(trans_el, f"{{{P159_NS}}}morph", option=morph_option)
        else:
            raise ValueError(f"Unsupported transition kind: {k}")

    # Wrap p14:dur / p159:morph in <mc:AlternateContent> for 100% Office + XSD compatibility
    ac = etree.Element(f"{{{MC_NS}}}AlternateContent", nsmap={"mc": MC_NS})
    if kind == "morph":
        choice = etree.SubElement(
            ac, f"{{{MC_NS}}}Choice",
            nsmap={"p159": P159_NS, "p14": P14_NS},
            Requires="p159",
        )
        tr_c = etree.SubElement(choice, _p("transition"), **extra_attrs)
        tr_c.set(f"{{{P14_NS}}}dur", str(int(duration_ms)))
        _add_transition_child(tr_c, "morph")
        fb = etree.SubElement(ac, f"{{{MC_NS}}}Fallback")
        tr_fb = etree.SubElement(fb, _p("transition"), **extra_attrs)
        _add_transition_child(tr_fb, "fade")
    else:
        choice = etree.SubElement(
            ac, f"{{{MC_NS}}}Choice",
            nsmap={"p14": P14_NS},
            Requires="p14",
        )
        tr_c = etree.SubElement(choice, _p("transition"), **extra_attrs)
        tr_c.set(f"{{{P14_NS}}}dur", str(int(duration_ms)))
        _add_transition_child(tr_c, kind)
        fb = etree.SubElement(ac, f"{{{MC_NS}}}Fallback")
        tr_fb = etree.SubElement(fb, _p("transition"), **extra_attrs)
        _add_transition_child(tr_fb, kind)

    # ISO OOXML order inside <p:sld>: cSld -> clrMapOvr -> transition -> timing -> extLst
    insert_idx = len(sld)
    for i, ch in enumerate(sld):
        if ch.tag in (_p("timing"), _p("extLst")):
            insert_idx = i
            break
    sld.insert(insert_idx, ac)


# ==============================================================================
# 2. NATIVE ELEMENT ANIMATIONS (<p:timing> MainSequence)
# ==============================================================================

def _make_target(spid: int, para_idx: Optional[int] = None):
    tgt = etree.Element(_p("tgtEl"))
    spTgt = etree.SubElement(tgt, _p("spTgt"), spid=str(spid))
    if para_idx is not None:
        txEl = etree.SubElement(spTgt, _p("txEl"))
        etree.SubElement(txEl, _p("pRg"), st=str(para_idx), end=str(para_idx))
    return tgt


def _make_set_visibility(nid: int, spid: int, visible: bool, delay: str = "0",
                         para_idx: Optional[int] = None):
    return _make_set_value(nid, spid, "style.visibility", "visible" if visible else "hidden",
                           1, para_idx, delay=delay)


def _make_set_value(nid, spid, attr_name, value, dur, para_idx=None, *, delay=None):
    el = etree.Element(_p("set"))
    cBhvr = etree.SubElement(el, _p("cBhvr"))
    cTn = etree.SubElement(cBhvr, _p("cTn"), id=str(nid), dur=str(dur), fill="hold")
    if delay is not None:
        st = etree.SubElement(cTn, _p("stCondLst"))
        etree.SubElement(st, _p("cond"), delay=delay)
    cBhvr.append(_make_target(spid, para_idx))
    attrLst = etree.SubElement(cBhvr, _p("attrNameLst"))
    etree.SubElement(attrLst, _p("attrName")).text = attr_name
    to = etree.SubElement(el, _p("to"))
    etree.SubElement(to, _p("strVal"), val=value)
    return el


def _make_anim_effect(nid: int, spid: int, transition: str, filt: str, dur_ms: int,
                      para_idx: Optional[int] = None):
    el = etree.Element(_p("animEffect"), transition=transition, filter=filt)
    cBhvr = etree.SubElement(el, _p("cBhvr"))
    etree.SubElement(cBhvr, _p("cTn"), id=str(nid), dur=str(int(dur_ms)))
    cBhvr.append(_make_target(spid, para_idx))
    return el


def _make_anim_prop(nid: int, spid: int, attr_name: str, frm: str, to_val: str,
                    dur_ms: int, accel: int = 0, decel: int = 0,
                    para_idx: Optional[int] = None):
    el = etree.Element(_p("anim"), calcmode="lin", valueType="num")
    cBhvr = etree.SubElement(el, _p("cBhvr"), additive="base")
    attrs = {"id": str(nid), "dur": str(int(dur_ms)), "fill": "hold"}
    if accel:
        attrs["accel"] = str(accel)
    if decel:
        attrs["decel"] = str(decel)
    etree.SubElement(cBhvr, _p("cTn"), **attrs)
    cBhvr.append(_make_target(spid, para_idx))
    attrLst = etree.SubElement(cBhvr, _p("attrNameLst"))
    etree.SubElement(attrLst, _p("attrName")).text = attr_name
    tavLst = etree.SubElement(el, _p("tavLst"))
    t0 = etree.SubElement(tavLst, _p("tav"), tm="0")
    etree.SubElement(etree.SubElement(t0, _p("val")), _p("strVal"), val=frm)
    t1 = etree.SubElement(tavLst, _p("tav"), tm="100000")
    etree.SubElement(etree.SubElement(t1, _p("val")), _p("strVal"), val=to_val)
    return el


def _make_anim_scale(nid: int, spid: int, by_x: int, by_y: int, dur_ms: int,
                     auto_rev: bool = False, from_x: Optional[int] = None,
                     from_y: Optional[int] = None, to_x: Optional[int] = None,
                     to_y: Optional[int] = None, para_idx: Optional[int] = None):
    el = etree.Element(_p("animScale"))
    cBhvr = etree.SubElement(el, _p("cBhvr"))
    attrs = {"id": str(nid), "dur": str(int(dur_ms)), "fill": "hold"}
    if auto_rev:
        attrs["autoRev"] = "1"
    etree.SubElement(cBhvr, _p("cTn"), **attrs)
    cBhvr.append(_make_target(spid, para_idx))
    if from_x is not None and to_x is not None:
        etree.SubElement(el, _p("from"), x=str(from_x), y=str(from_y))
        etree.SubElement(el, _p("to"), x=str(to_x), y=str(to_y))
    else:
        etree.SubElement(el, _p("by"), x=str(by_x), y=str(by_y))
    return el


def _effect_options(effect, repeat_count, accel_pct, decel_pct, to_alpha_pct, to_color, target_attr, direction):
    attrs = {}
    if repeat_count == "indefinite":
        attrs["repeatCount"] = repeat_count
    elif repeat_count is not None:
        if isinstance(repeat_count, bool) or not isinstance(repeat_count, Integral) or not 1 <= repeat_count <= 4294967:
            raise ValueError("repeat_count must be a positive integer or 'indefinite'")
        attrs["repeatCount"] = str(repeat_count * 1000)
    for name, percent in (("accel", accel_pct), ("decel", decel_pct)):
        if percent is not None:
            if not 0 <= percent <= 100:
                raise ValueError(f"{name}_pct must be between 0 and 100")
            attrs[name] = str(round(percent * 1000))
    options = {"timing_attrs": attrs}
    if effect == "dim_emphasis":
        if not 0 <= to_alpha_pct <= 100:
            raise ValueError("to_alpha_pct must be between 0 and 100")
        options["opacity"] = str(float(to_alpha_pct) / 100)
    elif effect == "color_emphasis":
        if target_attr not in {"fillcolor", "style.color"}:
            raise ValueError("target_attr must be 'fillcolor' or 'style.color'")
        if not isinstance(to_color, str) or not re.fullmatch(r"#?[0-9a-fA-F]{6}", to_color):
            raise ValueError("to_color must be a six-digit hex color")
        options.update(target_attr=target_attr, to_color=to_color.lstrip("#").upper())
    elif effect == "fly_out" and direction not in {"top", "right", "bottom", "left"}:
        raise ValueError("fly_out direction must be top, right, bottom, or left")
    elif effect == "float_out" and direction not in {"up", "down", "bottom"}:
        raise ValueError("float_out direction must be up or down")
    return options


class SlideTimeline:
    """
    Builds a clean, native PowerPoint MainSequence <p:timing> tree for one slide.

    Usage:
        tl = SlideTimeline(slide)
        tl.add(title_shape, "float_in", trigger="with_previous", dur_ms=650, delay_ms=100)
        tl.add(hero_shape, "zoom_in", trigger="after_previous", dur_ms=600)
        tl.animate_by_paragraph(bullets_shape, "fade_in", trigger="on_click", dur_ms=450)
        tl.apply()
    """

    def __init__(self, slide):
        self.slide = slide
        self._id = 1
        self._entries = []  # list of dicts (mainSeq)
        self._trigger_seqs = {}  # trigger_spid -> list of entry dicts (interactiveSeq)
        self._para_build_spids = set()
        self._chart_builds = {}

    def _next_id(self) -> int:
        self._id += 1
        return self._id

    def add(self, shape, effect: str = "fade_in",
            trigger: str = "on_click", dur_ms: int = 600, delay_ms: int = 0,
            direction: str = "bottom", scale_pct: float = 112.0,
            auto_reverse: bool = True, path_str: Optional[str] = None,
            para_idx: Optional[int] = None, *,
            repeat_count=None, accel_pct=None, decel_pct=None, to_alpha_pct=35.0,
            to_color="38BDF8", target_attr="fillcolor"):
        """
        Queue a native animation effect on `shape`.
        effect:
          - 'fade_in', 'fade_out'
          - 'fly_in', 'fly_out' (direction: bottom|top|left|right)
          - 'float_in', 'float_out' (direction: up|down)
          - 'wipe_in' (direction: left|right|up|down)
          - 'zoom_in'
          - 'pulse', 'grow_shrink' (scale_pct, auto_reverse)
          - 'dim_emphasis' (to_alpha_pct) and 'color_emphasis' (to_color, target_attr)
          - 'motion_path' (path_str e.g. 'M 0 0 L 0.22 -0.08' or 'M 0 0 C 0.1 -0.15 0.2 0.12 0.30 -0.04')
        trigger: 'on_click' | 'with_previous' | 'after_previous'
        """
        options = _effect_options(effect, repeat_count, accel_pct, decel_pct,
                                  to_alpha_pct, to_color, target_attr, direction)
        self._entries.append({
            "spid": shape.shape_id,
            "effect": effect,
            "trigger": trigger,
            "dur_ms": int(dur_ms),
            "delay_ms": int(delay_ms),
            "direction": direction,
            "scale_pct": scale_pct,
            "auto_reverse": auto_reverse,
            "path_str": path_str,
            "para_idx": para_idx,
            **options,
        })
        if para_idx is not None:
            self._para_build_spids.add(shape.shape_id)
        return self

    def animate_by_paragraph(self, textbox_shape, effect: str = "fade_in",
                             first_trigger: str = "on_click",
                             subsequent_trigger: str = "after_previous",
                             dur_ms: int = 480, stagger_delay_ms: int = 120,
                             direction: str = "up"):
        """Animate every non-empty paragraph of a textbox sequentially via native <p:pRg>."""
        paras = textbox_shape.text_frame.paragraphs
        first = True
        for idx, p in enumerate(paras):
            if not p.text.strip():
                continue
            trig = first_trigger if first else subsequent_trigger
            dly = 0 if first else stagger_delay_ms
            self.add(textbox_shape, effect=effect, trigger=trig,
                     dur_ms=dur_ms, delay_ms=dly, direction=direction, para_idx=idx)
            first = False
        return self

    def add_trigger(self, trigger_shape, target_shape, effect: str = "fade_in",
                    trigger: str = "on_click", dur_ms: int = 500, delay_ms: int = 0,
                    direction: str = "bottom", scale_pct: float = 112.0,
                    auto_reverse: bool = True, path_str: Optional[str] = None,
                    para_idx: Optional[int] = None, *,
                    repeat_count=None, accel_pct=None, decel_pct=None, to_alpha_pct=35.0,
                    to_color="38BDF8", target_attr="fillcolor"):
        """
        Queue a native PowerPoint On-Shape-Click interactive trigger animation
        (<p:cTn nodeType="interactiveSeq"> with <p:cond evt="onClick"><p:tgtEl><p:spTgt spid="..."/>).
        Multiple effects on the same `trigger_shape` can be chained using
        trigger='with_previous' or 'after_previous'.
        """
        options = _effect_options(effect, repeat_count, accel_pct, decel_pct,
                                  to_alpha_pct, to_color, target_attr, direction)
        tspid = trigger_shape.shape_id
        self._trigger_seqs.setdefault(tspid, []).append({
            "spid": target_shape.shape_id,
            "effect": effect,
            "trigger": trigger,
            "dur_ms": int(dur_ms),
            "delay_ms": int(delay_ms),
            "direction": direction,
            "scale_pct": scale_pct,
            "auto_reverse": auto_reverse,
            "path_str": path_str,
            "para_idx": para_idx,
            **options,
        })
        if para_idx is not None:
            self._para_build_spids.add(target_shape.shape_id)
        return self

    def animate_chart(self, chart_shape, by="category", effect="fade_in",
                      first_trigger="on_click", subsequent_trigger="after_previous",
                      dur_ms=450, stagger_delay_ms=120, direction="up"):
        """Animate the categories or series of a native chart in their data order."""
        if by not in {"category", "series"}:
            raise ValueError("Chart build must be by 'category' or 'series'")
        if not chart_shape.has_chart or chart_shape.part is not self.slide.part:
            raise ValueError("animate_chart requires a native chart on this slide")
        chart = chart_shape.chart
        if by == "category":
            count = max((len(plot.categories) for plot in chart.plots), default=0)
        else:
            count = len(chart.series)
        if not count:
            raise ValueError(f"The chart has no {by} steps to animate")
        if dur_ms <= 0 or stagger_delay_ms < 0:
            raise ValueError("Chart duration must be positive and delay nonnegative")
        key = (chart_shape.shape_id, by)
        group_id = self._chart_builds.get(key, len(self._chart_builds) + 1)
        for index in range(count):
            trigger = first_trigger if index == 0 else subsequent_trigger
            delay = index * stagger_delay_ms if trigger == "with_previous" else stagger_delay_ms
            self.add(chart_shape, effect=effect, trigger=trigger, dur_ms=dur_ms,
                     delay_ms=delay if index else 0, direction=direction)
            self._entries[-1].update(chart_build=(by, index), chart_group_id=group_id)
        self._chart_builds[key] = group_id
        return self

    def add_group_reveal(self, shapes, effect: str = "float_in",
                         stagger_ms: int = 120, dur_ms: int = 450,
                         direction: str = "up", start_trigger: str = "with_previous"):
        """Choreograph a smooth staggered multi-element reveal across `shapes`."""
        for idx, sh in enumerate(shapes):
            self.add(
                sh,
                effect=effect,
                trigger=start_trigger if idx == 0 else "with_previous",
                dur_ms=dur_ms,
                delay_ms=idx * stagger_ms,
                direction=direction,
            )
        return self

    def _build_effect_par(self, entry: dict):
        spid = entry["spid"]
        eff = entry["effect"]
        dur = entry["dur_ms"]
        delay = entry["delay_ms"]
        trig = entry["trigger"]
        direction = entry["direction"]
        pidx = entry["para_idx"]

        node_type_map = {
            "on_click": "clickEffect",
            "with_previous": "withEffect",
            "after_previous": "afterEffect",
        }
        node_type = node_type_map.get(trig, "clickEffect")

        # Determine PowerPoint preset metadata
        preset_class = "entr"
        preset_id = "10"
        preset_sub = "0"

        if eff == "fade_in":
            preset_class, preset_id, preset_sub = "entr", "10", "0"
        elif eff == "fade_out":
            preset_class, preset_id, preset_sub = "exit", "10", "0"
        elif eff in {"fly_in", "fly_out"}:
            sub_map = {"top": "1", "right": "2", "bottom": "4", "left": "8"}
            preset_class, preset_id, preset_sub = ("entr" if eff == "fly_in" else "exit"), "2", sub_map.get(direction, "4")
        elif eff == "float_in":
            sub_map = {"down": "1", "up": "4"}
            preset_class, preset_id, preset_sub = "entr", "42", sub_map.get(direction, "4")
        elif eff == "float_out":
            preset_class, preset_id = "exit", ("47" if direction == "up" else "42")
        elif eff == "wipe_in":
            sub_map = {"down": "1", "right": "2", "up": "4", "left": "8"}
            preset_class, preset_id, preset_sub = "entr", "22", sub_map.get(direction, "8")
        elif eff == "wipe_out":
            sub_map = {"down": "1", "right": "2", "up": "4", "left": "8"}
            preset_class, preset_id, preset_sub = "exit", "22", sub_map.get(direction, "8")
        elif eff == "zoom_in":
            preset_class, preset_id, preset_sub = "entr", "53", "16"
        elif eff == "zoom_out":
            preset_class, preset_id, preset_sub = "exit", "53", "16"
        elif eff == "pulse":
            preset_class, preset_id, preset_sub = "emph", "26", "0"
        elif eff == "grow_shrink":
            preset_class, preset_id, preset_sub = "emph", "6", "0"
        elif eff == "spin":
            preset_class, preset_id, preset_sub = "emph", "8", "0"
        elif eff == "dim_emphasis":
            preset_class, preset_id = "emph", "9"
        elif eff == "color_emphasis":
            preset_class, preset_id, preset_sub = "emph", ("1" if entry["target_attr"] == "fillcolor" else "3"), "2"
        elif eff == "motion_path":
            preset_class, preset_id, preset_sub = "path", "0", "0"
        else:
            raise ValueError(f"Unsupported animation effect: {eff}")

        par = etree.Element(_p("par"))
        cTn = etree.SubElement(
            par, _p("cTn"),
            id=str(self._next_id()),
            presetID=preset_id,
            presetClass=preset_class,
            presetSubtype=preset_sub,
            fill="hold",
            grpId=str(entry.get("chart_group_id", 0)),
            nodeType=node_type,
            **entry["timing_attrs"],
        )
        if "chart_build" in entry:
            cTn.set("bldLvl", str(entry["chart_build"][1]))
        st = etree.SubElement(cTn, _p("stCondLst"))
        etree.SubElement(st, _p("cond"), delay=str(delay))
        kids = etree.SubElement(cTn, _p("childTnLst"))

        if eff == "fade_in":
            kids.append(_make_set_visibility(self._next_id(), spid, True, "0", pidx))
            kids.append(_make_anim_effect(self._next_id(), spid, "in", "fade", dur, pidx))

        elif eff == "fade_out":
            kids.append(_make_anim_effect(self._next_id(), spid, "out", "fade", dur, pidx))
            kids.append(_make_set_visibility(self._next_id(), spid, False, str(dur), pidx))

        elif eff == "fly_in":
            kids.append(_make_set_visibility(self._next_id(), spid, True, "0", pidx))
            if direction == "bottom":
                kids.append(_make_anim_prop(self._next_id(), spid, "ppt_y", "1+#ppt_h/2", "#ppt_y", dur, decel=80000, para_idx=pidx))
            elif direction == "top":
                kids.append(_make_anim_prop(self._next_id(), spid, "ppt_y", "0-#ppt_h/2", "#ppt_y", dur, decel=80000, para_idx=pidx))
            elif direction == "left":
                kids.append(_make_anim_prop(self._next_id(), spid, "ppt_x", "0-#ppt_w/2", "#ppt_x", dur, decel=80000, para_idx=pidx))
            elif direction == "right":
                kids.append(_make_anim_prop(self._next_id(), spid, "ppt_x", "1+#ppt_w/2", "#ppt_x", dur, decel=80000, para_idx=pidx))

        elif eff == "float_in":
            kids.append(_make_set_visibility(self._next_id(), spid, True, "0", pidx))
            kids.append(_make_anim_effect(self._next_id(), spid, "in", "fade", dur, pidx))
            frm_y = "#ppt_y+0.06" if direction == "up" else "#ppt_y-0.06"
            kids.append(_make_anim_prop(self._next_id(), spid, "ppt_y", frm_y, "#ppt_y", dur, decel=100000, para_idx=pidx))

        elif eff in {"fly_out", "float_out"}:
            if eff == "float_out":
                kids.append(_make_anim_effect(self._next_id(), spid, "out", "fade", dur, pidx))
                axis = "ppt_y"
                end = "ppt_y-.1" if direction == "up" else "ppt_y+.1"
            else:
                axis, end = {
                    "top": ("ppt_y", "0-ppt_h/2"), "bottom": ("ppt_y", "1+ppt_h/2"),
                    "left": ("ppt_x", "0-ppt_w/2"), "right": ("ppt_x", "1+ppt_w/2"),
                }[direction]
            kids.append(_make_anim_prop(self._next_id(), spid, axis, axis, end, dur, para_idx=pidx))
            kids.append(_make_set_visibility(self._next_id(), spid, False, str(dur), pidx))

        elif eff == "wipe_in":
            wipe_dir_map = {"left": "right", "right": "left", "up": "up", "down": "down"}
            kids.append(_make_set_visibility(self._next_id(), spid, True, "0", pidx))
            kids.append(_make_anim_effect(self._next_id(), spid, "in", f"wipe({wipe_dir_map.get(direction, 'right')})", dur, pidx))

        elif eff == "wipe_out":
            wipe_dir_map = {"left": "right", "right": "left", "up": "up", "down": "down"}
            kids.append(_make_anim_effect(self._next_id(), spid, "out", f"wipe({wipe_dir_map.get(direction, 'right')})", dur, pidx))
            kids.append(_make_set_visibility(self._next_id(), spid, False, str(dur), pidx))

        elif eff == "zoom_in":
            kids.append(_make_set_visibility(self._next_id(), spid, True, "0", pidx))
            kids.append(_make_anim_effect(self._next_id(), spid, "in", "fade", int(dur * 0.7), pidx))
            kids.append(_make_anim_scale(self._next_id(), spid, 100000, 100000, dur,
                                         from_x=65000, from_y=65000, to_x=100000, to_y=100000, para_idx=pidx))

        elif eff == "zoom_out":
            kids.append(_make_anim_effect(self._next_id(), spid, "out", "fade", dur, pidx))
            kids.append(_make_anim_scale(self._next_id(), spid, 65000, 65000, dur,
                                         from_x=100000, from_y=100000, to_x=65000, to_y=65000, para_idx=pidx))
            kids.append(_make_set_visibility(self._next_id(), spid, False, str(dur), pidx))

        elif eff == "spin":
            rot = etree.Element(_p("animRot"), by=str(int(round(entry["scale_pct"] * 60000))))
            cBhvr = etree.SubElement(rot, _p("cBhvr"))
            etree.SubElement(cBhvr, _p("cTn"), id=str(self._next_id()), dur=str(dur), fill="hold")
            cBhvr.append(_make_target(spid, pidx))
            kids.append(rot)

        elif eff == "pulse":
            half = max(150, dur // 2)
            kids.append(_make_anim_scale(self._next_id(), spid, 107000, 107000, half, auto_rev=True, para_idx=pidx))

        elif eff == "grow_shrink":
            val = int(round(entry["scale_pct"] * 1000))
            kids.append(_make_anim_scale(self._next_id(), spid, val, val, dur,
                                         auto_rev=entry["auto_reverse"], para_idx=pidx))

        elif eff == "dim_emphasis":
            opacity = entry["opacity"]
            kids.append(_make_set_value(self._next_id(), spid, "style.opacity", opacity, dur, pidx))
            visual = etree.Element(_p("animEffect"), filter="image", prLst=f"opacity: {opacity}")
            behavior = etree.SubElement(visual, _p("cBhvr"), rctx="IE")
            etree.SubElement(behavior, _p("cTn"), id=str(self._next_id()), dur=str(dur))
            behavior.append(_make_target(spid, pidx))
            kids.append(visual)

        elif eff == "color_emphasis":
            attr = entry["target_attr"]
            change = etree.Element(_p("animClr"), clrSpc="rgb", dir="cw")
            behavior = etree.SubElement(change, _p("cBhvr"))
            etree.SubElement(behavior, _p("cTn"), id=str(self._next_id()), dur=str(dur), fill="hold")
            behavior.append(_make_target(spid, pidx))
            names = etree.SubElement(behavior, _p("attrNameLst"))
            etree.SubElement(names, _p("attrName")).text = attr
            etree.SubElement(etree.SubElement(change, _p("to")), _a("srgbClr"), val=entry["to_color"])
            kids.append(change)
            if attr == "fillcolor":
                kids.append(_make_set_value(self._next_id(), spid, "fill.type", "solid", dur, pidx))
                kids.append(_make_set_value(self._next_id(), spid, "fill.on", "true", dur, pidx))

        elif eff == "motion_path":
            p_str = entry["path_str"] or "M 0 0 L 0.20 0"
            mot = etree.Element(
                _p("animMotion"),
                origin="layout",
                path=p_str,
                pathEditMode="relative",
                rAng="0",
                ptsTypes="AA",
            )
            cBhvr = etree.SubElement(mot, _p("cBhvr"))
            etree.SubElement(cBhvr, _p("cTn"), id=str(self._next_id()), dur=str(dur),
                             accel="30000", decel="50000", fill="hold")
            cBhvr.append(_make_target(spid, pidx))
            kids.append(mot)

        if {"accel", "decel"} & entry["timing_attrs"].keys():
            for child in kids.iter(_p("cTn")):
                child.attrib.pop("accel", None)
                child.attrib.pop("decel", None)
        if "chart_build" in entry:
            by, index = entry["chart_build"]
            for target in kids.iter(_p("spTgt")):
                graphic = etree.SubElement(target, _p("graphicEl"))
                etree.SubElement(graphic, _a("chart"), bldStep=by,
                                 categoryIdx=str(index if by == "category" else -1),
                                 seriesIdx=str(index if by == "series" else -1))
        return par

    def _populate_seq_entries(self, seq_kids, entries: list, trigger_spid: Optional[int] = None):
        """Populate a mainSeq or interactiveSeq childTnLst with click groups & after_previous chains."""
        click_groups = []
        for entry in entries:
            if entry["trigger"] == "on_click" or not click_groups:
                click_groups.append([entry])
            else:
                click_groups[-1].append(entry)

        for grp in click_groups:
            c_par = etree.SubElement(seq_kids, _p("par"))
            c_cTn = etree.SubElement(c_par, _p("cTn"), id=str(self._next_id()), fill="hold")
            c_st = etree.SubElement(c_cTn, _p("stCondLst"))
            if trigger_spid is not None:
                c_trig = etree.SubElement(c_st, _p("cond"), evt="onClick", delay="0")
                etree.SubElement(etree.SubElement(c_trig, _p("tgtEl")), _p("spTgt"), spid=str(trigger_spid))
            else:
                is_auto = (grp is click_groups[0] and grp[0]["trigger"] != "on_click")
                etree.SubElement(c_st, _p("cond"), delay="0" if is_auto else "indefinite")
            c_kids = etree.SubElement(c_cTn, _p("childTnLst"))

            steps = []
            for e in grp:
                if not steps or e["trigger"] == "after_previous":
                    steps.append([e])
                else:
                    steps[-1].append(e)

            for step in steps:
                s_par = etree.SubElement(c_kids, _p("par"))
                s_cTn = etree.SubElement(s_par, _p("cTn"), id=str(self._next_id()), fill="hold")
                s_st = etree.SubElement(s_cTn, _p("stCondLst"))
                etree.SubElement(s_st, _p("cond"), delay="0")
                s_kids = etree.SubElement(s_cTn, _p("childTnLst"))
                for e in step:
                    s_kids.append(self._build_effect_par(e))

    def apply(self):
        """Serialize the queued mainSeq + interactiveSeq animations into native <p:timing> XML."""
        if not self._entries and not self._trigger_seqs:
            return
        sld = self.slide._element
        timing = etree.Element(_p("timing"))
        tnLst = etree.SubElement(timing, _p("tnLst"))
        root_par = etree.SubElement(tnLst, _p("par"))
        root_cTn = etree.SubElement(root_par, _p("cTn"), id="1", dur="indefinite", restart="never", nodeType="tmRoot")
        root_kids = etree.SubElement(root_cTn, _p("childTnLst"))

        # 1. Main Sequence (always present before interactiveSeqs)
        seq = etree.SubElement(root_kids, _p("seq"), concurrent="1", nextAc="seek")
        seq_cTn = etree.SubElement(seq, _p("cTn"), id=str(self._next_id()), dur="indefinite", nodeType="mainSeq")
        if self._entries:
            seq_kids = etree.SubElement(seq_cTn, _p("childTnLst"))
            self._populate_seq_entries(seq_kids, self._entries, trigger_spid=None)

        prev_lst = etree.SubElement(seq, _p("prevCondLst"))
        c_prev = etree.SubElement(prev_lst, _p("cond"), evt="onPrev", delay="0")
        etree.SubElement(etree.SubElement(c_prev, _p("tgtEl")), _p("sldTgt"))
        next_lst = etree.SubElement(seq, _p("nextCondLst"))
        c_next = etree.SubElement(next_lst, _p("cond"), evt="onNext", delay="0")
        etree.SubElement(etree.SubElement(c_next, _p("tgtEl")), _p("sldTgt"))

        # 2. Interactive Trigger Sequences (<p:cTn nodeType="interactiveSeq">)
        for tspid, t_entries in self._trigger_seqs.items():
            iseq = etree.SubElement(root_kids, _p("seq"), concurrent="1", nextAc="seek")
            icTn = etree.SubElement(iseq, _p("cTn"), id=str(self._next_id()), dur="indefinite", nodeType="interactiveSeq")
            ist = etree.SubElement(icTn, _p("stCondLst"))
            icond = etree.SubElement(ist, _p("cond"), evt="onClick", delay="0")
            etree.SubElement(etree.SubElement(icond, _p("tgtEl")), _p("spTgt"), spid=str(tspid))
            ikids = etree.SubElement(icTn, _p("childTnLst"))
            self._populate_seq_entries(ikids, t_entries, trigger_spid=tspid)
            # Standard nextCondLst for interactiveSeq
            inext = etree.SubElement(iseq, _p("nextCondLst"))
            inc = etree.SubElement(inext, _p("cond"), evt="onClick", delay="0")
            etree.SubElement(etree.SubElement(inc, _p("tgtEl")), _p("spTgt"), spid=str(tspid))

        if self._para_build_spids or self._chart_builds:
            bldLst = etree.SubElement(timing, _p("bldLst"))
            for spid in sorted(self._para_build_spids):
                etree.SubElement(bldLst, _p("bldP"), spid=str(spid), grpId="0", build="p")
            for (spid, by), group_id in self._chart_builds.items():
                graphic = etree.SubElement(bldLst, _p("bldGraphic"), spid=str(spid), grpId=str(group_id))
                etree.SubElement(etree.SubElement(graphic, _p("bldSub")), _a("bldChart"), bld=by, animBg="0")

        for ex in sld.findall(_p("timing")):
            sld.remove(ex)
        insert_idx = len(sld)
        for i, ch in enumerate(sld):
            if ch.tag == _p("extLst"):
                insert_idx = i
                break
        sld.insert(insert_idx, timing)
