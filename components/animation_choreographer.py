"""
animation_choreographer.py — Automated Content-Aware Slide Animation Orchestrator
=================================================================================
Eliminates manual animation setup and prevents meaningless animation clutter:
  - Uses semantic shape names and falls back to content and geometry on imported slides
  - Automatically SKIPS backgrounds, nav bars, hairlines, and hitboxes
  - Applies restrained, rhythm-matched native <p:timing> animations and transitions
    tailored to 'business', 'courseware', or 'storytelling' styles.
"""

import re
import sys
from pathlib import Path
from typing import Optional

from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_motion_kit import SlideTimeline, set_slide_transition  # noqa: E402

_SKIP_TOKENS = (
    "bg", "background", "scrim", "nav", "track", "rail", "stem",
    "hitbox", "trigger", "ghost", "guide", "gridframe", "container", "stripe",
)
_SKIP_PREFIXES = ("editorialgrid", "glasscard")
_DEFAULT_NAME = re.compile(
    r"(?:text ?box|(?:rounded )?rectangle|picture|(?:svg )?image|shape|group|freeform|path|"
    r"(?:[a-z]+ )*placeholder|graphic frame|ellipse|polygon|polyline|line|(?:straight )?connector)"
    r"(?:[ _-]*\d+)?",
    re.IGNORECASE,
)
_SVG_ID = re.compile(r"p\d+[-_]\S+", re.IGNORECASE)
_TITLE_PLACEHOLDERS = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE}


def _is_skippable(name: str) -> bool:
    low = (name or "").lower()
    if low.startswith("!!") or low.lstrip().startswith(_SKIP_PREFIXES):
        return True
    return any(tok in low for tok in _SKIP_TOKENS)


def _named_role(shape):
    name = (shape.name or "").lower()
    if shape.has_chart or "hero" in name or "metric" in name:
        return "primary"
    if any(token in name for token in ("title", "eyebrow", "headline")):
        return "title"
    if any(token in name for token in ("card", "insight", "timeline", "sector", "badge")):
        # Animate named containers without also animating their named text children.
        if any(token in name for token in ("txt", "text", "desc", "kpi", "head", "date", "num")):
            return "skip"
        return "card"
    return None


def _visible_fractions(shape, slide_width, slide_height):
    left, top = shape.left or 0, shape.top or 0
    width = min(slide_width, left + (shape.width or 0)) - max(0, left)
    height = min(slide_height, top + (shape.height or 0)) - max(0, top)
    return max(0, width) / slide_width, max(0, height) / slide_height


def _is_picture(shape):
    return (shape._element.tag == qn("p:pic") or
            shape._element.find(f"./{qn('p:spPr')}/{qn('a:blipFill')}") is not None)


def _is_title_placeholder(shape):
    return shape.is_placeholder and shape.placeholder_format.type in _TITLE_PLACEHOLDERS


def _has_large_type(shape):
    for paragraph in shape.text_frame.paragraphs:
        default = (paragraph._p.xpath("./a:pPr/a:defRPr/@sz") or [0])[0]
        for run in paragraph.runs:
            size = (run._r.xpath("./a:rPr/@sz") or [default])[0]
            if run.text.strip() and int(size) >= 2400:
                return True
    return False


def _fallback_role(shape, width, height):
    if shape.has_table:
        return "primary"
    if _is_title_placeholder(shape):
        return "title"
    has_text = shape.has_text_frame and bool(shape.text_frame.text.strip())
    if has_text and (shape.top or 0) < Inches(2.2) and _has_large_type(shape):
        return "title"
    is_picture = _is_picture(shape)
    if is_picture and width * height >= 0.15:
        return "primary"
    if width >= 0.10 and height >= 0.07:
        if has_text or is_picture or shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            return "card"
    return None


def _reading_order(shapes):
    """Sort top to bottom, keeping nearly aligned cards in a left-to-right row."""
    rows = []
    for shape in sorted(shapes, key=lambda sh: (sh.top or 0, sh.left or 0)):
        if not rows or (shape.top or 0) - (rows[-1][0].top or 0) > Inches(0.25):
            rows.append([])
        rows[-1].append(shape)
    return [shape for row in rows for shape in sorted(row, key=lambda sh: sh.left or 0)]


def _slide_roles(slide, budget):
    named = {"title": [], "primary": [], "card": []}
    detected = {"title": [], "primary": [], "card": []}
    unknown = []
    has_named_roles = False
    at_bottom = True
    presentation = slide.part.package.presentation_part.presentation
    for shape in slide.shapes:
        if _is_skippable(shape.name):
            continue
        role = _named_role(shape)
        if role is not None:
            if role != "skip":
                named[role].append(shape)
                has_named_roles |= not shape.has_chart
                at_bottom = False
            continue
        width, height = _visible_fractions(shape, presentation.slide_width, presentation.slide_height)
        if at_bottom and width * height >= 0.65:
            is_rectangle = (
                shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and
                shape.auto_shape_type in {MSO_SHAPE.RECTANGLE, MSO_SHAPE.ROUNDED_RECTANGLE} and
                not shape.text_frame.text.strip()
            )
            if is_rectangle or _is_picture(shape):
                continue
        if width * height >= 0.01:
            at_bottom = False
        unknown.append((shape, width, height))

    # SVG exports can preserve authored IDs alongside generic default names.
    has_svg_ids = any(_SVG_ID.fullmatch((shape.name or "").strip()) for shape, _, _ in unknown)
    for shape, width, height in unknown:
        name = (shape.name or "").strip()
        if (has_named_roles and not has_svg_ids and not shape.has_table and not _is_title_placeholder(shape)
                and name and name.isascii() and not _DEFAULT_NAME.fullmatch(name)):
            continue
        role = _fallback_role(shape, width, height)
        if role is not None:
            detected[role].append(shape)

    detected["card"] = _reading_order(detected["card"])
    detected["primary"].sort(key=lambda shape: not shape.has_table)
    chosen = {"title": [], "primary": [], "card": []}
    role_limit = {"title": 2, "primary": 2, "card": budget}
    # Keep the original English role choices within the cap before filling unused slots.
    for candidates in (named, detected):
        for role, shapes in candidates.items():
            count = min(budget, role_limit[role] - len(chosen[role]))
            selected = shapes[:count]
            chosen[role].extend(selected)
            budget -= len(selected)
    return chosen


def auto_choreograph_slide(
    slide,
    style: str = "business",
    transition: Optional[str] = "fade",
    transition_ms: int = 650,
    max_animated_elements: int = 7,
) -> dict:
    """
    Automatically assign purposeful, restrained native animations to a slide based on
    semantic names, visible content and presentation style ('business' | 'courseware' | 'storytelling').

    Returns a summary dict of animated shape names and chosen transition.
    """
    if transition:
        set_slide_transition(slide, transition, duration_ms=transition_ms)

    roles = _slide_roles(slide, max(0, max_animated_elements))

    tl = SlideTimeline(slide)
    animated = []

    # 1. Title / Eyebrow enters cleanly with slide transition (no wasted click!)
    for idx, sh in enumerate(roles["title"]):
        eff = "float_in" if style != "business" else "fade_in"
        tl.add(sh, effect=eff, trigger="with_previous", dur_ms=420, delay_ms=idx * 80, direction="up")
        animated.append((sh.name, eff, "with_previous"))

    # 2. Primary focal visual (Chart or Hero Card) enters smoothly right after title
    for idx, sh in enumerate(roles["primary"]):
        eff = "fade_in" if sh.has_chart else "float_in"
        tl.add(sh, effect=eff, trigger="with_previous", dur_ms=480, delay_ms=160 + idx * 100, direction="up")
        animated.append((sh.name, eff, "with_previous"))

    # 3. Supporting cards / insights / timeline nodes reveal in disciplined stagger
    stagger = 140 if style == "business" else 180
    card_eff = "float_in" if style in ("business", "storytelling") else "zoom_in"
    for idx, sh in enumerate(roles["card"]):
        trig = "on_click" if (style == "courseware" and idx == 0) else (
            "after_previous" if (style == "courseware" and idx > 0) else "with_previous"
        )
        dly = 0 if style == "courseware" else (240 + idx * stagger)
        tl.add(sh, effect=card_eff, trigger=trig, dur_ms=420, delay_ms=dly, direction="up")
        animated.append((sh.name, card_eff, trig))

    if animated:
        tl.apply()

    return {
        "style": style,
        "transition": transition,
        "animated_count": len(animated),
        "animated": animated,
    }
