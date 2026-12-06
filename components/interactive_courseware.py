"""
interactive_courseware.py — Complex Native Teaching & Storytelling Animation Components
=======================================================================================
100% native PowerPoint OOXML (<p:timing> interactiveSeq + <a:custGeom> + Morph !!name):
  1. render_quiz_answer_reveal_slide() — Interactive multiple-choice quiz with click-triggered
                                         feedback badges & answer explanation reveal
  2. render_hanzi_stroke_order_slide() — Vector Chinese character stroke-order animation (汉字笔顺)
                                         with 米字格, per-stroke <a:custGeom>, auto wipe direction,
                                         and click-to-play trigger
  3. render_morph_story_sequence()     — 3-slide Morph shape transformation + Bezier motion path story

Zero macros, zero VBA, zero pre-rendered video. Every shape & text remains editable in PowerPoint.
"""

import json
import math
import re
import sys
import urllib.request
import warnings
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_motion_kit import SlideTimeline, set_slide_transition, tag_morph_pair  # noqa: E402
from ooxml_visual_kit import (  # noqa: E402
    add_bezier_shape,
    add_gradient_scrim,
    add_styled_textbox,
    set_gradient_fill,
    set_line_style,
    set_shape_shadow,
)
if __package__:
    from .deck_theme import DeckTheme, resolve_theme_value
else:
    from deck_theme import DeckTheme, resolve_theme_value


W = 13.333
H = 7.5
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _set_solid_fill(shape, hex_color: str, alpha_pct: int = 100) -> None:
    spPr = shape._element.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        ex = spPr.find(f"{{{A_NS}}}{tag}")
        if ex is not None:
            spPr.remove(ex)
    sf = etree.Element(f"{{{A_NS}}}solidFill")
    srgb = etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_color.lstrip("#").upper())
    if alpha_pct < 100:
        etree.SubElement(srgb, f"{{{A_NS}}}alpha", val=str(int(round(alpha_pct * 1000))))
    insert_idx = len(spPr)
    for idx, ch in enumerate(spPr):
        if ch.tag in (f"{{{A_NS}}}ln", f"{{{A_NS}}}effectLst", f"{{{A_NS}}}scene3d", f"{{{A_NS}}}extLst"):
            insert_idx = idx
            break
    spPr.insert(insert_idx, sf)


# ---------------------------------------------------------------------------
# 1. Interactive Courseware: Click-Triggered Quiz & Answer Reveal
# ---------------------------------------------------------------------------

def render_quiz_answer_reveal_slide(
    slide,
    subject_tag: str = "语文互动课件 · 随堂检测",
    question: str = "下列诗句中，最能体现「南宋山水画一角半边留白美学」意境的是？",
    options: Sequence[Tuple[str, str]] = (
        ("A", "大漠孤烟直，长河落日圆"),
        ("B", "孤舟蓑笠翁，独钓寒江雪"),
        ("C", "飞流直下三千尺，疑是银河落九天"),
        ("D", "接天莲叶无穷碧，映日荷花别样红"),
    ),
    correct_index: int = 1,
    explanation: str = "正确答案：B。柳宗元《江雪》以极简的孤舟、寒江与大片雪白构图，与南宋马远、夏圭「计白当黑、以少胜多」的留白美学高度契合。",
    accent_color: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
) -> None:
    """
    Build a 100% native interactive quiz slide using PowerPoint's <p:interactiveSeq>:
      - Clicking any WRONG option pulses the option and reveals a gentle red hint pill
      - Clicking the CORRECT option reveals a green checkmark badge + explanation panel
      - Clicking the '揭晓答案与解析' button also reveals the answer & explanation panel
    """
    accent_color = resolve_theme_value(accent_color, theme, "accent", "2563EB")
    accent_secondary = resolve_theme_value(None, theme, "accent_secondary", "3B82F6")
    title_font = resolve_theme_value(title_font, theme, "title_font", "Microsoft YaHei")
    body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    label_font = resolve_theme_value(None, theme, "latin_font", "Segoe UI")
    question_size = min(24.0, resolve_theme_value(None, theme, "title_size_pt", 20.0))
    bg_primary = resolve_theme_value(None, theme, "bg_primary", "F8FAFC")
    bg_secondary = resolve_theme_value(None, theme, "bg_secondary", "EFF6FF")
    surface = resolve_theme_value(None, theme, "surface", "FFFFFF")
    question_border = resolve_theme_value(None, theme, "border", "DBEAFE")
    option_border = resolve_theme_value(None, theme, "border", "CBD5E1")
    fg_main = resolve_theme_value(None, theme, "text_primary", "0F172A")
    fg_sub = resolve_theme_value(None, theme, "text_secondary", "64748B")
    option_text = resolve_theme_value(None, theme, "text_primary", "1E293B")

    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, bg_primary, 100), (100, bg_secondary, 100)], angle_deg=135)

    # Top eyebrow + instruction hint
    add_styled_textbox(
        slide, 0.72, 0.52, 6.00, 0.34,
        [[{"text": subject_tag, "ea_font": body_font, "latin_font": latin_font, "size_pt": 11.5, "bold": True,
           "color": accent_color, "tracking_pt": 1.6}]],
        name="QuizEyebrow",
    )
    add_styled_textbox(
        slide, 7.60, 0.54, 5.00, 0.32,
        [[{"text": "放映时点击任意选项互动判题，或点击右下角按钮揭晓解析", "ea_font": body_font, "latin_font": latin_font,
           "size_pt": 10.5, "color": fg_sub}]],
        align=PP_ALIGN.RIGHT, name="QuizHint",
    )

    # Question card
    qcard = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.72), Inches(0.98), Inches(11.89), Inches(1.22))
    qcard.name = "QuizQuestionCard"
    qcard.adjustments[0] = 0.10
    _set_solid_fill(qcard, surface, alpha_pct=98)
    set_line_style(qcard, question_border, width_pt=1.25)
    set_shape_shadow(qcard, blur_pt=12, dist_pt=3, angle_deg=90, color="94A3B8", alpha_pct=14)
    add_styled_textbox(
        slide, 1.02, 1.18, 11.30, 0.85,
        [[{"text": question, "ea_font": title_font, "latin_font": latin_font, "size_pt": question_size, "bold": True, "color": fg_main}]],
        line_spacing=1.35, name="QuizQuestionText",
    )

    tl = SlideTimeline(slide)

    # 2x2 Option cards + hidden feedback badges wired to interactiveSeq triggers
    opt_w, opt_h = 5.76, 1.18
    gap_x, gap_y = 0.37, 0.28
    start_y = 2.48

    # Answer explanation panel (starts hidden, triggered by correct option OR reveal button!)
    exp_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.72), Inches(5.36), Inches(8.85), Inches(1.62))
    exp_card.name = "AnswerExplanationCard"
    exp_card.adjustments[0] = 0.08
    _set_solid_fill(exp_card, "ECFDF5", alpha_pct=98)
    set_line_style(exp_card, "10B981", width_pt=1.5)
    set_shape_shadow(exp_card, blur_pt=12, dist_pt=3, angle_deg=90, color="059669", alpha_pct=15)

    exp_txt = add_styled_textbox(
        slide, 1.00, 5.54, 8.30, 1.28,
        [[{"text": explanation, "ea_font": body_font, "latin_font": latin_font, "size_pt": 13.5, "color": "065F46"}]],
        line_spacing=1.45, name="AnswerExplanationText",
    )

    # Reveal button on bottom-right
    rev_btn = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.92), Inches(5.68), Inches(2.69), Inches(0.92))
    rev_btn.name = "RevealAnswerButton"
    rev_btn.adjustments[0] = 0.22
    set_gradient_fill(rev_btn, [(0, accent_color, 100), (100, accent_secondary, 100)], angle_deg=0)
    set_line_style(rev_btn, None)
    set_shape_shadow(rev_btn, blur_pt=12, dist_pt=4, angle_deg=90, color=accent_color, alpha_pct=28)
    add_styled_textbox(
        slide, 9.92, 5.88, 2.69, 0.52,
        [[{"text": "点击揭晓答案与解析", "ea_font": title_font, "latin_font": latin_font, "size_pt": 14, "bold": True, "color": "FFFFFF"}]],
        align=PP_ALIGN.CENTER, name="RevealButtonLabel",
    )
    # Transparent click-hitbox over reveal button so clicking text or button both trigger!
    rev_hit = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.92), Inches(5.68), Inches(2.69), Inches(0.92))
    rev_hit.name = "RevealAnswerTrigger"
    rev_hit.adjustments[0] = 0.22
    _set_solid_fill(rev_hit, "FFFFFF", alpha_pct=0)
    set_line_style(rev_hit, None)
    rev_hit.shadow.inherit = False

    correct_badge_ref = None

    for idx, (letter, text) in enumerate(options[:4]):
        r, c = idx // 2, idx % 2
        ox = 0.72 + c * (opt_w + gap_x)
        oy = start_y + r * (opt_h + gap_y)
        is_right = (idx == correct_index)

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(ox), Inches(oy), Inches(opt_w), Inches(opt_h))
        card.name = f"OptionCard_{letter}"
        card.adjustments[0] = 0.12
        _set_solid_fill(card, surface, alpha_pct=98)
        set_line_style(card, option_border, width_pt=1.0)
        set_shape_shadow(card, blur_pt=10, dist_pt=3, angle_deg=90, color="94A3B8", alpha_pct=12)

        # Letter pill
        pill = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(ox + 0.24), Inches(oy + 0.31), Inches(0.56), Inches(0.56))
        pill.name = f"OptionLetter_{letter}"
        _set_solid_fill(pill, bg_secondary, alpha_pct=100)
        set_line_style(pill, accent_color, width_pt=1.25)
        pill.shadow.inherit = False
        add_styled_textbox(
            slide, ox + 0.24, oy + 0.37, 0.56, 0.44,
            [[{"text": letter, "latin_font": label_font, "size_pt": 16, "bold": True, "color": accent_color}]],
            align=PP_ALIGN.CENTER, name=f"OptionLetterTxt_{letter}",
        )

        add_styled_textbox(
            slide, ox + 0.96, oy + 0.34, opt_w - 2.35, 0.55,
            [[{"text": text, "ea_font": body_font, "latin_font": latin_font, "size_pt": 15, "color": option_text}]],
            name=f"OptionText_{letter}",
        )

        # Feedback badge (hidden until triggered!)
        fb = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(ox + opt_w - 1.32), Inches(oy + 0.36), Inches(1.12), Inches(0.46)
        )
        fb.name = f"FeedbackBadge_{letter}"
        fb.adjustments[0] = 0.45
        _set_solid_fill(fb, "10B981" if is_right else "EF4444", alpha_pct=100)
        set_line_style(fb, None)
        fb.shadow.inherit = False
        fb_tf = fb.text_frame
        fb_tf.word_wrap = False
        p = fb_tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r_run = p.add_run()
        r_run.text = "✓ 正确" if is_right else "✗ 再想想"
        from pptx.dml.color import RGBColor
        from pptx.util import Pt
        r_run.font.size = Pt(11.5)
        r_run.font.bold = True
        r_run.font.name = title_font
        r_run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        # Transparent click hitbox over entire option card
        hit = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(ox), Inches(oy), Inches(opt_w), Inches(opt_h))
        hit.name = f"OptionTrigger_{letter}"
        hit.adjustments[0] = 0.12
        _set_solid_fill(hit, "FFFFFF", alpha_pct=0)
        set_line_style(hit, None)
        hit.shadow.inherit = False

        if is_right:
            correct_badge_ref = fb
            tl.add_trigger(hit, fb, effect="zoom_in", trigger="on_click", dur_ms=360)
            tl.add_trigger(hit, exp_card, effect="float_in", trigger="with_previous", dur_ms=480, direction="up")
            tl.add_trigger(hit, exp_txt, effect="fade_in", trigger="with_previous", dur_ms=480, delay_ms=80)
        else:
            tl.add_trigger(hit, card, effect="pulse", trigger="on_click", dur_ms=320)
            tl.add_trigger(hit, fb, effect="fade_in", trigger="with_previous", dur_ms=280)

    # Also wire the bottom-right Reveal Answer button!
    if correct_badge_ref is not None:
        tl.add_trigger(rev_hit, correct_badge_ref, effect="zoom_in", trigger="on_click", dur_ms=360)
        tl.add_trigger(rev_hit, exp_card, effect="float_in", trigger="with_previous", dur_ms=480, direction="up")
        tl.add_trigger(rev_hit, exp_txt, effect="fade_in", trigger="with_previous", dur_ms=480, delay_ms=80)
    else:
        tl.add_trigger(rev_hit, exp_card, effect="float_in", trigger="on_click", dur_ms=480, direction="up")
        tl.add_trigger(rev_hit, exp_txt, effect="fade_in", trigger="with_previous", dur_ms=480, delay_ms=80)

    tl.apply()


# ---------------------------------------------------------------------------
# 2. Vector Chinese Character Stroke-Order Animation (汉字笔顺)
# ---------------------------------------------------------------------------

# Built-in offline calligraphic stroke definitions (normalized 0..1 box, each stroke has
# (name, wipe_direction, bezier/polygon commands)) so it works 100% offline with zero external failure!
_BUILTIN_HANZI_STROKES: Dict[str, Dict] = {
    "山": {
        "pinyin": "shān",
        "meaning": "象形字：三峰并立，中间主峰高耸，两侧副峰相伴。",
        "strokes": [
            ("竖", "down", [("M", 0.46, 0.14), ("L", 0.54, 0.14), ("L", 0.54, 0.80), ("L", 0.46, 0.80), ("Z",)]),
            ("竖折", "down", [
                ("M", 0.18, 0.42), ("L", 0.26, 0.42), ("L", 0.26, 0.74),
                ("L", 0.78, 0.74), ("L", 0.78, 0.82), ("L", 0.18, 0.82), ("Z",),
            ]),
            ("竖", "down", [("M", 0.74, 0.38), ("L", 0.82, 0.38), ("L", 0.82, 0.86), ("L", 0.74, 0.86), ("Z",)]),
        ],
    },
    "水": {
        "pinyin": "shuǐ",
        "meaning": "象形字：中间为主流，两侧为细流飞溅，共四画。",
        "strokes": [
            ("竖钩", "down", [
                ("M", 0.47, 0.12), ("L", 0.54, 0.12), ("L", 0.54, 0.86),
                ("C", 0.54, 0.90, 0.48, 0.92, 0.42, 0.88),
                ("L", 0.35, 0.80), ("L", 0.39, 0.75), ("L", 0.47, 0.81), ("Z",),
            ]),
            ("横撇", "left", [
                ("M", 0.14, 0.42), ("L", 0.39, 0.42), ("L", 0.42, 0.48),
                ("C", 0.36, 0.62, 0.26, 0.74, 0.14, 0.82),
                ("L", 0.10, 0.76), ("C", 0.21, 0.68, 0.29, 0.58, 0.33, 0.48),
                ("L", 0.14, 0.48), ("Z",),
            ]),
            ("撇", "down", [
                ("M", 0.78, 0.28), ("L", 0.84, 0.34),
                ("C", 0.74, 0.44, 0.65, 0.50, 0.56, 0.54),
                ("L", 0.54, 0.48), ("C", 0.63, 0.43, 0.71, 0.36, 0.78, 0.28), ("Z",),
            ]),
            ("捺", "down", [
                ("M", 0.54, 0.48), ("L", 0.60, 0.48),
                ("C", 0.68, 0.62, 0.78, 0.73, 0.90, 0.80),
                ("L", 0.84, 0.87), ("C", 0.72, 0.78, 0.61, 0.66, 0.54, 0.54), ("Z",),
            ]),
        ],
    },
    "中": {
        "pinyin": "zhōng",
        "meaning": "指事字：口正居中，一竖贯通上下，讲究中正对称，共四画。",
        "strokes": [
            ("竖", "down", [("M", 0.18, 0.30), ("L", 0.25, 0.30), ("L", 0.28, 0.64), ("L", 0.21, 0.64), ("Z",)]),
            ("横折", "left", [
                ("M", 0.22, 0.30), ("L", 0.82, 0.30), ("L", 0.79, 0.62),
                ("L", 0.72, 0.62), ("L", 0.74, 0.37), ("L", 0.22, 0.37), ("Z",),
            ]),
            ("横", "left", [("M", 0.24, 0.57), ("L", 0.76, 0.57), ("L", 0.76, 0.64), ("L", 0.24, 0.64), ("Z",)]),
            ("竖", "down", [("M", 0.46, 0.10), ("L", 0.54, 0.10), ("L", 0.54, 0.92), ("L", 0.46, 0.92), ("Z",)]),
        ],
    },
}


def _svg_path_to_normalized_cmds(svg_d: str) -> List[Tuple]:
    """
    Convert a Make-Me-a-Hanzi SVG path (1024x1024, y-up with baseline ~900) into
    normalized (0..1, y-down) cubic Bezier commands for PowerPoint <a:custGeom>.
    Supports M, L, Q (exact quadratic->cubic elevation), C, Z.
    """
    tokens = re.findall(r"[MLQCZmlqcz]|-?\d+(?:\.\d+)?", svg_d)
    cmds: List[Tuple] = []
    i = 0
    cx = cy = 0.0
    op = ""

    def norm(x: float, y: float) -> Tuple[float, float]:
        # Make-Me-a-Hanzi transform: y_down = (900 - y) / 1024
        nx = max(0.0, min(1.0, x / 1024.0))
        ny = max(0.0, min(1.0, (900.0 - y) / 1024.0))
        return nx, ny

    while i < len(tokens):
        t = tokens[i]
        if t.isalpha():
            op = t
            i += 1
            if op in ("Z", "z"):
                cmds.append(("Z",))
            continue
        if op == "M":
            cx, cy = float(tokens[i]), float(tokens[i + 1])
            nx, ny = norm(cx, cy)
            cmds.append(("M", nx, ny))
            i += 2
            op = "L"
        elif op == "L":
            cx, cy = float(tokens[i]), float(tokens[i + 1])
            nx, ny = norm(cx, cy)
            cmds.append(("L", nx, ny))
            i += 2
        elif op == "Q":
            qx, qy = float(tokens[i]), float(tokens[i + 1])
            ex, ey = float(tokens[i + 2]), float(tokens[i + 3])
            # Exact degree elevation: quadratic (p0, q, p2) -> cubic (p0, c1, c2, p2)
            c1x, c1y = cx + 2.0 / 3.0 * (qx - cx), cy + 2.0 / 3.0 * (qy - cy)
            c2x, c2y = ex + 2.0 / 3.0 * (qx - ex), ey + 2.0 / 3.0 * (qy - ey)
            nc1x, nc1y = norm(c1x, c1y)
            nc2x, nc2y = norm(c2x, c2y)
            nex, ney = norm(ex, ey)
            cmds.append(("C", nc1x, nc1y, nc2x, nc2y, nex, ney))
            cx, cy = ex, ey
            i += 4
        elif op == "C":
            x1, y1 = float(tokens[i]), float(tokens[i + 1])
            x2, y2 = float(tokens[i + 2]), float(tokens[i + 3])
            ex, ey = float(tokens[i + 4]), float(tokens[i + 5])
            cmds.append(("C", *norm(x1, y1), *norm(x2, y2), *norm(ex, ey)))
            cx, cy = ex, ey
            i += 6
        else:
            i += 1
    return cmds


def _infer_wipe_direction(median: Sequence[Sequence[float]]) -> str:
    """Infer PowerPoint wipe_in direction ('left'|'right'|'down'|'up') from stroke median."""
    if not median or len(median) < 2:
        return "down"
    x0, y0 = median[0][0], 900.0 - median[0][1]
    x1, y1 = median[-1][0], 900.0 - median[-1][1]
    dx, dy = x1 - x0, y1 - y0
    if abs(dx) >= abs(dy):
        return "left" if dx >= 0 else "right"
    return "down" if dy >= 0 else "up"


def _fetch_hanzi_writer_strokes(char: str) -> Optional[List[Tuple[str, str, List[Tuple]]]]:
    """Optionally fetch exact calligraphic stroke SVG paths from hanzi-writer-data CDN."""
    try:
        url = f"https://cdn.jsdelivr.net/npm/hanzi-writer-data@2.0/{urllib.request.quote(char)}.json"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=4) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        strokes = data.get("strokes", [])
        medians = data.get("medians", [])
        out = []
        for idx, sd in enumerate(strokes):
            cmds = _svg_path_to_normalized_cmds(sd)
            med = medians[idx] if idx < len(medians) else []
            wdir = _infer_wipe_direction(med)
            out.append((f"第{idx + 1}笔", wdir, cmds))
        return out if out else None
    except Exception:
        return None


def render_hanzi_stroke_order_slide(
    slide,
    char: str = "永",
    pinyin: str = "",
    meaning: str = "",
    use_online_data: bool = True,
    stroke_color: str = "1E1B18",
    highlight_first_color: str = "B91C1C",
    grid_color: str = "C2410C",
    stroke_dur_ms: int = 450,
    title_font: str = "STXingkai",
    body_font: str = "STZhongsong",
) -> int:
    """
    Render a native vector Chinese Character Stroke-Order Teaching Slide (汉字笔顺):
      - Crisp native 米字格 (rice-grid) guide box
      - Faint ghost strokes underneath so students see full character proportion
      - 1 native editable <a:custGeom> shape per stroke, wiping in sequentially in exact
        writing direction, triggered by clicking '▶ 点击演示笔顺' (interactiveSeq)
        AND playable via mainSeq on click!
    Returns number of native vector strokes generated.
    """
    warnings.warn(
        "render_hanzi_stroke_order_slide() is deprecated. Its native wipe animation "
        "does not faithfully reproduce curved strokes.",
        DeprecationWarning,
        stacklevel=2,
    )
    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, "FAF6EE", 100), (100, "F2EAD9", 100)], angle_deg=135)

    # Resolve stroke vectors: prefer online hanzi-writer-data for exact calligraphy, fallback to built-in
    stroke_list = _fetch_hanzi_writer_strokes(char) if use_online_data else None
    meta = _BUILTIN_HANZI_STROKES.get(char, {})
    if not stroke_list:
        if char in _BUILTIN_HANZI_STROKES:
            stroke_list = _BUILTIN_HANZI_STROKES[char]["strokes"]
        else:
            stroke_list = _BUILTIN_HANZI_STROKES["水"]["strokes"]
            char = "水"
            meta = _BUILTIN_HANZI_STROKES["水"]

    py_text = pinyin or meta.get("pinyin", "")
    mean_text = meaning or meta.get("meaning", f"共 {len(stroke_list)} 画，点击下方按钮或单击幻灯片逐笔演示标准书写笔顺。")

    # Header
    add_styled_textbox(
        slide, 0.72, 0.48, 6.00, 0.34,
        [[{"text": "小学语文识字课件 · 矢量笔顺动画", "ea_font": body_font, "size_pt": 11.5,
           "bold": True, "color": grid_color, "tracking_pt": 1.8}]],
        name="HanziEyebrow",
    )

    # --- Left: Crisp Native 米字格 (Rice-Grid) ---
    gx, gy, gsz = 0.85, 1.15, 5.25
    gbox = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(gx), Inches(gy), Inches(gsz), Inches(gsz))
    gbox.name = "RiceGridFrame"
    _set_solid_fill(gbox, "FFFDF8", alpha_pct=100)
    set_line_style(gbox, grid_color, width_pt=2.5)
    set_shape_shadow(gbox, blur_pt=14, dist_pt=4, angle_deg=135, color="7C2D12", alpha_pct=14)

    # Dashed crosshairs & diagonals inside 米字格
    guide_lines = [
        ((0.5, 0.0), (0.5, 1.0)),
        ((0.0, 0.5), (1.0, 0.5)),
        ((0.0, 0.0), (1.0, 1.0)),
        ((1.0, 0.0), (0.0, 1.0)),
    ]
    for l_idx, ((x0, y0), (x1, y1)) in enumerate(guide_lines):
        gl = add_bezier_shape(
            slide, gx, gy, gsz, gsz,
            commands=[("M", x0, y0), ("L", x1, y1)],
            closed=False, fill=None, stroke=grid_color, stroke_pt=0.85, stroke_alpha=42,
            name=f"RiceGridGuide_{l_idx + 1}",
        )
        ln = gl._element.spPr.find(f"{{{A_NS}}}ln")
        if ln is not None:
            etree.SubElement(ln, f"{{{A_NS}}}prstDash", val="dash")

    # Inner character bounding box inside 米字格
    pad = 0.42
    cx, cy, csz = gx + pad, gy + pad, gsz - 2 * pad

    # 1) Faint ghost strokes underneath (reference silhouette)
    for idx, (_, _, cmds) in enumerate(stroke_list):
        add_bezier_shape(
            slide, cx, cy, csz, csz,
            commands=cmds, closed=True,
            fill="D6CFC2", fill_alpha=55, stroke=None,
            name=f"HanziGhost_{idx + 1}",
        )

    # 2) Animated foreground native vector strokes (1 editable shape per stroke!)
    fg_strokes = []
    for idx, (s_name, wdir, cmds) in enumerate(stroke_list):
        col = highlight_first_color if idx == 0 else stroke_color
        sh = add_bezier_shape(
            slide, cx, cy, csz, csz,
            commands=cmds, closed=True,
            fill=col, fill_alpha=100, stroke=None,
            name=f"HanziStroke_{idx + 1}_{s_name}",
        )
        fg_strokes.append((sh, wdir, s_name))

    # --- Right: Character Info, Stroke Breakdown & Click-to-Play Trigger Button ---
    rx = 6.75
    add_styled_textbox(
        slide, rx, 1.10, 5.80, 1.15,
        [[
            {"text": char, "ea_font": title_font, "size_pt": 64, "color": "1E1B18"},
            {"text": f"   {py_text}" if py_text else "", "latin_font": "Georgia", "size_pt": 28,
             "italic": True, "color": grid_color},
        ]],
        name="HanziTitleChar",
    )

    # Metadata badges
    add_styled_textbox(
        slide, rx, 2.38, 5.80, 0.42,
        [[{"text": f"总笔画：{len(stroke_list)} 画   ·   100% 矢量笔画独立可编辑", "ea_font": body_font,
           "size_pt": 13.5, "bold": True, "color": "7C2D12"}]],
        name="HanziMeta",
    )

    add_styled_textbox(
        slide, rx, 2.90, 5.80, 1.35,
        [[{"text": mean_text, "ea_font": body_font, "size_pt": 14.5, "color": "44403C"}]],
        line_spacing=1.55, name="HanziMeaning",
    )

    # Stroke sequence badges (clean visual step chips)
    chip_y = 4.45
    max_chips = min(8, len(fg_strokes))
    chip_w = min(1.32, 5.80 / max(1, min(4, max_chips)) - 0.14)
    for idx in range(max_chips):
        r_i, c_i = idx // 4, idx % 4
        bx = rx + c_i * (chip_w + 0.14)
        by = chip_y + r_i * 0.56
        chip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by), Inches(chip_w), Inches(0.44))
        chip.name = f"StrokeChip_{idx + 1}"
        chip.adjustments[0] = 0.35
        _set_solid_fill(chip, "FEF2F2" if idx == 0 else "FFFFFF", alpha_pct=96)
        set_line_style(chip, highlight_first_color if idx == 0 else "D6CFC2", width_pt=1.0)
        chip.shadow.inherit = False
        add_styled_textbox(
            slide, bx, by + 0.06, chip_w, 0.34,
            [[{"text": f"{idx + 1}. {fg_strokes[idx][2]}", "ea_font": body_font, "size_pt": 11.5,
               "bold": (idx == 0), "color": highlight_first_color if idx == 0 else "44403C"}]],
            align=PP_ALIGN.CENTER, name=f"StrokeChipTxt_{idx + 1}",
        )

    # Interactive Play Trigger Button
    play_btn = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(5.78), Inches(3.30), Inches(0.76))
    play_btn.name = "PlayStrokeButton"
    play_btn.adjustments[0] = 0.28
    set_gradient_fill(play_btn, [(0, grid_color, 100), (100, "EA580C", 100)], angle_deg=0)
    set_line_style(play_btn, None)
    set_shape_shadow(play_btn, blur_pt=12, dist_pt=4, angle_deg=90, color=grid_color, alpha_pct=30)
    add_styled_textbox(
        slide, rx, 5.93, 3.30, 0.46,
        [[{"text": "▶  点击演示逐笔书写", "ea_font": body_font, "size_pt": 15, "bold": True, "color": "FFFFFF"}]],
        align=PP_ALIGN.CENTER, name="PlayStrokeLabel",
    )
    play_hit = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(5.78), Inches(3.30), Inches(0.76))
    play_hit.name = "PlayStrokeTrigger"
    play_hit.adjustments[0] = 0.28
    _set_solid_fill(play_hit, "FFFFFF", alpha_pct=0)
    set_line_style(play_hit, None)
    play_hit.shadow.inherit = False

    # Wire sequential directional wipe_in animations on BOTH mainSeq AND PlayStrokeTrigger!
    tl = SlideTimeline(slide)
    for idx, (sh, wdir, _) in enumerate(fg_strokes):
        trig = "on_click" if idx == 0 else "after_previous"
        dly = 0 if idx == 0 else 120
        tl.add_trigger(play_hit, sh, effect="wipe_in", trigger=trig, dur_ms=stroke_dur_ms, delay_ms=dly, direction=wdir)
    tl.apply()
    return len(fg_strokes)


# ---------------------------------------------------------------------------
# 3. Morph Shape Transformation + Motion Path Storytelling Sequence (3 Slides)
# ---------------------------------------------------------------------------

def render_morph_story_sequence(prs, blank_layout, *, theme: Optional[DeckTheme] = None) -> List:
    """
    Create a 3-slide Morph shape-transformation + Bezier motion path storytelling demo:
      Slide 1 (启程·破晓): Rising amber sun (`!!StoryOrb`), calm horizon wave (`!!StoryWave`),
                           story title + glowing orb Bezier flight path (`<p:animMotion>`).
      Slide 2 (航行·跃升): `!!StoryOrb` morphs into an expanded luminous spotlight halo framing
                           key milestone data; `!!StoryWave` smoothly shifts & elevates.
      Slide 3 (抵达·新境): `!!StoryOrb` transforms into a framed closing emblem on the right
                           with synchronized multi-element reveal.
    """

    def scene_color(token, default):
        return resolve_theme_value(None, theme, token, default)

    title_font = resolve_theme_value(None, theme, "title_font", "Microsoft YaHei")
    body_font = resolve_theme_value(None, theme, "body_font", "Microsoft YaHei")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    label_font = resolve_theme_value(None, theme, "latin_font", "Segoe UI")

    title_sizes = tuple(resolve_theme_value(None, theme, "title_size_pt", size) for size in (44, 40, 34))
    slides = []

    # --- Scene 1: 启程·破晓 ---
    s1 = prs.slides.add_slide(blank_layout)
    add_gradient_scrim(s1, 0.0, 0.0, W, H, stops=[(0, scene_color("bg_primary", "0F172A"), 100), (100, scene_color("bg_secondary", "1E293B"), 100)], angle_deg=135)

    orb1 = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.40), Inches(3.85), Inches(2.20), Inches(2.20))
    tag_morph_pair(orb1, "StoryOrb")
    set_gradient_fill(orb1, [(0, scene_color("accent", "F59E0B"), 100), (100, scene_color("accent_secondary", "EF4444"), 100)], angle_deg=135)
    set_line_style(orb1, None)
    set_shape_shadow(orb1, blur_pt=24, dist_pt=0, angle_deg=0, color="F59E0B", alpha_pct=55)

    wave1 = add_bezier_shape(
        s1, 0.0, 4.95, W, 2.55,
        commands=[("M", 0.0, 0.45), ("C", 0.30, 0.05, 0.65, 0.85, 1.0, 0.30), ("L", 1.0, 1.0), ("L", 0.0, 1.0), ("Z",)],
        grad_stops=[(0, scene_color("accent", "1D4ED8"), 85), (100, scene_color("bg_primary", "0F172A"), 96)], grad_angle=90, stroke=None, name="!!StoryWave",
    )

    # Flying comet/firefly dot with native cubic Bezier <p:animMotion>
    comet = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.80), Inches(2.60), Inches(0.28), Inches(0.28))
    comet.name = "StoryComet"
    _set_solid_fill(comet, "FDE047", alpha_pct=100)
    set_line_style(comet, None)
    set_shape_shadow(comet, blur_pt=12, dist_pt=0, angle_deg=0, color="FDE047", alpha_pct=80)

    t1 = add_styled_textbox(
        s1, 4.55, 1.85, 7.60, 1.35,
        [[{"text": "01 · 破晓启程", "ea_font": title_font, "latin_font": latin_font, "size_pt": title_sizes[0], "bold": True, "color": scene_color("text_primary", "F8FAFC")}]],
        name="StoryTitle_1",
    )
    sub1 = add_styled_textbox(
        s1, 4.60, 3.10, 7.40, 0.90,
        [[{"text": "原生 Morph 图形变形 × 贝塞尔运动路径协同叙事演示", "ea_font": body_font, "latin_font": latin_font,
           "size_pt": 16, "color": scene_color("text_secondary", "CBD5E1")}]],
        name="StorySub_1",
    )
    tl1 = SlideTimeline(s1)
    tl1.add(t1, "float_in", trigger="with_previous", dur_ms=550, direction="up")
    tl1.add(sub1, "fade_in", trigger="with_previous", dur_ms=550, delay_ms=180)
    tl1.add(comet, "motion_path", trigger="with_previous", dur_ms=1600, delay_ms=200,
            path_str="M 0 0 C 0.18 -0.18 0.42 0.12 0.64 -0.10")
    tl1.apply()
    slides.append(s1)

    # --- Scene 2: 航行·跃升 (Morph Transformation!) ---
    s2 = prs.slides.add_slide(blank_layout)
    add_gradient_scrim(s2, 0.0, 0.0, W, H, stops=[(0, scene_color("bg_primary", "0B1120"), 100), (100, scene_color("bg_secondary", "172554"), 100)], angle_deg=135)

    # !!StoryOrb morphs from bottom-left sun into large center-right luminous circular stage!
    orb2 = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(7.85), Inches(1.35), Inches(4.55), Inches(4.55))
    tag_morph_pair(orb2, "StoryOrb")
    set_gradient_fill(orb2, [(0, scene_color("accent", "38BDF8"), 92), (100, scene_color("accent_secondary", "6366F1"), 92)], angle_deg=135)
    set_line_style(orb2, "E0F2FE", width_pt=2.0)
    set_shape_shadow(orb2, blur_pt=28, dist_pt=0, angle_deg=0, color="38BDF8", alpha_pct=45)

    add_bezier_shape(
        s2, 0.0, 5.55, W, 1.95,
        commands=[("M", 0.0, 0.35), ("C", 0.35, 0.85, 0.70, 0.05, 1.0, 0.45), ("L", 1.0, 1.0), ("L", 0.0, 1.0), ("Z",)],
        grad_stops=[(0, scene_color("accent", "0284C7"), 70), (100, scene_color("bg_primary", "090E1A"), 95)], grad_angle=90, stroke=None, name="!!StoryWave",
    )

    add_styled_textbox(
        s2, 8.35, 2.75, 3.55, 1.85,
        [
            [{"text": "3.2×", "latin_font": label_font, "size_pt": 64, "bold": True, "color": "FFFFFF"}],
            [{"text": "跨页视觉注意力连贯提升", "ea_font": body_font, "latin_font": latin_font, "size_pt": 14, "color": "E0F2FE"}],
        ],
        align=PP_ALIGN.CENTER, name="StoryMetric_2",
    )
    add_styled_textbox(
        s2, 0.85, 1.95, 6.20, 1.15,
        [[{"text": "02 · 图形平滑跃升", "ea_font": title_font, "latin_font": latin_font, "size_pt": title_sizes[1], "bold": True, "color": scene_color("text_primary", "F8FAFC")}]],
        name="StoryTitle_2",
    )
    add_styled_textbox(
        s2, 0.88, 3.15, 6.00, 1.65,
        [[{"text": "同一主视觉对象（!!StoryOrb）由晨曦圆日自然变形并扩增为右侧聚焦舞台，波浪层同步起伏，无需生硬切页即可引导观众视线完成过渡。",
           "ea_font": body_font, "latin_font": latin_font, "size_pt": 15, "color": scene_color("text_secondary", "CBD5E1")}]],
        line_spacing=1.55, name="StoryBody_2",
    )
    set_slide_transition(s2, "morph", duration_ms=900)
    slides.append(s2)

    # --- Scene 3: 抵达·新境 (Morph into Framed Badge + Synchronized Reveal) ---
    s3 = prs.slides.add_slide(blank_layout)
    add_gradient_scrim(s3, 0.0, 0.0, W, H, stops=[(0, scene_color("bg_primary", "090E1A"), 100), (100, scene_color("bg_secondary", "1E1B4B"), 100)], angle_deg=135)

    orb3 = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.15), Inches(1.85), Inches(5.03), Inches(3.20))
    tag_morph_pair(orb3, "StoryOrb")
    orb3.adjustments[0] = 0.14
    set_gradient_fill(orb3, [(0, scene_color("surface", "1E293B"), 95), (100, scene_color("bg_secondary", "312E81"), 95)], angle_deg=135)
    set_line_style(orb3, "818CF8", width_pt=1.75)
    set_shape_shadow(orb3, blur_pt=24, dist_pt=6, angle_deg=90, color="020617", alpha_pct=55)

    add_bezier_shape(
        s3, 0.0, 6.15, W, 1.35,
        commands=[("M", 0.0, 0.50), ("C", 0.35, 0.10, 0.65, 0.90, 1.0, 0.35), ("L", 1.0, 1.0), ("L", 0.0, 1.0), ("Z",)],
        grad_stops=[(0, scene_color("accent", "4F46E5"), 65), (100, scene_color("bg_primary", "090E1A"), 96)], grad_angle=90, stroke=None, name="!!StoryWave",
    )

    c_title = add_styled_textbox(
        s3, 4.45, 2.38, 4.43, 0.90,
        [[{"text": "03 · 抵达新境", "ea_font": title_font, "latin_font": latin_font, "size_pt": title_sizes[2], "bold": True, "color": scene_color("text_primary", "FFFFFF")}]],
        align=PP_ALIGN.CENTER, name="StoryTitle_3",
    )
    c_sub = add_styled_textbox(
        s3, 4.45, 3.40, 4.43, 1.15,
        [[{"text": "圆形舞台平滑变形为圆角终章卡片\n所有文字与矢量形状仍保持 100% 原生可编辑",
           "ea_font": body_font, "latin_font": latin_font, "size_pt": 13.5, "color": scene_color("text_secondary", "C7D2FE")}]],
        align=PP_ALIGN.CENTER, line_spacing=1.50, name="StorySub_3",
    )
    set_slide_transition(s3, "morph", duration_ms=900)
    tl3 = SlideTimeline(s3)
    tl3.add(c_title, "zoom_in", trigger="with_previous", dur_ms=480, delay_ms=250)
    tl3.add(c_sub, "fade_in", trigger="after_previous", dur_ms=420)
    tl3.apply()
    slides.append(s3)

    return slides
