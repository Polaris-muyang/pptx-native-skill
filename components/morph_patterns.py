"""
morph_patterns.py — Cinematic Native PowerPoint Morph Storytelling Patterns
=========================================================================
Two DeckTheme-aware, 100% PowerPoint-native Morph transition patterns built on
`ooxml_motion_kit` (`tag_morph_pair`, `set_slide_transition`, `validate_morph_pairs`,
and `SlideTimeline`):

  1. render_morph_card_expand_pair() — 3-card overview where one highlighted card
     (`!!MorphFocusCard`, `!!MorphFocusTitle`) expands smoothly into a full detail
     canvas while supplementary metrics and analysis fade in post-Morph.
  2. render_morph_parallax_pair()    — 3-plane depth parallax (`!!ParallaxBg*` small
     shift, `!!ParallaxMid*` medium shift, `!!ParallaxHero` large shift) producing
     cinematic camera-pan motion between slides.
"""

import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_motion_kit import (  # noqa: E402
    SlideTimeline,
    set_slide_transition,
    tag_morph_pair,
    validate_morph_pairs,
)
from ooxml_visual_kit import (  # noqa: E402
    add_gradient_scrim,
    add_picture_cover,
    add_picture_fit,
    add_radial_glow,
    add_styled_textbox,
    measure_text_box,
    place_shape_zorder,
    set_line_style,
    set_shape_alpha,
    set_shape_shadow,
)
from .deck_theme import (  # noqa: E402
    EXECUTIVE_SLATE_LIGHT,
    KEYNOTE_OBSIDIAN,
    DeckTheme,
)

W = 13.333
H = 7.5


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _tint(base: str, accent: str, share: float) -> str:
    b = base.lstrip("#")
    a = accent.lstrip("#")
    channels = (
        round(int(b[i:i + 2], 16) * (1.0 - share) + int(a[i:i + 2], 16) * share)
        for i in (0, 2, 4)
    )
    return "".join(f"{max(0, min(255, ch)):02X}" for ch in channels)


def _draw_backdrop(slide, t: DeckTheme, prefix: str):
    add_gradient_scrim(
        slide, 0, 0, W, H,
        stops=[(0, t.bg_primary, 100.0), (100, t.bg_secondary, 100.0)],
        angle_deg=135.0,
    )
    slide.shapes[-1].name = f"{prefix}Backdrop"
    if t.dark_mode:
        add_radial_glow(
            slide, cx=9.8, cy=2.4, diameter=7.6, core_hex=t.accent,
            edge_hex=t.bg_primary, alpha_core=14.0, name=f"{prefix}Glow",
        )


def _fit_box(slide, name: str, x: float, y: float, w: float, max_h: float, text: str,
             *, ea_font: str, latin_font: str, size_pt: float, color: str,
             bold: bool = False, line_spacing: float = 1.24, tracking_pt: float = 0.0,
             min_size_pt: Optional[float] = None):
    size = float(size_pt)
    lines = text.splitlines() or [""]
    while True:
        paras = [[{"text": line, "ea_font": ea_font, "latin_font": latin_font,
                   "size_pt": size, "color": color, "bold": bold, "tracking_pt": tracking_pt}]
                 for line in lines]
        fit = measure_text_box(paras, w=w, h=max_h, line_spacing=line_spacing)
        if not fit["overflow"]:
            h = min(max_h, fit["required_height_in"] + 0.06)
            tb = add_styled_textbox(slide, x, y, w, h, paras, line_spacing=line_spacing, name=name)
            return tb, h
        if min_size_pt is None or size <= min_size_pt:
            raise ValueError(f"{name} exceeds its bounding box ({w:.2f}\" x {max_h:.2f}\")")
        size = max(min_size_pt, size - 0.5)


def _hairline(slide, name: str, x: float, y: float, w: float, h: float, color: str, alpha_pct: float):
    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    rule.name = name
    rule.fill.solid()
    rule.fill.fore_color.rgb = _rgb(color)
    set_shape_alpha(rule, alpha_pct)
    set_line_style(rule, None)
    rule.shadow.inherit = False
    return rule


# ==============================================================================
# 1. MORPH CARD EXPAND — 3-Card Overview -> Expanded Hero Detail Canvas
# ==============================================================================

def render_morph_card_expand_pair(
    overview_slide,
    detail_slide,
    *,
    overview_eyebrow: str = "",
    overview_title: str,
    overview_subtitle: str = "",
    cards: Sequence[Dict[str, Any]],
    focus_index: int = 1,
    detail_eyebrow: str = "",
    detail_lead: str = "",
    detail_bullets: Sequence[str] = (),
    detail_metric: str = "",
    detail_metric_label: str = "",
    detail_specs: Sequence[Tuple[str, str]] = (),
    card_key: str = "MorphFocusCard",
    title_key: str = "MorphFocusTitle",
    morph_dur_ms: int = 850,
    detail_delay_ms: int = 420,
    morph_manifest=None,
    src_slide_num: Optional[int] = None,
    dst_slide_num: Optional[int] = None,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """
    Build a 2-slide Morph card-expansion sequence:
      - Overview slide: 3 topic cards (`cards`), with `focus_index` highlighted and
        tagged `!!MorphFocusCard` and `!!MorphFocusTitle`.
      - Detail slide: the focus card expands into a full detail canvas via native
        PowerPoint Morph (`p159:morph`), then detail copy & metrics fade in cleanly.
    """
    cards = tuple(cards)
    if len(cards) != 3:
        raise ValueError("render_morph_card_expand_pair requires exactly 3 overview cards")
    if not 0 <= focus_index < 3:
        raise ValueError("focus_index must be 0, 1, or 2")

    t = theme or EXECUTIVE_SLATE_LIGHT

    # ---- SLIDE 1: 3-CARD OVERVIEW ----
    _draw_backdrop(overview_slide, t, "MorphOverview")
    hy = 0.50
    if overview_eyebrow:
        _, eh = _fit_box(
            overview_slide, "OverviewEyebrow", 0.70, hy, 11.93, 0.28, overview_eyebrow,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
            color=t.accent, bold=True, line_spacing=1.08, tracking_pt=2.4,
        )
        hy += eh + 0.08
    _, th = _fit_box(
        overview_slide, "OverviewTitle", 0.70, hy, 11.93, 0.75, overview_title,
        ea_font=t.title_font, latin_font=t.latin_font, size_pt=t.title_size_pt,
        color=t.text_primary, bold=True, line_spacing=1.14, min_size_pt=22.0,
    )
    hy += th + 0.10
    if overview_subtitle:
        _, sh = _fit_box(
            overview_slide, "OverviewSubtitle", 0.70, hy, 11.20, 0.45, overview_subtitle,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.5,
            color=t.text_secondary, line_spacing=1.30, min_size_pt=11.5,
        )
        hy += sh + 0.24
    else:
        hy += 0.22

    card_y = max(1.88, hy)
    card_h = min(4.65, 6.72 - card_y)
    gap = 0.36
    card_w = (W - 1.40 - 2.0 * gap) / 3.0

    for i, card in enumerate(cards):
        cx = 0.70 + i * (card_w + gap)
        is_focus = i == focus_index
        bg = _tint(t.surface, t.accent, 0.07 if not t.dark_mode else 0.10) if is_focus else t.surface
        border_col = t.accent if is_focus else t.border
        border_pt = 1.6 if is_focus else 0.85

        panel = overview_slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(card_y), Inches(card_w), Inches(card_h)
        )
        panel.adjustments[0] = 0.045
        panel.fill.solid()
        panel.fill.fore_color.rgb = _rgb(bg)
        set_line_style(panel, border_col, width_pt=border_pt)
        set_shape_shadow(
            panel, blur_pt=18 if is_focus else 10, dist_pt=6 if is_focus else 3, angle_deg=90,
            color="020617" if t.dark_mode else "64748B",
            alpha_pct=(34 if is_focus else 20) if t.dark_mode else (16 if is_focus else 8),
        )
        if is_focus:
            tag_morph_pair(panel, card_key)
        else:
            panel.name = f"OverviewCard{i + 1}"

        pad_x = 0.32
        inner_w = card_w - 2.0 * pad_x
        iy = card_y + 0.32
        kicker = str(card.get("kicker") or f"{i + 1:02d}")
        _, kh = _fit_box(
            overview_slide, f"OverviewCard{i + 1}Kicker", cx + pad_x, iy, inner_w, 0.28, kicker,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=11.0,
            color=t.accent if is_focus else t.text_secondary, bold=True,
            line_spacing=1.08, tracking_pt=1.8,
        )
        iy += kh + 0.14

        title_tb, cth = _fit_box(
            overview_slide, f"OverviewCard{i + 1}Title", cx + pad_x, iy, inner_w, 0.85,
            str(card.get("title", "")),
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=20.0,
            color=t.text_primary, bold=True, line_spacing=1.18, min_size_pt=16.0,
        )
        if is_focus:
            tag_morph_pair(title_tb, title_key)
        iy += cth + 0.18

        summary = str(card.get("summary", "")).strip()
        if summary:
            _, smh = _fit_box(
                overview_slide, f"OverviewCard{i + 1}Summary", cx + pad_x, iy, inner_w, 1.45, summary,
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.0,
                color=t.text_secondary, line_spacing=1.42, min_size_pt=11.5,
            )
            iy += smh + 0.20

        metric_val = str(card.get("metric", "")).strip()
        metric_lbl = str(card.get("metric_label", "")).strip()
        if metric_val:
            my = card_y + card_h - 1.10
            _hairline(overview_slide, f"OverviewCard{i + 1}Rule", cx + pad_x, my - 0.16, inner_w, 0.008,
                      t.border, 65.0)
            _, mh = _fit_box(
                overview_slide, f"OverviewCard{i + 1}Metric", cx + pad_x, my, inner_w, 0.56, metric_val,
                ea_font=t.title_font, latin_font=t.latin_font, size_pt=28.0,
                color=t.accent if is_focus else t.text_primary, bold=True, line_spacing=1.05,
                min_size_pt=22.0,
            )
            if metric_lbl:
                _fit_box(
                    overview_slide, f"OverviewCard{i + 1}MetricLbl", cx + pad_x, my + mh + 0.04,
                    inner_w, 0.30, metric_lbl,
                    ea_font=t.body_font, latin_font=t.latin_font, size_pt=11.0,
                    color=t.text_secondary, line_spacing=1.15,
                )

    # ---- SLIDE 2: EXPANDED DETAIL CANVAS ----
    focus_card = cards[focus_index]
    _draw_backdrop(detail_slide, t, "MorphDetail")

    # Subtle top breadcrumb / eyebrow outside the expanded card
    d_eyebrow = detail_eyebrow or overview_eyebrow
    if d_eyebrow:
        _fit_box(
            detail_slide, "DetailEyebrow", 0.70, 0.52, 11.93, 0.30, d_eyebrow,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
            color=t.accent, bold=True, line_spacing=1.08, tracking_pt=2.4,
        )

    # Expanded focus container (same shape kind ROUNDED_RECTANGLE -> smooth Morph)
    exp_x, exp_y, exp_w, exp_h = 0.70, 1.08, 11.933, 5.72
    exp_bg = _tint(t.surface, t.accent, 0.05 if not t.dark_mode else 0.08)
    exp_card = detail_slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(exp_x), Inches(exp_y), Inches(exp_w), Inches(exp_h)
    )
    exp_card.adjustments[0] = 0.032
    exp_card.fill.solid()
    exp_card.fill.fore_color.rgb = _rgb(exp_bg)
    set_line_style(exp_card, t.accent, width_pt=1.5)
    set_shape_shadow(
        exp_card, blur_pt=22, dist_pt=8, angle_deg=90,
        color="020617" if t.dark_mode else "64748B", alpha_pct=36 if t.dark_mode else 16,
    )
    tag_morph_pair(exp_card, card_key)

    # Expanded focus title (`!!MorphFocusTitle`)
    left_x, left_w = exp_x + 0.52, 6.32
    exp_title_tb, eth = _fit_box(
        detail_slide, "DetailFocusTitle", left_x, exp_y + 0.86, left_w, 1.15,
        str(focus_card.get("title", "")),
        ea_font=t.title_font, latin_font=t.latin_font, size_pt=32.0,
        color=t.text_primary, bold=True, line_spacing=1.15, min_size_pt=24.0,
    )
    tag_morph_pair(exp_title_tb, title_key)

    # Post-Morph faded-in detail elements
    fade_shapes: List[Any] = []

    kicker_tb, _ = _fit_box(
        detail_slide, "DetailKicker", left_x, exp_y + 0.44, left_w, 0.30,
        str(focus_card.get("kicker") or f"{focus_index + 1:02d}  ·  DEEP DIVE"),
        ea_font=t.body_font, latin_font=t.latin_font, size_pt=11.0,
        color=t.accent, bold=True, line_spacing=1.08, tracking_pt=2.0,
    )
    fade_shapes.append(kicker_tb)

    dy = exp_y + 0.86 + eth + 0.24
    lead_copy = detail_lead or str(focus_card.get("summary", ""))
    if lead_copy:
        lead_tb, ldh = _fit_box(
            detail_slide, "DetailLead", left_x, dy, left_w, 1.35, lead_copy,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=14.5,
            color=t.text_secondary, line_spacing=1.45, min_size_pt=12.5,
        )
        fade_shapes.append(lead_tb)
        dy += ldh + 0.26

    if detail_bullets:
        rule = _hairline(detail_slide, "DetailBulletRule", left_x, dy - 0.08, left_w * 0.92, 0.008,
                         t.border, 70.0)
        fade_shapes.append(rule)
        dy += 0.14
        for j, bullet in enumerate(detail_bullets, 1):
            avail = (exp_y + exp_h - 0.36) - dy
            if avail < 0.30:
                break
            dot = detail_slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(left_x), Inches(dy + 0.095), Inches(0.068), Inches(0.068)
            )
            dot.name = f"DetailDot{j}"
            dot.fill.solid()
            dot.fill.fore_color.rgb = _rgb(t.accent)
            set_line_style(dot, None)
            dot.shadow.inherit = False
            fade_shapes.append(dot)

            btb, bh = _fit_box(
                detail_slide, f"DetailBullet{j}", left_x + 0.20, dy, left_w - 0.20, avail, str(bullet),
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.5,
                color=t.text_primary, line_spacing=1.32, min_size_pt=12.0,
            )
            fade_shapes.append(btb)
            dy += bh + 0.16

    # Right metric & spec column inside expanded card
    div_x = exp_x + 7.22
    v_rule = _hairline(detail_slide, "DetailVerticalDivider", div_x, exp_y + 0.44, 0.010, exp_h - 0.88,
                       t.border, 75.0)
    fade_shapes.append(v_rule)

    rx, rw = div_x + 0.42, (exp_x + exp_w - 0.48) - (div_x + 0.42)
    ry = exp_y + 0.56
    m_val = detail_metric or str(focus_card.get("metric", ""))
    m_lbl = detail_metric_label or str(focus_card.get("metric_label", ""))
    if m_val:
        m_box = detail_slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(ry), Inches(rw), Inches(2.05)
        )
        m_box.name = "DetailMetricPanel"
        m_box.adjustments[0] = 0.06
        m_box.fill.solid()
        m_box.fill.fore_color.rgb = _rgb(t.bg_secondary)
        set_line_style(m_box, t.border, width_pt=0.8)
        m_box.shadow.inherit = False
        fade_shapes.append(m_box)

        mtb, mh = _fit_box(
            detail_slide, "DetailMetricValue", rx + 0.32, ry + 0.34, rw - 0.64, 0.95, m_val,
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=50.0,
            color=t.accent, bold=True, line_spacing=1.02, min_size_pt=34.0,
        )
        fade_shapes.append(mtb)
        if m_lbl:
            mltb, _ = _fit_box(
                detail_slide, "DetailMetricLabel", rx + 0.32, ry + 0.34 + mh + 0.08, rw - 0.64, 0.48,
                m_lbl, ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.0,
                color=t.text_secondary, line_spacing=1.25,
            )
            fade_shapes.append(mltb)
        ry += 2.34

    for s_idx, (sp_label, sp_value) in enumerate(detail_specs, 1):
        if ry + 0.64 > exp_y + exp_h - 0.32:
            break
        ltb, lh = _fit_box(
            detail_slide, f"DetailSpecLabel{s_idx}", rx, ry, rw, 0.28, str(sp_label),
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=11.0,
            color=t.text_secondary, line_spacing=1.10,
        )
        vtb, vh = _fit_box(
            detail_slide, f"DetailSpecValue{s_idx}", rx, ry + lh + 0.02, rw, 0.38, str(sp_value),
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=16.5,
            color=t.text_primary, bold=True, line_spacing=1.15, min_size_pt=13.5,
        )
        fade_shapes.extend((ltb, vtb))
        ry += lh + vh + 0.20
        if s_idx < len(detail_specs):
            srule = _hairline(detail_slide, f"DetailSpecRule{s_idx}", rx, ry - 0.10, rw, 0.008, t.border, 60.0)
            fade_shapes.append(srule)

    # Native PowerPoint Morph transition + post-Morph fade-in timeline
    set_slide_transition(detail_slide, "morph", duration_ms=morph_dur_ms, morph_option="byObject")
    tl = SlideTimeline(detail_slide)
    for idx_f, sh in enumerate(fade_shapes):
        tl.add(
            sh, effect="fade_in", trigger="with_previous",
            dur_ms=420, delay_ms=detail_delay_ms + min(idx_f * 20, 160),
        )
    tl.apply()

    declared = []
    if src_slide_num is not None and dst_slide_num is not None:
        declared = [(src_slide_num, dst_slide_num, card_key), (src_slide_num, dst_slide_num, title_key)]
        if morph_manifest is not None:
            morph_manifest.declare(src_slide_num, dst_slide_num, card_key)
            morph_manifest.declare(src_slide_num, dst_slide_num, title_key)

    return {
        "focus_index": focus_index,
        "morph_keys": [card_key, title_key],
        "declared_pairs": declared,
        "faded_shape_count": len(fade_shapes),
    }


# ==============================================================================
# 2. MORPH PARALLAX PAIR — 3-Plane Depth Camera Pan (Far / Mid / Foreground)
# ==============================================================================

def render_morph_parallax_pair(
    slide_a,
    slide_b,
    *,
    foreground_image_path: str,
    mid_display_text: str,
    slide_a_eyebrow: str = "",
    slide_a_title: str,
    slide_a_body: str = "",
    slide_b_eyebrow: str = "",
    slide_b_title: str,
    slide_b_body: str = "",
    slide_b_specs: Sequence[Tuple[str, str]] = (),
    bg_image_path: Optional[str] = None,
    morph_dur_ms: int = 950,
    detail_delay_ms: int = 440,
    morph_manifest=None,
    src_slide_num: Optional[int] = None,
    dst_slide_num: Optional[int] = None,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """
    Build a 2-slide 3-plane cinematic parallax Morph sequence:
      - Far plane (`!!ParallaxBgGlow`, optional `!!ParallaxBgPhoto`): subtle ~0.6" drift
      - Mid plane (`!!ParallaxMidTitle`): medium ~2.4" glide behind the subject
      - Foreground plane (`!!ParallaxHero`): bold ~5.2" sweep & scale across canvas
    """
    t = theme or KEYNOTE_OBSIDIAN
    bg_key = "ParallaxBgPhoto"
    glow_key = "ParallaxBgGlow"
    mid_key = "ParallaxMidTitle"
    hero_key = "ParallaxHero"

    def _build_plane_stack(slide, *, is_second: bool):
        # Static base background
        base = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(W), Inches(H))
        base.name = "ParallaxBaseBg"
        base.fill.solid()
        base.fill.fore_color.rgb = _rgb(t.bg_primary)
        set_line_style(base, None)
        base.shadow.inherit = False

        # Plane 1 (Far): optional subtle background photo (small delta -0.55") + radial glow (-0.75")
        if bg_image_path is not None:
            bx = -0.55 if is_second else 0.0
            bg_pic, _ = add_picture_cover(
                slide, str(bg_image_path), bx, 0.0, W + 0.60, H,
                focal_x=0.5, focal_y=0.5, name=f"!!{bg_key}",
            )
            tag_morph_pair(bg_pic, bg_key)
            # Soft atmospheric darken scrim so parallax typography & cutout command focus
            scrim = add_gradient_scrim(
                slide, 0, 0, W, H,
                stops=[(0, t.bg_primary, 84.0), (45, t.bg_primary, 54.0), (55, t.bg_primary, 56.0), (100, t.bg_primary, 88.0)],
                angle_deg=0.0,
            )
            scrim.name = "ParallaxBgScrim"

        glow_cx = 8.45 if is_second else 9.20
        glow_cy = 3.55 if is_second else 3.75
        glow_d = 8.40 if is_second else 7.40
        glow = add_radial_glow(
            slide, cx=glow_cx, cy=glow_cy, diameter=glow_d,
            core_hex=t.accent, edge_hex=t.bg_primary,
            alpha_core=24.0 if t.dark_mode else 18.0,
            name=f"!!{glow_key}",
        )
        tag_morph_pair(glow, glow_key)

        # Plane 2 (Mid): Oversized architectural display word (medium delta: x 6.10 -> 3.25, -2.85")
        mid_x = 3.25 if is_second else 6.10
        mid_y = 1.50 if is_second else 1.80
        mid_tb = add_styled_textbox(
            slide, mid_x, mid_y, 6.20, 3.80,
            [[{"text": line, "ea_font": t.title_font, "latin_font": "Arial Black",
               "size_pt": 84.0, "color": t.text_primary, "text_alpha_pct": 15.0 if t.dark_mode else 12.0,
               "bold": True, "tracking_pt": -1.5}]
             for line in mid_display_text.splitlines()],
            line_spacing=0.98, name=f"!!{mid_key}",
        )
        tag_morph_pair(mid_tb, mid_key)

        # Plane 3 (Foreground): Hero transparent cutout (large delta: x 6.95 -> 1.15, -5.80" + scale up)
        hero_box = (1.15, 0.42, 6.20, 6.65) if is_second else (6.95, 0.72, 5.65, 6.05)
        hero_pic, _ = add_picture_fit(
            slide, str(foreground_image_path),
            box_x=hero_box[0], box_y=hero_box[1], box_w=hero_box[2], box_h=hero_box[3],
            anchor_x=0.5, anchor_y=0.5,
        )
        tag_morph_pair(hero_pic, hero_key)
        # Keep strict z-order parity: glow -> mid_tb -> hero_pic
        place_shape_zorder(mid_tb, glow, "in_front")
        place_shape_zorder(hero_pic, mid_tb, "in_front")
        return hero_pic

    sub_color = "CBD5E1" if t.dark_mode else t.text_secondary

    # ---- SLIDE A (ESTABLISHING WIDE SHOT) ----
    _build_plane_stack(slide_a, is_second=False)
    ay = 1.92
    if slide_a_eyebrow:
        _, eh = _fit_box(
            slide_a, "ParallaxAEyebrow", 0.72, ay, 4.85, 0.30, slide_a_eyebrow,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
            color=t.accent, bold=True, line_spacing=1.08, tracking_pt=2.4,
        )
        ay += eh + 0.16
    _, ath = _fit_box(
        slide_a, "ParallaxATitle", 0.72, ay, 4.85, 1.90, slide_a_title,
        ea_font=t.title_font, latin_font=t.latin_font, size_pt=38.0,
        color=t.text_primary, bold=True, line_spacing=1.18, min_size_pt=28.0,
    )
    ay += ath + 0.24
    if slide_a_body:
        _fit_box(
            slide_a, "ParallaxABody", 0.72, ay, 4.75, 1.85, slide_a_body,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=14.0,
            color=sub_color, line_spacing=1.48, min_size_pt=12.0,
        )

    # ---- SLIDE B (PARALLAX PAN DETAIL SHOT) ----
    _build_plane_stack(slide_b, is_second=True)
    fade_b: List[Any] = []
    bx, bw = 7.85, 4.78
    by = 1.38
    if slide_b_eyebrow:
        etb, eh = _fit_box(
            slide_b, "ParallaxBEyebrow", bx, by, bw, 0.30, slide_b_eyebrow,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
            color=t.accent, bold=True, line_spacing=1.08, tracking_pt=2.4,
        )
        fade_b.append(etb)
        by += eh + 0.14

    ttb, bth = _fit_box(
        slide_b, "ParallaxBTitle", bx, by, bw, 1.65, slide_b_title,
        ea_font=t.title_font, latin_font=t.latin_font, size_pt=32.0,
        color=t.text_primary, bold=True, line_spacing=1.18, min_size_pt=24.0,
    )
    fade_b.append(ttb)
    by += bth + 0.20

    if slide_b_body:
        btb, bbh = _fit_box(
            slide_b, "ParallaxBBody", bx, by, bw, 1.75, slide_b_body,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.5,
            color=sub_color, line_spacing=1.46, min_size_pt=11.5,
        )
        fade_b.append(btb)
        by += bbh + 0.28

    if slide_b_specs:
        r0 = _hairline(slide_b, "ParallaxBTopRule", bx, by, bw, 0.008, t.border, 70.0)
        fade_b.append(r0)
        by += 0.20
        for idx_s, (s_lbl, s_val) in enumerate(slide_b_specs, 1):
            if by + 0.56 > H - 0.45:
                break
            ltb, lh = _fit_box(
                slide_b, f"ParallaxBSpecLbl{idx_s}", bx, by, 1.85, 0.32, str(s_lbl),
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=12.0,
                color=sub_color, line_spacing=1.15,
            )
            vtb, vh = _fit_box(
                slide_b, f"ParallaxBSpecVal{idx_s}", bx + 1.95, by - 0.02, bw - 1.95, 0.36, str(s_val),
                ea_font=t.title_font, latin_font=t.latin_font, size_pt=14.5,
                color=t.text_primary, bold=True, line_spacing=1.15, min_size_pt=12.0,
            )
            fade_b.extend((ltb, vtb))
            by += max(lh, vh) + 0.16
            if idx_s < len(slide_b_specs):
                sr = _hairline(slide_b, f"ParallaxBSpecRule{idx_s}", bx, by - 0.08, bw, 0.008, t.border, 48.0)
                fade_b.append(sr)

    set_slide_transition(slide_b, "morph", duration_ms=morph_dur_ms, morph_option="byObject")
    tl = SlideTimeline(slide_b)
    for idx_f, sh in enumerate(fade_b):
        tl.add(
            sh, effect="fade_in", trigger="with_previous",
            dur_ms=420, delay_ms=detail_delay_ms + min(idx_f * 25, 160),
        )
    tl.apply()

    keys = [glow_key, mid_key, hero_key]
    if bg_image_path is not None:
        keys.insert(0, bg_key)
    declared = []
    if src_slide_num is not None and dst_slide_num is not None:
        declared = [(src_slide_num, dst_slide_num, k) for k in keys]
        if morph_manifest is not None:
            for k in keys:
                morph_manifest.declare(src_slide_num, dst_slide_num, k)

    return {
        "morph_keys": keys,
        "declared_pairs": declared,
        "has_bg_photo": bg_image_path is not None,
    }


def validate_morph_sequence(prs, declared_pairs: Sequence[Tuple[int, int, str]], strict: bool = True) -> dict:
    """Validate Morph pair registration on a Presentation via `validate_morph_pairs`."""
    return validate_morph_pairs(prs, declared_pairs, strict=strict)
