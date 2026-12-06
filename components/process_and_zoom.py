"""
process_and_zoom.py — Reusable Progressive Step-Reveal & Morph Image-Zoom Components
====================================================================================
Two 100% PowerPoint-native, DeckTheme-aware, independently editable components:
  1. render_step_reveal_flow():
     - Title & eyebrow visible immediately on entry.
     - Variable number of steps (2–5); each click reveals one complete step group
       (number + native vector icon + title + description + connector) simultaneously
       using a single shared SlideTimeline applied once.
     - After the final step appears, the next click advances cleanly to the next slide.
  2. render_image_morph_zoom_pair():
     - Overview slide: two-column layout with full original image (aspect-ratio-safe
       for both landscape and portrait images) + thin accent ROI frame.
     - Detail slide: native PowerPoint Morph smoothly zooms the exact same <p:pic>
       into the normalized ROI with zero distortion, then fades in the callout panel
       in open negative space so the annotation never covers the inspected detail.
"""

import sys
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_motion_kit import (  # noqa: E402
    MorphManifest,
    SlideTimeline,
    set_slide_transition,
    tag_morph_pair,
)
from ooxml_visual_kit import (  # noqa: E402
    _rgb,
    add_gradient_scrim,
    add_styled_textbox,
    measure_text_box,
    set_gradient_fill,
    set_line_style,
    set_shape_alpha,
    set_shape_shadow,
)

try:
    from .deck_theme import DeckTheme, resolve_theme_value
except ImportError:
    from deck_theme import DeckTheme, resolve_theme_value

W, H = 13.333, 7.5


def _add_native_step_icon(slide, icon_kind: str, cx: float, cy: float, size: float,
                          accent: str, accent2: str, dark_mode: bool, prefix: str) -> List:
    """Draw a crisp 100% native PowerPoint vector icon inside a subtle circular badge."""
    shapes = []
    # Outer circular badge
    badge = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - size / 2.0), Inches(cy - size / 2.0), Inches(size), Inches(size)
    )
    badge.name = f"{prefix}_IconBadge"
    badge.fill.solid()
    badge.fill.fore_color.rgb = _rgb(accent)
    set_shape_alpha(badge, 18.0 if dark_mode else 14.0)
    set_line_style(badge, color=accent, width_pt=1.35, alpha_pct=85.0)
    badge.shadow.inherit = False
    shapes.append(badge)

    kind = (icon_kind or "camera").lower()
    if kind == "camera":
        # Camera body + lens ring
        bw, bh = size * 0.48, size * 0.34
        body = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx - bw / 2), Inches(cy - bh / 2 + size * 0.03), Inches(bw), Inches(bh)
        )
        body.adjustments[0] = 0.22
        body.fill.background()
        set_line_style(body, color=accent, width_pt=1.6)
        body.shadow.inherit = False
        body.name = f"{prefix}_IconBody"
        shapes.append(body)

        lr = size * 0.105
        lens = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - lr), Inches(cy - lr + size * 0.03), Inches(lr * 2), Inches(lr * 2)
        )
        lens.fill.solid()
        lens.fill.fore_color.rgb = _rgb(accent2)
        set_line_style(lens, None)
        lens.shadow.inherit = False
        lens.name = f"{prefix}_IconLens"
        shapes.append(lens)
    elif kind == "target":
        # Concentric target reticle
        for idx, (scale, col) in enumerate(((0.46, accent), (0.24, accent2))):
            d = size * scale
            ring = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d)
            )
            ring.fill.background()
            set_line_style(ring, color=col, width_pt=1.6)
            ring.shadow.inherit = False
            ring.name = f"{prefix}_IconRing{idx}"
            shapes.append(ring)
        dot_d = size * 0.09
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - dot_d / 2), Inches(cy - dot_d / 2), Inches(dot_d), Inches(dot_d)
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = _rgb(accent2)
        set_line_style(dot, None)
        dot.shadow.inherit = False
        dot.name = f"{prefix}_IconDot"
        shapes.append(dot)
    elif kind == "check":
        # Precision decision diamond + inner check badge
        d = size * 0.44
        dia = slide.shapes.add_shape(
            MSO_SHAPE.DIAMOND, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d)
        )
        dia.fill.background()
        set_line_style(dia, color=accent2, width_pt=1.7)
        dia.shadow.inherit = False
        dia.name = f"{prefix}_IconDiamond"
        shapes.append(dia)

        dot_d = size * 0.14
        core = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - dot_d / 2), Inches(cy - dot_d / 2), Inches(dot_d), Inches(dot_d)
        )
        core.fill.solid()
        core.fill.fore_color.rgb = _rgb(accent)
        set_line_style(core, None)
        core.shadow.inherit = False
        core.name = f"{prefix}_IconCore"
        shapes.append(core)
    else:
        # Generic geometric hexagon glyph
        d = size * 0.44
        hx = slide.shapes.add_shape(
            MSO_SHAPE.HEXAGON, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d)
        )
        hx.fill.background()
        set_line_style(hx, color=accent, width_pt=1.6)
        hx.shadow.inherit = False
        hx.name = f"{prefix}_IconHex"
        shapes.append(hx)

    return shapes


# ==============================================================================
# 1. Progressive Click-by-Click Step Reveal Flow
# ==============================================================================

def render_step_reveal_flow(
    slide,
    eyebrow: str,
    title: str,
    steps: Sequence[Dict],
    subtitle: Optional[str] = None,
    dark_mode: Optional[bool] = None,
    bg_color: Optional[str] = None,
    accent_color: Optional[str] = None,
    accent_color_2: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    latin_font: Optional[str] = None,
    title_size_pt: Optional[float] = None,
    theme: Optional[DeckTheme] = None,
    timeline: Optional[SlideTimeline] = None,
    apply_timeline: bool = True,
    step_effect: str = "float_in",
    step_dur_ms: int = 500,
) -> dict:
    """
    Render a progressive click-by-click process flow slide:
      - Eyebrow, title, and optional subtitle are visible immediately on slide entry.
      - Each click reveals one complete step group (connector + card + number + icon +
        title + description) simultaneously via a single shared SlideTimeline.
      - Supports 2 to 5 steps with custom copy and DeckTheme integration.
    """
    n = len(steps)
    if n < 1:
        raise ValueError("render_step_reveal_flow requires at least 1 step.")

    _dark = resolve_theme_value(dark_mode, theme, "dark_mode", True)
    _accent = resolve_theme_value(accent_color, theme, "accent", "38BDF8")
    _accent2 = resolve_theme_value(accent_color_2, theme, "accent_secondary", "FBBF24")
    _title_font = resolve_theme_value(title_font, theme, "title_font", "Noto Sans SC Bold")
    _body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    _latin_font = resolve_theme_value(latin_font, theme, "latin_font", "Segoe UI")
    _title_size = resolve_theme_value(title_size_pt, theme, "title_size_pt", 30.0)

    bg1 = resolve_theme_value(bg_color, theme, "bg_primary", "070B14" if _dark else "F8FAFC")
    bg2 = theme.bg_secondary if theme is not None else ("10192B" if _dark else "EEF2F8")
    card_bg = theme.surface if theme is not None else ("131D33" if _dark else "FFFFFF")
    card_border = theme.border if theme is not None else ("243554" if _dark else "CBD5E1")
    fg_main = theme.text_primary if theme is not None else ("F4F7FB" if _dark else "0F172A")
    fg_sub = theme.text_secondary if theme is not None else ("9AA8BC" if _dark else "475569")

    # Background gradient
    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    # Static Header (visible immediately — NOT animated)
    add_styled_textbox(
        slide, 0.72, 0.56, 8.0, 0.30,
        [[{"text": eyebrow, "ea_font": _body_font, "latin_font": _latin_font,
           "size_pt": 11.0, "bold": True, "color": _accent, "tracking_pt": 2.6}]],
        name="FlowEyebrow",
    )
    add_styled_textbox(
        slide, 0.72, 0.90, 11.8, 0.72,
        [[{"text": title, "ea_font": _title_font, "latin_font": _latin_font,
           "size_pt": _title_size, "bold": True, "color": fg_main}]],
        name="FlowTitle",
    )
    if subtitle:
        add_styled_textbox(
            slide, 0.72, 1.60, 11.2, 0.42,
            [[{"text": subtitle, "ea_font": _body_font, "latin_font": _latin_font,
               "size_pt": 13.5, "color": fg_sub}]],
            name="FlowSubtitle",
        )

    # Compute responsive horizontal geometry for N steps
    margin_x = 0.72
    total_w = W - 2.0 * margin_x
    gap = 0.42 if n <= 3 else (0.28 if n == 4 else 0.22)
    card_w = (total_w - gap * (n - 1)) / n
    card_y = 2.38 if subtitle else 2.15
    card_h = 4.42 if subtitle else 4.60

    tl = timeline if timeline is not None else SlideTimeline(slide)
    step_groups = []

    default_icons = ("camera", "target", "check", "hex", "target")

    for idx, step in enumerate(steps):
        sx = margin_x + idx * (card_w + gap)
        num_txt = str(step.get("num", f"{idx + 1:02d}"))
        s_title = str(step.get("title", f"步骤 {idx + 1}"))
        s_desc = str(step.get("desc", ""))
        s_badge = str(step.get("badge", ""))
        s_icon = str(step.get("icon", default_icons[idx % len(default_icons)]))
        step_accent = _accent2 if (idx == n - 1 and n >= 2) else _accent
        prefix = f"Step{idx + 1}"
        group_shapes = []

        # Connector arrow from previous step (appears with current step!)
        if idx > 0:
            arr_w = gap * 0.56
            arr_h = 0.20
            arr_x = sx - gap + (gap - arr_w) / 2.0
            arr_y = card_y + card_h * 0.46
            arr = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, Inches(arr_x), Inches(arr_y), Inches(arr_w), Inches(arr_h)
            )
            arr.name = f"{prefix}_Connector"
            set_gradient_fill(arr, [(0, _accent, 85), (100, step_accent, 95)], angle_deg=0)
            set_line_style(arr, None)
            arr.shadow.inherit = False
            group_shapes.append(arr)

        # Step Card Container (subtle surface elevation, NO side accent stripes)
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(sx), Inches(card_y), Inches(card_w), Inches(card_h)
        )
        card.name = f"{prefix}_Card"
        card.adjustments[0] = 0.06
        card.fill.solid()
        card.fill.fore_color.rgb = _rgb(card_bg)
        set_shape_alpha(card, 95.0)
        set_line_style(card, color=card_border, width_pt=1.1)
        set_shape_shadow(card, blur_pt=14, dist_pt=5, angle_deg=90,
                         color="020617" if _dark else "94A3B8", alpha_pct=28 if _dark else 14)
        group_shapes.append(card)

        pad_x = 0.34 if n <= 3 else 0.24
        inner_w = card_w - 2.0 * pad_x

        # Step Number (top-left)
        num_tb = add_styled_textbox(
            slide, sx + pad_x, card_y + 0.34, 1.1, 0.50,
            [[{"text": num_txt, "ea_font": _title_font, "latin_font": _latin_font,
               "size_pt": 28 if n <= 3 else 24, "bold": True, "color": step_accent}]],
            name=f"{prefix}_Num",
        )
        group_shapes.append(num_tb)

        # Native Vector Icon (top-right inside card)
        icon_size = 0.68 if n <= 3 else 0.56
        icon_shapes = _add_native_step_icon(
            slide, s_icon,
            cx=sx + card_w - pad_x - icon_size / 2.0,
            cy=card_y + 0.34 + icon_size / 2.0,
            size=icon_size,
            accent=step_accent,
            accent2=_accent2 if step_accent == _accent else _accent,
            dark_mode=_dark,
            prefix=prefix,
        )
        group_shapes.extend(icon_shapes)

        # Step Title (measured dynamically so long titles never collide with description)
        title_y = card_y + 1.34
        t_size = 26 if n <= 3 else 20.5
        t_paras = [[{"text": s_title, "ea_font": _title_font, "latin_font": _latin_font,
                     "size_pt": t_size, "bold": True, "color": fg_main}]]
        m_title = measure_text_box(t_paras, w=inner_w, line_spacing=1.22)
        title_h = max(0.52, m_title["required_height_in"] + 0.08)
        title_tb = add_styled_textbox(
            slide, sx + pad_x, title_y, inner_w, title_h,
            t_paras, line_spacing=1.22, name=f"{prefix}_Title",
        )
        group_shapes.append(title_tb)

        # Step Description (measured via measure_text_box to guarantee zero clipping)
        desc_y = title_y + title_h + 0.16
        desc_size = 13.5 if n <= 3 else 12.0
        desc_paras = [[{"text": s_desc, "ea_font": _body_font, "latin_font": _latin_font,
                        "size_pt": desc_size, "color": fg_sub}]]
        m_desc = measure_text_box(desc_paras, w=inner_w, h=card_h - (desc_y - card_y) - 0.65, line_spacing=1.48)
        desc_h = max(1.05, m_desc["required_height_in"] + 0.12)
        desc_tb = add_styled_textbox(
            slide, sx + pad_x, desc_y, inner_w, desc_h,
            desc_paras, line_spacing=1.48, name=f"{prefix}_Desc",
        )
        group_shapes.append(desc_tb)

        # Optional subtle footer tag inside step card
        if s_badge:
            badge_tb = add_styled_textbox(
                slide, sx + pad_x, card_y + card_h - 0.56, inner_w, 0.34,
                [[{"text": s_badge, "ea_font": _body_font, "latin_font": _latin_font,
                   "size_pt": 10.5, "bold": True, "color": step_accent, "tracking_pt": 1.4}]],
                name=f"{prefix}_Badge",
            )
            group_shapes.append(badge_tb)

        # Queue entire step group on ONE click (first shape = on_click, all siblings = with_previous)
        for s_i, sh in enumerate(group_shapes):
            tl.add(
                sh,
                effect=step_effect,
                trigger="on_click" if s_i == 0 else "with_previous",
                dur_ms=step_dur_ms,
                delay_ms=0,
                direction="up",
            )
        step_groups.append(group_shapes)

    if apply_timeline:
        tl.apply()

    return {"timeline": tl, "step_groups": step_groups, "step_count": n}


# ==============================================================================
# 2. Overview-to-Detail Smooth Native Morph Image Zoom Pair
# ==============================================================================

def _compute_aspect_safe_crop(
    img_w_px: int,
    img_h_px: int,
    roi: Tuple[float, float, float, float],
    target_ar: float,
    roi_pad: float = 0.22,
) -> Tuple[float, float, float, float, float, float]:
    """
    Compute exact PowerPoint <a:srcRect> crop fractions (cL, cT, cR, cB) and visible fractions
    (vis_w, vis_h) around normalized ROI `(rx, ry, rw, rh)` so the cropped region's physical
    pixel aspect ratio matches `target_ar` with zero distortion on both landscape & portrait images.
    """
    rx, ry, rw, rh = roi
    rcx = rx + rw / 2.0
    rcy = ry + rh / 2.0

    # Desired visible span around ROI (padded so surrounding context stays visible)
    px_w = min(float(img_w_px), rw * (1.0 + 2.0 * roi_pad) * img_w_px)
    px_h = min(float(img_h_px), rh * (1.0 + 2.0 * roi_pad) * img_h_px)

    # Expand smaller dimension to match target_ar without clipping ROI
    if (px_w / max(1.0, px_h)) < target_ar:
        px_w = px_h * target_ar
    else:
        px_h = px_w / target_ar

    # Clamp inside image bounds while preserving exact target_ar
    if px_w > img_w_px:
        px_w = float(img_w_px)
        px_h = px_w / target_ar
    if px_h > img_h_px:
        px_h = float(img_h_px)
        px_w = px_h * target_ar

    vis_w = max(0.01, min(1.0, px_w / img_w_px))
    vis_h = max(0.01, min(1.0, px_h / img_h_px))

    cL = max(0.0, min(1.0 - vis_w, rcx - vis_w / 2.0))
    cT = max(0.0, min(1.0 - vis_h, rcy - vis_h / 2.0))
    cR = max(0.0, 1.0 - (cL + vis_w))
    cB = max(0.0, 1.0 - (cT + vis_h))
    return cL, cT, cR, cB, vis_w, vis_h


def render_image_morph_zoom_pair(
    overview_slide,
    detail_slide,
    image_path: str,
    roi: Tuple[float, float, float, float],
    overview_eyebrow: str,
    overview_title: str,
    overview_body: str,
    callout_title: str,
    callout_desc: str,
    detail_eyebrow: Optional[str] = None,
    detail_title: Optional[str] = None,
    overview_bullets: Optional[Sequence[str]] = None,
    callout_meta: Optional[str] = None,
    roi_pad: float = 0.30,
    detail_image_side: str = "left",
    pointer_target: Optional[Tuple[float, float]] = None,
    roi_color: Optional[str] = None,
    morph_key: str = "ZoomImage",
    roi_key: str = "ZoomROI",
    morph_dur_ms: int = 1100,
    callout_delay_ms: int = 200,
    dark_mode: Optional[bool] = None,
    bg_color: Optional[str] = None,
    accent_color: Optional[str] = None,
    accent_color_2: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    latin_font: Optional[str] = None,
    title_size_pt: Optional[float] = None,
    theme: Optional[DeckTheme] = None,
    morph_manifest: Optional[MorphManifest] = None,
    src_slide_num: Optional[int] = None,
    dst_slide_num: Optional[int] = None,
) -> dict:
    """
    Build a paired Overview -> Detail native PowerPoint Morph zoom sequence:
      - `overview_slide`: two-column layout; left = editorial narrative, right = full original
        image (aspect-ratio-safe for both landscape & portrait) with thin ROI box `!!<roi_key>`.
      - `detail_slide`: Morph transition (`p159:morph`) smoothly zooms `!!<morph_key>` and
        `!!<roi_key>` into the exact target ROI; after Morph settles, the callout card and
        leader line fade in cleanly in open space (never occluding the detail).
      - `detail_image_side`:
          * `"left"` (default): wide detail viewport on left, callout card on right.
          * `"right"` (same-side anchored): keeps the zoomed image in the exact same right-side
            picture area as `overview_slide` for minimal sideways movement during Morph, and
            fades in the editable callout card on the left.
      - `pointer_target`: optional normalized `(px, py)` point inside the original image where
        the callout leader line & anchor dot should point (e.g. directly onto an O-ring seal).
    """
    rx, ry, rw, rh = roi
    if not (0.0 <= rx < 1.0 and 0.0 <= ry < 1.0 and rw > 0.0 and rh > 0.0 and rx + rw <= 1.001 and ry + rh <= 1.001):
        raise ValueError(f"ROI must be normalized within [0..1]: got {roi}")
    if detail_image_side not in ("left", "right"):
        raise ValueError(f"detail_image_side must be 'left' or 'right', got {detail_image_side!r}")

    with Image.open(image_path) as im:
        img_w_px, img_h_px = im.size
    img_ar = img_w_px / float(img_h_px)

    _dark = resolve_theme_value(dark_mode, theme, "dark_mode", True)
    _accent = resolve_theme_value(accent_color, theme, "accent", "38BDF8")
    _accent2 = resolve_theme_value(accent_color_2, theme, "accent_secondary", "FBBF24")
    _roi_col = roi_color or _accent2
    _title_font = resolve_theme_value(title_font, theme, "title_font", "Noto Sans SC Bold")
    _body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    _latin_font = resolve_theme_value(latin_font, theme, "latin_font", "Segoe UI")
    _title_size = resolve_theme_value(title_size_pt, theme, "title_size_pt", 28.0)

    bg1 = resolve_theme_value(bg_color, theme, "bg_primary", "070B14" if _dark else "F8FAFC")
    bg2 = theme.bg_secondary if theme is not None else ("10192B" if _dark else "EEF2F8")
    surface = theme.surface if theme is not None else ("131D33" if _dark else "FFFFFF")
    border = theme.border if theme is not None else ("243554" if _dark else "CBD5E1")
    fg_main = theme.text_primary if theme is not None else ("F4F7FB" if _dark else "0F172A")
    fg_sub = theme.text_secondary if theme is not None else ("9AA8BC" if _dark else "475569")

    # ==========================================================================
    # SLIDE A — OVERVIEW (Two-column: Left text, Right full image + ROI box)
    # ==========================================================================
    add_gradient_scrim(overview_slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    # Left column narrative
    left_x, left_w = 0.70, 4.35
    add_styled_textbox(
        overview_slide, left_x, 0.80, left_w, 0.30,
        [[{"text": overview_eyebrow, "ea_font": _body_font, "latin_font": _latin_font,
           "size_pt": 11.0, "bold": True, "color": _accent, "tracking_pt": 2.4}]],
        name="OverviewEyebrow",
    )
    t_paras = [[{"text": overview_title, "ea_font": _title_font, "latin_font": _latin_font,
                 "size_pt": _title_size, "bold": True, "color": fg_main}]]
    m_t = measure_text_box(t_paras, w=left_w, line_spacing=1.22)
    t_h = max(0.75, m_t["required_height_in"] + 0.12)
    add_styled_textbox(overview_slide, left_x, 1.18, left_w, t_h, t_paras, line_spacing=1.22, name="OverviewTitle")

    body_y = 1.18 + t_h + 0.24
    b_paras = [[{"text": overview_body, "ea_font": _body_font, "latin_font": _latin_font,
                 "size_pt": 13.5, "color": fg_sub}]]
    m_b = measure_text_box(b_paras, w=left_w, line_spacing=1.52)
    b_h = max(0.80, m_b["required_height_in"] + 0.12)
    add_styled_textbox(overview_slide, left_x, body_y, left_w, b_h, b_paras, line_spacing=1.52, name="OverviewBody")

    if overview_bullets:
        cur_y = body_y + b_h + 0.30
        for b_idx, item in enumerate(overview_bullets):
            dot = overview_slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(left_x + 0.02), Inches(cur_y + 0.09), Inches(0.10), Inches(0.10)
            )
            dot.fill.solid()
            dot.fill.fore_color.rgb = _rgb(_accent2 if b_idx == len(overview_bullets) - 1 else _accent)
            set_line_style(dot, None)
            dot.shadow.inherit = False
            dot.name = f"OverviewDot_{b_idx + 1}"

            ip = [[{"text": item, "ea_font": _body_font, "latin_font": _latin_font,
                    "size_pt": 12.5, "color": fg_main}]]
            mi = measure_text_box(ip, w=left_w - 0.26, line_spacing=1.42)
            ih = max(0.36, mi["required_height_in"] + 0.08)
            add_styled_textbox(overview_slide, left_x + 0.24, cur_y, left_w - 0.26, ih,
                               ip, line_spacing=1.42, name=f"OverviewBullet_{b_idx + 1}")
            cur_y += ih + 0.14

    # Right column stage (fits both landscape and portrait cleanly at native aspect ratio)
    stage_x, stage_y, stage_w, stage_h = 5.42, 0.72, 7.22, 6.08
    stage = overview_slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(stage_x), Inches(stage_y), Inches(stage_w), Inches(stage_h)
    )
    stage.name = "OverviewImageStage"
    stage.adjustments[0] = 0.03
    stage.fill.solid()
    stage.fill.fore_color.rgb = _rgb(surface)
    set_shape_alpha(stage, 88.0)
    set_line_style(stage, color=border, width_pt=1.0)
    stage.shadow.inherit = False

    pad = 0.22
    inner_w, inner_h = stage_w - 2 * pad, stage_h - 2 * pad
    if img_ar >= inner_w / inner_h:
        pic1_w = inner_w
        pic1_h = inner_w / img_ar
    else:
        pic1_h = inner_h
        pic1_w = inner_h * img_ar
    pic1_x = stage_x + (stage_w - pic1_w) / 2.0
    pic1_y = stage_y + (stage_h - pic1_h) / 2.0

    pic1 = overview_slide.shapes.add_picture(
        image_path, Inches(pic1_x), Inches(pic1_y), Inches(pic1_w), Inches(pic1_h)
    )
    tag_morph_pair(pic1, morph_key)

    # Exact ROI thin highlight frame on Overview image
    roi1_x = pic1_x + rx * pic1_w
    roi1_y = pic1_y + ry * pic1_h
    roi1_w = rw * pic1_w
    roi1_h = rh * pic1_h

    roi1 = overview_slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(roi1_x), Inches(roi1_y), Inches(roi1_w), Inches(roi1_h)
    )
    roi1.fill.background()
    set_line_style(roi1, color=_roi_col, width_pt=2.2)
    roi1.shadow.inherit = False
    tag_morph_pair(roi1, roi_key)

    # ==========================================================================
    # SLIDE B — DETAIL ZOOM (Morph zoom into ROI + post-Morph callout fade-in)
    # ==========================================================================
    add_gradient_scrim(detail_slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    same_side_right = (detail_image_side == "right")

    if same_side_right:
        # Same-side anchored zoom: keep the exact same right-hand picture stage as Slide 2
        d_stage = detail_slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(stage_x), Inches(stage_y), Inches(stage_w), Inches(stage_h)
        )
        d_stage.name = "DetailImageStage"
        d_stage.adjustments[0] = 0.03
        d_stage.fill.solid()
        d_stage.fill.fore_color.rgb = _rgb(surface)
        set_shape_alpha(d_stage, 88.0)
        set_line_style(d_stage, color=border, width_pt=1.0)
        d_stage.shadow.inherit = False

        vp_x = stage_x + pad
        vp_y = stage_y + pad
        vp_w = stage_w - 2 * pad
        vp_h = stage_h - 2 * pad

        # Header anchored cleanly in left column above the callout card
        add_styled_textbox(
            detail_slide, left_x, 0.80, left_w, 0.30,
            [[{"text": detail_eyebrow or overview_eyebrow, "ea_font": _body_font, "latin_font": _latin_font,
               "size_pt": 11.0, "bold": True, "color": _roi_col, "tracking_pt": 2.4}]],
            name="DetailEyebrow",
        )
        dt_paras = [[{"text": detail_title or f"局部放大：{callout_title}", "ea_font": _title_font, "latin_font": _latin_font,
                      "size_pt": _title_size, "bold": True, "color": fg_main}]]
        m_dt = measure_text_box(dt_paras, w=left_w, line_spacing=1.22)
        dt_h = max(0.58, m_dt["required_height_in"] + 0.08)
        add_styled_textbox(detail_slide, left_x, 1.18, left_w, dt_h, dt_paras, line_spacing=1.22, name="DetailTitle")
        callout_min_y = 1.18 + dt_h + 0.30
    else:
        # Classic left-viewport + right-callout layout
        add_styled_textbox(
            detail_slide, 0.70, 0.52, 7.6, 0.28,
            [[{"text": detail_eyebrow or overview_eyebrow, "ea_font": _body_font, "latin_font": _latin_font,
               "size_pt": 11.0, "bold": True, "color": _roi_col, "tracking_pt": 2.4}]],
            name="DetailEyebrow",
        )
        add_styled_textbox(
            detail_slide, 0.70, 0.82, 11.8, 0.58,
            [[{"text": detail_title or f"局部放大：{callout_title}", "ea_font": _title_font, "latin_font": _latin_font,
               "size_pt": _title_size, "bold": True, "color": fg_main}]],
            name="DetailTitle",
        )
        vp_x, vp_y, vp_w, vp_h = 0.70, 1.56, 7.62, 5.36
        callout_min_y = 1.60

    vp_ar = vp_w / vp_h
    cL, cT, cR, cB, vis_w, vis_h = _compute_aspect_safe_crop(img_w_px, img_h_px, roi, vp_ar, roi_pad=roi_pad)

    pic2 = detail_slide.shapes.add_picture(
        image_path, Inches(vp_x), Inches(vp_y), Inches(vp_w), Inches(vp_h)
    )
    pic2.crop_left = cL
    pic2.crop_right = cR
    pic2.crop_top = cT
    pic2.crop_bottom = cB
    tag_morph_pair(pic2, morph_key)

    # Exact landed ROI frame inside Detail viewport
    roi2_x = vp_x + ((rx - cL) / vis_w) * vp_w
    roi2_y = vp_y + ((ry - cT) / vis_h) * vp_h
    roi2_w = (rw / vis_w) * vp_w
    roi2_h = (rh / vis_h) * vp_h

    roi2 = detail_slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(roi2_x), Inches(roi2_y), Inches(roi2_w), Inches(roi2_h)
    )
    roi2.fill.background()
    set_line_style(roi2, color=_roi_col, width_pt=2.4)
    roi2.shadow.inherit = False
    tag_morph_pair(roi2, roi_key)

    # Measure callout title + description first so card height adapts cleanly to 1- or 2-line titles
    if same_side_right:
        co_x, co_w = left_x, left_w
    else:
        co_x, co_w = 8.76, 3.88
    co_inner_w = co_w - 0.64
    ct_paras = [[{"text": callout_title, "ea_font": _title_font, "latin_font": _latin_font,
                  "size_pt": 22.0 if len(callout_title) > 7 else 24.0, "bold": True, "color": fg_main}]]
    m_ct = measure_text_box(ct_paras, w=co_inner_w, line_spacing=1.22)
    ct_h = max(0.46, m_ct["required_height_in"] + 0.08)

    cd_paras = [[{"text": callout_desc, "ea_font": _body_font, "latin_font": _latin_font,
                  "size_pt": 13.0, "color": fg_sub}]]
    m_cd = measure_text_box(cd_paras, w=co_inner_w, line_spacing=1.48)
    cd_h = max(0.85, m_cd["required_height_in"] + 0.10)

    co_h = max(3.25, 0.66 + ct_h + 0.14 + cd_h + (0.62 if callout_meta else 0.34))

    # Resolve exact leader-line anchor point (optional pointer_target in normalized image coords)
    if pointer_target is not None:
        px, py = pointer_target
        tgt_x = vp_x + ((px - cL) / vis_w) * vp_w
        tgt_y = vp_y + ((py - cT) / vis_h) * vp_h
    elif same_side_right:
        tgt_x = roi2_x
        tgt_y = roi2_y + roi2_h / 2.0
    else:
        tgt_x = roi2_x + roi2_w
        tgt_y = roi2_y + roi2_h / 2.0

    co_y = max(callout_min_y, min(H - co_h - 0.52, tgt_y - co_h / 2.0))
    leader_y = max(co_y + 0.35, min(co_y + co_h - 0.35, tgt_y))

    # Horizontal leader line connecting callout card directly to target point (e.g. O-ring)
    if same_side_right:
        line_x0 = co_x + co_w
        line_w = max(0.15, tgt_x - line_x0)
        grad_pair = [(0, _accent, 95), (100, _roi_col, 95)]
        dot_x = tgt_x
    else:
        line_x0 = tgt_x
        line_w = max(0.15, co_x - line_x0)
        grad_pair = [(0, _roi_col, 95), (100, _accent, 95)]
        dot_x = tgt_x

    leader = detail_slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(line_x0), Inches(leader_y - 0.015), Inches(line_w), Inches(0.03)
    )
    leader.name = "CalloutLeaderLine"
    set_gradient_fill(leader, grad_pair, angle_deg=0)
    set_line_style(leader, None)
    leader.shadow.inherit = False

    # Anchor dot right at the pointer target (e.g. O-ring edge)
    adot = detail_slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(dot_x - 0.075), Inches(leader_y - 0.075), Inches(0.15), Inches(0.15)
    )
    adot.name = "CalloutAnchorDot"
    adot.fill.solid()
    adot.fill.fore_color.rgb = _rgb(_roi_col)
    set_line_style(adot, color=surface, width_pt=1.5)
    adot.shadow.inherit = False

    # Callout Card
    co_card = detail_slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(co_x), Inches(co_y), Inches(co_w), Inches(co_h)
    )
    co_card.name = "CalloutCard"
    co_card.adjustments[0] = 0.07
    co_card.fill.solid()
    co_card.fill.fore_color.rgb = _rgb(surface)
    set_shape_alpha(co_card, 96.0)
    set_line_style(co_card, color=_roi_col, width_pt=1.5)
    set_shape_shadow(co_card, blur_pt=16, dist_pt=5, angle_deg=90,
                     color="020617" if _dark else "94A3B8", alpha_pct=34 if _dark else 16)

    co_tag = add_styled_textbox(
        detail_slide, co_x + 0.32, co_y + 0.28, co_inner_w, 0.28,
        [[{"text": "KEY CHECKPOINT · 关键标注", "ea_font": _body_font, "latin_font": _latin_font,
           "size_pt": 10.0, "bold": True, "color": _roi_col, "tracking_pt": 1.8}]],
        name="CalloutTag",
    )
    co_title_tb = add_styled_textbox(
        detail_slide, co_x + 0.32, co_y + 0.62, co_inner_w, ct_h,
        ct_paras, line_spacing=1.22, name="CalloutTitle",
    )
    co_desc_tb = add_styled_textbox(
        detail_slide, co_x + 0.32, co_y + 0.62 + ct_h + 0.14, co_inner_w, cd_h,
        cd_paras, line_spacing=1.48, name="CalloutDesc",
    )
    callout_shapes = [leader, adot, co_card, co_tag, co_title_tb, co_desc_tb]

    if callout_meta:
        co_meta_tb = add_styled_textbox(
            detail_slide, co_x + 0.32, co_y + co_h - 0.44, co_inner_w, 0.28,
            [[{"text": callout_meta, "ea_font": _body_font, "latin_font": _latin_font,
               "size_pt": 9.5, "bold": True, "color": _accent, "tracking_pt": 0.8}]],
            name="CalloutMeta",
        )
        callout_shapes.append(co_meta_tb)

    # Native Morph transition on detail_slide + automatic fade-in of callout right after Morph settles
    set_slide_transition(detail_slide, "morph", duration_ms=morph_dur_ms, morph_option="byObject")
    tl_detail = SlideTimeline(detail_slide)
    for idx_c, sh in enumerate(callout_shapes):
        tl_detail.add(
            sh,
            effect="fade_in",
            trigger="with_previous",
            dur_ms=480,
            delay_ms=callout_delay_ms + (0 if idx_c < 2 else 80),
        )
    tl_detail.apply()

    if morph_manifest is not None and src_slide_num is not None and dst_slide_num is not None:
        morph_manifest.declare(src_slide_num, dst_slide_num, morph_key)
        morph_manifest.declare(src_slide_num, dst_slide_num, roi_key)

    occludes = not (
        co_x >= roi2_x + roi2_w
        or co_x + co_w <= roi2_x
        or co_y >= roi2_y + roi2_h
        or co_y + co_h <= roi2_y
    )
    return {
        "image_size_px": (img_w_px, img_h_px),
        "crop": (cL, cT, cR, cB),
        "detail_image_side": detail_image_side,
        "overview_picture_center": (round(pic1_x + pic1_w / 2.0, 3), round(pic1_y + pic1_h / 2.0, 3)),
        "detail_picture_center": (round(vp_x + vp_w / 2.0, 3), round(vp_y + vp_h / 2.0, 3)),
        "overview_roi_box": (roi1_x, roi1_y, roi1_w, roi1_h),
        "detail_roi_box": (roi2_x, roi2_y, roi2_w, roi2_h),
        "pointer_point": (round(dot_x, 3), round(leader_y, 3)),
        "callout_box": (co_x, co_y, co_w, co_h),
        "callout_occludes_roi": occludes,
    }
