"""
editorial_showcase.py — High-Craft Static Editorial & Visual Showcase Components
================================================================================
Three 100% PowerPoint-native, DeckTheme-aware showcase layouts built on top of
`ooxml_visual_kit` glassmorphism, polygon Bezier clipping, editorial grids, and
multi-plane z-order interleaving:

  1. render_glassmorphism_showcase_slide() — True backdrop-blurred frosted glass
     cards (`add_glass_card`) over atmospheric fluid/glow backgrounds.
  2. render_geometric_collage_slide()      — Regular polygon picture mosaic
     (`polygon_commands` + `add_bezier_picture`) in `triangle_x` or `hex_cluster`.
  3. render_magazine_interleave_slide()    — Swiss 12x6 grid + bold color block +
     3-plane typography/cutout depth interleaving (`hollow=True` front stroke).
"""

import math
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_visual_kit import (  # noqa: E402
    add_bezier_picture,
    add_editorial_grid,
    add_glass_card,
    add_gradient_scrim,
    add_picture_cover,
    add_picture_fit,
    add_radial_glow,
    add_styled_textbox,
    measure_text_box,
    place_shape_zorder,
    polygon_commands,
    set_line_style,
    set_radial_gradient_fill,
    set_shape_alpha,
    set_soft_edge,
)
from .deck_theme import (  # noqa: E402
    CULTURAL_XUAN_WARM,
    KEYNOTE_OBSIDIAN,
    DeckTheme,
    resolve_theme_value,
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


def _add_hairline(slide, x: float, y: float, w: float, color: str, alpha_pct: float = 35.0,
                  name: str = "HairlineRule"):
    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.008))
    rule.name = name
    rule.fill.solid()
    rule.fill.fore_color.rgb = _rgb(color)
    set_shape_alpha(rule, alpha_pct)
    set_line_style(rule, None)
    rule.shadow.inherit = False
    return rule


def _fit_text(slide, name: str, x: float, y: float, w: float, max_h: float, text: str,
              *, ea_font: str, latin_font: str, size_pt: float, color: str,
              bold: bool = False, line_spacing: float = 1.24, align=PP_ALIGN.LEFT,
              tracking_pt: float = 0.0, min_size_pt: Optional[float] = None) -> float:
    size = float(size_pt)
    lines = text.splitlines() or [""]
    while True:
        paras = [[{"text": line, "ea_font": ea_font, "latin_font": latin_font,
                   "size_pt": size, "color": color, "bold": bold, "tracking_pt": tracking_pt}]
                 for line in lines]
        fit = measure_text_box(paras, w=w, h=max_h, line_spacing=line_spacing)
        if not fit["overflow"]:
            h = min(max_h, fit["required_height_in"] + 0.06)
            add_styled_textbox(slide, x, y, w, h, paras, align=align,
                               line_spacing=line_spacing, name=name)
            return h
        if min_size_pt is None or size <= min_size_pt:
            raise ValueError(f"{name} exceeds its bounding box ({w:.2f}\" x {max_h:.2f}\"). Shorten copy.")
        size = max(min_size_pt, size - 0.5)


# ==============================================================================
# 1. GLASSMORPHISM SHOWCASE — Backdrop-Blurred Frosted Glass Cards
# ==============================================================================

def _render_glass_card_contents(
    slide, x: float, y: float, w: float, h: float, card: Dict[str, Any], idx: int,
    *, t: DeckTheme, accent_col: str, fg_main: str, fg_sub: str, rule_col: str, rule_alpha: float,
):
    pad_x = 0.42
    inner_w = w - 2.0 * pad_x
    cy = y + 0.36
    prefix = f"GlassCard{idx + 1}"

    kicker = str(card.get("kicker", "")).strip()
    if kicker:
        kh = _fit_text(
            slide, f"{prefix}Kicker", x + pad_x, cy, inner_w, 0.28, kicker,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.0,
            color=accent_col, bold=True, line_spacing=1.05, tracking_pt=2.2,
        )
        cy += kh + 0.14

    metric = str(card.get("metric", "")).strip()
    metric_label = str(card.get("metric_label", "")).strip()
    if metric:
        mh = _fit_text(
            slide, f"{prefix}Metric", x + pad_x, cy, inner_w, 0.96, metric,
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=46.0 if w < 6.2 else 54.0,
            color=fg_main, bold=True, line_spacing=1.02, min_size_pt=34.0,
        )
        cy += mh + 0.04
        if metric_label:
            mlh = _fit_text(
                slide, f"{prefix}MetricLabel", x + pad_x, cy, inner_w, 0.34, metric_label,
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=12.5,
                color=fg_sub, line_spacing=1.18, min_size_pt=11.0,
            )
            cy += mlh + 0.18
        else:
            cy += 0.14

    _add_hairline(slide, x + pad_x, cy, inner_w, rule_col, alpha_pct=rule_alpha, name=f"{prefix}Rule")
    cy += 0.22

    card_title = str(card.get("title", "")).strip()
    if card_title:
        th = _fit_text(
            slide, f"{prefix}Title", x + pad_x, cy, inner_w, 0.62, card_title,
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=19.0,
            color=fg_main, bold=True, line_spacing=1.20, min_size_pt=15.0,
        )
        cy += th + 0.14

    body = str(card.get("body", "")).strip()
    if body:
        avail_body_h = max(0.40, (y + h - 0.34) - cy)
        bh = _fit_text(
            slide, f"{prefix}Body", x + pad_x, cy, inner_w, avail_body_h, body,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.0,
            color=fg_sub, line_spacing=1.42, min_size_pt=11.5,
        )
        cy += bh + 0.16

    items = card.get("items", ())
    if isinstance(items, str):
        items = tuple(line.strip() for line in items.splitlines() if line.strip())
    if items:
        dot_d = 0.06
        for j, item in enumerate(items, 1):
            avail_h = (y + h - 0.30) - cy
            if avail_h < 0.26:
                break
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(x + pad_x), Inches(cy + 0.085), Inches(dot_d), Inches(dot_d)
            )
            dot.name = f"{prefix}Dot{j}"
            dot.fill.solid()
            dot.fill.fore_color.rgb = _rgb(accent_col)
            set_line_style(dot, None)
            dot.shadow.inherit = False
            ih = _fit_text(
                slide, f"{prefix}Item{j}", x + pad_x + 0.18, cy, inner_w - 0.18, avail_h, str(item),
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.0,
                color=fg_main, line_spacing=1.28, min_size_pt=11.5,
            )
            cy += ih + 0.12


def render_glassmorphism_showcase_slide(
    slide,
    *,
    title: str,
    eyebrow: str = "",
    subtitle: str = "",
    cards: Sequence[Dict[str, Any]],
    bg_image_path: Optional[str] = None,
    layout: str = "auto",
    blur_radius: float = 22.0,
    tint_alpha_pct: Optional[float] = None,
    border_alpha_pct: Optional[float] = None,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """
    Render a backdrop-blurred frosted glassmorphism showcase slide.
    Supports 1 hero card (`split_hero`) or 2 side-by-side glass cards (`dual_cards`).
    """
    cards = tuple(cards)
    if not 1 <= len(cards) <= 2:
        raise ValueError("Provide 1 or 2 cards for glassmorphism showcase")
    if layout not in {"auto", "split_hero", "dual_cards"}:
        raise ValueError(f"Unknown layout {layout!r}; use 'auto', 'split_hero', or 'dual_cards'")

    t = theme or KEYNOTE_OBSIDIAN
    chosen = ("split_hero" if len(cards) == 1 else "dual_cards") if layout == "auto" else layout
    if chosen == "split_hero" and len(cards) == 2:
        # Stack two cards compactly in split_hero or fall back to dual_cards if desired;
        # keep split_hero focused on 1-2 cards cleanly.
        pass

    if bg_image_path is not None:
        add_picture_cover(slide, str(bg_image_path), 0, 0, W, H, focal_x=0.5, focal_y=0.5, name="GlassBackdropPhoto")
        # Gentle directional scrim behind text region so foreground typography stays razor-sharp
        if chosen == "split_hero":
            add_gradient_scrim(
                slide, 0, 0, W * 0.56, H,
                stops=[(0, t.bg_primary, 78.0), (55, t.bg_primary, 48.0), (100, t.bg_primary, 0.0)],
                angle_deg=0.0,
            )
        else:
            add_gradient_scrim(
                slide, 0, 0, W, 2.55,
                stops=[(0, t.bg_primary, 74.0), (62, t.bg_primary, 42.0), (100, t.bg_primary, 0.0)],
                angle_deg=90.0,
            )
        slide.shapes[-1].name = "GlassReadabilityScrim"
    else:
        add_gradient_scrim(
            slide, 0, 0, W, H,
            stops=[(0, t.bg_primary, 100.0), (55, t.bg_secondary, 100.0), (100, t.bg_primary, 100.0)],
            angle_deg=135.0,
        )
        slide.shapes[-1].name = "GlassBackdropGrad"
        add_radial_glow(slide, cx=9.6, cy=2.4, diameter=6.2, core_hex=t.accent,
                        edge_hex=t.bg_primary, alpha_core=36.0 if t.dark_mode else 24.0, name="GlassOrb1")
        add_radial_glow(slide, cx=4.2, cy=5.8, diameter=5.4, core_hex=t.accent_secondary,
                        edge_hex=t.bg_primary, alpha_core=28.0 if t.dark_mode else 20.0, name="GlassOrb2")

    fg_main = t.text_primary
    fg_sub = "E2E8F0" if t.dark_mode else t.text_secondary
    accent_col = "7DD3FC" if t.dark_mode else t.accent
    tint_hex = "0F172A" if t.dark_mode else "FFFFFF"
    _tint_alpha = tint_alpha_pct if tint_alpha_pct is not None else (30.0 if t.dark_mode else 58.0)
    border_hex = "FFFFFF" if t.dark_mode else t.border
    _border_alpha = border_alpha_pct if border_alpha_pct is not None else (48.0 if t.dark_mode else 82.0)
    rule_col = "FFFFFF" if t.dark_mode else t.border
    rule_alpha = 26.0 if t.dark_mode else 70.0

    if chosen == "split_hero":
        # Left editorial anchor
        lx, lw = 0.72, 4.75
        cy = 1.65 if len(cards) == 1 else 1.45
        if eyebrow:
            cy += _fit_text(
                slide, "GlassEyebrow", lx, cy, lw, 0.30, eyebrow,
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
                color=accent_col, bold=True, line_spacing=1.08, tracking_pt=2.4,
            ) + 0.16
        cy += _fit_text(
            slide, "GlassTitle", lx, cy, lw, 1.85, title,
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=38.0,
            color=fg_main, bold=True, line_spacing=1.18, min_size_pt=28.0,
        ) + 0.24
        if subtitle:
            _fit_text(
                slide, "GlassSubtitle", lx, cy, lw, 2.20, subtitle,
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=14.0,
                color=fg_sub, line_spacing=1.48, min_size_pt=12.0,
            )

        # Right hero glass card(s)
        rx, rw = 5.88, 6.75
        if len(cards) == 1:
            boxes = [(rx, 1.05, rw, 5.40)]
        else:
            boxes = [(rx, 0.85, rw, 2.75), (rx, 3.88, rw, 2.75)]
    else:
        # Dual cards layout: compact top editorial header + 2 large side-by-side glass cards
        cy = 0.48
        if eyebrow:
            cy += _fit_text(
                slide, "GlassEyebrow", 0.72, cy, 11.88, 0.28, eyebrow,
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
                color=accent_col, bold=True, line_spacing=1.08, tracking_pt=2.4,
            ) + 0.10
        cy += _fit_text(
            slide, "GlassTitle", 0.72, cy, 11.88, 0.90, title,
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=30.0,
            color=fg_main, bold=True, line_spacing=1.15, min_size_pt=24.0,
        ) + 0.10
        if subtitle:
            cy += _fit_text(
                slide, "GlassSubtitle", 0.72, cy, 10.60, 0.56, subtitle,
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.5,
                color=fg_sub, line_spacing=1.35, min_size_pt=11.5,
            ) + 0.18
        card_y = max(2.05, cy + 0.10)
        card_h = min(4.78, 6.92 - card_y)
        gap = 0.44
        card_w = (W - 1.44 - gap) / 2.0
        if len(cards) == 1:
            boxes = [(0.72, card_y, W - 1.44, card_h)]
        else:
            boxes = [(0.72, card_y, card_w, card_h), (0.72 + card_w + gap, card_y, card_w, card_h)]

    for idx, (card, (bx, by, bw, bh)) in enumerate(zip(cards, boxes)):
        add_glass_card(
            slide, bx, by, bw, bh,
            bg_image_path=bg_image_path, slide_w=W, slide_h=H,
            blur_radius=blur_radius, tint_hex=tint_hex, tint_alpha_pct=_tint_alpha,
            border_hex=border_hex, border_alpha_pct=_border_alpha, border_pt=1.0,
            corner_radius=0.055, shadow=True, noise_strength=3,
            name=f"GlassCard{idx + 1}",
        )
        _render_glass_card_contents(
            slide, bx, by, bw, bh, card, idx,
            t=t, accent_col=accent_col, fg_main=fg_main, fg_sub=fg_sub,
            rule_col=rule_col, rule_alpha=rule_alpha,
        )

    return {"layout": chosen, "card_count": len(cards), "photo_backed": bg_image_path is not None}


# ==============================================================================
# 2. GEOMETRIC COLLAGE — Polygon Picture Mosaic (Triangle-X / Hex Cluster)
# ==============================================================================

def _triangle_x_specs(stage_x: float, stage_y: float, stage_w: float, stage_h: float):
    """Build 13 staggered triangles forming an architectural X / hourglass matrix."""
    tw, th = 2.02, 1.75
    step_x, step_y = 1.12, 1.89
    total_w = 4 * step_x + tw
    total_h = 2 * step_y + th
    x0 = stage_x + (stage_w - total_w) / 2.0
    y0 = stage_y + (stage_h - total_h) / 2.0

    up_cmds = polygon_commands(vertices=[(0.5, 0.0), (1.0, 1.0), (0.0, 1.0)])
    dn_cmds = polygon_commands(vertices=[(0.0, 0.0), (1.0, 0.0), (0.5, 1.0)])

    # Row 0: cols 0..4; Row 1: pinched waist cols 1..3; Row 2: cols 0..4
    layout = (
        (0, 0, False), (0, 1, True), (0, 2, False), (0, 3, True), (0, 4, False),
        (1, 1, False), (1, 2, True), (1, 3, False),
        (2, 0, True), (2, 1, False), (2, 2, True), (2, 3, False), (2, 4, True),
    )
    specs = []
    for r, c, is_up in layout:
        specs.append((x0 + c * step_x, y0 + r * step_y, tw, th, up_cmds if is_up else dn_cmds))
    return specs


def _hex_cluster_specs(stage_x: float, stage_y: float, stage_w: float, stage_h: float):
    """Build 10 regular pointy-top hexagons arranged in a 3-4-3 honeycomb cluster."""
    size = 1.88
    gap = 0.13
    dx = 0.8660254 * size + gap
    dy = 0.75 * size + gap * 0.8660254
    hex_w = 0.8660254 * size
    total_w = 3 * dx + size
    total_h = 2 * dy + size
    x0 = stage_x + (stage_w - total_w) / 2.0 - (size - hex_w) * 0.10
    y0 = stage_y + (stage_h - total_h) / 2.0
    cmds = polygon_commands(6, rotation_deg=0.0)

    specs = []
    for row_idx, (count, offset) in enumerate(((3, 0.5 * dx), (4, 0.0), (3, 0.5 * dx))):
        for col_idx in range(count):
            specs.append((x0 + offset + col_idx * dx, y0 + row_idx * dy, size, size, cmds))
    return specs


def render_geometric_collage_slide(
    slide,
    *,
    images: Sequence[str],
    title: str,
    eyebrow: str = "",
    body: str = "",
    metric_value: str = "",
    metric_label: str = "",
    pattern: str = "triangle_x",
    stroke_color: Optional[str] = None,
    stroke_pt: float = 0.9,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """
    Render a modern geometric photo collage slide (`triangle_x` or `hex_cluster`)
    using `polygon_commands()` + `add_bezier_picture()`. Every tile is an independent
    editable `<a:custGeom>` + `<a:blipFill>` shape.
    """
    images = [str(p) for p in images]
    if not images:
        raise ValueError("Provide at least one image path for render_geometric_collage_slide")
    if pattern not in {"triangle_x", "hex_cluster"}:
        raise ValueError(f"Unknown pattern {pattern!r}; use 'triangle_x' or 'hex_cluster'")

    t = theme or CULTURAL_XUAN_WARM
    add_gradient_scrim(
        slide, 0, 0, W, H,
        stops=[(0, t.bg_primary, 100.0), (100, t.bg_secondary, 100.0)],
        angle_deg=140.0,
    )
    slide.shapes[-1].name = "CollageBackground"

    # Left minimal editorial column
    lx, lw = 0.72, 4.35
    cy = 1.25
    if eyebrow:
        cy += _fit_text(
            slide, "CollageEyebrow", lx, cy, lw, 0.28, eyebrow,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
            color=t.accent, bold=True, line_spacing=1.08, tracking_pt=2.4,
        ) + 0.16

    cy += _fit_text(
        slide, "CollageTitle", lx, cy, lw, 1.85, title,
        ea_font=t.title_font, latin_font=t.latin_font, size_pt=34.0,
        color=t.text_primary, bold=True, line_spacing=1.18, min_size_pt=26.0,
    ) + 0.24

    if body:
        cy += _fit_text(
            slide, "CollageBody", lx, cy, lw, 1.95, body,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=13.5,
            color=t.text_secondary, line_spacing=1.48, min_size_pt=11.5,
        ) + 0.34

    if metric_value:
        my = max(cy + 0.08, 4.88)
        _add_hairline(slide, lx, my, lw * 0.78, t.border, alpha_pct=75.0, name="CollageMetricRule")
        my += 0.24
        mh = _fit_text(
            slide, "CollageMetricValue", lx, my, lw, 0.85, metric_value,
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=42.0,
            color=t.accent, bold=True, line_spacing=1.05, min_size_pt=30.0,
        )
        if metric_label:
            _fit_text(
                slide, "CollageMetricLabel", lx, my + mh + 0.06, lw, 0.36, metric_label,
                ea_font=t.body_font, latin_font=t.latin_font, size_pt=12.5,
                color=t.text_secondary, line_spacing=1.22, min_size_pt=11.0,
            )

    # Right geometric picture cluster
    stage_x, stage_y, stage_w, stage_h = 5.42, 0.62, 7.22, 6.26
    specs = (
        _triangle_x_specs(stage_x, stage_y, stage_w, stage_h)
        if pattern == "triangle_x"
        else _hex_cluster_specs(stage_x, stage_y, stage_w, stage_h)
    )
    tile_stroke = stroke_color if stroke_color is not None else t.bg_primary
    # Varied focal crops across tiles so even a single hero photograph forms a rich mosaic
    focal_presets = (
        (0.24, 0.32, 1.55), (0.50, 0.30, 1.45), (0.76, 0.36, 1.50),
        (0.32, 0.56, 1.40), (0.55, 0.50, 1.35), (0.78, 0.62, 1.55),
        (0.22, 0.72, 1.50), (0.48, 0.74, 1.45), (0.74, 0.76, 1.50),
        (0.38, 0.42, 1.60), (0.64, 0.44, 1.60), (0.44, 0.62, 1.50),
        (0.68, 0.52, 1.45),
    )

    tile_names: List[str] = []
    for idx, (tx, ty, tw, th, cmds) in enumerate(specs):
        img = images[idx % len(images)]
        fx, fy, zm = focal_presets[idx % len(focal_presets)]
        # If caller supplied multiple distinct photos, lower zoom slightly so each photo shines
        if len(images) >= 3:
            zm = max(1.12, zm - 0.25)
        name = f"CollageTile_{idx + 1:02}"
        add_bezier_picture(
            slide, img, tx, ty, tw, th, cmds,
            stroke=tile_stroke, stroke_pt=stroke_pt, stroke_alpha=90.0,
            focal_x=fx, focal_y=fy, zoom=zm,
            shadow={"blur_pt": 10.0, "dist_pt": 3.0, "alpha_pct": 14.0 if not t.dark_mode else 32.0},
            name=name,
        )
        tile_names.append(name)

    return {"pattern": pattern, "tile_count": len(tile_names), "tiles": tile_names}


# ==============================================================================
# 3. MAGAZINE INTERLEAVE — Swiss Grid + Oversized Type + Foreground Cutout
# ==============================================================================

def render_magazine_interleave_slide(
    slide,
    *,
    cutout_path: str,
    back_text: str,
    front_text: str,
    eyebrow: str = "",
    subtitle: str = "",
    caption: str = "",
    issue_tag: str = "",
    canvas_bg: Optional[str] = None,
    block_color: Optional[str] = None,
    grid_color: Optional[str] = None,
    back_text_color: Optional[str] = None,
    front_stroke_color: Optional[str] = None,
    back_size_pt: float = 152.0,
    front_size_pt: float = 144.0,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """
    Build a Swiss-grid magazine cover with true 3-plane depth interleaving:
      Plane 1 (Back)  : Contrasting color-block Swiss grid + giant solid display type
      Plane 2 (Middle): Transparent foreground cutout overlapping Plane 1
      Plane 3 (Front) : Offset hollow-stroked display type (`style_run(hollow=True)`)
    """
    t = theme or CULTURAL_XUAN_WARM
    _canvas = (canvas_bg or ("111317" if t.dark_mode else "F4EFE6")).lstrip("#").upper()
    _block = (block_color or ("D9381E" if not t.dark_mode else "1D4ED8")).lstrip("#").upper()
    _fg_dark = "14161A" if not t.dark_mode else "F8FAFC"
    _fg_muted = "4B4843" if not t.dark_mode else "CBD5E1"
    _grid_col = (grid_color or ("14161A" if not t.dark_mode else "FFFFFF")).lstrip("#").upper()
    _back_col = (back_text_color or ("FFFFFF" if not t.dark_mode else "38BDF8")).lstrip("#").upper()
    _front_stroke = (front_stroke_color or ("FFFFFF" if not t.dark_mode else "F8FAFC")).lstrip("#").upper()

    # 1. Base canvas + bold Swiss asymmetric color block (cols 5..12, full bleed right)
    base = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(W), Inches(H))
    base.name = "SwissCanvas"
    base.fill.solid()
    base.fill.fore_color.rgb = _rgb(_canvas)
    set_line_style(base, None)
    base.shadow.inherit = False

    # Right color-blocked field aligned to 12-column Swiss grid (left margin 0.55, grid width 12.233)
    grid_mx, grid_my = 0.55, 0.45
    col_w = (W - 2 * grid_mx) / 12.0
    block_x = grid_mx + 4.0 * col_w
    block = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(block_x), Inches(0), Inches(W - block_x), Inches(H))
    block.name = "SwissColorBlock"
    block.fill.solid()
    block.fill.fore_color.rgb = _rgb(_block)
    set_line_style(block, None)
    block.shadow.inherit = False

    # Secondary subtle dark strip in bottom-right grid cell for editorial index rhythm
    sub_block_w = 3.0 * col_w
    sub_block_h = (H - 2 * grid_my) / 6.0
    sub_block = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(grid_mx + 9.0 * col_w), Inches(grid_my + 5.0 * sub_block_h),
        Inches(sub_block_w), Inches(sub_block_h),
    )
    sub_block.name = "SwissCornerBlock"
    sub_block.fill.solid()
    sub_block.fill.fore_color.rgb = _rgb("14161A")
    set_line_style(sub_block, None)
    sub_block.shadow.inherit = False

    # 2. 12x6 Swiss Editorial Grid
    add_editorial_grid(
        slide, cols=12, rows=6, margin_x=grid_mx, margin_y=grid_my,
        color=_grid_col, alpha_pct=13.0, width_pt=0.5, name_prefix="SwissGrid",
    )

    # 3. Foreground Cutout Anchor (Middle Plane)
    cutout_pic, (px, py, pw, ph) = add_picture_fit(
        slide, str(cutout_path),
        box_x=3.85, box_y=0.58, box_w=7.10, box_h=6.35,
        anchor_x=0.5, anchor_y=0.5,
    )
    cutout_pic.name = "MagazineCutoutSubject"

    # Grounded ambient shadow strictly BEHIND cutout
    cast = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(px + pw * 0.14), Inches(py + ph * 0.84), Inches(pw * 0.72), Inches(0.68)
    )
    cast.name = "MagazineCutoutShadow"
    set_radial_gradient_fill(cast, [(0, "000000", 56.0), (65, "000000", 22.0), (100, "000000", 0.0)])
    set_line_style(cast, None)
    set_soft_edge(cast, radius_pt=16.0)
    place_shape_zorder(cast, cutout_pic, "behind")

    # 4. Giant Solid Back Display Typography (Plane 1 — strictly BEHIND cutout)
    back_tb = add_styled_textbox(
        slide, grid_mx + 0.12, 0.92, W - 2 * grid_mx, 2.75,
        [[{"text": back_text, "ea_font": t.title_font, "latin_font": "Arial Black",
           "size_pt": back_size_pt, "color": _back_col, "bold": True, "tracking_pt": -2.0}]],
        align=PP_ALIGN.RIGHT, line_spacing=0.95, name="MagazineBackDisplay",
    )
    place_shape_zorder(back_tb, cutout_pic, "behind")

    # 5. Offset Hollow-Stroked Front Display Typography (Plane 3 — strictly IN FRONT OF cutout)
    front_tb = add_styled_textbox(
        slide, grid_mx + 1.95, 4.15, W - 2 * grid_mx - 1.95, 2.55,
        [[{"text": front_text, "ea_font": t.title_font, "latin_font": "Arial Black",
           "size_pt": front_size_pt, "hollow": True, "stroke_color": _front_stroke,
           "stroke_pt": 2.8, "stroke_alpha": 96.0, "bold": True, "tracking_pt": -1.5}]],
        align=PP_ALIGN.RIGHT, line_spacing=0.95, name="MagazineFrontHollowDisplay",
    )
    place_shape_zorder(front_tb, cutout_pic, "in_front")

    # 6. Swiss Grid-Aligned Editorial Metadata (Left open zone, clear of cutout)
    left_w = 3.60 * col_w
    if eyebrow:
        _fit_text(
            slide, "MagazineEyebrow", grid_mx + 0.16, grid_my + 0.22, left_w, 0.34, eyebrow,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=10.5,
            color=_block if not t.dark_mode else t.accent, bold=True, line_spacing=1.08, tracking_pt=2.2,
        )

    sub_y = grid_my + 4.02 * sub_block_h
    if subtitle:
        sh = _fit_text(
            slide, "MagazineSubtitle", grid_mx + 0.16, sub_y, left_w, 1.05, subtitle,
            ea_font=t.title_font, latin_font=t.latin_font, size_pt=22.0,
            color=_fg_dark, bold=True, line_spacing=1.20, min_size_pt=17.0,
        )
        sub_y += sh + 0.14
    if caption:
        _fit_text(
            slide, "MagazineCaption", grid_mx + 0.16, sub_y, left_w, 1.25, caption,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=12.0,
            color=_fg_muted, line_spacing=1.42, min_size_pt=10.5,
        )

    if issue_tag:
        _fit_text(
            slide, "MagazineIssueTag", grid_mx + 9.18 * col_w, grid_my + 5.28 * sub_block_h,
            sub_block_w - 0.36, 0.45, issue_tag,
            ea_font=t.body_font, latin_font=t.latin_font, size_pt=11.0,
            color="FFFFFF", bold=True, line_spacing=1.08, align=PP_ALIGN.CENTER, tracking_pt=1.8,
        )

    return {
        "cutout_shape": cutout_pic.name,
        "back_text_shape": back_tb.name,
        "front_text_shape": front_tb.name,
        "grid_lines": 20,
    }
