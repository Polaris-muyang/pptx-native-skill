"""
product_hero_studio.py — Reusable Editable Dark-Studio Product Hero Compositing Component
=========================================================================================
Turns a single static product image into a layered, fully editable PowerPoint studio hero
composition with controlled radial backlighting, subtle floor reflection, grounded contact
shadows, and a restrained circular focal accent overlapped by the product foreground.

Every layer is an independent native PowerPoint object with a semantic name so designers
can fine-tune brightness, color, ring radius, shadow depth, or swap the product image
directly inside PowerPoint (Selection Pane / Format Shape).
"""

import sys
from pathlib import Path
from typing import Dict, Optional, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_visual_kit import (  # noqa: E402
    add_gradient_scrim,
    add_picture_fit,
    add_radial_glow,
    add_styled_textbox,
    measure_text_box,
    set_line_style,
    set_radial_gradient_fill,
    set_shape_alpha,
    set_shape_shadow,
    set_soft_edge,
)
from .deck_theme import DeckTheme, KEYNOTE_OBSIDIAN, resolve_theme_value  # noqa: E402

W = 13.333
H = 7.5
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_solid_alpha_fill(shape, hex_color: str, alpha_pct: float = 100.0) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(hex_color)
    if alpha_pct < 100.0:
        set_shape_alpha(shape, alpha_pct)


def render_baseline_product_cover(
    slide,
    image_path: str,
    title: str,
    subtitle: str,
    eyebrow: str = "BEFORE · BASELINE COVER",
    product_box: Tuple[float, float, float, float] = (4.82, 0.58, 8.26, 6.17),
    theme: Optional[DeckTheme] = None,
) -> Dict:
    """
    Render a clean, unembellished baseline product cover for fair before/after comparison.
    Uses identical title, subtitle, and product placement/scale as `render_studio_product_hero()`.
    """
    t = theme or KEYNOTE_OBSIDIAN
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, t.bg_primary, 100), (100, t.bg_secondary, 100)],
        angle_deg=135,
    )

    bx, by, bw, bh = product_box
    pic, (px, py, pw, ph) = add_picture_fit(
        slide, image_path, box_x=bx, box_y=by, box_w=bw, box_h=bh, anchor_x=0.5, anchor_y=0.5
    )
    pic.name = "BaselineProductImage"
    # Clean subtle 1pt framing border so the unmodified static image boundary is neat
    set_line_style(pic, color=t.border, width_pt=1.0, alpha_pct=65.0)

    # Identical left typography block
    left_x, left_w = 0.84, 4.95
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left_x), Inches(2.22), Inches(0.56), Inches(0.045)
    )
    bar.name = "BaselineAccentBar"
    _set_solid_alpha_fill(bar, t.text_secondary, alpha_pct=85.0)
    set_line_style(bar, None)
    bar.shadow.inherit = False

    add_styled_textbox(
        slide, left_x, 2.46, left_w, 0.30,
        [[{"text": eyebrow, "ea_font": t.body_font, "latin_font": t.latin_font,
           "size_pt": 10.5, "bold": True, "color": t.text_secondary, "tracking_pt": 2.6}]],
        name="BaselineEyebrow",
    )

    t_paras = [[{"text": title, "ea_font": t.title_font, "latin_font": t.latin_font,
                 "size_pt": 42.0, "bold": True, "color": t.text_primary}]]
    m_t = measure_text_box(t_paras, w=left_w, line_spacing=1.18)
    t_h = max(0.84, m_t["required_height_in"] + 0.12)
    add_styled_textbox(
        slide, left_x, 2.88, left_w, t_h,
        t_paras, line_spacing=1.18, name="BaselineTitle",
    )

    sub_y = 2.88 + t_h + 0.16
    s_paras = [[{"text": subtitle, "ea_font": t.body_font, "latin_font": t.latin_font,
                 "size_pt": 18.0, "color": "CBD5E1"}]]
    m_s = measure_text_box(s_paras, w=left_w, line_spacing=1.45)
    s_h = max(0.46, m_s["required_height_in"] + 0.08)
    add_styled_textbox(
        slide, left_x, sub_y, left_w, s_h,
        s_paras, line_spacing=1.45, name="BaselineSubtitle",
    )

    return {"product_rect": (round(px, 3), round(py, 3), round(pw, 3), round(ph, 3))}


def render_studio_product_hero(
    slide,
    image_path: str,
    title: str,
    subtitle: str,
    eyebrow: str = "AFTER · STUDIO HERO COMPOSITE",
    product_box: Tuple[float, float, float, float] = (4.82, 0.58, 8.26, 6.17),
    focal_point: Tuple[float, float] = (0.358, 0.525),
    focal_ring_diameter: float = 3.72,
    shadow_y_norm: float = 0.785,
    accent_color: Optional[str] = None,
    backlight_deep_color: str = "0284C7",
    backlight_core_color: str = "38BDF8",
    backlight_strength: float = 1.0,
    warm_rim_color: Optional[str] = None,
    warm_rim_deep_color: str = "C2410C",
    rim_edge_x_norm: float = 0.800,
    rim_edge_y_span: Tuple[float, float] = (0.26, 0.74),
    apply_picture_soft_edge_pt: Optional[float] = None,
    theme: Optional[DeckTheme] = None,
) -> Dict:
    """
    Build an 8-layer editable dark-studio product hero composition around a static product image.

    Stacking order (back -> front, all independent PowerPoint objects):
      1. StudioBackdrop          — Deep obsidian gradient cyclorama keeping left text high-contrast
      2. StudioFloorPlane        — Subtle dark horizon floor plane
      3. StudioFloorLightPool    — Soft blue-cyan floor reflection pool beneath product
      4. BacklightOuterHalo      — Controlled wide cerulean radial studio backlight
      5. BacklightCyanCore       — Focused cyan rim backlight pulling attention to focal area
      6. LensFocalRingHalo       — Soft optical bloom ring behind product focal point
      7. LensFocalRingMain       — Restrained thin gradient circular focal accent (partially
                                   overlapped by foreground product for clear 3D depth)
      8. CameraCastShadow / CameraContactShadow — Dual-layer grounded studio shadows
      9. HeroProductImage        — Foreground product image (transparent PNG cutout recommended
                                   for true silhouette overlap; falls back cleanly with soft edge)
     10. LensSpecularGlint       — Subtle low-alpha foreground optical highlight
     11. Left Editorial Text     — Independent editable AccentBar, Eyebrow, Title, Subtitle
    """
    t = theme or KEYNOTE_OBSIDIAN
    _accent = resolve_theme_value(accent_color, t, "accent", "38BDF8")

    # Compute exact product placement first (identical geometry to baseline cover)
    bx, by, bw, bh = product_box
    from PIL import Image
    with Image.open(image_path) as im:
        iw, ih = im.size
    ar = iw / float(ih)
    if ar > bw / bh:
        pw, ph = bw, bw / ar
    else:
        ph, pw = bh, bh * ar
    px = bx + (bw - pw) * 0.5
    py = by + (bh - ph) * 0.5

    # Exact focal center (e.g. optical lens center) & product center in slide inches
    fx_n, fy_n = focal_point
    focal_cx = px + fx_n * pw
    focal_cy = py + fy_n * ph
    prod_cx = px + 0.52 * pw
    prod_cy = py + 0.50 * ph
    floor_y = py + shadow_y_norm * ph

    # ------------------------------------------------------------------
    # Layer 1: Deep Dark Studio Cyclorama Backdrop
    # ------------------------------------------------------------------
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, "030710", 100), (50, "060C18", 100), (100, "0B1526", 100)],
        angle_deg=135,
    )
    slide.shapes[-1].name = "StudioBackdrop"

    # ------------------------------------------------------------------
    # Layer 2 & 3: Subtle Studio Floor Plane & Soft Floor Light Bounce
    # ------------------------------------------------------------------
    floor_top = floor_y - 0.65
    add_gradient_scrim(
        slide, 0.0, floor_top, W, H - floor_top,
        stops=[(0, "0B172B", 0), (24, "10223D", 56), (55, "0A1526", 86), (100, "03060E", 100)],
        angle_deg=90,
    )
    slide.shapes[-1].name = "StudioFloorPlane"

    # Soft cyan-slate floor illumination pool spanning under lens & camera body
    pool_w, pool_h = 7.80, 1.85
    pool_x = prod_cx - pool_w * 0.50
    pool_y = floor_y - 0.36
    floor_pool = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(pool_x), Inches(pool_y), Inches(pool_w), Inches(pool_h)
    )
    floor_pool.name = "StudioFloorLightPool"
    set_radial_gradient_fill(
        floor_pool,
        stops=[
            (0, backlight_core_color, min(42.0, 26.0 * backlight_strength)),
            (46, backlight_deep_color, min(22.0, 13.0 * backlight_strength)),
            (100, "07101E", 0.0),
        ],
        center_x=0.40, center_y=0.46,
    )
    set_line_style(floor_pool, None)
    set_soft_edge(floor_pool, radius_pt=38.0)

    # Optional restrained warm floor bounce on the opposite (right) edge of the table
    if warm_rim_color:
        rim_x = px + rim_edge_x_norm * pw
        w_pool_w, w_pool_h = 3.55, 0.96
        w_pool = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(rim_x - w_pool_w * 0.52), Inches(floor_y - 0.22),
            Inches(w_pool_w), Inches(w_pool_h),
        )
        w_pool.name = "WarmFloorRimBounce"
        set_radial_gradient_fill(
            w_pool,
            stops=[
                (0, warm_rim_color, 13.0),
                (52, warm_rim_deep_color, 5.0),
                (100, "07101E", 0.0),
            ],
            center_x=0.52, center_y=0.50,
        )
        set_line_style(w_pool, None)
        set_soft_edge(w_pool, radius_pt=28.0)

    # ------------------------------------------------------------------
    # Layer 4 & 5: Controlled Blue-Cyan Radial Backlight (Depth & Rim Separation)
    # ------------------------------------------------------------------
    add_radial_glow(
        slide,
        cx=prod_cx - 0.28,
        cy=prod_cy - 0.14,
        diameter=8.20 if backlight_strength > 1.05 else 7.90,
        core_hex=backlight_deep_color,
        edge_hex="050B16",
        alpha_core=min(62.0, 36.0 * backlight_strength),
        soft_edge_pt=48.0,
        name="BacklightOuterHalo",
    )
    add_radial_glow(
        slide,
        cx=focal_cx + 0.30,
        cy=focal_cy - 0.14,
        diameter=5.20 if backlight_strength > 1.05 else 4.85,
        core_hex=backlight_core_color,
        edge_hex=backlight_deep_color,
        alpha_core=min(68.0, 42.0 * backlight_strength),
        soft_edge_pt=38.0,
        name="BacklightCyanCore",
    )

    # Optional restrained warm rim light behind the opposite (right) camera edge
    if warm_rim_color:
        rim_x = px + rim_edge_x_norm * pw
        rim_y0 = py + rim_edge_y_span[0] * ph
        rim_y1 = py + rim_edge_y_span[1] * ph
        rim_cy = (rim_y0 + rim_y1) / 2.0
        rim_h = rim_y1 - rim_y0

        # Soft warm ambient rim halo tucked right behind the opposite edge
        add_radial_glow(
            slide,
            cx=rim_x - 0.08,
            cy=rim_cy - 0.06,
            diameter=4.25,
            core_hex="EA580C",
            edge_hex="431407",
            alpha_core=26.0,
            soft_edge_pt=44.0,
            name="WarmRimBackGlow",
        )
        # Tight, restrained sculpted warm amber rim hugging the vertical rear-right bevel
        kicker_w = 0.56
        kicker = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(rim_x - kicker_w * 0.56), Inches(rim_y0 - 0.06),
            Inches(kicker_w), Inches(rim_h + 0.12),
        )
        kicker.name = "WarmRimEdgeKicker"
        set_radial_gradient_fill(
            kicker,
            stops=[
                (0, "FDBA74", 44.0),
                (38, warm_rim_color, 26.0),
                (76, warm_rim_deep_color, 9.0),
                (100, "060C18", 0.0),
            ],
            center_x=0.52, center_y=0.48,
        )
        set_line_style(kicker, None)
        set_soft_edge(kicker, radius_pt=14.0)

    # ------------------------------------------------------------------
    # Layer 6 & 7: Restrained Circular Light Accent Around the Lens (Behind Product!)
    # Camera foreground cleanly overlaps the right/upper-right arc for 3D depth.
    # ------------------------------------------------------------------
    ring_d = focal_ring_diameter
    ring_x = focal_cx - ring_d / 2.0
    ring_y = focal_cy - ring_d / 2.0

    # Soft optical bloom halo behind thin ring
    ring_halo = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(ring_x), Inches(ring_y), Inches(ring_d), Inches(ring_d)
    )
    ring_halo.name = "LensFocalRingHalo"
    ring_halo.fill.background()
    set_line_style(
        ring_halo,
        width_pt=7.5,
        grad_stops=[(0, "7DD3FC", 34.0), (50, backlight_core_color, 22.0), (100, backlight_deep_color, 6.0)],
        grad_angle=25.0,
    )
    set_soft_edge(ring_halo, radius_pt=6.0)

    # Crisp restrained circular optical accent line
    ring_main = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(ring_x), Inches(ring_y), Inches(ring_d), Inches(ring_d)
    )
    ring_main.name = "LensFocalRingMain"
    ring_main.fill.background()
    set_line_style(
        ring_main,
        width_pt=1.85,
        grad_stops=[(0, "BAE6FD", 94.0), (45, backlight_core_color, 82.0), (100, backlight_deep_color, 22.0)],
        grad_angle=25.0,
    )
    set_shape_shadow(
        ring_main, blur_pt=10, dist_pt=0, angle_deg=0, color=backlight_core_color, alpha_pct=48
    )

    # Subtle inner concentric hairline tick ring (very faint, 18% alpha, pure optical precision)
    inner_d = ring_d * 0.88
    ring_inner = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(focal_cx - inner_d / 2.0), Inches(focal_cy - inner_d / 2.0),
        Inches(inner_d), Inches(inner_d),
    )
    ring_inner.name = "LensFocalRingInnerHairline"
    ring_inner.fill.background()
    set_line_style(ring_inner, color="7DD3FC", width_pt=0.65, alpha_pct=20.0, dashed="dash")
    ring_inner.shadow.inherit = False

    # ------------------------------------------------------------------
    # Layer 8: Dual-Layer Grounded Studio Shadow (Cast + Tight Contact Shadow)
    # ------------------------------------------------------------------
    cast_w, cast_h = 5.75, 0.96
    cast_sh = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(prod_cx - cast_w * 0.50), Inches(floor_y - 0.24),
        Inches(cast_w), Inches(cast_h),
    )
    cast_sh.name = "CameraCastShadow"
    set_radial_gradient_fill(
        cast_sh,
        stops=[(0, "010308", 92.0), (58, "020610", 58.0), (100, "020610", 0.0)],
        center_x=0.50, center_y=0.46,
    )
    set_line_style(cast_sh, None)
    set_soft_edge(cast_sh, radius_pt=22.0)

    contact_w, contact_h = 4.65, 0.40
    contact_sh = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(prod_cx - contact_w * 0.49), Inches(floor_y - 0.18),
        Inches(contact_w), Inches(contact_h),
    )
    contact_sh.name = "CameraContactShadow"
    set_radial_gradient_fill(
        contact_sh,
        stops=[(0, "000000", 98.0), (62, "000000", 72.0), (100, "000000", 0.0)],
        center_x=0.50, center_y=0.48,
    )
    set_line_style(contact_sh, None)
    set_soft_edge(contact_sh, radius_pt=10.0)

    # ------------------------------------------------------------------
    # Layer 9: Foreground Hero Product Image (Overlaps Focal Ring & Backlight!)
    # ------------------------------------------------------------------
    pic, (apx, apy, apw, aph) = add_picture_fit(
        slide, image_path, box_x=bx, box_y=by, box_w=bw, box_h=bh, anchor_x=0.5, anchor_y=0.5
    )
    pic.name = "HeroProductImage"
    if apply_picture_soft_edge_pt is not None and apply_picture_soft_edge_pt > 0:
        set_soft_edge(pic, radius_pt=apply_picture_soft_edge_pt)

    # ------------------------------------------------------------------
    # Layer 10: Subtle Foreground Specular Accents (Cool Lens Glint + Optional Warm Edge Kiss)
    # ------------------------------------------------------------------
    add_radial_glow(
        slide,
        cx=focal_cx - 0.06,
        cy=focal_cy - 0.04,
        diameter=1.05,
        core_hex="BAE6FD",
        edge_hex=backlight_core_color,
        alpha_core=10.0,
        soft_edge_pt=14.0,
        name="LensSpecularGlint",
    )
    if warm_rim_color:
        rim_x = px + rim_edge_x_norm * pw
        rim_y0 = py + rim_edge_y_span[0] * ph
        rim_h = (rim_edge_y_span[1] - rim_edge_y_span[0]) * ph
        kiss_w = 0.18
        kiss = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(rim_x - kiss_w * 0.72), Inches(rim_y0 + 0.14),
            Inches(kiss_w), Inches(rim_h - 0.28),
        )
        kiss.name = "WarmRimBevelKiss"
        set_radial_gradient_fill(
            kiss,
            stops=[
                (0, "FDBA74", 20.0),
                (55, warm_rim_color, 10.0),
                (100, warm_rim_deep_color, 0.0),
            ],
            center_x=0.55, center_y=0.48,
        )
        set_line_style(kiss, None)
        set_soft_edge(kiss, radius_pt=6.0)

    # ------------------------------------------------------------------
    # Layer 11: Independent Editable Left Typography (Identical Coordinates & Copy)
    # ------------------------------------------------------------------
    left_x, left_w = 0.84, 4.95
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left_x), Inches(2.22), Inches(0.56), Inches(0.045)
    )
    bar.name = "HeroAccentBar"
    _set_solid_alpha_fill(bar, _accent, alpha_pct=100.0)
    set_line_style(bar, None)
    set_shape_shadow(bar, blur_pt=8, dist_pt=0, angle_deg=0, color=_accent, alpha_pct=55)

    add_styled_textbox(
        slide, left_x, 2.46, left_w, 0.30,
        [[{"text": eyebrow, "ea_font": t.body_font, "latin_font": t.latin_font,
           "size_pt": 10.5, "bold": True, "color": _accent, "tracking_pt": 2.6}]],
        name="HeroEyebrow",
    )

    t_paras = [[{"text": title, "ea_font": t.title_font, "latin_font": t.latin_font,
                 "size_pt": 42.0, "bold": True, "color": "F8FAFC"}]]
    m_t = measure_text_box(t_paras, w=left_w, line_spacing=1.18)
    t_h = max(0.84, m_t["required_height_in"] + 0.12)
    add_styled_textbox(
        slide, left_x, 2.88, left_w, t_h,
        t_paras, line_spacing=1.18, name="HeroTitle",
    )

    sub_y = 2.88 + t_h + 0.16
    s_paras = [[{"text": subtitle, "ea_font": t.body_font, "latin_font": t.latin_font,
                 "size_pt": 18.0, "color": "CBD5E1"}]]
    m_s = measure_text_box(s_paras, w=left_w, line_spacing=1.45)
    s_h = max(0.46, m_s["required_height_in"] + 0.08)
    add_styled_textbox(
        slide, left_x, sub_y, left_w, s_h,
        s_paras, line_spacing=1.45, name="HeroSubtitle",
    )

    return {
        "product_rect": (round(apx, 3), round(apy, 3), round(apw, 3), round(aph, 3)),
        "focal_center": (round(focal_cx, 3), round(focal_cy, 3)),
        "focal_ring_diameter": ring_d,
        "layer_count": len(slide.shapes),
    }
