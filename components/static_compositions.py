"""
static_compositions.py — Three Reusable Static Image Composition Paradigms
==========================================================================
Reusable, theme-aware, 100% PowerPoint-native static image composition layouts built
directly on top of `ooxml_visual_kit` mask, focal-crop, gradient, and z-order primitives:

  1. render_editorial_mask_slide()   — Bold asymmetric Bezier/diagonal picture mask
                                       driving the entire composition with focal-point framing.
  2. render_layered_cutout_slide()   — Transparent cutout breaking out beyond a graphic frame,
                                       with explicit background and foreground shapes for depth.
  3. render_gradient_field_slide()   — Gradient-blended full-bleed photo paired with a bold
                                       directional color field and readable text zone.

All text, graphic shapes, masks, and picture fills remain independently editable and
replaceable in PowerPoint.
"""

import math
import re
import sys
from pathlib import Path
from typing import Any, Dict, Optional, Sequence, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_visual_kit import (  # noqa: E402
    add_bezier_picture,
    add_bezier_shape,
    add_gradient_scrim,
    add_picture_cover,
    add_picture_fit,
    add_radial_glow,
    add_styled_textbox,
    editorial_mask_commands,
    measure_text_box,
    place_shape_zorder,
    set_gradient_fill,
    set_line_style,
    set_radial_gradient_fill,
    set_shape_alpha,
    set_shape_shadow,
    set_soft_edge,
)
from .deck_theme import DeckTheme, KEYNOTE_OBSIDIAN, resolve_theme_value  # noqa: E402

W = 13.333
H = 7.5


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def render_gradient_mask_text_knockout(
    slide,
    *,
    slide_index: int,
    image_path: str,
    knockout_text: str,
    subtitle: str = "",
    body: str = "",
    eyebrow: str = "",
    mask_color: Optional[str] = None,
    mask_box: Tuple[float, float, float, float] = (0.0, 0.0, 13.333, 7.5),
    gradient_direction: str = "left_to_right",
    gradient_angle_deg: Optional[float] = None,
    gradient_stops: Optional[Sequence[Tuple[float, str, float]]] = None,
    title_font: Optional[str] = None,
    title_latin_font: Optional[str] = None,
    title_size_pt: float = 82.0,
    title_box: Optional[Tuple[float, float, float, float]] = None,
    title_align=None,
    focal_x: float = 0.35,
    focal_y: float = 0.5,
    zoom: float = 1.0,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """Build the editable inputs and return the native text-subtraction operation."""
    if not knockout_text.strip() or slide_index < 1 or not math.isfinite(title_size_pt) or title_size_pt <= 0:
        raise ValueError("Supply a one-based slide index, knockout copy, and positive title size")
    directions = {"left_to_right": 0, "right_to_left": 180, "top_to_bottom": 90, "bottom_to_top": 270}
    if gradient_angle_deg is None and gradient_direction not in directions:
        raise ValueError(f"Unknown gradient direction {gradient_direction!r}")
    angle = float(gradient_angle_deg if gradient_angle_deg is not None else directions[gradient_direction])
    if not math.isfinite(angle):
        raise ValueError("gradient_angle_deg must be finite")
    radians = math.radians(angle % 360)
    dx, dy = math.cos(radians), math.sin(radians)
    mask = resolve_theme_value(mask_color, theme, "bg_primary", "FFFFFF").lstrip("#").upper()
    if gradient_stops is not None:
        stops = tuple(gradient_stops)
    elif abs(dx) >= abs(dy):
        stops = ((0, mask, 0.0), (24, mask, 10.0), (46, mask, 94.0), (64, mask, 99.0), (100, mask, 100.0))
    else:
        stops = ((0, mask, 0.0), (22, mask, 10.0), (40, mask, 94.0), (60, mask, 99.0), (100, mask, 100.0))
    if len(stops) < 2 or any(
        not (0 <= pos <= 100 and 0 <= opacity <= 100 and re.fullmatch(r"#?[0-9A-Fa-f]{6}", color))
        for pos, color, opacity in stops
    ) or any(first[0] > second[0] for first, second in zip(stops, stops[1:])):
        raise ValueError("Gradient stops must be ordered and use positions and opacities between 0 and 100")

    mx, my, mw, mh = mask_box
    if not all(math.isfinite(value) for value in mask_box) or min(mw, mh) <= 0:
        raise ValueError("mask_box must have a positive width and height")
    title_font = resolve_theme_value(title_font, theme, "title_font", "Microsoft YaHei")
    title_latin_font = resolve_theme_value(title_latin_font, theme, "latin_font", "Arial Black")
    body_font = resolve_theme_value(None, theme, "body_font", "Microsoft YaHei")
    body_latin = resolve_theme_value(None, theme, "latin_font", "Segoe UI")
    opaque_stop = max(stops, key=lambda stop: stop[2])
    rgb = _rgb(opaque_stop[1])
    light_mask = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2] >= 144
    main = resolve_theme_value(None, theme, "text_primary", "0F172A" if light_mask else "F8FAFC")
    muted = resolve_theme_value(None, theme, "text_secondary", "475569" if light_mask else "CBD5E1")
    accent = resolve_theme_value(None, theme, "accent", muted)

    if title_box is None:
        if opaque_stop[0] < 50:
            dx, dy = -dx, -dy
        if abs(dx) >= abs(dy):
            margin = mw * 0.042
            title_box = (mx + (mw * 0.538 if dx > 0 else margin), my + mh * 0.315,
                         mw * 0.462 - margin, mh * 0.29)
        else:
            title_box = (mx + mw * 0.065, my + mh * (0.17 if dy < 0 else 0.505),
                         mw * 0.87, mh * 0.28)
        automatic_title_box = True
    else:
        automatic_title_box = False
    tx, ty, tw, th = title_box
    if not all(math.isfinite(value) for value in title_box) or min(tw, th) <= 0:
        raise ValueError("title_box must have a positive width and height")
    title_runs = [[{"text": line, "ea_font": title_font, "latin_font": title_latin_font,
                    "size_pt": title_size_pt, "bold": True, "auto_fallback": False}]
                  for line in knockout_text.splitlines()]
    title_fit = measure_text_box(title_runs, tw, th, line_spacing=1.0)
    if title_fit["overflow"]:
        raise ValueError("Knockout title exceeds title_box. Choose a smaller size or a wider box.")
    if automatic_title_box:
        th = min(th, title_fit["required_height_in"] + 0.10)

    add_picture_cover(slide, image_path, 0, 0, W, H, focal_x=focal_x, focal_y=focal_y, zoom=zoom, name="KnockoutBg")
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(mx), Inches(my), Inches(mw), Inches(mh))
    shape.name = "KnockoutSourceMask"
    set_gradient_fill(shape, stops, angle)
    set_line_style(shape, None)
    shape.shadow.inherit = False
    align = PP_ALIGN.LEFT if title_align is None else title_align
    add_styled_textbox(slide, tx, ty, tw, th, title_runs, align=align, line_spacing=1.0, name="KnockoutSourceText")

    def add_copy(text, name, y, size, color, bold=False):
        paragraphs = [[{"text": line, "ea_font": body_font, "latin_font": body_latin,
                        "size_pt": size, "color": color, "bold": bold}] for line in text.splitlines()]
        room = H - 0.40 - y
        fit = measure_text_box(paragraphs, tw, room, line_spacing=1.22)
        if y < 0 or room <= 0 or fit["overflow"]:
            raise ValueError(f"{name} exceeds the space beside the knockout title")
        height = min(room, fit["required_height_in"] + 0.06)
        add_styled_textbox(slide, tx, y, tw, height, paragraphs, align=align,
                           line_spacing=1.22, name=name)
        return height

    if eyebrow:
        add_copy(eyebrow, "KnockoutEyebrow", ty - 0.44, 10.5, accent, bold=True)
    # All-caps Latin/digit titles carry empty WinDescent padding inside th; trim it for subtitle spacing.
    caps_only = all(ch.isascii() and (ch.isupper() or ch.isdigit() or ch.isspace() or ch in "-_./:")
                    for ch in knockout_text)
    descender_trim = (0.28 * title_size_pt / 72.0) if (automatic_title_box and caps_only) else 0.0
    next_y = ty + th - descender_trim + 0.18
    if subtitle:
        next_y += add_copy(subtitle, "KnockoutSubtitle", next_y, 18, main, bold=True) + 0.22
    if body:
        add_copy(body, "KnockoutBody", next_y, 13.0, muted)

    return {
        "op": "gradient_mask_knockout", "slide_index": slide_index, "bg_name": "KnockoutBg",
        "mask_name": "KnockoutSourceMask", "text_name": "KnockoutSourceText",
        "result_name": "GradientKnockoutMask", "gradient_stops": stops, "gradient_angle_deg": angle,
    }


# ==============================================================================
# 1. EDITORIAL MASK — Asymmetric Bezier / Diagonal Picture Mask Composition
# ==============================================================================

def render_editorial_mask_slide(
    slide,
    image_path: str,
    title: str,
    subtitle: str,
    eyebrow: str = "01 · EDITORIAL MASK",
    footnote: str = "非对称曲线蒙版构图  ·  主体与光轴特征完整保留",
    mask_style: str = "bezier_sweep_right",
    mask_box: Tuple[float, float, float, float] = (4.05, 0.0, 9.283, 7.5),
    cut_top: float = 0.28,
    cut_bot: float = 0.02,
    curve_bulge: float = 0.13,
    focal_x: float = 0.51,
    focal_y: float = 0.50,
    zoom: float = 1.12,
    place_x: float = 0.62,
    place_y: float = 0.50,
    accent_color: str = "0284C7",
    accent_secondary: str = "38BDF8",
    theme: Optional[DeckTheme] = None,
) -> Dict:
    """
    Build a high-contrast light editorial slide driven by a bold asymmetric Bezier or
    diagonal picture mask. The photo inside `<a:custGeom><a:blipFill>` is framed using
    `compute_focal_crop()` so important subject features stay cleanly inside the mask cavity.
    """
    t = theme or KEYNOTE_OBSIDIAN
    mx, my, mw, mh = mask_box

    # Bright architectural light canvas (distinct high-key editorial polarity)
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, "F5F8FC", 100), (65, "ECF2F8", 100), (100, "E2EBF4", 100)],
        angle_deg=135,
    )
    slide.shapes[-1].name = "EditorialLightBackdrop"

    # Subtle architectural vertical grid hairline on the light left zone
    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.74), Inches(0.78), Inches(0.015), Inches(5.94)
    )
    rule.name = "EditorialMarginRule"
    rule.fill.solid()
    rule.fill.fore_color.rgb = _rgb("CBD5E1")
    set_line_style(rule, None)
    rule.shadow.inherit = False

    # Generate reusable asymmetric mask geometry + matching open boundary curve
    closed_cmds, edge_cmds = editorial_mask_commands(
        style=mask_style, cut_top=cut_top, cut_bot=cut_bot, curve_bulge=curve_bulge
    )

    # Secondary soft shadow wedge slightly offset left behind the mask for depth
    add_bezier_shape(
        slide, mx - 0.16, my, mw + 0.16, mh,
        closed_cmds,
        closed=True,
        fill="0F172A",
        fill_alpha=8.0,
        stroke=None,
        name="EditorialMaskShadowEcho",
    )

    # Primary replaceable masked picture shape (<a:custGeom> + <a:blipFill>)
    mask_pic = add_bezier_picture(
        slide,
        img_path=image_path,
        x=mx, y=my, w=mw, h=mh,
        commands=closed_cmds,
        focal_x=focal_x, focal_y=focal_y,
        zoom=zoom, place_x=place_x, place_y=place_y,
        shadow={"blur_pt": 22, "dist_pt": 6, "angle_deg": 180, "color": "0F172A", "alpha_pct": 24},
        name="EditorialMaskPicture",
    )

    # Crisp gradient accent curve hugging the sweeping cut edge
    add_bezier_shape(
        slide, mx, my, mw, mh,
        edge_cmds,
        closed=False,
        fill=None,
        stroke_pt=3.2,
        stroke_grad=[(0, accent_secondary, 95), (55, accent_color, 100), (100, "0F172A", 80)],
        grad_angle=90.0,
        name="EditorialMaskEdgeAccent",
    )

    # Left light-space editorial typography (generous clearance from sweeping curve)
    tx, tw = 1.02, 4.45
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(tx), Inches(1.76), Inches(0.54), Inches(0.05)
    )
    bar.name = "EditorialAccentBar"
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(accent_color)
    set_line_style(bar, None)
    bar.shadow.inherit = False

    add_styled_textbox(
        slide, tx, 2.00, tw, 0.30,
        [[{"text": eyebrow, "ea_font": t.body_font, "latin_font": t.latin_font,
           "size_pt": 10.5, "bold": True, "color": accent_color, "tracking_pt": 2.6}]],
        name="EditorialEyebrow",
    )

    t_paras = [[{"text": title, "ea_font": t.title_font, "latin_font": t.latin_font,
                 "size_pt": 36.0, "bold": True, "color": "0F172A"}]]
    m_t = measure_text_box(t_paras, w=tw, line_spacing=1.18)
    t_h = max(0.72, m_t["required_height_in"] + 0.12)
    add_styled_textbox(
        slide, tx, 2.52, tw, t_h,
        t_paras, line_spacing=1.18, name="EditorialTitle",
    )

    sub_y = 2.52 + t_h + 0.16
    s_paras = [[{"text": subtitle, "ea_font": t.body_font, "latin_font": t.latin_font,
                 "size_pt": 16.5, "color": "475569"}]]
    m_s = measure_text_box(s_paras, w=tw, line_spacing=1.50)
    s_h = max(0.46, m_s["required_height_in"] + 0.08)
    add_styled_textbox(
        slide, tx, sub_y, tw, s_h,
        s_paras, line_spacing=1.50, name="EditorialSubtitle",
    )

    add_styled_textbox(
        slide, tx, 6.24, 3.65, 0.40,
        [[{"text": footnote, "ea_font": t.body_font, "latin_font": t.latin_font,
           "size_pt": 10.5, "color": "64748B"}]],
        name="EditorialFootnote",
    )

    return {
        "style": "editorial_mask",
        "mask_shape": mask_pic.name,
        "mask_box": mask_box,
        "shape_count": len(slide.shapes),
    }


# ==============================================================================
# 2. LAYERED CUTOUT — Silhouette Breaking Out of a Frame with Back/Front Depth
# ==============================================================================

def render_layered_cutout_slide(
    slide,
    cutout_path: str,
    title: str,
    subtitle: str,
    eyebrow: str = "02 · LAYERED CUTOUT",
    frame_watermark: str = "02",
    ribbon_text: str = "C-MOUNT  ·  AREA SCAN  ·  破框立体分层",
    frame_box: Tuple[float, float, float, float] = (6.72, 0.84, 3.92, 5.82),
    cutout_box: Tuple[float, float, float, float] = (3.68, 0.24, 9.36, 6.98),
    accent_color: str = "38BDF8",
    accent_warm: str = "F59E0B",
    theme: Optional[DeckTheme] = None,
) -> Dict:
    """
    Build a depth-layered cutout composition where the product silhouette extends boldly
    beyond a graphic poster frame on both sides, sandwiched between explicit background
    and foreground editable shapes using `place_shape_zorder()`.
    """
    t = theme or KEYNOTE_OBSIDIAN
    fx, fy, fw, fh = frame_box
    cx_box, cy_box, cw_box, ch_box = cutout_box

    # Matte architectural slate-charcoal backdrop
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, "0E1522", 100), (55, "131D2F", 100), (100, "0A101C", 100)],
        angle_deg=145,
    )
    slide.shapes[-1].name = "CutoutGalleryBackdrop"

    # Insert replaceable transparent product cutout first as our z-order anchor
    cutout_pic, (px, py, pw, ph) = add_picture_fit(
        slide, cutout_path,
        box_x=cx_box, box_y=cy_box, box_w=cw_box, box_h=ch_box,
        anchor_x=0.5, anchor_y=0.5,
    )
    cutout_pic.name = "LayeredProductCutout"

    # ---- BACKGROUND LAYERS (explicitly placed BEHIND cutout) ----
    # 1. Vertical architectural poster frame card
    frame_bg = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(fx), Inches(fy), Inches(fw), Inches(fh)
    )
    frame_bg.name = "BreakoutFrameBg"
    frame_bg.adjustments[0] = 0.045
    set_gradient_fill(
        frame_bg,
        [(0, "193257", 100), (55, "11223D", 100), (100, "0B1526", 100)],
        angle_deg=150,
    )
    set_line_style(frame_bg, color="38BDF8", width_pt=1.5, alpha_pct=62.0)
    set_shape_shadow(frame_bg, blur_pt=24, dist_pt=8, angle_deg=90, color="020617", alpha_pct=52)
    place_shape_zorder(frame_bg, cutout_pic, "behind")

    # 2. Subtle internal blueprint crosshair hairlines inside frame
    vline = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(fx + fw * 0.5), Inches(fy + 0.35), Inches(0.012), Inches(fh - 0.70)
    )
    vline.name = "BreakoutFrameVAxis"
    vline.fill.solid()
    vline.fill.fore_color.rgb = _rgb("7DD3FC")
    set_shape_alpha(vline, 15.0)
    set_line_style(vline, None)
    vline.shadow.inherit = False
    place_shape_zorder(vline, cutout_pic, "behind")

    hline = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(fx + 0.30), Inches(fy + fh * 0.48), Inches(fw - 0.60), Inches(0.012)
    )
    hline.name = "BreakoutFrameHAxis"
    hline.fill.solid()
    hline.fill.fore_color.rgb = _rgb("7DD3FC")
    set_shape_alpha(hline, 15.0)
    set_line_style(hline, None)
    hline.shadow.inherit = False
    place_shape_zorder(hline, cutout_pic, "behind")

    # 3. Large muted architectural numeral inside top of frame (behind camera)
    wm = add_styled_textbox(
        slide, fx + 0.28, fy + 0.14, fw - 0.56, 1.35,
        [[{"text": frame_watermark, "ea_font": t.title_font, "latin_font": t.latin_font,
           "size_pt": 72.0, "bold": True, "color": "1E3B63"}]],
        align=PP_ALIGN.RIGHT, name="BreakoutFrameWatermark",
    )
    place_shape_zorder(wm, cutout_pic, "behind")

    # 4. Soft studio backlight inside the frame behind camera silhouette
    bg_glow = add_radial_glow(
        slide, cx=fx + fw * 0.48, cy=fy + fh * 0.50, diameter=4.60,
        core_hex=accent_color, edge_hex="11223D", alpha_core=30.0, soft_edge_pt=38.0,
        name="BreakoutFrameBackGlow",
    )
    place_shape_zorder(bg_glow, cutout_pic, "behind")

    # 5. Grounded shadow behind camera spanning bottom of frame
    sh = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(fx - 0.45), Inches(py + 0.72 * ph), Inches(fw + 0.90), Inches(0.76)
    )
    sh.name = "BreakoutCastShadow"
    set_radial_gradient_fill(
        sh, [(0, "000000", 88.0), (62, "020610", 48.0), (100, "020610", 0.0)]
    )
    set_line_style(sh, None)
    set_soft_edge(sh, radius_pt=18.0)
    place_shape_zorder(sh, cutout_pic, "behind")

    # ---- FOREGROUND LAYERS (explicitly placed IN FRONT OF cutout for 3D interlocking depth) ----
    # 1. Translucent frosted spec ribbon crossing cleanly across the bottom frame edge
    rib_x, rib_y, rib_w, rib_h = fx - 0.58, fy + fh - 0.92, fw + 1.16, 0.62
    ribbon = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rib_x), Inches(rib_y), Inches(rib_w), Inches(rib_h)
    )
    ribbon.name = "ForegroundSpecRibbon"
    ribbon.adjustments[0] = 0.24
    ribbon.fill.solid()
    ribbon.fill.fore_color.rgb = _rgb("091324")
    set_shape_alpha(ribbon, 84.0)
    set_line_style(ribbon, color=accent_color, width_pt=1.15, alpha_pct=68.0)
    set_shape_shadow(ribbon, blur_pt=14, dist_pt=4, angle_deg=90, color="020617", alpha_pct=45)
    place_shape_zorder(ribbon, cutout_pic, "in_front")

    rib_txt = add_styled_textbox(
        slide, rib_x + 0.20, rib_y + 0.15, rib_w - 0.40, 0.32,
        [[{"text": ribbon_text, "ea_font": t.body_font, "latin_font": t.latin_font,
           "size_pt": 11.0, "bold": True, "color": "E0F2FE", "tracking_pt": 1.4}]],
        align=PP_ALIGN.CENTER, name="ForegroundSpecRibbonText",
    )
    place_shape_zorder(rib_txt, ribbon, "in_front")

    # 2. Crisp foreground warm accent notch on upper-left of frame corner (clear of lens)
    corner_h = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(fx - 0.02), Inches(fy - 0.02), Inches(0.88), Inches(0.055)
    )
    corner_h.name = "ForegroundTopAccentH"
    corner_h.fill.solid()
    corner_h.fill.fore_color.rgb = _rgb(accent_warm)
    set_line_style(corner_h, None)
    corner_h.shadow.inherit = False
    place_shape_zorder(corner_h, cutout_pic, "in_front")

    corner_v = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(fx - 0.02), Inches(fy - 0.02), Inches(0.055), Inches(0.76)
    )
    corner_v.name = "ForegroundTopAccentV"
    corner_v.fill.solid()
    corner_v.fill.fore_color.rgb = _rgb(accent_warm)
    set_line_style(corner_v, None)
    corner_v.shadow.inherit = False
    place_shape_zorder(corner_v, cutout_pic, "in_front")

    # ---- LEFT EDITORIAL TYPOGRAPHY (stacked compact column clear of protruding lens) ----
    tx, tw = 0.72, 4.40
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(tx), Inches(1.82), Inches(0.54), Inches(0.045)
    )
    bar.name = "CutoutAccentBar"
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(accent_color)
    set_line_style(bar, None)
    bar.shadow.inherit = False

    add_styled_textbox(
        slide, tx, 2.04, tw, 0.30,
        [[{"text": eyebrow, "ea_font": t.body_font, "latin_font": t.latin_font,
           "size_pt": 10.5, "bold": True, "color": accent_color, "tracking_pt": 2.6}]],
        name="CutoutEyebrow",
    )

    # Stacked title fits cleanly inside left column with generous breathing room before protruding lens
    stacked_title = title if "\n" in title else (title[:4] + "\n" + title[4:] if len(title) >= 6 else title)
    t_paras = [[{"text": line, "ea_font": t.title_font, "latin_font": t.latin_font,
                 "size_pt": 44.0, "bold": True, "color": "F8FAFC"}]
               for line in stacked_title.split("\n")]
    m_t = measure_text_box(t_paras, w=tw, line_spacing=1.14)
    t_h = max(1.45, m_t["required_height_in"] + 0.14)
    add_styled_textbox(
        slide, tx, 2.46, tw, t_h,
        t_paras, line_spacing=1.14, name="CutoutTitle",
    )

    sub_y = 2.46 + t_h + 0.22
    s_paras = [[{"text": subtitle, "ea_font": t.body_font, "latin_font": t.latin_font,
                 "size_pt": 16.0, "color": "94A3B8"}]]
    m_s = measure_text_box(s_paras, w=tw, line_spacing=1.50)
    s_h = max(0.46, m_s["required_height_in"] + 0.08)
    add_styled_textbox(
        slide, tx, sub_y, tw, s_h,
        s_paras, line_spacing=1.50, name="CutoutSubtitle",
    )

    return {
        "style": "layered_cutout",
        "frame_box": frame_box,
        "cutout_rect": (round(px, 3), round(py, 3), round(pw, 3), round(ph, 3)),
        "shape_count": len(slide.shapes),
    }


# ==============================================================================
# 3. GRADIENT & SHAPE — Blended Full-Bleed Photo + Directional Color Field
# ==============================================================================

def render_gradient_field_slide(
    slide,
    image_path: str,
    title: str,
    subtitle: str,
    eyebrow: str = "03 · GRADIENT & COLOR FIELD",
    tags: Sequence[str] = ("高帧率稳定采集", "精密 C 接口光学"),
    photo_box: Tuple[float, float, float, float] = (2.60, 0.0, 10.733, 7.5),
    focal_x: float = 0.45,
    focal_y: float = 0.54,
    zoom: float = 1.24,
    place_x: float = 0.62,
    place_y: float = 0.56,
    field_top_x: float = 0.48,
    field_bot_x: float = 0.34,
    field_colors: Tuple[str, str, str] = ("0A2447", "0D4A73", "0E7490"),
    accent_color: str = "38BDF8",
    theme: Optional[DeckTheme] = None,
) -> Dict:
    """
    Build a cinematic gradient-and-shape composition:
      - Dramatic macro full-bleed replaceable photo (`add_picture_cover`) on right/bottom.
      - Smooth directional gradient scrim melting the photo into the dark backdrop.
      - Large bold angled directional color field establishing a crisp readable text zone
        plus a translucent directional beam pointing attention directly to the subject focal point.
    """
    t = theme or KEYNOTE_OBSIDIAN
    px, py, pw, ph = photo_box

    # Deep dark base canvas
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, "050A14", 100), (100, "091322", 100)],
        angle_deg=135,
    )
    slide.shapes[-1].name = "GradientFieldBackdrop"

    # Full-bleed macro replaceable photo (higher zoom & dramatic right-lower framing)
    pic, crop = add_picture_cover(
        slide, image_path,
        x=px, y=py, w=pw, h=ph,
        focal_x=focal_x, focal_y=focal_y,
        zoom=zoom, place_x=place_x, place_y=place_y,
        name="MacroCoverPhoto",
    )

    # Smooth horizontal gradient blend melting photo left edge seamlessly into dark canvas
    scrim_h = add_gradient_scrim(
        slide, 0.0, 0.0, 9.20, H,
        stops=[(0, "050B16", 100), (42, "060E1C", 96), (74, "060E1C", 48), (100, "060E1C", 0)],
        angle_deg=0.0,
    )
    scrim_h.name = "PhotoHorizontalBlendScrim"

    # Subtle top vignette blend for atmospheric depth
    scrim_top = add_gradient_scrim(
        slide, 0.0, 0.0, W, 2.20,
        stops=[(0, "040812", 82), (100, "040812", 0)],
        angle_deg=90.0,
    )
    scrim_top.name = "PhotoTopVignetteScrim"

    # Large bold angled directional color field on the left (defines clear readable text zone)
    field_cmds = [
        ("M", 0.0, 0.0),
        ("L", field_top_x, 0.0),
        ("L", field_bot_x, 1.0),
        ("L", 0.0, 1.0),
    ]
    add_bezier_shape(
        slide, 0.0, 0.0, W, H,
        field_cmds,
        closed=True,
        grad_stops=[(0, field_colors[0], 98), (55, field_colors[1], 95), (100, field_colors[2], 90)],
        grad_angle=125.0,
        shadow={"blur_pt": 28, "dist_pt": 10, "angle_deg": 0, "color": "020617", "alpha_pct": 50},
        name="DirectionalColorField",
    )

    # Translucent directional focal ribbon extending cleanly along the field edge (never overlaps lens)
    beam_cmds = [
        ("M", field_top_x - 0.01, 0.0),
        ("L", field_top_x + 0.055, 0.0),
        ("L", field_bot_x + 0.045, 1.0),
        ("L", field_bot_x - 0.01, 1.0),
    ]
    add_bezier_shape(
        slide, 0.0, 0.0, W, H,
        beam_cmds,
        closed=True,
        grad_stops=[(0, accent_color, 28), (60, "0EA5E9", 12), (100, "060E1C", 0)],
        grad_angle=0.0,
        name="DirectionalFocalRibbon",
    )

    # Crisp diagonal highlight stroke along the leading edge of the color field
    edge_cmds = [("M", field_top_x, 0.0), ("L", field_bot_x, 1.0)]
    add_bezier_shape(
        slide, 0.0, 0.0, W, H,
        edge_cmds,
        closed=False,
        fill=None,
        stroke_pt=2.6,
        stroke_grad=[(0, "7DD3FC", 92), (55, accent_color, 72), (100, "0E7490", 25)],
        grad_angle=90.0,
        name="ColorFieldLeadingEdge",
    )

    # Readable typography cleanly anchored inside the cobalt-teal directional color field
    tx, tw = 0.78, 4.35
    add_styled_textbox(
        slide, tx, 1.64, tw, 0.30,
        [[{"text": eyebrow, "ea_font": t.body_font, "latin_font": t.latin_font,
           "size_pt": 10.5, "bold": True, "color": "7DD3FC", "tracking_pt": 2.6}]],
        name="FieldEyebrow",
    )

    stacked_title = title if "\n" in title else (title[:4] + "\n" + title[4:] if len(title) >= 6 else title)
    t_paras = [[{"text": line, "ea_font": t.title_font, "latin_font": t.latin_font,
                 "size_pt": 42.0, "bold": True, "color": "FFFFFF"}]
               for line in stacked_title.split("\n")]
    m_t = measure_text_box(t_paras, w=tw, line_spacing=1.15)
    t_h = max(1.40, m_t["required_height_in"] + 0.14)
    add_styled_textbox(
        slide, tx, 2.04, tw, t_h,
        t_paras, line_spacing=1.15, name="FieldTitle",
    )

    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(tx), Inches(2.04 + t_h + 0.16), Inches(1.10), Inches(0.04)
    )
    rule.name = "FieldTitleDivider"
    rule.fill.solid()
    rule.fill.fore_color.rgb = _rgb("7DD3FC")
    set_line_style(rule, None)
    rule.shadow.inherit = False

    sub_y = 2.04 + t_h + 0.42
    s_paras = [[{"text": subtitle, "ea_font": t.body_font, "latin_font": t.latin_font,
                 "size_pt": 17.0, "color": "E2E8F0"}]]
    m_s = measure_text_box(s_paras, w=tw, line_spacing=1.48)
    s_h = max(0.48, m_s["required_height_in"] + 0.08)
    add_styled_textbox(
        slide, tx, sub_y, tw, s_h,
        s_paras, line_spacing=1.48, name="FieldSubtitle",
    )

    # Compact frosted tags near lower-left of color field (stays comfortably inside diagonal boundary)
    if tags:
        chip_y = 5.72
        cur_x = tx
        for idx, tg in enumerate(tags[:2]):
            cw = 1.66
            chip = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cur_x), Inches(chip_y), Inches(cw), Inches(0.42)
            )
            chip.name = f"FieldTagBg_{idx + 1}"
            chip.adjustments[0] = 0.25
            chip.fill.solid()
            chip.fill.fore_color.rgb = _rgb("071D38")
            set_shape_alpha(chip, 74.0)
            set_line_style(chip, color="7DD3FC", width_pt=0.9, alpha_pct=52.0)
            chip.shadow.inherit = False

            add_styled_textbox(
                slide, cur_x + 0.10, chip_y + 0.07, cw - 0.20, 0.28,
                [[{"text": tg, "ea_font": t.body_font, "latin_font": t.latin_font,
                   "size_pt": 11.0, "bold": True, "color": "E0F2FE"}]],
                align=PP_ALIGN.CENTER, name=f"FieldTagText_{idx + 1}",
            )
            cur_x += cw + 0.16

    return {
        "style": "gradient_field",
        "photo_crop": tuple(round(v, 4) for v in crop),
        "shape_count": len(slide.shapes),
    }
