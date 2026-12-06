"""
section_dividers.py — Reusable Native Section Divider (过渡页) Components
=========================================================================
Distilled from professional PPT section-divider tutorials (Templates 1–4):
  1. render_giant_number_split_divider     — Giant number boolean Fragment split
  2. render_diagonal_cutout_text_divider   — Diagonal triangle + rotated text XOR cutout
  3. render_nested_diamond_window_divider  — Concentric 45° diamonds with native Slide Background Fill
  4. render_frosted_step_curtain_divider   — 4-layer stepped translucent rounded-corner frosted curtain

Templates 3 & 4 are 100% pure Python OOXML (zero COM required).
Templates 1 & 2 return a boolean-op descriptor dict to be executed via
`components.com_boolean_ops.apply_boolean_ops(pptx_path, ops)` right after `prs.save()`.
"""

import math
import sys
from pathlib import Path
from typing import Any, Dict, Optional, Sequence, Tuple

from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# Import existing visual engine without duplicating code
_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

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
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _set_solid_fill(shape, hex_color: str, alpha_pct: int = 100) -> None:
    """Set solid fill with optional alpha (0..100%) on a shape's spPr."""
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


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _auto_dominant_color(image_path: str, fallback: str = "5B8AD4") -> str:
    """Sample a clean, moderately saturated dominant color from an image."""
    try:
        with Image.open(image_path) as im:
            small = im.convert("RGB").resize((64, 64))
            pixels = list(small.getdata())
        # Filter out near-white / near-black pixels to find a pleasant mid-tone accent
        candidates = [
            (r, g, b) for (r, g, b) in pixels
            if 45 < (r + g + b) / 3 < 215 and (max(r, g, b) - min(r, g, b)) > 25
        ]
        if not candidates:
            candidates = pixels
        r = int(sum(p[0] for p in candidates) / len(candidates))
        g = int(sum(p[1] for p in candidates) / len(candidates))
        b = int(sum(p[2] for p in candidates) / len(candidates))
        return f"{r:02X}{g:02X}{b:02X}"
    except Exception:
        return fallback


def _calc_src_rect(image_path: str, box_w: float, box_h: float) -> Tuple[int, int, int, int]:
    """Return (l, t, r, b) in 1/100000 units for aspect-ratio-safe center-crop."""
    with Image.open(image_path) as im:
        iw, ih = im.size
    img_ar = iw / max(1, ih)
    box_ar = box_w / max(1e-6, box_h)
    l = t = r = b = 0
    if img_ar > box_ar:
        crop = int(round((1.0 - box_ar / img_ar) * 50000))
        l = r = crop
    elif img_ar < box_ar:
        crop = int(round((1.0 - img_ar / box_ar) * 50000))
        t = b = crop
    return l, t, r, b


def _add_fullbleed_photo(slide, image_path: str, name: str = "BgPhoto"):
    """Add an aspect-ratio-cropped full-bleed native shape with <a:blipFill>."""
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(W), Inches(H))
    sh.name = name
    set_line_style(sh, None)
    sh.shadow.inherit = False

    _, rId = slide.part.get_or_add_image_part(str(image_path))
    l, t, r, b = _calc_src_rect(image_path, W, H)

    spPr = sh._element.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        ex = spPr.find(f"{{{A_NS}}}{tag}")
        if ex is not None:
            spPr.remove(ex)

    blipFill = etree.Element(f"{{{A_NS}}}blipFill", dpi="0", rotWithShape="1")
    etree.SubElement(blipFill, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rId})
    src_attrs = {}
    if l:
        src_attrs["l"] = str(l)
    if t:
        src_attrs["t"] = str(t)
    if r:
        src_attrs["r"] = str(r)
    if b:
        src_attrs["b"] = str(b)
    etree.SubElement(blipFill, f"{{{A_NS}}}srcRect", **src_attrs)
    stretch = etree.SubElement(blipFill, f"{{{A_NS}}}stretch")
    etree.SubElement(stretch, f"{{{A_NS}}}fillRect")

    # Insert right after prstGeom / custGeom
    insert_idx = len(spPr)
    for idx, ch in enumerate(spPr):
        if ch.tag in (f"{{{A_NS}}}ln", f"{{{A_NS}}}effectLst", f"{{{A_NS}}}scene3d", f"{{{A_NS}}}extLst"):
            insert_idx = idx
            break
    spPr.insert(insert_idx, blipFill)
    return sh


# ---------------------------------------------------------------------------
# Reusable Pure-OOXML Helpers (Slide Background Fill & Picture-Filled Text)
# ---------------------------------------------------------------------------

def set_slide_background_picture(slide, image_path: str, slide_w: float = W, slide_h: float = H) -> None:
    """
    Set a slide's native <p:bg><p:bgPr><a:blipFill> picture with aspect-ratio-safe
    center-crop. Required for PowerPoint's native Slide Background Fill (`useBgFill="1"`).
    """
    cSld = slide._element.cSld
    for ex in cSld.findall(f"{{{P_NS}}}bg"):
        cSld.remove(ex)

    _, rId = slide.part.get_or_add_image_part(str(image_path))
    l, t, r, b = _calc_src_rect(image_path, slide_w, slide_h)

    bg = etree.Element(f"{{{P_NS}}}bg")
    bgPr = etree.SubElement(bg, f"{{{P_NS}}}bgPr")
    blipFill = etree.SubElement(bgPr, f"{{{A_NS}}}blipFill", dpi="0", rotWithShape="1")
    etree.SubElement(blipFill, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rId})
    src_attrs = {}
    if l:
        src_attrs["l"] = str(l)
    if t:
        src_attrs["t"] = str(t)
    if r:
        src_attrs["r"] = str(r)
    if b:
        src_attrs["b"] = str(b)
    etree.SubElement(blipFill, f"{{{A_NS}}}srcRect", **src_attrs)
    stretch = etree.SubElement(blipFill, f"{{{A_NS}}}stretch")
    etree.SubElement(stretch, f"{{{A_NS}}}fillRect")
    etree.SubElement(bgPr, f"{{{A_NS}}}effectLst")

    # <p:bg> MUST be the very first child of <p:cSld>, before <p:spTree>
    cSld.insert(0, bg)


def set_shape_use_bg_fill(shape) -> None:
    """
    Apply native PowerPoint Slide Background Fill ('幻灯片背景填充') to a shape:
    sets `useBgFill="1"` on <p:sp> and strips explicit fill children from <p:spPr>.
    """
    sp = shape._element
    sp.set("useBgFill", "1")
    spPr = sp.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        ex = spPr.find(f"{{{A_NS}}}{tag}")
        if ex is not None:
            spPr.remove(ex)


def set_text_picture_fill(run, slide, image_path: str) -> None:
    """
    Fill a text run natively with an image (<a:blipFill> inside <a:rPr>),
    keeping the text 100% editable in PowerPoint.
    """
    rPr = run._r.get_or_add_rPr()
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        ex = rPr.find(f"{{{A_NS}}}{tag}")
        if ex is not None:
            rPr.remove(ex)

    _, rId = slide.part.get_or_add_image_part(str(image_path))
    blipFill = etree.Element(f"{{{A_NS}}}blipFill", dpi="0", rotWithShape="1")
    etree.SubElement(blipFill, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rId})
    stretch = etree.SubElement(blipFill, f"{{{A_NS}}}stretch")
    etree.SubElement(stretch, f"{{{A_NS}}}fillRect")

    # In CT_TextCharacterProperties, fill comes right after <a:ln> (if any) and before effectLst/latin/ea/cs
    insert_idx = 0
    for idx, ch in enumerate(rPr):
        if ch.tag == f"{{{A_NS}}}ln":
            insert_idx = idx + 1
            break
    rPr.insert(insert_idx, blipFill)


# ---------------------------------------------------------------------------
# Template 1 (14-15): Giant Number Boolean Fragment Split Divider
# ---------------------------------------------------------------------------

def render_giant_number_split_divider(
    slide,
    slide_index: int,
    image_path: str,
    number_text: str = "5",
    title: str = "“爱大海，\n    爱落日”",
    subtitle: str = "爱这世间永不褪色的蔚蓝",
    accent_color: Optional[str] = None,
    left_transparency: float = 0.20,
    num_transparency: float = 0.20,
    num_font: Optional[str] = None,
    num_size_pt: float = 980.0,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """
    Render Tutorial Template 1 (14.jpg–15.jpg): Giant Number Boolean Fragment Divider.
    Returns a COM boolean-op descriptor dict to pass into `apply_boolean_ops(pptx_path, ops)`.
    """

    color = resolve_theme_value(accent_color or None, theme, "accent", None)
    if color is None:
        color = _auto_dominant_color(image_path, fallback="5B8AD4")
    title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    body_font = resolve_theme_value(body_font, theme, "body_font", "STXingkai")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    title_size = resolve_theme_value(None, theme, "hero_title_size_pt", 56.0)
    num_font = resolve_theme_value(num_font, theme, "latin_font", "STLiti")

    # 1. Full-bleed background photo
    _add_fullbleed_photo(slide, image_path, name="SplitBgPhoto")

    # 2. Left rectangle extending well past the digit's right edge (w=12.60") so the giant
    #    digit cleanly slices it into [LeftMask touching x=0] + [Intact Digit strictly inside] +
    #    [RightSlivers touching x=12.60" to delete].
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(12.60), Inches(H))
    rect.name = "SplitMaskRect"
    _set_solid_fill(rect, color, alpha_pct=int(round((1.0 - left_transparency) * 100)))
    set_line_style(rect, None)
    rect.shadow.inherit = False

    # 3. Giant number textbox overflowing BOTH top (y<0) and bottom (y>7.5") cleanly
    tb = slide.shapes.add_textbox(Inches(3.75), Inches(-2.90), Inches(5.20), Inches(13.30))
    tb.name = "SplitGiantNum"
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = number_text
    run.font.size = Pt(num_size_pt)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    run.font.name = num_font
    rPr = run._r.get_or_add_rPr()
    for tag in ("latin", "ea", "cs"):
        for ex in rPr.findall(f"{{{A_NS}}}{tag}"):
            rPr.remove(ex)
        etree.SubElement(rPr, f"{{{A_NS}}}{tag}", typeface=num_font)

    # 4. Foreground editorial typography on the left tinted zone
    t_lines = [[{"text": ln, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size, "color": "FFFFFF",
                 "shadow": {"blur_pt": 6, "dist_pt": 2, "angle_deg": 120, "color": "1A2E4C", "alpha_pct": 35}}]
               for ln in title.strip().splitlines()]
    add_styled_textbox(slide, 0.72, 2.05, 5.20, 2.60, t_lines,
                       align=PP_ALIGN.LEFT, line_spacing=1.18, name="SplitTitle")

    if subtitle:
        add_styled_textbox(slide, 0.92, 4.90, 4.80, 0.55, [
            [{"text": subtitle, "ea_font": body_font, "latin_font": latin_font, "size_pt": 18, "color": "F2F7FF", "tracking_pt": 1.8}]
        ], align=PP_ALIGN.LEFT, name="SplitSubtitle")

    return {
        "op": "giant_number_fragment",
        "slide_index": slide_index,
        "rect_name": "SplitMaskRect",
        "text_name": "SplitGiantNum",
        "bg_name": "SplitBgPhoto",
        "left_color": color,
        "left_transparency": left_transparency,
        "num_color": "FFFFFF",
        "num_transparency": num_transparency,
    }


# ---------------------------------------------------------------------------
# Template 2 (16-17): Diagonal Triangle + Rotated Text XOR Cutout Divider
# ---------------------------------------------------------------------------

def render_diagonal_cutout_text_divider(
    slide,
    slide_index: int,
    image_path: str,
    cutout_text: str = "PART 5",
    title: str = "“爱大海，\n    爱落日”",
    subtitle: str = "爱这世间永不褪色的蔚蓝",
    accent_color: Optional[str] = None,
    panel_color: Optional[str] = None,
    cutout_font: Optional[str] = None,
    cutout_size_pt: float = 96.0,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
) -> Dict[str, Any]:
    """
    Render Tutorial Template 2 (16.jpg–17.jpg): Diagonal Right-Triangle + Rotated
    Text XOR (Combine) Cutout Divider.
    Returns a COM boolean-op descriptor dict to pass into `apply_boolean_ops(pptx_path, ops)`.
    """

    color = resolve_theme_value(accent_color or None, theme, "accent", None)
    if color is None:
        color = _auto_dominant_color(image_path, fallback="6A9EE0")
    title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    body_font = resolve_theme_value(body_font, theme, "body_font", "STXingkai")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    title_size = resolve_theme_value(None, theme, "hero_title_size_pt", 54.0)
    panel_color = resolve_theme_value(panel_color, theme, "bg_primary", "FFFFFF")
    cutout_font = resolve_theme_value(cutout_font, theme, "latin_font", "Arial Black")

    # 1. Full-bleed background photo
    _add_fullbleed_photo(slide, image_path, name="DiagBgPhoto")

    # 2. Native Right Triangle flipped horizontally -> vertices (0, H) -> (W, 0) -> (W, H)
    tri = slide.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(0.0), Inches(0.0), Inches(W), Inches(H))
    tri.name = "DiagTriangle"
    tri._element.spPr.xfrm.set("flipH", "1")
    _set_solid_fill(tri, panel_color, alpha_pct=100)
    set_line_style(tri, None)
    tri.shadow.inherit = False

    # 3. Bold text rotated parallel to hypotenuse: atan2(-H, W) ≈ -29.358°
    diag_angle_deg = -math.degrees(math.atan2(H, W))
    tw, th = 7.40, 1.75
    # Center the text right on the diagonal slightly left-of-center (x ≈ 5.65, y ≈ 4.32)
    cx = 5.65
    cy = H * (1.0 - cx / W)
    tb = slide.shapes.add_textbox(Inches(cx - tw / 2), Inches(cy - th / 2), Inches(tw), Inches(th))
    tb.name = "DiagCutoutText"
    tb.rotation = diag_angle_deg
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = cutout_text
    run.font.size = Pt(cutout_size_pt)
    run.font.bold = True
    run.font.name = cutout_font
    run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    # 4. Lower-right editorial typography on the crisp white triangle
    t_lines = [[{"text": ln, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size, "color": color}]
               for ln in title.strip().splitlines()]
    add_styled_textbox(slide, 7.20, 4.05, 5.45, 2.25, t_lines,
                       align=PP_ALIGN.LEFT, line_spacing=1.18, name="DiagTitle")

    if subtitle:
        add_styled_textbox(slide, 7.35, 6.45, 5.30, 0.50, [
            [{"text": subtitle, "ea_font": body_font, "latin_font": latin_font, "size_pt": 17, "color": color, "tracking_pt": 2.2}]
        ], align=PP_ALIGN.LEFT, name="DiagSubtitle")

    return {
        "op": "diagonal_combine_cutout",
        "slide_index": slide_index,
        "base_name": "DiagTriangle",
        "text_name": "DiagCutoutText",
        "bg_name": "DiagBgPhoto",
        "fill_color": panel_color,
        "transparency": 0.0,
    }


# ---------------------------------------------------------------------------
# Template 3 (18-19): Nested 45° Diamonds with Native Slide Background Fill
# ---------------------------------------------------------------------------

def render_nested_diamond_window_divider(
    slide,
    image_path: str,
    chapter_num: str = "05",
    title: str = "“爱大海，\n    爱落日”",
    subtitle: str = "爱这世间永不褪色的蔚蓝",
    accent_color: Optional[str] = None,
    diamond_sizes_in: Sequence[float] = (2.76, 2.36, 1.97, 1.57),
    diamond_cx: float = 2.65,
    diamond_cy: float = 4.05,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    num_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
) -> None:
    """
    Render Tutorial Template 3 (18.jpg–19.jpg): Concentric 45° Rounded Diamonds
    using native PowerPoint Slide Background Fill (<p:sp useBgFill="1">) over a
    right-to-left translucent gradient scrim. 100% pure Python OOXML (no COM).
    """

    color = resolve_theme_value(accent_color or None, theme, "accent", None)
    if color is None:
        color = _auto_dominant_color(image_path, fallback="5A8ED6")
    title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    body_font = resolve_theme_value(body_font, theme, "body_font", "STXingkai")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    title_size = resolve_theme_value(None, theme, "hero_title_size_pt", 58.0)
    num_font = resolve_theme_value(num_font, theme, "latin_font", "Georgia")

    # 1. Native <p:bg> slide background picture (enables useBgFill="1" on diamonds!)
    set_slide_background_picture(slide, image_path)

    # 2. Full-screen linear gradient overlay (180° = right -> left: 0% clear, 50%..100% 80% opaque)
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, color, 0), (50, color, 80), (100, color, 80)],
        angle_deg=180,
    )

    # 3. Thin vertical white hanging line from top edge to outer diamond top vertex
    outer_size = float(diamond_sizes_in[0])
    half_diag = outer_size * math.sqrt(2) / 2.0
    line_h = max(0.25, diamond_cy - half_diag + 0.08)
    hline = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(diamond_cx - 0.012), Inches(0.0), Inches(0.024), Inches(line_h),
    )
    hline.name = "DiamondHangingLine"
    _set_solid_fill(hline, "FFFFFF", alpha_pct=82)
    set_line_style(hline, None)
    hline.shadow.inherit = False

    # 4. 4 concentric 45°-rotated rounded rectangles (outermost = white outline only,
    #    inner 3 = native Slide Background Fill + soft 50pt ambient halo shadow)
    for idx, sz in enumerate(diamond_sizes_in):
        sh = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(diamond_cx - sz / 2.0),
            Inches(diamond_cy - sz / 2.0),
            Inches(sz),
            Inches(sz),
        )
        sh.name = f"NestedDiamond_{idx + 1}"
        sh.adjustments[0] = 0.16
        sh.rotation = 45.0
        sh.shadow.inherit = False

        if idx == 0:
            # Outermost frame: true <a:noFill/> placed before <a:ln>, crisp white hairline
            spPr = sh._element.spPr
            for tag in ("solidFill", "gradFill", "blipFill", "noFill", "pattFill", "grpFill"):
                ex = spPr.find(f"{{{A_NS}}}{tag}")
                if ex is not None:
                    spPr.remove(ex)
            insert_idx = len(spPr)
            for ci, ch in enumerate(spPr):
                if ch.tag in (f"{{{A_NS}}}ln", f"{{{A_NS}}}effectLst", f"{{{A_NS}}}scene3d", f"{{{A_NS}}}extLst"):
                    insert_idx = ci
                    break
            spPr.insert(insert_idx, etree.Element(f"{{{A_NS}}}noFill"))
            set_line_style(sh, "FFFFFF", width_pt=1.5)
        else:
            # Inner windows: true native Slide Background Fill + ambient shadow
            set_shape_use_bg_fill(sh)
            set_line_style(sh, None)
            set_shape_shadow(sh, blur_pt=42, dist_pt=0, angle_deg=0, color="0E1A2E", alpha_pct=62)

    # 5. Center chapter number inside the innermost diamond
    add_styled_textbox(
        slide, diamond_cx - 0.85, diamond_cy - 0.42, 1.70, 0.84,
        [[{"text": chapter_num, "latin_font": num_font, "ea_font": num_font,
           "size_pt": 30, "bold": True, "color": "FFFFFF",
           "shadow": {"blur_pt": 6, "dist_pt": 1, "angle_deg": 90, "color": "0D1B2A", "alpha_pct": 50}}]],
        align=PP_ALIGN.CENTER, name="DiamondCenterNum",
    )

    # 6. Right-center editorial title & subtitle
    t_lines = [[{"text": ln, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size, "color": "FFFFFF",
                 "shadow": {"blur_pt": 8, "dist_pt": 2, "angle_deg": 120, "color": "152B4A", "alpha_pct": 40}}]
               for ln in title.strip().splitlines()]
    add_styled_textbox(slide, 5.25, 2.05, 6.40, 2.65, t_lines,
                       align=PP_ALIGN.LEFT, line_spacing=1.18, name="DiamondTitle")

    if subtitle:
        add_styled_textbox(slide, 5.50, 4.92, 5.90, 0.55, [
            [{"text": subtitle, "ea_font": body_font, "latin_font": latin_font, "size_pt": 18, "color": "F2F7FF", "tracking_pt": 2.0}]
        ], align=PP_ALIGN.LEFT, name="DiamondSubtitle")

    # 7. Large translucent bottom-right watermark number
    add_styled_textbox(
        slide, 9.55, 4.75, 3.60, 2.55,
        [[{"text": chapter_num, "latin_font": num_font, "ea_font": num_font,
           "size_pt": 144, "bold": True, "color": "FFFFFF", "text_alpha_pct": 36}]],
        align=PP_ALIGN.RIGHT, name="DiamondWatermarkNum",
    )


# ---------------------------------------------------------------------------
# Template 4 (20-21): Stepped Frosted-Glass Rounded-Corner Curtain Divider
# ---------------------------------------------------------------------------

def _single_corner_rounded_rect_cmds(box_w: float, box_h: float, corner_r: float):
    """
    Normalized (0..1) cubic Bezier commands for a full-height rectangle whose
    BOTTOM-RIGHT corner has a smooth quarter-circle arc of radius `corner_r`.
    Matches intersecting a full-height rectangle with a diagonal-rounded rectangle.
    """
    rx = min(0.45, corner_r / max(1e-6, box_w))
    ry = min(0.45, corner_r / max(1e-6, box_h))
    k = 0.5522847498
    return [
        ("M", 0.0, 0.0),
        ("L", 1.0, 0.0),
        ("L", 1.0, 1.0 - ry),
        ("C", 1.0, 1.0 - ry * (1.0 - k), 1.0 - rx * (1.0 - k), 1.0, 1.0 - rx, 1.0),
        ("L", 0.0, 1.0),
        ("Z",),
    ]


def render_frosted_step_curtain_divider(
    slide,
    image_path: str,
    chapter_num: str = "05",
    title: str = "“爱大海，\n    爱落日”",
    accent_color: Optional[str] = None,
    curtain_color: Optional[str] = None,
    base_width: float = 5.45,
    step_dx: float = 0.44,
    corner_r: float = 1.65,
    transparencies_pct: Sequence[float] = (0, 25, 50, 75),
    title_font: Optional[str] = None,
    title_size_pt: Optional[float] = None,
    num_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
) -> None:
    """
    Render Tutorial Template 4 (20.jpg–21.jpg): 4-Layer Stepped Translucent
    Rounded-Corner Curtain Divider + Native Picture-Filled Chapter Number.
    100% pure Python OOXML (no COM).
    """

    color = resolve_theme_value(accent_color or None, theme, "accent", None)
    if color is None:
        color = _auto_dominant_color(image_path, fallback="6A9EE0")
    title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    num_font = resolve_theme_value(num_font, theme, "latin_font", "Georgia")
    curtain_color = resolve_theme_value(curtain_color, theme, "bg_primary", "FFFFFF")
    title_size_pt = resolve_theme_value(title_size_pt, theme, "hero_title_size_pt", 56.0)

    # 1. Full-bleed background photo
    _add_fullbleed_photo(slide, image_path, name="CurtainBgPhoto")

    # 2. 4 staggered white rounded-corner curtains drawn back-to-front
    #    (widest & most transparent at back -> narrowest & 100% opaque on top)
    layers = list(enumerate(transparencies_pct))
    for idx, trans_pct in reversed(layers):
        cw = base_width + idx * step_dx
        cmds = _single_corner_rounded_rect_cmds(cw, H, corner_r)
        sh = add_bezier_shape(
            slide, 0.0, 0.0, cw, H,
            commands=cmds,
            fill=curtain_color,
            fill_alpha=float(100 - trans_pct),
            stroke=None,
            name=f"FrostedCurtain_{idx + 1}",
        )
        sh.shadow.inherit = False

    # 3. Left editorial calligraphic title
    t_lines = [[{"text": ln, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size_pt, "color": color}]
               for ln in title.strip().splitlines()]
    add_styled_textbox(slide, 0.68, 1.38, 4.55, 2.40, t_lines,
                       align=PP_ALIGN.LEFT, line_spacing=1.18, name="CurtainTitle")

    # 4. Sleek tapered diagonal accent bar separating title and picture-filled number
    needle = add_bezier_shape(
        slide, 0.72, 3.82, 4.10, 0.65,
        commands=[("M", 0.0, 0.96), ("L", 1.0, 0.04), ("L", 1.0, 0.14), ("L", 0.0, 1.00), ("Z",)],
        fill=color,
        stroke=None,
        name="CurtainAccentBar",
    )
    set_gradient_fill(needle, [(0, color, 45), (50, color, 95), (100, color, 35)], angle_deg=0)
    needle.shadow.inherit = False

    # 5. Bold serif chapter number natively filled with the background photo (<a:blipFill> on run)
    tb = slide.shapes.add_textbox(Inches(1.15), Inches(4.52), Inches(3.60), Inches(1.85))
    tb.name = "CurtainPhotoNum"
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = chapter_num
    run.font.size = Pt(96)
    run.font.bold = True
    run.font.name = num_font
    set_text_picture_fill(run, slide, image_path)
