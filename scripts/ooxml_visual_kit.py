"""
ooxml_visual_kit.py — Native DrawingML Visual Design Engine for python-pptx
===========================================================================
Provides high-craft, 100% native PowerPoint editable visual capabilities:
  1. Native Cubic Bezier shapes (<a:custGeom> with <a:cubicBezTo>) & Bezier-clipped
     Picture Fills (<a:blipFill> with aspect-ratio-safe <a:srcRect> center-crop).
  2. Parametric wave bands, dual-curve ribbons, organic blobs, diagonal fluid slashes,
     and architectural arch masks.
  3. Native rich text styling: multi-stop text gradients (<a:gradFill>), text strokes
     (<a:ln>), soft drop shadows (<a:outerShdw>), letter spacing (spc), and CJK+Latin
     dual font pairing (<a:ea> + <a:latin>).
  4. Native translucent alpha-gradient scrims & shape shadows.
  5. OpenCV/Pillow automatic foreground cutout (GrabCut / chroma / sky / solid-bg)
     and procedural tactile texture backgrounds (Xuan paper, dark slate, linen).
"""

import io
import math
import os
import random
from numbers import Integral, Real
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw, ImageFilter, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

if __package__:
    from .office.fonts import find_font_face
else:
    from office.fonts import find_font_face

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

COORD_SCALE = 100000  # High-precision integer coordinate space for <a:custGeom>


def _hex(color) -> str:
    if isinstance(color, RGBColor):
        return f"{color[0]:02X}{color[1]:02X}{color[2]:02X}"
    s = str(color).strip().lstrip("#")
    return s.upper()


def _rgb(color) -> RGBColor:
    if isinstance(color, RGBColor):
        return color
    h = _hex(color)
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


# ==============================================================================
# 1. NATIVE DRAWINGML GRADIENT, ALPHA & SHADOW HELPERS
# ==============================================================================

def _make_srgb_clr(hex_color: str, alpha_pct: float = 100.0):
    clr = etree.Element(f"{{{A_NS}}}srgbClr", val=_hex(hex_color))
    if alpha_pct < 99.99:
        etree.SubElement(clr, f"{{{A_NS}}}alpha", val=str(int(round(alpha_pct * 1000))))
    return clr


def _make_grad_fill(stops: Sequence[Tuple[float, str, float]], angle_deg: float = 0.0):
    """
    Create native <a:gradFill>.
    stops: sequence of (pos_0_to_100, hex_color, alpha_0_to_100)
    """
    grad = etree.Element(f"{{{A_NS}}}gradFill", flip="none", rotWithShape="1")
    gsLst = etree.SubElement(grad, f"{{{A_NS}}}gsLst")
    for pos, col, alp in stops:
        gs = etree.SubElement(gsLst, f"{{{A_NS}}}gs", pos=str(int(round(pos * 1000))))
        gs.append(_make_srgb_clr(col, alp))
    etree.SubElement(grad, f"{{{A_NS}}}lin", ang=str(int(round((angle_deg % 360) * 60000))), scaled="1")
    return grad


def _make_radial_grad_fill(stops: Sequence[Tuple[float, str, float]],
                           center_x: float = 0.5, center_y: float = 0.5):
    """
    Create native radial <a:gradFill> (<a:path path="circle">).
    stops: sequence of (pos_0_to_100, hex_color, alpha_0_to_100)
    center_x, center_y: focal center in [0..1]
    """
    grad = etree.Element(f"{{{A_NS}}}gradFill", flip="none", rotWithShape="1")
    gsLst = etree.SubElement(grad, f"{{{A_NS}}}gsLst")
    for pos, col, alp in stops:
        gs = etree.SubElement(gsLst, f"{{{A_NS}}}gs", pos=str(int(round(pos * 1000))))
        gs.append(_make_srgb_clr(col, alp))
    path = etree.SubElement(grad, f"{{{A_NS}}}path", path="circle")
    cx = max(0.0, min(1.0, center_x))
    cy = max(0.0, min(1.0, center_y))
    etree.SubElement(
        path, f"{{{A_NS}}}fillToRect",
        l=str(int(round(cx * 100000))),
        t=str(int(round(cy * 100000))),
        r=str(int(round((1.0 - cx) * 100000))),
        b=str(int(round((1.0 - cy) * 100000))),
    )
    return grad


def _make_outer_shadow_el(blur_pt: float = 8.0, dist_pt: float = 3.0, angle_deg: float = 90.0,
                          color: str = "0E0B09", alpha_pct: float = 45.0):
    shdw = etree.Element(
        f"{{{A_NS}}}outerShdw",
        blurRad=str(int(round(blur_pt * 12700))),
        dist=str(int(round(dist_pt * 12700))),
        dir=str(int(round((angle_deg % 360) * 60000))),
        algn="ctr",
        rotWithShape="0",
    )
    shdw.append(_make_srgb_clr(color, alpha_pct))
    return shdw


def _make_outer_shadow(blur_pt: float = 8.0, dist_pt: float = 3.0, angle_deg: float = 90.0,
                       color: str = "0E0B09", alpha_pct: float = 45.0):
    eff = etree.Element(f"{{{A_NS}}}effectLst")
    eff.append(_make_outer_shadow_el(blur_pt, dist_pt, angle_deg, color, alpha_pct))
    return eff


# ISO/IEC 29500 CT_EffectList child order
_EFFECT_LST_ORDER = (
    "blur", "fillOverlay", "glow", "innerShdw",
    "outerShdw", "prstShdw", "reflection", "softEdge",
)


def _get_or_add_effect_lst(spPr):
    eff = spPr.find(f"{{{A_NS}}}effectLst")
    if eff is not None:
        return eff
    eff = etree.Element(f"{{{A_NS}}}effectLst")
    # Valid spPr order: xfrm -> geom -> fill -> ln -> effectLst -> scene3d -> sp3d -> extLst
    insert_idx = len(spPr)
    for i, ch in enumerate(spPr):
        local = etree.QName(ch).localname
        if local in ("scene3d", "sp3d", "extLst"):
            insert_idx = i
            break
    spPr.insert(insert_idx, eff)
    return eff


def _upsert_effect(eff, tag_local: str, new_el):
    """Replace `tag_local` inside <a:effectLst> while preserving all sibling effects in XSD order."""
    for ex in eff.findall(f"{{{A_NS}}}{tag_local}"):
        eff.remove(ex)
    target_rank = _EFFECT_LST_ORDER.index(tag_local) if tag_local in _EFFECT_LST_ORDER else len(_EFFECT_LST_ORDER)
    insert_idx = len(eff)
    for i, ch in enumerate(eff):
        ch_local = etree.QName(ch).localname
        ch_rank = _EFFECT_LST_ORDER.index(ch_local) if ch_local in _EFFECT_LST_ORDER else len(_EFFECT_LST_ORDER)
        if ch_rank > target_rank:
            insert_idx = i
            break
    eff.insert(insert_idx, new_el)


def _clear_fills(parent_el):
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill"):
        for existing in parent_el.findall(f"{{{A_NS}}}{tag}"):
            parent_el.remove(existing)


def set_gradient_fill(shape, stops: Sequence[Tuple[float, str, float]], angle_deg: float = 0.0):
    """Apply a native multi-stop DrawingML linear gradient fill (with per-stop alpha) to any shape."""
    spPr = shape._element.spPr
    _clear_fills(spPr)
    grad = _make_grad_fill(stops, angle_deg)
    # Insert after prstGeom / custGeom so OOXML schema child order stays 100% valid
    insert_idx = 0
    for i, ch in enumerate(spPr):
        if ch.tag in (f"{{{A_NS}}}xfrm", f"{{{A_NS}}}custGeom", f"{{{A_NS}}}prstGeom"):
            insert_idx = i + 1
    spPr.insert(insert_idx, grad)


def set_radial_gradient_fill(shape, stops: Sequence[Tuple[float, str, float]],
                             center_x: float = 0.5, center_y: float = 0.5):
    """Apply a native multi-stop DrawingML radial gradient fill (<a:path path='circle'>) to any shape."""
    spPr = shape._element.spPr
    _clear_fills(spPr)
    grad = _make_radial_grad_fill(stops, center_x=center_x, center_y=center_y)
    insert_idx = 0
    for i, ch in enumerate(spPr):
        if ch.tag in (f"{{{A_NS}}}xfrm", f"{{{A_NS}}}custGeom", f"{{{A_NS}}}prstGeom"):
            insert_idx = i + 1
    spPr.insert(insert_idx, grad)


def set_shape_alpha(shape, alpha_pct: float):
    spPr = shape._element.spPr
    sf = spPr.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        clr = sf.find(f"{{{A_NS}}}srgbClr")
        if clr is not None:
            for ex in clr.findall(f"{{{A_NS}}}alpha"):
                clr.remove(ex)
            etree.SubElement(clr, f"{{{A_NS}}}alpha", val=str(int(round(alpha_pct * 1000))))


def set_line_style(shape, color: Optional[str] = None, width_pt: float = 1.0,
                   alpha_pct: float = 100.0, dashed: Optional[str] = None,
                   grad_stops: Optional[Sequence[Tuple[float, str, float]]] = None,
                   grad_angle: float = 0.0):
    """Set solid or gradient stroke on a shape's <a:ln>."""
    spPr = shape._element.spPr
    for ex in spPr.findall(f"{{{A_NS}}}ln"):
        spPr.remove(ex)
    if color is None and grad_stops is None:
        ln = etree.SubElement(spPr, f"{{{A_NS}}}ln")
        etree.SubElement(ln, f"{{{A_NS}}}noFill")
        return
    ln = etree.SubElement(spPr, f"{{{A_NS}}}ln", w=str(int(round(width_pt * 12700))), cap="rnd")
    if grad_stops is not None:
        ln.append(_make_grad_fill(grad_stops, grad_angle))
    else:
        sf = etree.SubElement(ln, f"{{{A_NS}}}solidFill")
        sf.append(_make_srgb_clr(color, alpha_pct))
    if dashed:
        etree.SubElement(ln, f"{{{A_NS}}}prstDash", val=dashed)
    etree.SubElement(ln, f"{{{A_NS}}}round")


def set_shape_shadow(shape, blur_pt: float = 10.0, dist_pt: float = 4.0,
                     angle_deg: float = 90.0, color: str = "0E0B09", alpha_pct: float = 35.0):
    """Add or update <a:outerShdw> on a shape without clobbering sibling effects (e.g. softEdge, glow, reflection)."""
    spPr = shape._element.spPr
    eff = _get_or_add_effect_lst(spPr)
    _upsert_effect(eff, "outerShdw", _make_outer_shadow_el(blur_pt, dist_pt, angle_deg, color, alpha_pct))


def set_soft_edge(shape, radius_pt: float = 18.0):
    """Apply native DrawingML <a:softEdge> feathering while preserving sibling effects (e.g. outerShdw)."""
    spPr = shape._element.spPr
    eff = _get_or_add_effect_lst(spPr)
    soft = etree.Element(f"{{{A_NS}}}softEdge", rad=str(int(round(max(0.0, radius_pt) * 12700))))
    _upsert_effect(eff, "softEdge", soft)


def add_radial_glow(slide, cx: float, cy: float, diameter: float,
                    core_hex: str, edge_hex: Optional[str] = None,
                    alpha_core: float = 42.0, soft_edge_pt: float = 18.0,
                    name: str = "RadialGlow"):
    """
    Add a seamless, borderless volumetric light halo using native radial gradient + softEdge.
    100% PowerPoint-native editable Oval; compatible with !!name Morph pairing.
    """
    x = cx - diameter / 2.0
    y = cy - diameter / 2.0
    edge = edge_hex or core_hex
    orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(diameter), Inches(diameter))
    orb.name = name
    set_radial_gradient_fill(orb, [
        (0.0, core_hex, alpha_core),
        (52.0, edge, alpha_core * 0.42),
        (100.0, edge, 0.0),
    ])
    set_line_style(orb, None)
    orb.shadow.inherit = False
    if soft_edge_pt > 0:
        set_soft_edge(orb, soft_edge_pt)
    return orb


def add_gradient_scrim(slide, x: float, y: float, w: float, h: float,
                       stops: Sequence[Tuple[float, str, float]], angle_deg: float = 90.0):
    """Add a borderless native translucent gradient scrim for smooth visual blending."""
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    set_gradient_fill(shp, stops, angle_deg)
    set_line_style(shp, None)
    shp.shadow.inherit = False
    return shp


# ==============================================================================
# 2. NATIVE CUBIC BEZIER GEOMETRY & PICTURE-FILL MASK ENGINE (<a:custGeom>)
# ==============================================================================

def _build_cust_geom(commands: Sequence[Tuple], closed: bool = True):
    """
    Build an ISO-valid <a:custGeom> from normalized [0..1] commands:
      ('M', x, y)
      ('L', x, y)
      ('C', cx1, cy1, cx2, cy2, x, y)
      ('Z',) closes the current contour before the next move.
    """
    cust = etree.Element(f"{{{A_NS}}}custGeom")
    etree.SubElement(cust, f"{{{A_NS}}}avLst")
    etree.SubElement(cust, f"{{{A_NS}}}gdLst")
    etree.SubElement(cust, f"{{{A_NS}}}ahLst")
    etree.SubElement(cust, f"{{{A_NS}}}cxnLst")
    etree.SubElement(cust, f"{{{A_NS}}}rect", l="l", t="t", r="r", b="b")
    pathLst = etree.SubElement(cust, f"{{{A_NS}}}pathLst")
    path = etree.SubElement(pathLst, f"{{{A_NS}}}path", w=str(COORD_SCALE), h=str(COORD_SCALE))

    def pt(v):
        return str(int(round(v * COORD_SCALE)))

    for cmd in commands:
        op = cmd[0]
        if op == "M":
            mv = etree.SubElement(path, f"{{{A_NS}}}moveTo")
            etree.SubElement(mv, f"{{{A_NS}}}pt", x=pt(cmd[1]), y=pt(cmd[2]))
        elif op == "L":
            ln = etree.SubElement(path, f"{{{A_NS}}}lnTo")
            etree.SubElement(ln, f"{{{A_NS}}}pt", x=pt(cmd[1]), y=pt(cmd[2]))
        elif op == "C":
            cb = etree.SubElement(path, f"{{{A_NS}}}cubicBezTo")
            etree.SubElement(cb, f"{{{A_NS}}}pt", x=pt(cmd[1]), y=pt(cmd[2]))
            etree.SubElement(cb, f"{{{A_NS}}}pt", x=pt(cmd[3]), y=pt(cmd[4]))
            etree.SubElement(cb, f"{{{A_NS}}}pt", x=pt(cmd[5]), y=pt(cmd[6]))
        elif op == "Z":
            etree.SubElement(path, qn("a:close"))
    if closed and (not len(path) or path[-1].tag != qn("a:close")):
        etree.SubElement(path, f"{{{A_NS}}}close")
    return cust


def _replace_with_cust_geom(shape, commands: Sequence[Tuple], closed: bool = True):
    spPr = shape._element.spPr
    for tag in ("prstGeom", "custGeom"):
        for ex in spPr.findall(f"{{{A_NS}}}{tag}"):
            spPr.remove(ex)
    cust = _build_cust_geom(commands, closed=closed)
    # Insert right after <a:xfrm>
    insert_idx = 0
    for i, ch in enumerate(spPr):
        if ch.tag == f"{{{A_NS}}}xfrm":
            insert_idx = i + 1
            break
    spPr.insert(insert_idx, cust)


def add_bezier_shape(slide, x: float, y: float, w: float, h: float,
                     commands: Sequence[Tuple], closed: bool = True,
                     fill: Optional[str] = None, fill_alpha: float = 100.0,
                     grad_stops: Optional[Sequence[Tuple[float, str, float]]] = None,
                     grad_angle: float = 0.0,
                     stroke: Optional[str] = None, stroke_pt: float = 1.5,
                     stroke_alpha: float = 100.0,
                     stroke_grad: Optional[Sequence[Tuple[float, str, float]]] = None,
                     shadow: Optional[dict] = None, name: str = "BezierShape"):
    """Create a 100% native editable PowerPoint cubic Bezier freeform shape."""
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.name = name
    _replace_with_cust_geom(shp, commands, closed=closed)

    if grad_stops is not None:
        set_gradient_fill(shp, grad_stops, grad_angle)
    elif fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
        if fill_alpha < 100.0:
            set_shape_alpha(shp, fill_alpha)
    else:
        shp.fill.background()

    set_line_style(shp, color=stroke, width_pt=stroke_pt, alpha_pct=stroke_alpha,
                   grad_stops=stroke_grad, grad_angle=grad_angle)
    shp.shadow.inherit = False
    if shadow:
        set_shape_shadow(shp, **shadow)
    return shp


def compute_focal_crop(
    img_w: int,
    img_h: int,
    box_w: float,
    box_h: float,
    focal_x: float = 0.5,
    focal_y: float = 0.5,
    zoom: float = 1.0,
    place_x: float = 0.5,
    place_y: float = 0.5,
) -> Tuple[float, float, float, float]:
    """
    Compute exact aspect-ratio-preserving crop fractions (cL, cT, cR, cB) in [0..1]
    so an image fills (box_w, box_h) with ZERO stretching while placing normalized
    subject coordinate (focal_x, focal_y) near (place_x, place_y) inside the box
    at the requested `zoom >= 1.0`.
    """
    z = max(1.0, float(zoom))
    img_ar = img_w / float(max(1, img_h))
    box_ar = box_w / float(max(1e-6, box_h))
    if img_ar >= box_ar:
        base_vis_w = box_ar / img_ar
        base_vis_h = 1.0
    else:
        base_vis_w = 1.0
        base_vis_h = img_ar / box_ar

    vis_w = max(0.02, min(1.0, base_vis_w / z))
    vis_h = max(0.02, min(1.0, base_vis_h / z))

    cL = max(0.0, min(1.0 - vis_w, focal_x - place_x * vis_w))
    cT = max(0.0, min(1.0 - vis_h, focal_y - place_y * vis_h))
    cR = max(0.0, 1.0 - (cL + vis_w))
    cB = max(0.0, 1.0 - (cT + vis_h))
    return cL, cT, cR, cB


def add_picture_cover(
    slide,
    img_path: str,
    x: float,
    y: float,
    w: float,
    h: float,
    focal_x: float = 0.5,
    focal_y: float = 0.5,
    zoom: float = 1.0,
    place_x: float = 0.5,
    place_y: float = 0.5,
    name: str = "CoverPicture",
):
    """Insert a native replaceable PowerPoint picture filling (x, y, w, h) with focal-point crop."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    cL, cT, cR, cB = compute_focal_crop(
        iw, ih, w, h, focal_x=focal_x, focal_y=focal_y, zoom=zoom, place_x=place_x, place_y=place_y
    )
    pic = slide.shapes.add_picture(img_path, Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    pic.crop_left = cL
    pic.crop_top = cT
    pic.crop_right = cR
    pic.crop_bottom = cB
    return pic, (cL, cT, cR, cB)


def place_shape_zorder(shape, anchor, position: str = "behind") -> None:
    """Move `shape` immediately 'behind' or 'in_front' of `anchor` in the slide's z-order tree."""
    if position == "behind":
        anchor._element.addprevious(shape._element)
    elif position == "in_front":
        anchor._element.addnext(shape._element)
    else:
        raise ValueError(f"position must be 'behind' or 'in_front', got {position!r}")


def _set_picture_fill(shape, slide, image_source, crop):
    _, relationship = slide.part.get_or_add_image_part(image_source)
    properties = shape._element.spPr
    _clear_fills(properties)
    fill = etree.Element(qn("a:blipFill"), dpi="0", rotWithShape="1")
    etree.SubElement(fill, qn("a:blip"), {qn("r:embed"): relationship})
    attributes = {}
    for side, fraction in zip(("l", "t", "r", "b"), crop):
        if value := int(round(fraction * 100000)):
            attributes[side] = str(value)
    etree.SubElement(fill, qn("a:srcRect"), attributes)
    etree.SubElement(etree.SubElement(fill, qn("a:stretch")), qn("a:fillRect"))
    geometry = properties.find(qn("a:custGeom"))
    if geometry is None:
        geometry = properties.find(qn("a:prstGeom"))
    geometry.addnext(fill)


def add_bezier_picture(slide, img_path: str, x: float, y: float, w: float, h: float,
                       commands: Sequence[Tuple],
                       stroke: Optional[str] = None, stroke_pt: float = 0.0,
                       stroke_alpha: float = 100.0,
                       focal_x: float = 0.5, focal_y: float = 0.5,
                       zoom: float = 1.0, place_x: float = 0.5, place_y: float = 0.5,
                       shadow: Optional[dict] = None, name: str = "BezierPicture"):
    """
    Create a 100% native PowerPoint cubic Bezier shape filled with an unstretched photo
    (<a:custGeom> + <a:blipFill> with exact aspect-ratio-preserving <a:srcRect> crop).
    Users can click 'Edit Points' or 'Format Shape -> Picture Fill -> Insert' directly in PowerPoint!
    """
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.name = name
    _replace_with_cust_geom(shp, commands, closed=True)

    # Compute exact <a:srcRect> crop so the photo fills (w, h) with ZERO stretching!
    with Image.open(img_path) as im:
        iw, ih = im.size
    crop = compute_focal_crop(
        iw, ih, w, h, focal_x=focal_x, focal_y=focal_y, zoom=zoom, place_x=place_x, place_y=place_y
    )
    _set_picture_fill(shp, slide, img_path, crop)

    if stroke and stroke_pt > 0:
        set_line_style(shp, color=stroke, width_pt=stroke_pt, alpha_pct=stroke_alpha)
    else:
        set_line_style(shp, None)

    shp.shadow.inherit = False
    if shadow:
        set_shape_shadow(shp, **shadow)
    return shp


def polygon_commands(sides=3, rotation_deg=0.0, vertices=None) -> List[Tuple]:
    """Return a closed M/L path in the unit box. Regular polygons start at the top."""
    if vertices is None:
        if isinstance(sides, bool) or not isinstance(sides, int) or sides < 3:
            raise ValueError("A regular polygon needs at least three sides")
        if not math.isfinite(rotation_deg):
            raise ValueError("rotation_deg must be finite")
        origin = math.radians(rotation_deg % 360 - 90)
        points = [(0.5 + 0.5 * math.cos(origin + math.tau * i / sides),
                   0.5 + 0.5 * math.sin(origin + math.tau * i / sides)) for i in range(sides)]
    else:
        points = [(float(x), float(y)) for x, y in vertices]
        if points and points[-1] == points[0]:
            points.pop()
        if len(set(points)) < 3 or any(not (0 <= x <= 1 and 0 <= y <= 1) for x, y in points):
            raise ValueError("Supply at least three distinct vertices in the [0, 1] unit box")
    return [("M", *points[0]), *(("L", *point) for point in points[1:]), ("L", *points[0])]


def fade_image_alpha(src_path, out_path, direction="left", start_pct=0.0, end_pct=38.0) -> str:
    """Multiply the original alpha by an edge-to-interior smoothstep mask."""
    if direction not in {"left", "right", "top", "bottom", "radial"}:
        raise ValueError(f"Unknown fade direction: {direction!r}")
    if not 0 <= start_pct < end_pct <= 100:
        raise ValueError("Require 0 <= start_pct < end_pct <= 100")
    with Image.open(src_path) as original:
        pixels = np.array(ImageOps.exif_transpose(original).convert("RGBA"))
    height, width = pixels.shape[:2]
    if direction == "radial":
        x = np.linspace(-1, 1, width) if width > 1 else np.zeros(1)
        y = np.linspace(-1, 1, height) if height > 1 else np.zeros(1)
        distance = 100 * (1 - np.hypot(x[None, :], y[:, None]))
    elif direction in {"left", "right"}:
        axis = np.linspace(0, 100, width)
        distance = (axis if direction == "left" else axis[::-1])[None, :]
    else:
        axis = np.linspace(0, 100, height)
        distance = (axis if direction == "top" else axis[::-1])[:, None]
    ramp = np.clip((distance - start_pct) / (end_pct - start_pct), 0, 1)
    pixels[..., 3] = np.rint(pixels[..., 3] * ramp**2 * (3 - 2 * ramp)).astype(np.uint8)
    result = Path(out_path)
    result.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(pixels).save(result, format="PNG")
    return str(result)


def add_glass_card(
    slide, x, y, w, h, *, bg_image_path=None, slide_w=13.333, slide_h=7.5,
    blur_radius=18.0, tint_hex="FFFFFF", tint_alpha_pct=22.0, border_hex="FFFFFF",
    border_alpha_pct=55.0, border_pt=1.0, corner_radius=0.08, shadow=True,
    noise_strength=4, name="GlassCard",
):
    """Add one native rounded glass container. Blur and noise are measured in image pixels."""
    if not all(math.isfinite(v) for v in (x, y, w, h, slide_w, slide_h)) or min(w, h, slide_w, slide_h) <= 0:
        raise ValueError("Card and slide dimensions must be finite and positive")
    if not 0 <= corner_radius <= 0.5 or any(not 0 <= v <= 100 for v in (tint_alpha_pct, border_alpha_pct)):
        raise ValueError("Opacity must be within 0–100 and corner_radius within 0–0.5")
    if any(not math.isfinite(v) or v < 0 for v in (blur_radius, noise_strength, border_pt)):
        raise ValueError("Blur, noise strength, and border width must be finite and nonnegative")

    patch = None
    if bg_image_path is not None:
        if not (0 <= x < x + w <= slide_w + 1e-8 and 0 <= y < y + h <= slide_h + 1e-8):
            raise ValueError("A photo-backed glass card must lie inside the background bounds")
        with Image.open(bg_image_path) as original:
            bg = ImageOps.exif_transpose(original).convert("RGB")
        iw, ih = bg.size
        left, top, right, bottom = compute_focal_crop(iw, ih, slide_w, slide_h)
        cw, ch = iw * (1 - left - right), ih * (1 - top - bottom)
        bx, by = left * iw + x / slide_w * cw, top * ih + y / slide_h * ch
        pw, ph = w / slide_w * cw, h / slide_h * ch
        size = max(1, round(pw)), max(1, round(ph))
        blurred = bg.resize(size, Image.Resampling.LANCZOS,
                            box=(max(0, bx), max(0, by), min(iw, bx + pw), min(ih, by + ph)))
        blurred = blurred.filter(ImageFilter.GaussianBlur(blur_radius))
        tinted = Image.blend(blurred, Image.new("RGB", size, tuple(_rgb(tint_hex))), tint_alpha_pct / 100)
        if noise_strength:
            noise = np.random.default_rng(0).normal(0, noise_strength, (size[1], size[0], 1))
            pixels = np.clip(np.rint(np.asarray(tinted) + noise), 0, 255).astype(np.uint8)
            tinted = Image.fromarray(pixels)
        patch = io.BytesIO()
        tinted.save(patch, format="PNG")
        patch.seek(0)

    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    shape.adjustments[0] = corner_radius
    if patch is not None:
        _set_picture_fill(shape, slide, patch, compute_focal_crop(*size, w, h))
    else:
        stops = ((0, tint_hex, min(100, tint_alpha_pct * 1.55)), (42, tint_hex, tint_alpha_pct),
                 (100, tint_hex, tint_alpha_pct * 0.48))
        set_gradient_fill(shape, stops, angle_deg=105)
    set_line_style(shape, border_hex if border_pt else None, width_pt=border_pt, alpha_pct=border_alpha_pct)
    shape.shadow.inherit = False
    if shadow:
        set_shape_shadow(shape, blur_pt=16, dist_pt=5, alpha_pct=18)
    return shape


def add_editorial_grid(
    slide, *, cols=12, rows=6, margin_x=0.55, margin_y=0.45, color="FFFFFF",
    alpha_pct=12.0, width_pt=0.5, name_prefix="EditorialGrid",
) -> List:
    """Draw editable guide lines at each row and column boundary."""
    if any(isinstance(n, bool) or not isinstance(n, int) or n < 1 for n in (cols, rows)):
        raise ValueError("rows and cols must be positive integers")
    if not 0 <= alpha_pct <= 100 or not math.isfinite(width_pt) or width_pt <= 0:
        raise ValueError("Grid opacity must be within 0–100 and line width positive")
    prs = slide.part.package.presentation_part.presentation
    w, h = prs.slide_width.inches, prs.slide_height.inches
    if not (0 <= margin_x < w / 2 and 0 <= margin_y < h / 2):
        raise ValueError("Grid margins must leave a positive drawing area")
    left, top, right, bottom = margin_x, margin_y, w - margin_x, h - margin_y
    result = []
    for axis, count in (("V", cols), ("H", rows)):
        for i in range(count + 1):
            if axis == "V":
                x = left + (right - left) * i / count
                points = x, top, x, bottom
            else:
                y = top + (bottom - top) * i / count
                points = left, y, right, y
            line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Inches, points))
            line.name = f"{name_prefix}_GridFrame_{axis}{i + 1:02}"
            set_line_style(line, color, width_pt=width_pt, alpha_pct=alpha_pct)
            result.append(line)
    return result


def add_environment_lighting(
    slide,
    mode: str = "diagonal_sunlight",
    *,
    light_angle_deg: float = 32.0,
    direction: str = "top_right",
    shadow_color: str = "0A0708",
    shadow_opacity_pct: float = 72.0,
    soft_edge_pt: float = 28.0,
    beam_width_ratio: float = 0.34,
    beam_center_x: float = 0.44,
    beam_center_y: float = 0.50,
    ambient_falloff: bool = True,
    ambient_opacity_pct: float = 55.0,
    ambient_angle_deg: Optional[float] = None,
    light_color: str = "FFF4DC",
    light_opacity_pct: float = 12.0,
    secondary_light_color: str = "F97316",
    secondary_light_opacity_pct: float = 32.0,
    window_cols: int = 2,
    window_rows: int = 2,
    window_mullion_in: float = 0.32,
    slide_w: float = 13.333,
    slide_h: float = 7.5,
    name_prefix: str = "BgEnvLight",
) -> List:
    """Add editable lighting layers in back-to-front order.

    Angles follow on-screen coordinates. Corner sunlight uses the angle as the
    elevation above horizontal, while "top" tilts from vertical and "left_right"
    tilts from horizontal. For window_gobo the angle rotates the pane grid.
    Supply the slide dimensions in inches and place foreground content afterward.
    """
    if mode not in ("diagonal_sunlight", "window_gobo", "stage_spotlight", "dual_ambient"):
        raise ValueError(f"Unknown environment lighting mode: {mode!r}")
    if direction not in ("top_left", "top_right", "top", "left_right"):
        raise ValueError(f"Unknown light direction: {direction!r}")
    if not isinstance(name_prefix, str) or not name_prefix.lower().startswith("bg"):
        raise ValueError("name_prefix must begin with 'Bg' so choreography skips these layers")
    if not isinstance(ambient_falloff, bool):
        raise ValueError("ambient_falloff must be a bool")

    for label, value, low, high in (
        ("shadow_opacity_pct", shadow_opacity_pct, 0, 100),
        ("ambient_opacity_pct", ambient_opacity_pct, 0, 100),
        ("light_opacity_pct", light_opacity_pct, 0, 100),
        ("secondary_light_opacity_pct", secondary_light_opacity_pct, 0, 100),
        ("soft_edge_pt", soft_edge_pt, 0, math.inf),
        ("beam_width_ratio", beam_width_ratio, 0, 1),
        ("beam_center_x", beam_center_x, 0, 1),
        ("beam_center_y", beam_center_y, 0, 1),
        ("slide_w", slide_w, 0, math.inf),
        ("slide_h", slide_h, 0, math.inf),
        ("window_mullion_in", window_mullion_in, 0, math.inf),
        ("light_angle_deg", light_angle_deg, -math.inf, math.inf),
        ("ambient_angle_deg", 0 if ambient_angle_deg is None else ambient_angle_deg, -math.inf, math.inf),
    ):
        if (isinstance(value, bool) or not isinstance(value, Real) or
                not math.isfinite(value) or not low <= value <= high):
            raise ValueError(f"{label} must be finite and within [{low}, {high}]")
    if min(slide_w, slide_h, beam_width_ratio, window_mullion_in) <= 0:
        raise ValueError("Slide dimensions, beam width ratio, and window mullion must be positive")
    if any(isinstance(count, bool) or not isinstance(count, Integral) or count < 1
           for count in (window_cols, window_rows)):
        raise ValueError("window_cols and window_rows must be positive integers")
    shadow_color, light_color, secondary_light_color = map(_hex, (shadow_color, light_color, secondary_light_color))
    if any(len(color) != 6 or any(ch not in "0123456789ABCDEF" for ch in color)
           for color in (shadow_color, light_color, secondary_light_color)):
        raise ValueError("Lighting colors must be six-digit RGB hex values")

    cx, cy = beam_center_x * slide_w, beam_center_y * slide_h
    angle = math.radians(light_angle_deg % 360)
    cos_angle, sin_angle = math.cos(angle), math.sin(angle)
    sx, sy = {
        "top_left": (-abs(cos_angle), -abs(sin_angle)),
        "top_right": (abs(cos_angle), -abs(sin_angle)),
        "top": (sin_angle, -abs(cos_angle)),
        "left_right": (-abs(cos_angle), sin_angle),
    }[direction]
    source_angle = math.degrees(math.atan2(sy, sx))
    ambient_angle = source_angle if ambient_angle_deg is None else ambient_angle_deg
    beam_half = 0.5 * beam_width_ratio * slide_w
    layers = []

    def linear_fill_direction(shape):
        # Keep the gradient angle in slide coordinates on non-square shapes.
        linear = shape._element.spPr.find(f"./{qn('a:gradFill')}/{qn('a:lin')}")
        linear.set("scaled", "0")
        # Rounding near 360 degrees can otherwise exceed ST_PositiveFixedAngle.
        linear.set("ang", str(int(linear.get("ang")) % 21600000))

    def scrim(suffix, stops, angle_deg):
        shape = add_gradient_scrim(slide, 0, 0, slide_w, slide_h, stops, angle_deg=angle_deg)
        shape.name = f"{name_prefix}_{suffix}"
        linear_fill_direction(shape)
        layers.append(shape)

    def ambient(amount):
        scrim("AmbientFalloff", [(0, shadow_color, amount), (100, shadow_color, 0)], ambient_angle)

    def polygon(suffix, points, edge=soft_edge_pt, *, holes=(), **fill):
        xs, ys = zip(*points)
        left, top = min(xs), min(ys)
        width, height = max(xs) - left, max(ys) - top
        commands = []
        for contour in (points, *holes):
            commands.extend(("M" if i == 0 else "L", (x - left) / width, (y - top) / height)
                            for i, (x, y) in enumerate(contour))
            commands.append(("Z",))
        shape = add_bezier_shape(slide, left, top, width, height, commands, closed=False,
                                 name=f"{name_prefix}_{suffix}", **fill)
        if edge:
            set_soft_edge(shape, edge)
        layers.append(shape)
        return shape

    def panel_points(axis, u0, u1, v0, v1):
        ux, uy = axis
        return [(cx + ux * u - uy * v, cy + uy * u + ux * v)
                for u, v in ((u0, v0), (u1, v0), (u1, v1), (u0, v1))]

    def projected_bounds(axis, margin):
        ux, uy = axis
        corners = [(x - cx, y - cy) for x in (-margin, slide_w + margin)
                   for y in (-margin, slide_h + margin)]
        u = [ux * x + uy * y for x, y in corners]
        v = [-uy * x + ux * y for x, y in corners]
        return min(u), max(u), min(v), max(v)

    if mode == "diagonal_sunlight":
        axis = (sx, sy)
        margin = max(2.2, soft_edge_pt / 72 + 0.2)
        u0, u1, v0, v1 = projected_bounds(axis, margin)
        for suffix, lower, upper in (
            ("ShadowA", min(v0, -beam_half - margin), -beam_half),
            ("ShadowB", beam_half, max(v1, beam_half + margin)),
        ):
            polygon(suffix, panel_points(axis, u0, u1, lower, upper),
                    fill=shadow_color, fill_alpha=shadow_opacity_pct)
        if ambient_falloff:
            ambient(ambient_opacity_pct)
        if light_opacity_pct > 0:
            polygon("LightBand", panel_points(axis, u0, u1, -beam_half, beam_half),
                    edge=soft_edge_pt * 1.25, fill=light_color, fill_alpha=light_opacity_pct)

    elif mode == "window_gobo":
        axis = (cos_angle, -sin_angle if direction == "top_left" else sin_angle)
        half_w, half_h = slide_w * 0.33, slide_h * 0.37
        pane_w = (2 * half_w - (window_cols - 1) * window_mullion_in) / window_cols
        pane_h = (2 * half_h - (window_rows - 1) * window_mullion_in) / window_rows
        if min(pane_w, pane_h) <= 0:
            raise ValueError("The mullions and pane counts must fit inside the window opening")
        edge = max(8.0, soft_edge_pt * 0.65)
        margin = max(2.2, edge / 72 + 0.2)
        u0, u1, v0, v1 = projected_bounds(axis, margin)
        u0, u1 = min(u0, -half_w - margin), max(u1, half_w + margin)
        v0, v1 = min(v0, -half_h - margin), max(v1, half_h + margin)
        # Reverse each opening relative to the outer contour. The frame and
        # mullions share one fill and one soft edge, including at intersections.
        openings = []
        for row in range(window_rows):
            top = -half_h + row * (pane_h + window_mullion_in)
            for col in range(window_cols):
                left = -half_w + col * (pane_w + window_mullion_in)
                openings.append(panel_points(axis, left, left + pane_w, top, top + pane_h)[::-1])
        polygon("WindowMask", panel_points(axis, u0, u1, v0, v1), edge=edge, holes=openings,
                fill=shadow_color, fill_alpha=shadow_opacity_pct)
        if ambient_falloff:
            ambient(ambient_opacity_pct * 0.75)

    elif mode == "stage_spotlight":
        vignette = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(slide_w), Inches(slide_h))
        vignette.name = f"{name_prefix}_Vignette"
        set_radial_gradient_fill(vignette, [
            (0, shadow_color, 0), (24, shadow_color, 0),
            (62, shadow_color, shadow_opacity_pct * 0.62), (100, shadow_color, shadow_opacity_pct),
        ], center_x=beam_center_x, center_y=beam_center_y)
        set_line_style(vignette)
        vignette.shadow.inherit = False
        layers.append(vignette)
        if light_opacity_pct > 0:
            # The projector sits beyond the first upper or side edge of the canvas.
            rise = max(0.15, abs(sy))
            length = math.hypot(sx, rise)
            ux, uy = sx / length, -rise / length
            margin = max(0.6, soft_edge_pt / 72 + 0.2)
            side = ((slide_w - cx if ux > 0 else cx) + margin) / abs(ux) if ux else math.inf
            distance = min((cy + margin) / -uy, side)
            source_x, source_y = cx + ux * distance, cy + uy * distance
            nx, ny = -uy, ux
            aperture = beam_half * 0.16
            cone = polygon("LightCone", [
                (source_x - nx * aperture, source_y - ny * aperture),
                (source_x + nx * aperture, source_y + ny * aperture),
                (cx + nx * beam_half, cy + ny * beam_half),
                (cx - nx * beam_half, cy - ny * beam_half),
            ], grad_stops=[(0, light_color, light_opacity_pct), (56, light_color, light_opacity_pct * 0.65),
                           (100, light_color, light_opacity_pct * 0.2)],
                grad_angle=math.degrees(math.atan2(-uy, -ux)))
            linear_fill_direction(cone)
            layers.append(add_radial_glow(slide, cx, min(slide_h, cy + slide_h * 0.035),
                                          diameter=beam_half * 1.8, core_hex=light_color,
                                          alpha_core=light_opacity_pct * 0.82, soft_edge_pt=soft_edge_pt,
                                          name=f"{name_prefix}_LightPool"))

    else:
        if ambient_falloff:
            scrim("AmbientBase", [(0, shadow_color, ambient_opacity_pct * 0.42),
                                  (100, shadow_color, ambient_opacity_pct * 0.22)], ambient_angle)
        # Keep the glow centers in opposing parts of the canvas on any aspect ratio.
        dx = math.copysign(max(0.38, abs(sx)), sx)
        dy = math.copysign(max(0.38, abs(sy)), sy)
        spread = 0.29 / max(abs(dx), abs(dy))
        dx, dy = dx * spread * slide_w, dy * spread * slide_h
        for suffix, polarity, size, color, opacity in (
            ("PrimaryGlow", 1, 7.8, light_color, light_opacity_pct),
            ("SecondaryGlow", -1, 8.3, secondary_light_color, secondary_light_opacity_pct),
        ):
            layers.append(add_radial_glow(slide, slide_w * 0.5 + polarity * dx, slide_h * 0.5 + polarity * dy,
                                          diameter=size * min(slide_w, slide_h) / 7.5,
                                          core_hex=color, alpha_core=opacity, soft_edge_pt=soft_edge_pt * 1.25,
                                          name=f"{name_prefix}_{suffix}"))
        scrim("ColorBlend", [(0, secondary_light_color, min(10, secondary_light_opacity_pct * 0.3)),
                             (100, light_color, min(10, light_opacity_pct * 0.3))],
              math.degrees(math.atan2(dy, dx)))

    return layers


# ==============================================================================
# 3. PARAMETRIC CURVE & SILHOUETTE GENERATORS (normalized [0..1])
# ==============================================================================

def wave_band_commands(top_y0=0.22, top_y1=0.06, top_y2=0.34, top_y3=0.14,
                       bot_y0=0.82, bot_y1=0.68, bot_y2=0.96, bot_y3=0.76) -> List[Tuple]:
    """Dual S-curve horizontal wave band (ideal for landscape photo masks & ribbons)."""
    return [
        ("M", 0.0, top_y0),
        ("C", 0.28, top_y1, 0.56, top_y2, 1.0, top_y3),
        ("L", 1.0, bot_y3),
        ("C", 0.62, bot_y2, 0.30, bot_y1, 0.0, bot_y0),
    ]


def single_wave_curve_commands(y0=0.22, cy1=0.06, cy2=0.34, y3=0.14) -> List[Tuple]:
    """Open single smooth cubic Bezier curve (for offset gold/accent strokes)."""
    return [
        ("M", 0.0, y0),
        ("C", 0.28, cy1, 0.56, cy2, 1.0, y3),
    ]


def editorial_mask_commands(
    style: str = "bezier_sweep_right",
    cut_top: float = 0.28,
    cut_bot: float = 0.02,
    curve_bulge: float = 0.10,
) -> Tuple[List[Tuple], List[Tuple]]:
    """
    Generate normalized [0..1] (closed_mask_commands, open_edge_accent_commands) for
    bold asymmetric editorial picture masks.

    Styles:
      - 'bezier_sweep_right': Photo fills the right side of the mask box with a bold sweeping
        cubic Bezier curve entering from (cut_top, 0) down to (cut_bot, 1).
      - 'bezier_sweep_left': Photo fills the left side with a sweeping curve from (1-cut_top, 0)
        down to (1-cut_bot, 1).
      - 'diagonal_right': Crisp straight architectural diagonal cut on the left edge of a right-anchored photo.
      - 'diagonal_left': Crisp straight architectural diagonal cut on the right edge of a left-anchored photo.
    """
    if style == "bezier_sweep_right":
        c1x = max(0.0, min(1.0, cut_top - curve_bulge))
        c2x = max(0.0, min(1.0, cut_bot + curve_bulge * 1.4))
        edge = [("M", cut_top, 0.0), ("C", c1x, 0.34, c2x, 0.68, cut_bot, 1.0)]
        closed = edge + [("L", 1.0, 1.0), ("L", 1.0, 0.0)]
        return closed, edge
    if style == "bezier_sweep_left":
        rt = 1.0 - cut_top
        rb = 1.0 - cut_bot
        c1x = max(0.0, min(1.0, rt + curve_bulge))
        c2x = max(0.0, min(1.0, rb - curve_bulge * 1.4))
        edge = [("M", rt, 0.0), ("C", c1x, 0.34, c2x, 0.68, rb, 1.0)]
        closed = [("M", 0.0, 0.0), ("L", rt, 0.0), ("C", c1x, 0.34, c2x, 0.68, rb, 1.0), ("L", 0.0, 1.0)]
        return closed, edge
    if style == "diagonal_right":
        edge = [("M", cut_top, 0.0), ("L", cut_bot, 1.0)]
        closed = edge + [("L", 1.0, 1.0), ("L", 1.0, 0.0)]
        return closed, edge
    if style == "diagonal_left":
        rt, rb = 1.0 - cut_top, 1.0 - cut_bot
        edge = [("M", rt, 0.0), ("L", rb, 1.0)]
        closed = [("M", 0.0, 0.0), ("L", rt, 0.0), ("L", rb, 1.0), ("L", 0.0, 1.0)]
        return closed, edge
    raise ValueError(f"Unsupported editorial mask style: {style!r}")


def diagonal_fluid_commands(left_top=0.16, right_top=0.0, right_bot=0.82, left_bot=1.0) -> List[Tuple]:
    """Sweeping modern diagonal fluid Bezier band (ideal for tech/product slides)."""
    return [
        ("M", 0.0, left_top),
        ("C", 0.35, left_top - 0.14, 0.65, right_top + 0.18, 1.0, right_top),
        ("L", 1.0, right_bot),
        ("C", 0.68, right_bot + 0.14, 0.32, left_bot - 0.16, 0.0, left_bot),
    ]


def organic_blob_commands(seed: int = 7, wobble: float = 0.11, n_pts: int = 8) -> List[Tuple]:
    """Smooth closed organic Bezier blob (Catmull-Rom -> cubic Bezier conversion)."""
    rng = random.Random(seed)
    pts = []
    for i in range(n_pts):
        ang = 2 * math.pi * i / n_pts
        r = 0.42 + rng.uniform(-wobble, wobble)
        pts.append((0.5 + r * math.cos(ang), 0.5 + r * math.sin(ang)))

    cmds = [("M", pts[0][0], pts[0][1])]
    for i in range(n_pts):
        p0 = pts[(i - 1) % n_pts]
        p1 = pts[i]
        p2 = pts[(i + 1) % n_pts]
        p3 = pts[(i + 2) % n_pts]
        c1x = p1[0] + (p2[0] - p0[0]) / 6.0
        c1y = p1[1] + (p2[1] - p0[1]) / 6.0
        c2x = p2[0] - (p3[0] - p1[0]) / 6.0
        c2y = p2[1] - (p3[1] - p1[1]) / 6.0
        cmds.append(("C", c1x, c1y, c2x, c2y, p2[0], p2[1]))
    return cmds


def smooth_area_wave_commands(values: Sequence[float]) -> List[Tuple]:
    """Convert normalized [0..1] data series into a smooth cubic Bezier area silhouette."""
    n = len(values)
    xs = [i / float(n - 1) for i in range(n)]
    ys = [1.0 - max(0.05, min(0.95, v)) for v in values]
    cmds = [("M", 0.0, 1.0), ("L", xs[0], ys[0])]
    for i in range(n - 1):
        dx = (xs[i + 1] - xs[i]) * 0.45
        cmds.append(("C", xs[i] + dx, ys[i], xs[i + 1] - dx, ys[i + 1], xs[i + 1], ys[i + 1]))
    cmds.append(("L", 1.0, 1.0))
    return cmds


# ==============================================================================
# 4. NATIVE RICH TYPOGRAPHY ENGINE (GRADIENT, STROKE, SHADOW, GLOW, ALPHA, CJK FALLBACK)
# ==============================================================================

_FONT_CMAP_CACHE = {}
_FONT_METRICS_CACHE = {}

# Map common Windows CJK & Latin font family names to their physical font files
_WINDOWS_CJK_FONT_FILES = {
    "Source Han Serif SC Heavy": "Source Han Serif SC Heavy (TrueType).ttf",
    "Noto Serif SC Black": "NotoSerifSC-VF.ttf",
    "Noto Serif SC": "NotoSerifSC-VF.ttf",
    "Noto Serif SC SemiBold": "NotoSerifSC-VF.ttf",
    "Noto Serif SC Medium": "NotoSerifSC-VF.ttf",
    "STZhongsong": "STZHONGS.TTF",
    "STXinwei": "STXINWEI.TTF",
    "STXingkai": "STXINGKA.TTF",
    "STKaiti": "STKAITI.TTF",
    "STLiti": "STLITI.TTF",
    "STSong": "STSONG.TTF",
    "STFangsong": "STFANGSO.TTF",
    "Noto Sans SC Black": "NotoSansSC-VF.ttf",
    "Noto Sans SC Bold": "Noto Sans SC Bold (TrueType).otf",
    "Noto Sans SC": "NotoSansSC-VF.ttf",
    "Noto Sans SC Medium": "Noto Sans SC Medium (TrueType).otf",
    "Microsoft YaHei": "msyh.ttc",
    "Microsoft YaHei Bold": "msyhbd.ttc",
    "SimSun": "simsun.ttc",
    "SimHei": "simhei.ttf",
}

_WINDOWS_LATIN_FONT_FILES = {
    ("Segoe UI", False): "segoeui.ttf",
    ("Segoe UI", True): "segoeuib.ttf",
    ("Arial", False): "arial.ttf",
    ("Arial", True): "arialbd.ttf",
    ("Calibri", False): "calibri.ttf",
    ("Calibri", True): "calibrib.ttf",
    ("Cambria", False): "cambria.ttc",
    ("Cambria", True): "cambriab.ttf",
    ("Times New Roman", False): "times.ttf",
    ("Times New Roman", True): "timesbd.ttf",
    ("Georgia", False): "georgia.ttf",
    ("Georgia", True): "georgiab.ttf",
    ("Consolas", False): "consola.ttf",
    ("Consolas", True): "consolab.ttf",
    ("Constantia", False): "constan.ttf",
    ("Constantia", True): "constanb.ttf",
    ("Bahnschrift", False): "bahnschrift.ttf",
    ("Bahnschrift", True): "bahnschrift.ttf",
    ("Microsoft YaHei", False): "msyh.ttc",
    ("Microsoft YaHei", True): "msyhbd.ttc",
}

_CJK_FALLBACK_CHAINS = {
    "serif_heavy": ["Noto Serif SC Black", "STZhongsong", "SimSun"],
    "serif":       ["STZhongsong", "Noto Serif SC", "STSong", "SimSun"],
    "calligraphy": ["STXingkai", "STKaiti", "STZhongsong", "SimSun"],
    "sans":        ["Noto Sans SC", "Microsoft YaHei", "SimHei"],
}


def _get_font_cmap(font_name: str):
    if font_name in _FONT_CMAP_CACHE:
        return _FONT_CMAP_CACHE[font_name]
    known = _WINDOWS_CJK_FONT_FILES.get(font_name) or _WINDOWS_LATIN_FONT_FILES.get((font_name, False))
    face = find_font_face(font_name, known_filename=known)
    if face is None:
        _FONT_CMAP_CACHE[font_name] = None
        return None
    try:
        from fontTools.ttLib import TTFont
        path, index, _ = face
        with TTFont(path, fontNumber=index) as tt:
            cmap = set(tt.getBestCmap() or {})
        _FONT_CMAP_CACHE[font_name] = cmap
        return cmap
    except Exception:
        _FONT_CMAP_CACHE[font_name] = None
        return None


def check_font_coverage(text: str, font_name: str) -> List[str]:
    """Return list of non-whitespace characters in `text` missing from `font_name`."""
    cmap = _get_font_cmap(font_name)
    if cmap is None:
        return []
    seen = set()
    missing = []
    for ch in text:
        if ch.isspace() or ch in seen:
            continue
        seen.add(ch)
        if ord(ch) not in cmap:
            missing.append(ch)
    return missing


def resolve_safe_cjk_font(text: str, preferred_font: str,
                          category: str = "serif_heavy") -> Tuple[str, List[str]]:
    """
    Check if `preferred_font` covers every glyph in `text`.
    If rare CJK chars are missing (e.g., '祇' in Source Han Serif SC Heavy),
    automatically resolve to the nearest typographically matched complete CJK font.
    Returns: (resolved_font_name, missing_chars_in_preferred)
    """
    missing = check_font_coverage(text, preferred_font)
    if not missing:
        return preferred_font, []
    chain = _CJK_FALLBACK_CHAINS.get(category, _CJK_FALLBACK_CHAINS["serif"])
    for cand in chain:
        if cand == preferred_font:
            continue
        if _get_font_cmap(cand) is not None and not check_font_coverage(text, cand):
            return cand, missing
    return preferred_font, missing


def style_run(run, ea_font: str = "STZhongsong", latin_font: Optional[str] = None,
              size_pt: float = 20.0, color: Optional[str] = "24201C",
              text_alpha_pct: float = 100.0, bold: bool = False,
              italic: bool = False, tracking_pt: float = 0.0,
              grad_stops: Optional[Sequence[Tuple[float, str, float]]] = None,
              grad_angle: float = 90.0,
              stroke_color: Optional[str] = None, stroke_pt: float = 0.0,
              stroke_alpha: float = 100.0, hollow: bool = False,
              shadow: Optional[dict] = None,
              glow: Optional[dict] = None,
              auto_fallback: bool = True, fallback_category: str = "serif_heavy"):
    """
    Apply full native DrawingML text effects to a python-pptx Run:
      - Dual CJK (<a:ea>) + Latin (<a:latin>) font pairing
      - Automatic rare-CJK missing-glyph check & fallback (via fontTools)
      - Native text gradient fill (<a:gradFill>)
      - Native text transparency (text_alpha_pct on <a:solidFill>)
      - Native text outline stroke (<a:ln>), including hollow stroked display text
      - Native drop shadow (<a:outerShdw>) and/or subtle glow (<a:glow>)
      - Exact letter-spacing / tracking (spc in hundredths of a point)
    """
    if auto_fallback and run.text:
        ea_font, _ = resolve_safe_cjk_font(run.text, ea_font, category=fallback_category)

    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    rPr = run._r.get_or_add_rPr()

    if abs(tracking_pt) > 0.01:
        rPr.set("spc", str(int(round(tracking_pt * 100))))

    for tag in ("ln", "noFill", "solidFill", "gradFill", "effectLst", "latin", "ea", "cs"):
        for ex in rPr.findall(f"{{{A_NS}}}{tag}"):
            rPr.remove(ex)

    # ISO OOXML order inside <a:rPr>: ln -> fill -> effectLst -> latin -> ea -> cs
    if stroke_color and stroke_pt > 0:
        ln = etree.SubElement(rPr, f"{{{A_NS}}}ln", w=str(int(round(stroke_pt * 12700))), cap="rnd")
        sf = etree.SubElement(ln, f"{{{A_NS}}}solidFill")
        sf.append(_make_srgb_clr(stroke_color, stroke_alpha))
        etree.SubElement(ln, f"{{{A_NS}}}round")

    if hollow:
        etree.SubElement(rPr, f"{{{A_NS}}}noFill")
    elif grad_stops is not None:
        rPr.append(_make_grad_fill(grad_stops, grad_angle))
    elif color is not None:
        sf = etree.SubElement(rPr, f"{{{A_NS}}}solidFill")
        sf.append(_make_srgb_clr(color, text_alpha_pct))

    if shadow or glow:
        eff = etree.SubElement(rPr, f"{{{A_NS}}}effectLst")
        if glow:
            g_rad = glow.get("radius_pt", 6.0)
            g_col = glow.get("color", "6CD9E8")
            g_alp = glow.get("alpha_pct", 38.0)
            gl = etree.SubElement(eff, f"{{{A_NS}}}glow", rad=str(int(round(g_rad * 12700))))
            gl.append(_make_srgb_clr(g_col, g_alp))
        if shadow:
            shdw_eff = _make_outer_shadow(**shadow)
            for child in shdw_eff:
                eff.append(child)

    lat = latin_font or ea_font
    etree.SubElement(rPr, f"{{{A_NS}}}latin", typeface=lat)
    etree.SubElement(rPr, f"{{{A_NS}}}ea", typeface=ea_font)
    etree.SubElement(rPr, f"{{{A_NS}}}cs", typeface=lat)


def add_styled_textbox(slide, x: float, y: float, w: float, h: float,
                       paragraphs: Sequence[Sequence[dict]],
                       align=PP_ALIGN.LEFT, line_spacing: float = 1.32,
                       space_before_pt: float = 0.0, space_after_pt: float = 0.0,
                       rotation: float = 0.0, name: str = "StyledText"):
    """
    Add a zero-margin editable textbox with rich native DrawingML typography.
    Each paragraph is a list of dicts: {'text': '...', 'ea_font': ..., 'size_pt': ..., ...}
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    if abs(rotation) > 0.01:
        tb.rotation = rotation
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

    for idx, runs in enumerate(paragraphs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if space_before_pt > 0 and idx > 0:
            p.space_before = Pt(space_before_pt)
        if space_after_pt > 0 and idx < len(paragraphs) - 1:
            p.space_after = Pt(space_after_pt)
        for spec in runs:
            r = p.add_run()
            r.text = spec["text"]
            kw = {k: v for k, v in spec.items() if k != "text"}
            style_run(r, **kw)
    return tb


def _is_cjk_char(ch: str) -> bool:
    cp = ord(ch)
    return (
        0x2E80 <= cp <= 0x9FFF
        or 0xF900 <= cp <= 0xFAFF
        or 0xFE30 <= cp <= 0xFE4F
        or 0xFF00 <= cp <= 0xFFEF
        or 0x20000 <= cp <= 0x2FA1F
        or ch in "，。！？、；：“”‘’（）【】《》—…·"
    )


def _get_font_metrics(font_name: str, bold: bool = False):
    """Return cached (units_per_em, cmap_dict, hmtx_dict, line_height_ratio, has_bold_face) or None."""
    key = (font_name, bool(bold))
    if key in _FONT_METRICS_CACHE:
        return _FONT_METRICS_CACHE[key]

    fname = _WINDOWS_LATIN_FONT_FILES.get((font_name, bool(bold)))
    if not fname:
        if bold and f"{font_name} Bold" in _WINDOWS_CJK_FONT_FILES:
            fname = _WINDOWS_CJK_FONT_FILES[f"{font_name} Bold"]
        else:
            fname = _WINDOWS_CJK_FONT_FILES.get(font_name) or _WINDOWS_LATIN_FONT_FILES.get((font_name, False))

    face = find_font_face(font_name, bold=bold, known_filename=fname)
    if face is None:
        _FONT_METRICS_CACHE[key] = None
        return None
    try:
        from fontTools.ttLib import TTFont
        path, index, actual_bold = face
        with TTFont(path, fontNumber=index) as tt:
            upm = float(tt["head"].unitsPerEm or 1000)
            cmap = dict(tt.getBestCmap() or {})
            hmtx = dict(tt["hmtx"].metrics)
            lh_ratio = 1.24
            if "OS/2" in tt:
                os2 = tt["OS/2"]
                asc = getattr(os2, "usWinAscent", 0) or abs(getattr(os2, "sTypoAscender", 0))
                desc = getattr(os2, "usWinDescent", 0) or abs(getattr(os2, "sTypoDescender", 0))
                if asc + desc > 0:
                    lh_ratio = max(1.12, min(1.42, (asc + desc) / upm))
        res = (upm, cmap, hmtx, lh_ratio, actual_bold)
        _FONT_METRICS_CACHE[key] = res
        return res
    except Exception:
        _FONT_METRICS_CACHE[key] = None
        return None


def _char_advance_pt(ch: str, ea_font: str, latin_font: str, size_pt: float,
                     bold: bool = False, tracking_pt: float = 0.0) -> float:
    is_cjk = _is_cjk_char(ch)
    font_name = ea_font if is_cjk else latin_font
    metrics = _get_font_metrics(font_name, bold=bold)
    if metrics is not None:
        upm, cmap, hmtx, _, has_bold_face = metrics
        gname = cmap.get(ord(ch))
        if gname and gname in hmtx:
            adv_ratio = hmtx[gname][0] / upm
            # Synthetic bold widens Latin slightly when no dedicated bold file is loaded
            if bold and not has_bold_face and not is_cjk:
                adv_ratio *= 1.06
            return adv_ratio * size_pt + tracking_pt
    # Calibrated fallback when physical font file is unavailable
    if is_cjk:
        return size_pt * 1.0 + tracking_pt
    if ch == " ":
        return size_pt * 0.28 + tracking_pt
    if ch.isupper():
        return size_pt * (0.68 if bold else 0.63) + tracking_pt
    return size_pt * (0.55 if bold else 0.51) + tracking_pt


def measure_text_box(paragraphs: Sequence[Sequence[dict]],
                     w: float,
                     h: Optional[float] = None,
                     line_spacing: float = 1.32,
                     space_before_pt: float = 0.0,
                     space_after_pt: float = 0.0,
                     margin_h_in: float = 0.0,
                     margin_v_in: float = 0.0) -> dict:
    """
    Estimate wrapped line count, required box height (inches), and overflow status for the
    exact same `paragraphs` payload passed to `add_styled_textbox()`.

    Uses physical TTFont glyph advance metrics (via fontTools) + `resolve_safe_cjk_font()`
    fallback resolution so mixed CJK/Latin titles, narrow multi-line body columns, and
    rare-CJK fallback runs closely match Microsoft PowerPoint's actual line wrapping.
    """
    avail_w_pt = max(1.0, (w - 2.0 * margin_h_in) * 72.0)
    # Small 1.5% safety factor for PowerPoint kerning/subpixel rounding
    wrap_limit_pt = avail_w_pt * 0.985

    all_lines: List[str] = []
    max_line_w_pt = 0.0
    total_h_pt = margin_v_in * 2.0 * 72.0
    resolved_fonts = []

    for p_idx, runs in enumerate(paragraphs):
        if p_idx > 0 and space_before_pt > 0:
            total_h_pt += space_before_pt

        # Tokenize paragraph into atomic wrappable chunks: [(text, width_pt, size_pt, lh_ratio, is_space)]
        tokens = []
        p_default_size = 0.0
        p_default_lh = 1.24

        for spec in runs:
            raw_text = spec.get("text", "")
            ea_pref = spec.get("ea_font", "STZhongsong")
            auto_fb = spec.get("auto_fallback", True)
            fb_cat = spec.get("fallback_category", "serif_heavy")
            ea_font = ea_pref
            if auto_fb and raw_text:
                ea_font, missing = resolve_safe_cjk_font(raw_text, ea_pref, category=fb_cat)
                if missing:
                    resolved_fonts.append((ea_pref, ea_font, missing))
            lat_font = spec.get("latin_font") or ea_font
            size_pt = float(spec.get("size_pt", 20.0))
            bold = bool(spec.get("bold", False))
            tracking_pt = float(spec.get("tracking_pt", 0.0))

            run_lh = 1.24
            m_ea = _get_font_metrics(ea_font, bold=bold)
            if m_ea is not None:
                run_lh = m_ea[3]
            elif lat_font:
                m_lat = _get_font_metrics(lat_font, bold=bold)
                if m_lat is not None:
                    run_lh = m_lat[3]

            p_default_size = max(p_default_size, size_pt)
            p_default_lh = max(p_default_lh, run_lh)

            # Split explicit newlines first
            segments = raw_text.split("\n")
            for seg_i, seg in enumerate(segments):
                if seg_i > 0:
                    tokens.append(("\n", 0.0, size_pt, run_lh, False))
                buf = ""
                buf_w = 0.0
                for ch in seg:
                    cw = _char_advance_pt(ch, ea_font, lat_font, size_pt, bold=bold, tracking_pt=tracking_pt)
                    if _is_cjk_char(ch):
                        if buf:
                            tokens.append((buf, buf_w, size_pt, run_lh, buf.isspace()))
                            buf, buf_w = "", 0.0
                        tokens.append((ch, cw, size_pt, run_lh, False))
                    elif ch.isspace():
                        if buf:
                            tokens.append((buf, buf_w, size_pt, run_lh, False))
                            buf, buf_w = "", 0.0
                        tokens.append((ch, cw, size_pt, run_lh, True))
                    else:
                        buf += ch
                        buf_w += cw
                if buf:
                    tokens.append((buf, buf_w, size_pt, run_lh, False))

        if p_default_size <= 0.0:
            p_default_size = 12.0

        # Greedy line wrap matching PowerPoint's word-wrap rules (per-line actual font size)
        cur_txt = ""
        cur_w = 0.0
        cur_size = 0.0
        cur_lh = 0.0
        p_lines = []

        def _flush():
            nonlocal cur_txt, cur_w, cur_size, cur_lh, max_line_w_pt
            eff_sz = cur_size if cur_size > 0.0 else p_default_size
            eff_lh = cur_lh if cur_lh > 0.0 else p_default_lh
            p_lines.append((cur_txt.rstrip(), cur_w, eff_sz, eff_lh))
            if cur_w > max_line_w_pt:
                max_line_w_pt = cur_w
            cur_txt = ""
            cur_w = 0.0
            cur_size = 0.0
            cur_lh = 0.0

        for tok_txt, tok_w, tok_sz, tok_lh, is_sp in tokens:
            if tok_txt == "\n":
                _flush()
                continue
            if cur_txt and (cur_w + tok_w > wrap_limit_pt):
                if is_sp:
                    _flush()
                    continue
                _flush()
            # If a single long Latin token exceeds the entire line width, split by char
            if not cur_txt and tok_w > wrap_limit_pt and len(tok_txt) > 1:
                avg_cw = tok_w / len(tok_txt)
                for ch in tok_txt:
                    if cur_txt and cur_w + avg_cw > wrap_limit_pt:
                        _flush()
                    cur_txt += ch
                    cur_w += avg_cw
                    cur_size = max(cur_size, tok_sz)
                    cur_lh = max(cur_lh, tok_lh)
                continue
            if not cur_txt and is_sp:
                continue
            cur_txt += tok_txt
            cur_w += tok_w
            cur_size = max(cur_size, tok_sz)
            cur_lh = max(cur_lh, tok_lh)

        if cur_txt or not p_lines:
            _flush()

        for l_idx, (l_txt, _, l_sz, l_lh) in enumerate(p_lines):
            all_lines.append(l_txt)
            # Single-line or final line does not add trailing line-spacing gap below descent
            if len(p_lines) == 1 and len(paragraphs) == 1:
                total_h_pt += l_sz * l_lh
            else:
                eff_ls = line_spacing if (l_idx < len(p_lines) - 1 or len(paragraphs) > 1) else max(1.0, line_spacing * 0.92)
                total_h_pt += l_sz * l_lh * eff_ls

        if p_idx < len(paragraphs) - 1 and space_after_pt > 0:
            total_h_pt += space_after_pt

    req_h_in = round(total_h_pt / 72.0, 3)
    max_line_w_in = round(max_line_w_pt / 72.0, 3)
    avail_w_in = round(avail_w_pt / 72.0, 3)

    width_overflow = max_line_w_pt > avail_w_pt + 0.5
    width_overflow_in = round(max(0.0, (max_line_w_pt - avail_w_pt) / 72.0), 3)
    height_overflow = (h is not None) and (req_h_in > h + 0.01)
    height_overflow_in = round(max(0.0, req_h_in - h), 3) if h is not None else 0.0
    overflow = bool(width_overflow or height_overflow)

    return {
        "line_count": len(all_lines),
        "lines": all_lines,
        "required_height_in": req_h_in,
        "available_height_in": h,
        "available_width_in": avail_w_in,
        "max_line_width_in": max_line_w_in,
        "width_overflow": width_overflow,
        "width_overflow_in": width_overflow_in,
        "height_overflow": height_overflow,
        "height_overflow_in": height_overflow_in,
        "overflow": overflow,
        "overflow_in": height_overflow_in,
        "resolved_fonts": resolved_fonts,
    }


# ==============================================================================
# 5. AUTOMATIC FOREGROUND CUTOUT & TACTILE TEXTURE ENGINE (OpenCV + Pillow)
# ==============================================================================

def auto_cutout_foreground(src_path: str, out_path: str, mode: str = "grabcut",
                           rect_margin: float = 0.06, feather_px: float = 1.5,
                           bg_tolerance: int = 34, keep_largest_n: int = 0,
                           remove_interior_bg: bool = False) -> str:
    """
    Automatically remove background and export a clean transparent RGBA PNG.
    Modes:
      - 'grabcut': OpenCV GrabCut foreground segmentation (best for hero objects/buildings)
      - 'border' : Smart flood-fill from image corners/edges (best for studio/solid/sky bg)
      - 'light'  : Remove bright white/cream studio backgrounds cleanly
      - 'dark'   : Remove pure black/dark studio backgrounds cleanly
    keep_largest_n: if > 0, keep only the N largest connected foreground regions (drops stray
                    watermarks, floating specks, and edge artifacts).
    """
    import cv2

    data = np.fromfile(src_path, dtype=np.uint8)
    bgr = cv2.imdecode(data, cv2.IMREAD_COLOR) if data.size else None
    if bgr is None:
        raise ValueError(f"Cannot decode image: {src_path}")
    h, w = bgr.shape[:2]

    if mode == "grabcut":
        mask = np.zeros((h, w), np.uint8)
        bgd = np.zeros((1, 65), np.float64)
        fgd = np.zeros((1, 65), np.float64)
        mx = max(4, int(w * rect_margin))
        my = max(4, int(h * rect_margin))
        rect = (mx, my, w - 2 * mx, h - 2 * my)
        cv2.grabCut(bgr, mask, rect, bgd, fgd, 5, cv2.GC_INIT_WITH_RECT)
        alpha = np.where((mask == 2) | (mask == 0), 0, 255).astype(np.uint8)
        kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        alpha = cv2.morphologyEx(alpha, cv2.MORPH_OPEN, kernel, iterations=1)
        alpha = cv2.morphologyEx(alpha, cv2.MORPH_CLOSE, kernel, iterations=1)
    elif mode == "border":
        lab = cv2.cvtColor(bgr, cv2.COLOR_BGR2LAB).astype(np.float32)
        corners = [lab[2, 2], lab[2, w - 3], lab[h - 3, 2], lab[h - 3, w - 3]]
        bg_ref = np.median(corners, axis=0)
        dist = np.linalg.norm(lab - bg_ref, axis=2)
        bg_mask = (dist < bg_tolerance).astype(np.uint8)
        num_labels, labels = cv2.connectedComponents(bg_mask)
        border_labels = set(np.concatenate([
            labels[0, :], labels[-1, :], labels[:, 0], labels[:, -1]
        ])) - {0}
        is_bg = np.isin(labels, list(border_labels))
        if remove_interior_bg:
            # Also clear enclosed background holes (e.g., white gaps between leaves/branches)
            is_bg = is_bg | (dist < bg_tolerance * 0.78)
        alpha = np.where(is_bg, 0, 255).astype(np.uint8)
    elif mode == "light":
        gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
        alpha = np.clip((250 - gray) * (255.0 / max(1, bg_tolerance)), 0, 255).astype(np.uint8)
    elif mode == "dark":
        gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
        alpha = np.clip((gray - 12) * (255.0 / max(1, bg_tolerance)), 0, 255).astype(np.uint8)
    else:
        raise ValueError(f"Unknown cutout mode: {mode}")

    if keep_largest_n > 0:
        fg_bin = (alpha > 127).astype(np.uint8)
        num_fg, fg_labels, stats, _ = cv2.connectedComponentsWithStats(fg_bin, connectivity=8)
        if num_fg > 1:
            areas = [(stats[i, cv2.CC_STAT_AREA], i) for i in range(1, num_fg)]
            areas.sort(reverse=True)
            keep_ids = {lbl for _, lbl in areas[:keep_largest_n]}
            alpha = np.where(np.isin(fg_labels, list(keep_ids)), alpha, 0).astype(np.uint8)

    if feather_px > 0:
        k = max(3, int(round(feather_px * 2)) | 1)
        alpha = cv2.GaussianBlur(alpha, (k, k), feather_px)

    rgba = cv2.cvtColor(bgr, cv2.COLOR_BGR2RGBA)
    rgba[:, :, 3] = alpha

    # Tight trim around non-transparent bounding box with 4px pad
    ys, xs = np.where(alpha > 10)
    if len(xs) > 0 and len(ys) > 0:
        x0, x1 = max(0, int(xs.min()) - 4), min(w, int(xs.max()) + 4)
        y0, y1 = max(0, int(ys.min()) - 4), min(h, int(ys.max()) + 4)
        rgba = rgba[y0:y1, x0:x1]

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    Image.fromarray(rgba).save(out_path)
    return out_path


def make_texture_bg(out_path: str, style: str = "paper", base_hex: str = "F2E8D5",
                    size: Tuple[int, int] = (1920, 1080), seed: int = 42) -> str:
    """Generate subtle tactile background textures (paper, dark_slate, alabaster)."""
    rng = random.Random(seed)
    W_px, H_px = size
    c = _rgb(base_hex)
    br, bg, bb = c[0], c[1], c[2]

    cloud = Image.new("RGB", (160, 90))
    cpix = cloud.load()
    vign_strength = 9.0 if style == "dark_slate" else 5.5
    drift = 6.0 if style == "dark_slate" else 4.5
    for y in range(90):
        for x in range(160):
            dx = (x - 80) / 80.0
            dy = (y - 45) / 45.0
            vign = (dx * dx + dy * dy) * vign_strength
            n = rng.uniform(-drift, drift)
            r = max(0, min(255, int(br + n - vign)))
            g = max(0, min(255, int(bg + n * 0.95 - vign)))
            b = max(0, min(255, int(bb + n * 0.90 - vign)))
            cpix[x, y] = (r, g, b)

    base = cloud.resize((W_px, H_px), Image.Resampling.BICUBIC).filter(ImageFilter.GaussianBlur(14))
    overlay = Image.new("RGBA", (W_px, H_px), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)

    if style == "paper":
        for _ in range(950):
            x1, y1 = rng.randint(0, W_px), rng.randint(0, H_px)
            ang = rng.uniform(0, math.pi * 2)
            ln = rng.uniform(8, 28)
            col = (165, 142, 110, rng.randint(6, 16)) if rng.random() < 0.7 else (255, 250, 240, rng.randint(6, 14))
            draw.line([(x1, y1), (x1 + math.cos(ang) * ln, y1 + math.sin(ang) * ln)], fill=col, width=1)
        for _ in range(2400):
            draw.point((rng.randint(0, W_px - 1), rng.randint(0, H_px - 1)), fill=(120, 96, 70, rng.randint(5, 14)))
    elif style == "dark_slate":
        for _ in range(4500):
            v = rng.randint(180, 255)
            draw.point((rng.randint(0, W_px - 1), rng.randint(0, H_px - 1)), fill=(v, v, v, rng.randint(4, 12)))
    elif style == "alabaster":
        for y in range(0, H_px, 6):
            draw.line([(0, y), (W_px, y)], fill=(140, 128, 112, 5), width=1)
        for _ in range(2000):
            draw.point((rng.randint(0, W_px - 1), rng.randint(0, H_px - 1)), fill=(130, 118, 102, rng.randint(4, 10)))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    Image.alpha_composite(base.convert("RGBA"), overlay).convert("RGB").save(out_path, optimize=True)
    return out_path


def add_picture_fit(slide, img_path: str, box_x: float, box_y: float, box_w: float, box_h: float,
                    anchor_x: float = 0.5, anchor_y: float = 0.5):
    """Insert image strictly preserving native aspect ratio inside (box_x, box_y, box_w, box_h)."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / float(ih)
    box_ratio = box_w / float(box_h)
    if ratio > box_ratio:
        w, h = box_w, box_w / ratio
    else:
        h, w = box_h, box_h * ratio
    x = box_x + (box_w - w) * anchor_x
    y = box_y + (box_h - h) * anchor_y
    return slide.shapes.add_picture(img_path, Inches(x), Inches(y), Inches(w), Inches(h)), (x, y, w, h)
