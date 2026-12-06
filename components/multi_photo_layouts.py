"""
multi_photo_layouts.py — 4 Parameterized Native PowerPoint Multi-Photo Components
==================================================================================
Distilled from professional PPT design tutorials into 100% native, editable,
parameterized PowerPoint components (reusing ooxml_visual_kit & effects_3d):

  1. render_crescent_photo_cascade  — 样式一：弯月渐变弧带 × 透视缩进层叠画廊 × 倒影
  2. render_tilted_mosaic_wall      — 样式二：倾斜阶梯多图拼接墙 × 左上呼吸标题区
  3. render_perspective_3d_wall     — 样式三：真三维透视照片墙 (<a:scene3d>) × 三段渐变底
  4. render_radial_donut_gallery    — 样式四：扇环多图拼贴画廊 × 右侧圆心标题徽章
"""

import math
import os
import sys
from typing import List, Optional, Sequence, Tuple

from lxml import etree
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Inches, Pt

_SCRIPTS_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "scripts"))
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from ooxml_visual_kit import (
    A_NS,
    P_NS,
    R_NS,
    add_bezier_picture,
    add_bezier_shape,
    add_gradient_scrim,
    add_styled_textbox,
    set_gradient_fill,
    set_line_style,
    set_shape_alpha,
    set_shape_shadow,
    _rgb,
)
try:
    from .deck_theme import DeckTheme, resolve_theme_value
    from .effects_3d import set_scene3d_perspective, set_shape_reflection
except ImportError:
    from deck_theme import DeckTheme, resolve_theme_value
    from effects_3d import set_scene3d_perspective, set_shape_reflection

W, H = 13.333, 7.5


def _cycle_images(images: Sequence[str], count: int) -> List[str]:
    if not images:
        raise ValueError("At least one image path is required.")
    return [images[i % len(images)] for i in range(count)]


def _add_cropped_rect_picture(slide, img_path: str, x: float, y: float, w: float, h: float,
                              rotation: float = 0.0, border_color: Optional[str] = None,
                              border_pt: float = 0.0, shadow: Optional[dict] = None,
                              reflection: Optional[dict] = None, name: str = "TilePic"):
    """Insert a zero-distortion aspect-ratio-cropped picture shape (supports rotation, shadow, reflection)."""
    cmds = [("M", 0.0, 0.0), ("L", 1.0, 0.0), ("L", 1.0, 1.0), ("L", 0.0, 1.0)]
    shp = add_bezier_picture(
        slide, img_path, x, y, w, h, commands=cmds,
        stroke=border_color, stroke_pt=border_pt,
        shadow=shadow, name=name,
    )
    if abs(rotation) > 0.01:
        shp.rotation = rotation
    if reflection:
        set_shape_reflection(shp, **reflection)
    return shp


# ==============================================================================
# COMPONENT 1: 样式一 — 弯月渐变弧带 × 透视缩进层叠画廊 × 倒影
# ==============================================================================

def _crescent_arc_commands() -> List[Tuple]:
    """
    Smooth sweeping crescent moon arc (normalized [0..1]), mathematically matching
    two offset tilted ovals subtracted via PowerPoint Merge Shapes -> Subtract.
    """
    return [
        ("M", 0.02, 0.98),
        ("C", 0.14, 0.34, 0.56, 0.02, 0.99, 0.08),
        ("C", 0.62, 0.18, 0.36, 0.52, 0.34, 0.98),
    ]


def render_crescent_photo_cascade(
    slide,
    images: Sequence[str],
    title: str = "步履不停",
    top_quote: str = "把沿途的风光，铺成一条通往远方的路\n每一步跨越，都是为了看见更远的风景",
    body_text: str = "旅行，就是一场不断遇见惊喜的接力\n前一秒还在静谧的林间小路，下一秒就置身于金色的晨曦\n愿你既有出发的勇气，也有停下看风景的从容",
    accent_dark: Optional[str] = None,
    accent_light: Optional[str] = None,
    bg_tint: Optional[str] = None,
    count: int = 5,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
):
    """
    Render Tutorial Style 1: Sweeping Crescent Gradient Arc + Perspective-Scaled
    Overlapping Photo Cascade (with Shadow + Native Reflection).
    """
    accent_dark = resolve_theme_value(accent_dark, theme, "accent", "50753D")
    accent_light = resolve_theme_value(accent_light, theme, "accent_secondary", "82AF74")
    bg_tint = resolve_theme_value(bg_tint, theme, "bg_primary", "F7FAF5")
    bg_edge = resolve_theme_value(None, theme, "bg_secondary", "E8F0E2")
    bg_end = resolve_theme_value(None, theme, "surface", "FFFFFF")
    title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    body_font = resolve_theme_value(body_font, theme, "body_font", "STZhongsong")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    title_size = resolve_theme_value(None, theme, "hero_title_size_pt", 58.0)
    text_quote = resolve_theme_value(None, theme, "text_primary", "3B4237")
    text_body = resolve_theme_value(None, theme, "text_secondary", "4A5246")

    # 1. Soft atmospheric light-tinted gradient background
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, bg_edge, 65), (38, bg_tint, 100), (100, bg_end, 100)],
        angle_deg=135,
    )

    # 2. Sweeping Crescent Arc with 180-deg transparent-to-solid gradient (exact tutorial spec!)
    add_bezier_shape(
        slide, x=0.35, y=1.35, w=13.20, h=6.35,
        commands=_crescent_arc_commands(), closed=True,
        grad_stops=[(0, accent_dark, 0), (55, accent_light, 55), (100, accent_light, 95)],
        grad_angle=180,
        stroke=None, name="CrescentArcRibbon",
    )

    # 3. Perspective-scaled overlapping photo cascade (back-to-front Z-order so frontmost is on top!)
    pics = _cycle_images(images, count)
    # Place from far-back (index count-1, top-right, smaller) -> front-hero (index 0, bottom-left, largest)
    for k in range(count - 1, -1, -1):
        t = k / float(max(1, count - 1))  # 0 = front hero, 1 = farthest back
        pw = 3.25 - t * 1.45              # 3.25" down to 1.80"
        ph = pw * 0.62                    # crisp 16:10 photo ratio
        px = 0.72 + t * 5.65              # sweep right along arc
        py = 4.42 - t * 3.18              # rise smoothly along arc
        _add_cropped_rect_picture(
            slide, pics[k], px, py, pw, ph,
            shadow={"blur_pt": 12, "dist_pt": 4, "angle_deg": 120, "color": "1A2416", "alpha_pct": 34},
            reflection={"transparency_pct": 48.0, "size_pct": 27.0, "blur_pt": 2.0, "dist_pt": 0.0},
            name=f"CascadePhoto_{k+1}",
        )

    # 4. Top-left poetic lead-in
    if top_quote:
        q_lines = [[{"text": ln, "ea_font": body_font, "latin_font": latin_font, "size_pt": 15, "color": text_quote}]
                   for ln in top_quote.strip().splitlines()]
        add_styled_textbox(slide, 0.72, 0.75, 5.20, 1.10, q_lines, line_spacing=1.45, name="CascadeQuote")

    # 5. Right-aligned calligraphic title + vertical-bar editorial prose
    add_styled_textbox(slide, 7.65, 3.35, 5.00, 1.15, [
        [{
            "text": title, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size,
            "grad_stops": [(0, accent_dark, 100), (100, accent_light, 100)], "grad_angle": 90,
            "shadow": {"blur_pt": 5, "dist_pt": 2, "angle_deg": 120, "color": "20301A", "alpha_pct": 22},
        }]
    ], align=PP_ALIGN.RIGHT, name="CascadeTitle")

    if body_text:
        b_lines = [[{"text": ln, "ea_font": body_font, "latin_font": latin_font, "size_pt": 13.5, "color": text_body}]
                   for ln in body_text.strip().splitlines()]
        add_styled_textbox(slide, 6.75, 4.78, 5.65, 1.85, b_lines,
                           align=PP_ALIGN.RIGHT, line_spacing=1.55, name="CascadeBody")
        # Thin vertical accent bar on right edge (matching tutorial)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(12.56), Inches(4.84), Inches(0.045), Inches(1.25))
        bar.fill.solid(); bar.fill.fore_color.rgb = _rgb(accent_dark); set_line_style(bar, None)
        bar.shadow.inherit = False


# ==============================================================================
# COMPONENT 2: 样式二 — 倾斜阶梯多图拼接墙 × 左上呼吸标题区
# ==============================================================================

def render_tilted_mosaic_wall(
    slide,
    images: Sequence[str],
    title: str = "绿意无界",
    subtitle: str = "在广袤天地间，遇见最美的风景",
    angle_deg: float = -18.0,
    bg_from: Optional[str] = None,
    bg_to: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
):
    """
    Render Tutorial Style 2: Tilted Stepped Photo Mosaic Wall with clean
    upper-left diagonal breathing zone for calligraphic title.
    """
    bg_from = resolve_theme_value(bg_from, theme, "bg_primary", "50753D")
    bg_to = resolve_theme_value(bg_to, theme, "bg_secondary", "DCE6D5")
    bg_end = resolve_theme_value(None, theme, "surface", "F4F7F2")
    title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    body_font = resolve_theme_value(body_font, theme, "body_font", "STZhongsong")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    title_size = resolve_theme_value(None, theme, "hero_title_size_pt", 66.0)
    fg_main = resolve_theme_value(None, theme, "text_primary", "FFFFFF")
    fg_sub = resolve_theme_value(None, theme, "text_secondary", "2C3E24")

    # 1. Soft diagonal atmospheric background
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, bg_from, 78), (45, bg_to, 95), (100, bg_end, 100)],
        angle_deg=135,
    )

    # 2. Stepped 4x4 grid (omitting top-left 2 cells at row=0, col=0..1 for title breathing room!)
    #    Compute exact rotated center positions around pivot (7.6, 4.5) so every tile aligns seamlessly!
    tile_w, tile_h = 3.15, 1.82
    gap = 0.12
    step_x, step_y = tile_w + gap, tile_h + gap
    rad = math.radians(angle_deg)
    cos_a, sin_a = math.cos(rad), math.sin(rad)

    pivot_x, pivot_y = 7.40, 4.35
    cells = []
    for r in range(4):
        for c in range(4):
            # Omit top-left 2 cells (row 0, col 0 & 1) to create the signature stepped title pocket!
            if r == 0 and c in (0, 1):
                continue
            cells.append((r, c))

    pics = _cycle_images(images, len(cells))
    for idx, (r, c) in enumerate(cells):
        lx = (c - 1.5) * step_x
        ly = (r - 1.4) * step_y
        # Rotate local grid coordinates around pivot
        rx = pivot_x + lx * cos_a - ly * sin_a
        ry = pivot_y + lx * sin_a + ly * cos_a
        _add_cropped_rect_picture(
            slide, pics[idx],
            x=rx - tile_w / 2, y=ry - tile_h / 2, w=tile_w, h=tile_h,
            rotation=angle_deg,
            border_color="FFFFFF", border_pt=2.0,
            shadow={"blur_pt": 6, "dist_pt": 2, "angle_deg": 120, "color": "1A2416", "alpha_pct": 22},
            name=f"MosaicTile_{r}_{c}",
        )

    # 3. Clean upper-left editorial title zone
    add_styled_textbox(slide, 0.72, 0.85, 4.80, 1.35, [
        [{
            "text": title, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size, "color": fg_main,
            "shadow": {"blur_pt": 10, "dist_pt": 3, "angle_deg": 120, "color": "1D2E16", "alpha_pct": 52},
        }]
    ], name="MosaicTitle")

    if subtitle:
        add_styled_textbox(slide, 0.78, 2.25, 4.65, 0.65, [
            [{"text": subtitle, "ea_font": body_font, "latin_font": latin_font, "size_pt": 16, "color": fg_sub, "bold": True, "tracking_pt": 1.2}]
        ], name="MosaicSubtitle")


# ==============================================================================
# COMPONENT 3: 样式三 — 真三维透视照片墙 (<a:scene3d>) × 三段线性渐变底
# ==============================================================================

def _build_3d_photo_wall_group(slide, images: Sequence[str], x: float, y: float,
                               w: float, h: float, rows: int = 4, cols: int = 5,
                               gap: float = 0.08, rot_x_deg: float = 30.0,
                               fov_deg: float = 85.0):
    """
    Build a true native PowerPoint grouped photo wall (<p:grpSp>) with unified
    DrawingML <a:scene3d> 3D perspective camera (X Rotation=30 deg, FOV=85 deg).
    Every tile remains an individually editable picture shape inside the group!
    """
    grp = slide.shapes.add_group_shape()
    grp.name = "Perspective3DPhotoWall"

    tile_w = (w - (cols - 1) * gap) / cols
    tile_h = (h - (rows - 1) * gap) / rows
    pics = _cycle_images(images, rows * cols)

    idx = 0
    for r in range(rows):
        for c in range(cols):
            tx = x + c * (tile_w + gap)
            ty = y + r * (tile_h + gap)
            # Create cropped picture shape directly inside grp.shapes
            shp = grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(tx), Inches(ty), Inches(tile_w), Inches(tile_h))
            shp.name = f"WallTile_{r}_{c}"

            img_path = pics[idx]
            idx += 1
            image_part, rId = slide.part.get_or_add_image_part(img_path)
            with Image.open(img_path) as im:
                iw, ih = im.size
            img_ratio = iw / float(ih)
            box_ratio = tile_w / float(tile_h)
            l_c = r_c = t_c = b_c = 0
            if img_ratio > box_ratio:
                tc = 1.0 - (box_ratio / img_ratio)
                l_c = r_c = int(round(tc * 50000))
            elif img_ratio < box_ratio:
                tc = 1.0 - (img_ratio / box_ratio)
                t_c = b_c = int(round(tc * 50000))

            spPr = shp._element.spPr
            for tag in ("noFill", "solidFill", "gradFill", "blipFill"):
                for ex in spPr.findall(f"{{{A_NS}}}{tag}"):
                    spPr.remove(ex)
            bf = etree.Element(f"{{{A_NS}}}blipFill", dpi="0", rotWithShape="1")
            bl = etree.SubElement(bf, f"{{{A_NS}}}blip")
            bl.set(f"{{{R_NS}}}embed", rId)
            sr = etree.SubElement(bf, f"{{{A_NS}}}srcRect")
            if l_c: sr.set("l", str(l_c))
            if r_c: sr.set("r", str(r_c))
            if t_c: sr.set("t", str(t_c))
            if b_c: sr.set("b", str(b_c))
            etree.SubElement(etree.SubElement(bf, f"{{{A_NS}}}stretch"), f"{{{A_NS}}}fillRect")
            spPr.append(bf)
            set_line_style(shp, "FFFFFF", width_pt=0.75, alpha_pct=85)
            shp.shadow.inherit = False

    # Apply unified 3D perspective rotation on the group's <p:grpSpPr>
    grpSpPr = grp._element.find(f"{{{P_NS}}}grpSpPr")
    set_scene3d_perspective(grpSpPr, rot_x_deg=rot_x_deg, rot_y_deg=0.0, rot_z_deg=0.0,
                            fov_deg=fov_deg, camera_prst="perspectiveFront")
    return grp


def render_perspective_3d_wall(
    slide,
    images: Sequence[str],
    title_top: str = "行摄",
    title_bot: str = "山海",
    eyebrow: str = "生态保护 · 绿色低碳 · 自然美学",
    body_text: str = "从飞瀑流泉的磅礴，到绿水青山的静谧。每一帧风景都是自然的馈赠。我们以影像为媒介，记录大地的呼吸，探寻人与自然和谐共生的绿色未来。",
    bg_edge: Optional[str] = None,
    bg_mid: Optional[str] = None,
    rows: int = 4,
    cols: int = 5,
    rot_x_deg: float = 30.0,
    fov_deg: float = 85.0,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    latin_font: Optional[str] = None,
    title_size_pt: Optional[float] = None,
    theme: Optional[DeckTheme] = None,
):
    """
    Render Tutorial Style 3: 3-Stop Linear Background Gradient + Unified Native
    3D Perspective Photo Wall (X=30°, FOV=85°) + Left Editorial Typography.
    Precedence: explicit arg -> theme -> legacy component default.
    """
    _bg_edge = resolve_theme_value(bg_edge, theme, "bg_primary", "50753D")
    _bg_mid = resolve_theme_value(bg_mid, theme, "bg_secondary", "FAF7EE")
    _title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    _body_font = resolve_theme_value(body_font, theme, "body_font", "STZhongsong")
    _latin_font = resolve_theme_value(latin_font, theme, "latin_font", _body_font)
    _title_size = resolve_theme_value(title_size_pt, theme, "hero_title_size_pt", 64.0)

    eyebrow_color = theme.accent if theme is not None else "E8F0E2"
    title_color = theme.text_primary if theme is not None else "FFFFFF"
    body_color = theme.text_secondary if theme is not None else "EEF4EA"
    bar_color = theme.accent if theme is not None else "FFFFFF"
    shadow_color = "020617" if (theme is not None and theme.dark_mode) else "1C2E14"

    # 1. 3-stop 0° horizontal background gradient
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, _bg_edge, 100), (51, _bg_mid, 100), (100, _bg_edge, 100)],
        angle_deg=0,
    )

    # 2. Unified Native 3D Perspective Photo Wall on right 68%
    _build_3d_photo_wall_group(
        slide, images, x=4.05, y=0.58, w=8.85, h=6.35,
        rows=rows, cols=cols, gap=0.10, rot_x_deg=rot_x_deg, fov_deg=fov_deg,
    )

    # 3. Left Editorial Zone
    if eyebrow:
        add_styled_textbox(slide, 0.68, 0.45, 4.20, 0.40, [
            [{"text": eyebrow, "ea_font": _body_font, "latin_font": _latin_font,
              "size_pt": 11.5, "bold": bool(theme), "color": eyebrow_color, "tracking_pt": 1.6}]
        ], name="WallEyebrow")

    add_styled_textbox(slide, 0.65, 2.05, 3.25, 2.25, [
        [{"text": title_top, "ea_font": _title_font, "latin_font": _latin_font, "size_pt": _title_size,
          "bold": bool(theme), "color": title_color,
          "shadow": {"blur_pt": 8, "dist_pt": 3, "angle_deg": 120, "color": shadow_color, "alpha_pct": 48}}],
        [{"text": title_bot, "ea_font": _title_font, "latin_font": _latin_font, "size_pt": _title_size,
          "bold": bool(theme), "color": title_color,
          "shadow": {"blur_pt": 8, "dist_pt": 3, "angle_deg": 120, "color": shadow_color, "alpha_pct": 48}}],
    ], line_spacing=1.08, name="WallTitle")

    # Left vertical bar + body prose
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.70), Inches(4.55), Inches(0.05), Inches(1.75))
    bar.fill.solid(); bar.fill.fore_color.rgb = _rgb(bar_color); set_line_style(bar, None)
    bar.shadow.inherit = False

    add_styled_textbox(slide, 0.90, 4.50, 2.95, 1.95, [
        [{"text": body_text, "ea_font": _body_font, "latin_font": _latin_font,
          "size_pt": 12.5, "color": body_color}]
    ], line_spacing=1.55, name="WallBody")


# ==============================================================================
# COMPONENT 4: 样式四 — 扇环多图拼贴画廊 × 右侧圆心标题徽章
# ==============================================================================

def _annular_sector_commands(cx: float, cy: float, r_in: float, r_out: float,
                             a0_deg: float, a1_deg: float) -> Tuple[Tuple[float, float, float, float], List[Tuple]]:
    """
    Compute exact bounding box (x, y, w, h) and normalized [0..1] cubic Bezier commands
    for an annular sector (扇环) from angle a0_deg to a1_deg (standard screen coords:
    0°=right, 90°=down, 180°=left, 270°=up).
    """
    def arc_bezier(r, start_deg, end_deg):
        # Split into 2 segments if span > 60 deg for sub-pixel circular accuracy
        n_seg = max(1, int(math.ceil(abs(end_deg - start_deg) / 45.0)))
        step = (end_deg - start_deg) / n_seg
        segs = []
        for i in range(n_seg):
            t0 = math.radians(start_deg + i * step)
            t1 = math.radians(start_deg + (i + 1) * step)
            dt = t1 - t0
            k = (4.0 / 3.0) * math.tan(dt / 4.0)
            p0 = (cx + r * math.cos(t0), cy + r * math.sin(t0))
            p3 = (cx + r * math.cos(t1), cy + r * math.sin(t1))
            c1 = (p0[0] - k * r * math.sin(t0), p0[1] + k * r * math.cos(t0))
            c2 = (p3[0] + k * r * math.sin(t1), p3[1] - k * r * math.cos(t1))
            segs.append((p0, c1, c2, p3))
        return segs

    outer = arc_bezier(r_out, a0_deg, a1_deg)
    inner = arc_bezier(r_in, a1_deg, a0_deg)

    # Collect all control & anchor points to compute tight bounding box
    all_pts = []
    for seg in outer + inner:
        all_pts.extend(seg)
    xs = [p[0] for p in all_pts]
    ys = [p[1] for p in all_pts]
    x0, x1 = min(xs), max(xs)
    y0, y1 = min(ys), max(ys)
    bw, bh = max(0.01, x1 - x0), max(0.01, y1 - y0)

    def norm(p):
        return ((p[0] - x0) / bw, (p[1] - y0) / bh)

    cmds = [("M", *norm(outer[0][0]))]
    for _, c1, c2, p3 in outer:
        cmds.append(("C", *norm(c1), *norm(c2), *norm(p3)))
    cmds.append(("L", *norm(inner[0][0])))
    for _, c1, c2, p3 in inner:
        cmds.append(("C", *norm(c1), *norm(c2), *norm(p3)))
    return (x0, y0, bw, bh), cmds


def render_radial_donut_gallery(
    slide,
    images: Sequence[str],
    hub_title: str = "寻迹\n自然",
    headline: str = "逃离城市喧嚣\n邂逅山水间的治愈时光",
    pill_text: str = "跨越山海，感受生命的律动",
    eyebrow: str = "奔 · 赴 · 山 · 海",
    tags: Sequence[str] = ("暮色苍茫", "林间探秘", "喀斯特画卷", "竹海听风"),
    body_text: str = "人生就像一场没有终点的旅行。我们走过蜿蜒曲折的林间小路，看遍落日余晖下的群山叠嶂，最终在竹海听风中寻得内心的宁静。",
    accent_dark: Optional[str] = None,
    accent_mid: Optional[str] = None,
    segments: int = 4,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
):
    """
    Render Tutorial Style 4: Segmented Radial Donut Ring Photo Gallery (4 annular
    sectors via native cubic Bezier <a:custGeom> + <a:blipFill>) + Right Hub Circle
    + Left Editorial Band.
    """
    accent_dark = resolve_theme_value(accent_dark, theme, "accent", "4D7240")
    accent_mid = resolve_theme_value(accent_mid, theme, "accent_secondary", "6B8F5B")
    bg_secondary = resolve_theme_value(None, theme, "bg_secondary", "EEF3EA")
    bg_primary = resolve_theme_value(None, theme, "bg_primary", "F8FAF6")
    surface = resolve_theme_value(None, theme, "surface", "EAEFE6")
    title_font = resolve_theme_value(title_font, theme, "title_font", "STXingkai")
    body_font = resolve_theme_value(body_font, theme, "body_font", "STZhongsong")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    title_size = resolve_theme_value(None, theme, "hero_title_size_pt", 52.0)
    fg_sub = resolve_theme_value(None, theme, "text_secondary", "5A6854")
    fg_body = resolve_theme_value(None, theme, "text_primary", "454F41")

    # 1. Clean light cloud-paper background
    add_gradient_scrim(
        slide, 0.0, 0.0, W, H,
        stops=[(0, bg_secondary, 100), (50, bg_primary, 100), (100, surface, 100)],
        angle_deg=90,
    )

    # 2. Mid-left horizontal themed editorial ribbon (behind the donut sectors!)
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(1.95), Inches(9.50), Inches(3.55))
    set_gradient_fill(band, [(0, accent_dark, 96), (75, accent_mid, 92), (100, accent_mid, 0)], angle_deg=0)
    set_line_style(band, None)
    band.shadow.inherit = False

    # 3. Segmented Annular Sectors (扇环) on the right half (center near right edge so right hub bleeds cleanly)
    #    Spans 90° (bottom) -> 270° (top) across the left semicircle with crisp white gaps!
    cx, cy = 12.10, 3.75
    r_in, r_out = 2.08, 4.95
    gap_deg = 2.2
    total_span = 180.0
    seg_span = (total_span - gap_deg * (segments - 1)) / segments
    pics = _cycle_images(images, segments)

    for i in range(segments):
        a0 = 90.0 + i * (seg_span + gap_deg)
        a1 = a0 + seg_span
        (bx, by, bw, bh), cmds = _annular_sector_commands(cx, cy, r_in, r_out, a0, a1)
        add_bezier_picture(
            slide, pics[i], bx, by, bw, bh, commands=cmds,
            stroke="FFFFFF", stroke_pt=3.0,
            name=f"DonutSector_{i+1}",
        )

    # 4. Right Hub Circle framing the calligraphic theme title (bleeds cleanly off right edge)
    hub_r = 1.92
    hub = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(cx - hub_r), Inches(cy - hub_r), Inches(hub_r * 2), Inches(hub_r * 2),
    )
    hub.name = "DonutHubCircle"
    set_gradient_fill(hub, [(0, accent_dark, 100), (100, accent_mid, 100)], angle_deg=135)
    set_line_style(hub, "FFFFFF", width_pt=4.0)
    set_shape_shadow(hub, blur_pt=12, dist_pt=4, angle_deg=135, color="182814", alpha_pct=35)

    h_lines = [[{"text": ln, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size, "color": "FFFFFF",
                 "shadow": {"blur_pt": 6, "dist_pt": 2, "angle_deg": 120, "color": "182814", "alpha_pct": 45}}]
               for ln in hub_title.strip().splitlines()]
    add_styled_textbox(slide, cx - 1.78, cy - 1.05, 2.55, 2.10, h_lines,
                       align=PP_ALIGN.CENTER, line_spacing=1.10, name="DonutHubTitle")

    # 5. Left Editorial Content (Eyebrow + Pill + Headline + 4 Minimal Tags + Bottom Prose)
    add_styled_textbox(slide, 0.65, 0.42, 4.00, 0.35, [
        [{"text": eyebrow, "ea_font": body_font, "latin_font": latin_font, "size_pt": 11, "color": fg_sub, "tracking_pt": 2.0}]
    ], name="DonutEyebrow")

    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.0), Inches(0.95), Inches(4.55), Inches(0.52))
    pill.adjustments[0] = 0.5
    set_gradient_fill(pill, [(0, accent_mid, 100), (100, accent_dark, 100)], angle_deg=0)
    set_line_style(pill, None); pill.shadow.inherit = False
    add_styled_textbox(slide, 0.55, 1.06, 3.85, 0.36, [
        [{"text": pill_text, "ea_font": body_font, "latin_font": latin_font, "size_pt": 15, "color": "FFFFFF", "bold": True}]
    ], name="DonutPillText")

    hl_lines = [[{"text": ln, "ea_font": title_font, "latin_font": latin_font, "size_pt": 40, "color": "FFFFFF",
                  "shadow": {"blur_pt": 6, "dist_pt": 2, "angle_deg": 120, "color": "1E2E18", "alpha_pct": 42}}]
                for ln in headline.strip().splitlines()]
    add_styled_textbox(slide, 0.65, 2.35, 6.20, 1.85, hl_lines,
                       align=PP_ALIGN.LEFT, line_spacing=1.25, name="DonutHeadline")

    # 4 clean minimal tags along bottom of the green band
    for idx, tg in enumerate(tags[:4]):
        tx = 0.68 + idx * 1.48
        add_styled_textbox(slide, tx, 4.65, 1.40, 0.42, [
            [{"text": f"· {tg}", "ea_font": body_font, "latin_font": latin_font, "size_pt": 13.5, "color": "EEF4EA"}]
        ], name=f"DonutTag_{idx+1}")

    # Bottom clean prose with thin vertical bar
    bbar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(5.88), Inches(0.05), Inches(0.95))
    bbar.fill.solid(); bbar.fill.fore_color.rgb = _rgb(accent_dark); set_line_style(bbar, None)
    bbar.shadow.inherit = False

    add_styled_textbox(slide, 0.85, 5.82, 5.65, 1.15, [
        [{"text": body_text, "ea_font": body_font, "latin_font": latin_font, "size_pt": 13.5, "color": fg_body}]
    ], line_spacing=1.55, name="DonutBody")
