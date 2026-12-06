"""
build_industrial_camera_deck.py — Repeatable 2-Slide Sample: 《工业相机产品介绍》
==================================================================================
Demonstrates seamless Product Cover -> First Content Slide continuity using native
PowerPoint Morph on a single editable Picture object (`!!ProductCamera`):
  - Slide 1 (Product Cover): Large realistic industrial camera visual on the right,
    seamless dark obsidian gradient scrim, generous left space for editable title
    「工业相机产品介绍」 and subtitle 「面向自动化产线的工业成像」.
  - Slide 2 (Product Positioning): Two-column layout with 「产品定位」 + two concise
    lines of Chinese positioning copy on the left, and the exact same `!!ProductCamera`
    gliding smoothly in-place into a sleek right-hand display frame while preserving
    its exact proportions.

Reuses existing PPTX skill helpers:
  - Theme: `KEYNOTE_OBSIDIAN` (`components/deck_theme.py`)
  - Crop / Fit / Visuals: `_compute_aspect_safe_crop`, `add_picture_fit`,
    `add_gradient_scrim`, `add_radial_glow`, `add_styled_textbox`, `measure_text_box`
  - Morph & Validation: `tag_morph_pair`, `set_slide_transition`, `MorphManifest`

Usage:
    python examples/build_industrial_camera_deck.py
"""

import argparse
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from components.deck_theme import KEYNOTE_OBSIDIAN  # noqa: E402
from components.process_and_zoom import _compute_aspect_safe_crop  # noqa: E402
from ooxml_motion_kit import (  # noqa: E402
    MorphManifest,
    set_slide_transition,
    tag_morph_pair,
)
from ooxml_visual_kit import (  # noqa: E402
    add_gradient_scrim,
    add_picture_fit,
    add_radial_glow,
    add_styled_textbox,
    measure_text_box,
    set_line_style,
    set_shape_alpha,
    set_shape_shadow,
    set_soft_edge,
)

W = 13.333
H = 7.5
OUT_DIR = SKILL_DIR / "examples" / "output" / "industrial_camera_intro"
ASSETS_DIR = SKILL_DIR / "examples" / "assets" / "industrial_camera"
CAMERA_IMG = ASSETS_DIR / "industrial_camera_hero.jpg"
DEFAULT_PPTX = OUT_DIR / "工业相机产品介绍.pptx"
SEAMLESS_PPTX = OUT_DIR / "工业相机产品介绍_转场修正版.pptx"


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def build_industrial_camera_deck(out_path: Path = DEFAULT_PPTX) -> Path:
    """Build the editable 2-slide 《工业相机产品介绍》 deck with Morph cover-to-frame transition."""
    if not CAMERA_IMG.exists():
        raise FileNotFoundError(f"Missing industrial camera studio image: {CAMERA_IMG}")

    with Image.open(CAMERA_IMG) as im:
        img_w_px, img_h_px = im.size

    theme = KEYNOTE_OBSIDIAN
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]
    manifest = MorphManifest()

    # ==========================================================================
    # SLIDE 1 — Product Cover (Large right-side industrial camera + left typography)
    # ==========================================================================
    s1 = prs.slides.add_slide(blank)

    # Deep obsidian studio canvas tuned to harmonize with the camera photo edges (#030A12 -> #14212D)
    add_gradient_scrim(
        s1, 0.0, 0.0, W, H,
        stops=[(0, "040912", 100), (55, theme.bg_primary, 100), (100, "101B29", 100)],
        angle_deg=135,
    )
    add_radial_glow(
        s1, cx=9.40, cy=3.70, diameter=6.60,
        core_hex=theme.accent, alpha_core=14.0, soft_edge_pt=38.0,
        name="CoverAmbientGlow",
    )

    # Dominant right-side product camera visual (aspect-ratio-safe crop fills full right stage cleanly)
    pic1_x, pic1_y, pic1_w, pic1_h = 4.65, 0.00, W - 4.65, H
    cL, cT, cR, cB, vis_w, vis_h = _compute_aspect_safe_crop(
        img_w_px, img_h_px,
        roi=(0.08, 0.04, 0.84, 0.92),
        target_ar=pic1_w / pic1_h,
        roi_pad=0.04,
    )
    pic1 = s1.shapes.add_picture(
        str(CAMERA_IMG), Inches(pic1_x), Inches(pic1_y), Inches(pic1_w), Inches(pic1_h)
    )
    pic1.crop_left = cL
    pic1.crop_right = cR
    pic1.crop_top = cT
    pic1.crop_bottom = cB
    tag_morph_pair(pic1, "ProductCamera")

    # Seamless full-left-to-right feather scrim (x=0.0 -> 6.85, zero vertical seam!)
    add_gradient_scrim(
        s1, 0.0, 0.0, 6.85, H,
        stops=[(0, "050B14", 100), (66, "050B14", 100), (83, "050B14", 60), (100, "050B14", 0)],
        angle_deg=0,
    )

    # Left editorial title & subtitle block (generous breathing space, fully clear of lens)
    left_x, left_w = 0.84, 5.15

    bar1 = s1.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left_x), Inches(2.22), Inches(0.56), Inches(0.045)
    )
    bar1.name = "CoverAccentBar"
    bar1.fill.solid()
    bar1.fill.fore_color.rgb = _rgb(theme.accent)
    set_line_style(bar1, None)
    bar1.shadow.inherit = False

    add_styled_textbox(
        s1, left_x, 2.46, left_w, 0.30,
        [[{"text": "INDUSTRIAL VISION SERIES", "ea_font": theme.body_font, "latin_font": theme.latin_font,
           "size_pt": 10.5, "bold": True, "color": theme.accent, "tracking_pt": 3.0}]],
        name="CoverEyebrow",
    )

    title_paras = [[{"text": "工业相机产品介绍", "ea_font": theme.title_font, "latin_font": theme.latin_font,
                     "size_pt": 42.0, "bold": True, "color": theme.text_primary}]]
    m_title = measure_text_box(title_paras, w=left_w, line_spacing=1.18)
    title_h = max(0.84, m_title["required_height_in"] + 0.12)
    add_styled_textbox(
        s1, left_x, 2.88, left_w, title_h,
        title_paras, line_spacing=1.18, name="CoverTitle",
    )

    sub_y = 2.88 + title_h + 0.14
    sub_paras = [[{"text": "面向自动化产线的工业成像", "ea_font": theme.body_font, "latin_font": theme.latin_font,
                   "size_pt": 18.0, "color": "CBD5E1"}]]
    m_sub = measure_text_box(sub_paras, w=left_w, line_spacing=1.45)
    sub_h = max(0.46, m_sub["required_height_in"] + 0.08)
    add_styled_textbox(
        s1, left_x, sub_y, left_w, sub_h,
        sub_paras, line_spacing=1.45, name="CoverSubtitle",
    )

    set_slide_transition(s1, "fade", duration_ms=500)
    s1.notes_slide.notes_text_frame.text = (
        "【封面说明】右侧工业相机棚拍主视觉突出工业精密质感，左侧留白呈现主标题与副标题。\n"
        "【转场衔接】点击翻页时，右侧相机将通过原生 Morph 平滑收缩落入下一页右侧展示框内。"
    )

    # ==========================================================================
    # SLIDE 2 — Product Positioning (Two-column: left positioning copy, right framed camera)
    # ==========================================================================
    s2 = prs.slides.add_slide(blank)

    add_gradient_scrim(
        s2, 0.0, 0.0, W, H,
        stops=[(0, theme.bg_primary, 100), (100, theme.bg_secondary, 100)],
        angle_deg=135,
    )
    add_radial_glow(
        s2, cx=9.66, cy=3.72, diameter=5.40,
        core_hex=theme.accent, alpha_core=11.0, soft_edge_pt=36.0,
        name="PositioningGlow",
    )

    # Left column: heading "产品定位" + two short lines of Chinese positioning copy
    col_x, col_w = 0.84, 5.40

    bar2 = s2.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(col_x), Inches(1.86), Inches(0.56), Inches(0.045)
    )
    bar2.name = "PosAccentBar"
    bar2.fill.solid()
    bar2.fill.fore_color.rgb = _rgb(theme.accent)
    set_line_style(bar2, None)
    bar2.shadow.inherit = False

    add_styled_textbox(
        s2, col_x, 2.08, col_w, 0.30,
        [[{"text": "01 · PRODUCT POSITIONING", "ea_font": theme.body_font, "latin_font": theme.latin_font,
           "size_pt": 10.5, "bold": True, "color": theme.accent, "tracking_pt": 2.6}]],
        name="PosEyebrow",
    )

    h_paras = [[{"text": "产品定位", "ea_font": theme.title_font, "latin_font": theme.latin_font,
                 "size_pt": 36.0, "bold": True, "color": theme.text_primary}]]
    m_h = measure_text_box(h_paras, w=col_w, line_spacing=1.18)
    h_h = max(0.72, m_h["required_height_in"] + 0.10)
    add_styled_textbox(
        s2, col_x, 2.46, col_w, h_h,
        h_paras, line_spacing=1.18, name="PosHeading",
    )

    copy_y1 = 2.46 + h_h + 0.38
    line1_paras = [[{"text": "面向高速自动化产线的紧凑型工业面阵相机。",
                     "ea_font": theme.body_font, "latin_font": theme.latin_font,
                     "size_pt": 16.0, "color": theme.text_primary}]]
    m_l1 = measure_text_box(line1_paras, w=col_w, line_spacing=1.50)
    l1_h = max(0.44, m_l1["required_height_in"] + 0.08)
    add_styled_textbox(
        s2, col_x, copy_y1, col_w, l1_h,
        line1_paras, line_spacing=1.50, name="PosCopyLine1",
    )

    copy_y2 = copy_y1 + l1_h + 0.24
    line2_paras = [[{"text": "兼顾高帧率稳定采集与微米级精密视觉检测。",
                     "ea_font": theme.body_font, "latin_font": theme.latin_font,
                     "size_pt": 16.0, "color": theme.text_secondary}]]
    m_l2 = measure_text_box(line2_paras, w=col_w, line_spacing=1.50)
    l2_h = max(0.44, m_l2["required_height_in"] + 0.08)
    add_styled_textbox(
        s2, col_x, copy_y2, col_w, l2_h,
        line2_paras, line_spacing=1.50, name="PosCopyLine2",
    )

    # Right column: sleek framed container holding the exact same Morph-paired camera picture
    frame_x, frame_y, frame_w, frame_h = 6.62, 1.24, 5.88, 5.02
    frame = s2.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(frame_x), Inches(frame_y), Inches(frame_w), Inches(frame_h)
    )
    frame.name = "CameraShowcaseFrame"
    frame.adjustments[0] = 0.04
    frame.fill.solid()
    frame.fill.fore_color.rgb = _rgb(theme.surface)
    set_shape_alpha(frame, 92.0)
    set_line_style(frame, color=theme.border, width_pt=1.25)
    set_shape_shadow(frame, blur_pt=20, dist_pt=8, angle_deg=90, color="020617", alpha_pct=42)

    # Fit exact same editable picture strictly preserving native proportions inside right frame
    inner_pad_x, inner_pad_top, caption_band = 0.24, 0.24, 0.56
    pic2, (p2x, p2y, p2w, p2h) = add_picture_fit(
        s2, str(CAMERA_IMG),
        box_x=frame_x + inner_pad_x,
        box_y=frame_y + inner_pad_top,
        box_w=frame_w - 2 * inner_pad_x,
        box_h=frame_h - inner_pad_top - caption_band,
        anchor_x=0.5, anchor_y=0.5,
    )
    tag_morph_pair(pic2, "ProductCamera")

    add_styled_textbox(
        s2, frame_x + 0.28, frame_y + frame_h - 0.44, frame_w - 0.56, 0.28,
        [[{"text": "紧凑金属机身  ·  工业 C 接口光学系统", "ea_font": theme.body_font, "latin_font": theme.latin_font,
           "size_pt": 11.0, "color": theme.text_secondary, "tracking_pt": 0.8}]],
        align=PP_ALIGN.CENTER, name="CameraFrameCaption",
    )

    # Native PowerPoint Morph transition (Slide 1 -> Slide 2)
    set_slide_transition(s2, "morph", duration_ms=1050, morph_option="byObject")
    manifest.declare(1, 2, "ProductCamera")

    s2.notes_slide.notes_text_frame.text = (
        "【核心观点】本页承接封面主视觉，用两行精炼中文清晰界定工业相机在自动化产线中的产品定位。\n"
        "【转场验收】封面右侧大图通过原生 Morph 平滑收缩落入本页右侧展示框，全程同侧移动且比例无拉伸。"
    )

    # Validate declared Morph pair (object type compatibility + exact slide adjacency)
    rep = manifest.validate(prs, strict=True)
    c1 = (round(pic1_x + pic1_w / 2.0, 3), round(pic1_y + pic1_h / 2.0, 3))
    c2 = (round(p2x + p2w / 2.0, 3), round(p2y + p2h / 2.0, 3))
    assert c1[0] > W / 2.0 and c2[0] > W / 2.0, "Camera must remain on right side on both slides!"
    print(
        f"[PASS] Morph validation ({out_path.name}): {rep['checked_count']} declared pair verified | "
        f"!!ProductCamera center {c1} -> {c2}, "
        f"S1 size=({pic1_w:.2f}\"x{pic1_h:.2f}\", cropL/R={cL:.3f}), "
        f"S2 size=({p2w:.2f}\"x{p2h:.2f}\", native AR={p2w/p2h:.4f})"
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Saved editable 2-slide deck: {out_path}")
    return out_path


def build_seamless_industrial_camera_deck(
    out_path: Path = SEAMLESS_PPTX,
    soft_edge_pt: float = 42.0,
) -> Path:
    """
    Build the 2-slide 《工业相机产品介绍》 deck with matched image geometry and an outline-only frame:
      - IDENTICAL source image, IDENTICAL crop (0, 0, 0, 0), IDENTICAL native aspect ratio
        (1200x896 = 1.3393) on BOTH slides -> zero crop shift, pure proportional scaling.
      - MATCHING native DrawingML `<a:softEdge>` edge treatment directly on `!!ProductCamera`
        on BOTH slides, with the showcase frame using only an outline so its
        entrance during Morph cannot darken the image.
    """
    if not CAMERA_IMG.exists():
        raise FileNotFoundError(f"Missing industrial camera studio image: {CAMERA_IMG}")

    with Image.open(CAMERA_IMG) as im:
        img_w_px, img_h_px = im.size
    native_ar = img_w_px / float(img_h_px)

    theme = KEYNOTE_OBSIDIAN
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]
    manifest = MorphManifest()

    # ==========================================================================
    # SLIDE 1 — Product Cover (Large right-side camera, native soft-edge blend, zero scrim)
    # ==========================================================================
    s1 = prs.slides.add_slide(blank)

    add_gradient_scrim(
        s1, 0.0, 0.0, W, H,
        stops=[(0, "050A13", 100), (55, theme.bg_primary, 100), (100, "0F1A28", 100)],
        angle_deg=135,
    )
    add_radial_glow(
        s1, cx=9.15, cy=3.75, diameter=6.40,
        core_hex=theme.accent, alpha_core=13.0, soft_edge_pt=38.0,
        name="CoverAmbientGlow",
    )

    # Large right-side camera using add_picture_fit (exact native AR, zero crop, matching soft edge)
    pic1, (p1x, p1y, p1w, p1h) = add_picture_fit(
        s1, str(CAMERA_IMG),
        box_x=4.82, box_y=0.45, box_w=8.36, box_h=6.60,
        anchor_x=0.5, anchor_y=0.5,
    )
    set_soft_edge(pic1, radius_pt=soft_edge_pt)
    tag_morph_pair(pic1, "ProductCamera")

    # Left editorial title & subtitle block (generous breathing space, fully clear of camera)
    left_x, left_w = 0.84, 5.15

    bar1 = s1.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left_x), Inches(2.22), Inches(0.56), Inches(0.045)
    )
    bar1.name = "CoverAccentBar"
    bar1.fill.solid()
    bar1.fill.fore_color.rgb = _rgb(theme.accent)
    set_line_style(bar1, None)
    bar1.shadow.inherit = False

    add_styled_textbox(
        s1, left_x, 2.46, left_w, 0.30,
        [[{"text": "INDUSTRIAL VISION SERIES", "ea_font": theme.body_font, "latin_font": theme.latin_font,
           "size_pt": 10.5, "bold": True, "color": theme.accent, "tracking_pt": 3.0}]],
        name="CoverEyebrow",
    )

    title_paras = [[{"text": "工业相机产品介绍", "ea_font": theme.title_font, "latin_font": theme.latin_font,
                     "size_pt": 42.0, "bold": True, "color": theme.text_primary}]]
    m_title = measure_text_box(title_paras, w=left_w, line_spacing=1.18)
    title_h = max(0.84, m_title["required_height_in"] + 0.12)
    add_styled_textbox(
        s1, left_x, 2.88, left_w, title_h,
        title_paras, line_spacing=1.18, name="CoverTitle",
    )

    sub_y = 2.88 + title_h + 0.14
    sub_paras = [[{"text": "面向自动化产线的工业成像", "ea_font": theme.body_font, "latin_font": theme.latin_font,
                   "size_pt": 18.0, "color": "CBD5E1"}]]
    m_sub = measure_text_box(sub_paras, w=left_w, line_spacing=1.45)
    sub_h = max(0.46, m_sub["required_height_in"] + 0.08)
    add_styled_textbox(
        s1, left_x, sub_y, left_w, sub_h,
        sub_paras, line_spacing=1.45, name="CoverSubtitle",
    )

    set_slide_transition(s1, "fade", duration_ms=500)
    s1.notes_slide.notes_text_frame.text = (
        "【封面说明】右侧工业相机棚拍主视觉直接通过原生柔和边缘融入深色画布，无需额外遮罩层。\n"
        "【转场衔接】两页图片保持完全一致的原图、零裁切、等比例与柔和边缘处理，确保 Morph 全程无硬边矩形闪现。"
    )

    # ==========================================================================
    # SLIDE 2 — Product Positioning (Two-column: left copy, right framed camera)
    # ==========================================================================
    s2 = prs.slides.add_slide(blank)

    add_gradient_scrim(
        s2, 0.0, 0.0, W, H,
        stops=[(0, "050A13", 100), (55, theme.bg_primary, 100), (100, "0F1A28", 100)],
        angle_deg=135,
    )
    add_radial_glow(
        s2, cx=9.56, cy=3.70, diameter=5.40,
        core_hex=theme.accent, alpha_core=11.0, soft_edge_pt=36.0,
        name="PositioningGlow",
    )

    # Left column: heading "产品定位" + two short lines of Chinese positioning copy
    col_x, col_w = 0.84, 5.40

    bar2 = s2.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(col_x), Inches(1.86), Inches(0.56), Inches(0.045)
    )
    bar2.name = "PosAccentBar"
    bar2.fill.solid()
    bar2.fill.fore_color.rgb = _rgb(theme.accent)
    set_line_style(bar2, None)
    bar2.shadow.inherit = False

    add_styled_textbox(
        s2, col_x, 2.08, col_w, 0.30,
        [[{"text": "01 · PRODUCT POSITIONING", "ea_font": theme.body_font, "latin_font": theme.latin_font,
           "size_pt": 10.5, "bold": True, "color": theme.accent, "tracking_pt": 2.6}]],
        name="PosEyebrow",
    )

    h_paras = [[{"text": "产品定位", "ea_font": theme.title_font, "latin_font": theme.latin_font,
                 "size_pt": 36.0, "bold": True, "color": theme.text_primary}]]
    m_h = measure_text_box(h_paras, w=col_w, line_spacing=1.18)
    h_h = max(0.72, m_h["required_height_in"] + 0.10)
    add_styled_textbox(
        s2, col_x, 2.46, col_w, h_h,
        h_paras, line_spacing=1.18, name="PosHeading",
    )

    copy_y1 = 2.46 + h_h + 0.38
    line1_paras = [[{"text": "面向高速自动化产线的紧凑型工业面阵相机。",
                     "ea_font": theme.body_font, "latin_font": theme.latin_font,
                     "size_pt": 16.0, "color": theme.text_primary}]]
    m_l1 = measure_text_box(line1_paras, w=col_w, line_spacing=1.50)
    l1_h = max(0.44, m_l1["required_height_in"] + 0.08)
    add_styled_textbox(
        s2, col_x, copy_y1, col_w, l1_h,
        line1_paras, line_spacing=1.50, name="PosCopyLine1",
    )

    copy_y2 = copy_y1 + l1_h + 0.24
    line2_paras = [[{"text": "兼顾高帧率稳定采集与微米级精密视觉检测。",
                     "ea_font": theme.body_font, "latin_font": theme.latin_font,
                     "size_pt": 16.0, "color": theme.text_secondary}]]
    m_l2 = measure_text_box(line2_paras, w=col_w, line_spacing=1.50)
    l2_h = max(0.44, m_l2["required_height_in"] + 0.08)
    add_styled_textbox(
        s2, col_x, copy_y2, col_w, l2_h,
        line2_paras, line_spacing=1.50, name="PosCopyLine2",
    )

    # An unmatched filled frame can briefly render over the shared picture during Morph.
    # Use just the outline so the incoming frame has no surface or shadow over the picture.
    frame_x, frame_y, frame_w, frame_h = 6.62, 1.24, 5.88, 5.02
    frame = s2.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(frame_x), Inches(frame_y), Inches(frame_w), Inches(frame_h)
    )
    frame.name = "CameraShowcaseFrame"
    frame.adjustments[0] = 0.04
    frame.fill.background()
    set_line_style(frame, color=theme.border, width_pt=1.25)
    frame.shadow.inherit = False

    # Exact same picture, zero crop, exact same native AR, matching soft-edge radius
    inner_pad_x, inner_pad_top, caption_band = 0.22, 0.20, 0.56
    pic2, (p2x, p2y, p2w, p2h) = add_picture_fit(
        s2, str(CAMERA_IMG),
        box_x=frame_x + inner_pad_x,
        box_y=frame_y + inner_pad_top,
        box_w=frame_w - 2 * inner_pad_x,
        box_h=frame_h - inner_pad_top - caption_band,
        anchor_x=0.5, anchor_y=0.5,
    )
    set_soft_edge(pic2, radius_pt=soft_edge_pt)
    tag_morph_pair(pic2, "ProductCamera")

    add_styled_textbox(
        s2, frame_x + 0.28, frame_y + frame_h - 0.44, frame_w - 0.56, 0.28,
        [[{"text": "紧凑金属机身  ·  工业 C 接口光学系统", "ea_font": theme.body_font, "latin_font": theme.latin_font,
           "size_pt": 11.0, "color": theme.text_secondary, "tracking_pt": 0.8}]],
        align=PP_ALIGN.CENTER, name="CameraFrameCaption",
    )

    set_slide_transition(s2, "morph", duration_ms=1050, morph_option="byObject")
    manifest.declare(1, 2, "ProductCamera")

    s2.notes_slide.notes_text_frame.text = (
        "【核心观点】两页使用完全相同的原图、零裁切、等比例与一致的柔和边缘处理。\n"
        "【转场设置】相机等比缩入右侧细边框。展示框透明，避免转场时底色覆盖相机。"
    )

    # Strict assertions on crop identity, aspect-ratio identity, right-side continuity & Morph pairing
    rep = manifest.validate(prs, strict=True)
    ar1, ar2 = p1w / p1h, p2w / p2h
    assert abs(ar1 - native_ar) < 1e-3 and abs(ar2 - native_ar) < 1e-3, f"AR mismatch: {ar1} vs {ar2} vs {native_ar}"
    assert (pic1.crop_left, pic1.crop_right, pic1.crop_top, pic1.crop_bottom) == (0.0, 0.0, 0.0, 0.0)
    assert (pic2.crop_left, pic2.crop_right, pic2.crop_top, pic2.crop_bottom) == (0.0, 0.0, 0.0, 0.0)
    c1 = (round(p1x + p1w / 2.0, 3), round(p1y + p1h / 2.0, 3))
    c2 = (round(p2x + p2w / 2.0, 3), round(p2y + p2h / 2.0, 3))
    scale_x, scale_y = p2w / p1w, p2h / p1h
    assert abs(scale_x - scale_y) < 1e-4, f"Non-uniform scale: sx={scale_x}, sy={scale_y}"
    assert c1[0] > W / 2.0 and c2[0] > W / 2.0, "Camera must remain on right side!"
    print(
        f"[PASS] Seamless Morph validation ({out_path.name}): {rep['checked_count']} pair verified | "
        f"center {c1} -> {c2} | S1=({p1w:.2f}\"x{p1h:.2f}\", AR={ar1:.4f}) -> "
        f"S2=({p2w:.2f}\"x{p2h:.2f}\", AR={ar2:.4f}) | uniform scale={scale_x:.4f} | "
        f"crop=(0,0,0,0) both | softEdge={soft_edge_pt}pt both"
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Saved seamless editable 2-slide deck: {out_path}")
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--variant", choices=["seamless", "original", "both"], default="seamless")
    ap.add_argument("--out", type=str, default=None)
    args = ap.parse_args()
    if args.variant in ("original", "both"):
        p_orig = Path(args.out) if (args.out and args.variant == "original") else DEFAULT_PPTX
        build_industrial_camera_deck(p_orig)
    if args.variant in ("seamless", "both"):
        p_seam = Path(args.out) if (args.out and args.variant == "seamless") else SEAMLESS_PPTX
        build_seamless_industrial_camera_deck(p_seam)


if __name__ == "__main__":
    main()
