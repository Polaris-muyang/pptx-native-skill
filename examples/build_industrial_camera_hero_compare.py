"""
build_industrial_camera_hero_compare.py — 2-Slide Before/After Studio Hero Comparison
=====================================================================================
Demonstrates transforming one static product photograph (`industrial_camera_hero.jpg`)
into a dimensional, fully editable PowerPoint dark-studio hero composition:
  - Slide 1 (Baseline): Clean cover layout presenting the unmodified camera photo.
  - Slide 2 (Enhanced Product Hero): Multi-layer editable studio composition (deep
    backdrop, subtle floor plane & light bounce, controlled blue-cyan radial backlight,
    restrained circular optical focal ring overlapped by the foreground camera, dual
    grounded shadows, subtle lens glint, and identical left typography).

Usage:
    python examples/build_industrial_camera_hero_compare.py
    python examples/build_industrial_camera_hero_compare.py --light-trail
"""

import argparse
from math import cos, pi, radians, sin
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from components import (  # noqa: E402
    KEYNOTE_OBSIDIAN,
    render_baseline_product_cover,
    render_studio_product_hero,
)
from ooxml_motion_kit import set_slide_transition  # noqa: E402
from ooxml_visual_kit import (  # noqa: E402
    add_bezier_shape,
    add_radial_glow,
    set_radial_gradient_fill,
    set_soft_edge,
)

W = 13.333
H = 7.5
ASSETS_DIR = SKILL_DIR / "examples" / "assets" / "industrial_camera"
BASELINE_IMG = ASSETS_DIR / "industrial_camera_hero.jpg"
OUT_DIR = SKILL_DIR / "examples" / "output" / "industrial_camera_hero_compare"
CUTOUT_IMG = ASSETS_DIR / "industrial_camera_cutout.png"
DEFAULT_PPTX = OUT_DIR / "工业相机主视觉对比.pptx"
LIGHT_TRAIL_PPTX = OUT_DIR / "工业相机主视觉对比_光轨版.pptx"
SCULPTED_PPTX = OUT_DIR / "工业相机主视觉对比_冷暖光雕版.pptx"

TITLE = "工业相机产品介绍"
SUBTITLE = "面向自动化产线的工业成像"
PRODUCT_BOX = (4.82, 0.58, 8.26, 6.17)


def _optical_arc_commands(start_angle: float) -> list[tuple]:
    """Draw half of a tilted ellipse in normalized slide coordinates."""
    cx, cy = 9.32, 3.86
    rx, ry = 3.68, 1.50
    angle = radians(-24)

    def transform(x: float, y: float) -> tuple[float, float]:
        return ((cx + x * cos(angle) - y * sin(angle)) / W,
                (cy + x * sin(angle) + y * cos(angle)) / H)

    commands = [("M", *transform(rx * cos(start_angle), ry * sin(start_angle)))]
    for quarter in range(2):
        a = start_angle + quarter * pi / 2
        b = a + pi / 2
        k = 0.55228475
        p1 = transform(rx * (cos(a) - k * sin(a)), ry * (sin(a) + k * cos(a)))
        p2 = transform(rx * (cos(b) + k * sin(b)), ry * (sin(b) - k * cos(b)))
        end = transform(rx * cos(b), ry * sin(b))
        commands.append(("C", *p1, *p2, *end))
    return commands


def _add_optical_light_trail(slide) -> None:
    """Use a two-tone stage and place the near and far sides of one orbit around the product."""
    layers = {shape.name: shape for shape in slide.shapes}
    product = layers["HeroProductImage"]
    for name in ("LensFocalRingHalo", "LensFocalRingMain", "LensFocalRingInnerHairline"):
        element = layers[name]._element
        element.getparent().remove(element)

    beam = add_bezier_shape(
        slide, 0, 0, W, H,
        [("M", .46, 1), ("L", .73, 1), ("L", 1, .30), ("L", 1, 0), ("L", .84, 0)],
        grad_stops=[(0, "06242E", 0), (50, "057B97", 30), (100, "2143C9", 27)],
        grad_angle=326, name="DiagonalOpticalStage",
    )
    layers["BacklightOuterHalo"]._element.addprevious(beam._element)
    set_radial_gradient_fill(
        layers["BacklightOuterHalo"],
        [(0, "17BDEE", 82), (50, "056FCB", 58), (100, "071329", 0)],
    )
    warm = add_radial_glow(
        slide, cx=11.32, cy=3.46, diameter=4.72,
        core_hex="FFA360", edge_hex="612748", alpha_core=74,
        soft_edge_pt=22, name="AmberCounterlight",
    )
    layers["CameraCastShadow"]._element.addprevious(warm._element)

    trail_palette = [(0, "0CA3D8", 0), (40, "36CAFF", 70), (57, "B8FCFF", 100),
                     (77, "5D8DFF", 98), (94, "FFC37A", 100), (100, "FF8F47", 0)]
    bloom_palette = [(pos, color, alpha * 0.34) for pos, color, alpha in trail_palette]
    for label, angle in (("Far", pi), ("Near", 0)):
        contour = _optical_arc_commands(angle)
        for kind, width, colors in (("Bloom", 13.0, bloom_palette), ("Core", 2.8, trail_palette)):
            line = add_bezier_shape(
                slide, 0, 0, W, H, contour, closed=False, stroke_pt=width,
                stroke_grad=colors, grad_angle=0, name=f"OpticalOrbit{label}{kind}",
            )
            if kind == "Bloom":
                set_soft_edge(line, radius_pt=5)
            if label == "Far":
                product._element.addprevious(line._element)
            else:
                layers["LensSpecularGlint"]._element.addprevious(line._element)


def build_hero_compare_deck(
    out_path: Path = DEFAULT_PPTX,
    *,
    light_trail: bool = False,
    sculpted_lighting: bool = False,
) -> Path:
    if not BASELINE_IMG.exists():
        raise FileNotFoundError(f"Missing baseline product photo: {BASELINE_IMG}")
    if not CUTOUT_IMG.exists():
        raise FileNotFoundError(f"Missing transparent product cutout: {CUTOUT_IMG}")

    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]

    # Slide 1 — Baseline clean cover (manual advance; no auto timer)
    s1 = prs.slides.add_slide(blank)
    r1 = render_baseline_product_cover(
        s1,
        image_path=str(BASELINE_IMG),
        title=TITLE,
        subtitle=SUBTITLE,
        eyebrow="BEFORE · BASELINE COVER",
        product_box=PRODUCT_BOX,
        theme=KEYNOTE_OBSIDIAN,
    )
    if not light_trail and not sculpted_lighting:
        set_slide_transition(s1, "fade", duration_ms=500, advance_after_ms=None)
    s1.notes_slide.notes_text_frame.text = (
        "【对照基准页】直接使用原始静态产品图配合简洁深色封面排版，纯手动翻页便于停留审阅静态构图。"
    )

    # Slide 2 — Enhanced layered dark-studio product hero
    s2 = prs.slides.add_slide(blank)
    eyebrow_s2 = (
        "AFTER · OPTICAL LIGHT TRAIL"
        if light_trail
        else ("AFTER · DUAL-TONE STUDIO HERO" if sculpted_lighting else "AFTER · STUDIO HERO COMPOSITE")
    )
    r2 = render_studio_product_hero(
        s2,
        image_path=str(CUTOUT_IMG),
        title=TITLE,
        subtitle=SUBTITLE,
        eyebrow=eyebrow_s2,
        product_box=PRODUCT_BOX,
        focal_point=(0.358, 0.525),   # exact front lens optical center in 1200x896 canvas
        focal_ring_diameter=3.68,
        shadow_y_norm=0.778,
        accent_color="38BDF8",
        backlight_deep_color="0284C7",
        backlight_core_color="38BDF8",
        backlight_strength=1.45 if sculpted_lighting else 1.0,
        warm_rim_color="F59E0B" if sculpted_lighting else None,
        warm_rim_deep_color="C2410C",
        rim_edge_x_norm=0.800,
        rim_edge_y_span=(0.25, 0.74),
        theme=KEYNOTE_OBSIDIAN,
    )
    if light_trail:
        _add_optical_light_trail(s2)
        s2.notes_slide.notes_text_frame.text = (
            "【光轨版】蓝色背光与右侧暖光构成冷暖对比。斜向光束位于后景，"
            "光轨远端在相机后方，近端在相机前方。光束、背光与光轨可在 PowerPoint 中分别编辑。"
        )
    elif sculpted_lighting:
        set_slide_transition(s2, "fade", duration_ms=1200, advance_after_ms=None)
        s2.notes_slide.notes_text_frame.text = (
            "【冷暖光雕版】保持相同相机、比例、标题与排版；强化主体背后的蓝青色冷背光，"
            "并在右侧金属边缘叠加克制的暖琥珀色轮廓光，形成清晰立体塑形；两页采用 1.2 秒柔和淡入淡出且纯手动翻页。"
        )
    else:
        set_slide_transition(s2, "fade", duration_ms=650, advance_after_ms=None)
        s2.notes_slide.notes_text_frame.text = (
            "【棚拍光影增强页】同一工业相机以完全一致的位置与缩放落位；底层由深色背景、微弱台面光池、蓝青色径向背光、"
            "镜头环形光圈焦点（被前景相机自然遮挡形成前后景深）及双层落地阴影构成，所有图层均为独立可编辑的 PowerPoint 对象。"
        )

    assert r1["product_rect"] == r2["product_rect"], (
        f"Baseline vs Hero product rect mismatch: {r1['product_rect']} != {r2['product_rect']}"
    )
    print(
        f"[PASS] Before/After geometry matched ({out_path.name}): product_rect={r2['product_rect']}, "
        f"focal_center={r2['focal_center']}, slide2_objects={len(s2.shapes)}, sculpted={sculpted_lighting}"
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Saved editable 2-slide comparison deck: {out_path}")
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path)
    ap.add_argument("--light-trail", action="store_true", help="Add a blue/amber stage and depth-layered optical orbit.")
    ap.add_argument("--sculpted", action="store_true", help="Build cool-backlight + warm-rim version with manual 1.2s Fade.")
    args = ap.parse_args()
    out = args.out or (
        LIGHT_TRAIL_PPTX if args.light_trail else (SCULPTED_PPTX if args.sculpted else DEFAULT_PPTX)
    )
    build_hero_compare_deck(out, light_trail=args.light_trail, sculpted_lighting=args.sculpted)


if __name__ == "__main__":
    main()
