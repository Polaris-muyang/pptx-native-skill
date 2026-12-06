"""
build_static_composition_triptych.py — 3-Slide Static Image Composition Showcase
================================================================================
Generates three visibly distinct, 100% editable PowerPoint slides from the existing
industrial camera photo & transparent cutout using the same Chinese product title:
  - Slide 1: Editorial Mask     (`render_editorial_mask_slide`)
  - Slide 2: Layered Cutout     (`render_layered_cutout_slide`)
  - Slide 3: Gradient & Shape   (`render_gradient_field_slide`)

Usage:
    python examples/build_static_composition_triptych.py
"""

import argparse
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from components import (  # noqa: E402
    KEYNOTE_OBSIDIAN,
    render_editorial_mask_slide,
    render_gradient_field_slide,
    render_layered_cutout_slide,
)
from ooxml_motion_kit import set_slide_transition  # noqa: E402

W = 13.333
H = 7.5
ASSETS_DIR = SKILL_DIR / "examples" / "assets" / "industrial_camera"
CAMERA_PHOTO = ASSETS_DIR / "industrial_camera_hero.jpg"
CAMERA_CUTOUT = ASSETS_DIR / "industrial_camera_cutout.png"
OUT_DIR = SKILL_DIR / "examples" / "output" / "static_compositions"
DEFAULT_PPTX = OUT_DIR / "工业相机静态构图三方案.pptx"

TITLE = "工业相机产品介绍"
SUBTITLE = "面向自动化产线的工业成像"


def build_static_composition_triptych(out_path: Path = DEFAULT_PPTX) -> Path:
    if not CAMERA_PHOTO.exists():
        raise FileNotFoundError(f"Missing industrial camera photo: {CAMERA_PHOTO}")
    if not CAMERA_CUTOUT.exists():
        raise FileNotFoundError(f"Missing industrial camera cutout: {CAMERA_CUTOUT}")

    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]

    # Slide 1 — Editorial Mask (light architectural canvas + bold sweeping Bezier dark photo mask)
    s1 = prs.slides.add_slide(blank)
    r1 = render_editorial_mask_slide(
        s1,
        image_path=str(CAMERA_PHOTO),
        title=TITLE,
        subtitle=SUBTITLE,
        eyebrow="01 · EDITORIAL MASK",
        footnote="非对称曲线蒙版构图  ·  主体与光轴特征完整保留",
        mask_style="bezier_sweep_right",
        mask_box=(4.05, 0.0, 9.283, 7.5),
        cut_top=0.28,
        cut_bot=0.02,
        curve_bulge=0.13,
        focal_x=0.51,
        focal_y=0.50,
        zoom=1.12,
        place_x=0.62,
        place_y=0.50,
        theme=KEYNOTE_OBSIDIAN,
    )
    set_slide_transition(s1, "fade", duration_ms=600)
    s1.notes_slide.notes_text_frame.text = (
        "【方案一 · 非对称曲线蒙版】浅色编辑留白与右侧大幅 S 形贝塞尔照片蒙版形成强烈明暗斜切对比；"
        "可通过「编辑顶点」微调曲线，或在「设置形状格式 → 图片填充」直接替换照片。"
    )

    # Slide 2 — Layered Cutout (camera silhouette breaking out past both sides of a framed card)
    s2 = prs.slides.add_slide(blank)
    r2 = render_layered_cutout_slide(
        s2,
        cutout_path=str(CAMERA_CUTOUT),
        title=TITLE,
        subtitle=SUBTITLE,
        eyebrow="02 · LAYERED CUTOUT",
        frame_watermark="02",
        ribbon_text="C-MOUNT  ·  AREA SCAN  ·  破框立体分层",
        frame_box=(6.72, 0.84, 3.92, 5.82),
        cutout_box=(3.68, 0.24, 9.36, 6.98),
        theme=KEYNOTE_OBSIDIAN,
    )
    set_slide_transition(s2, "fade", duration_ms=700)
    s2.notes_slide.notes_text_frame.text = (
        "【方案二 · 破框立体分层】透明抠图工业相机居中放大，镜头向左破框、机身散热面与青色指示灯向右破框；"
        "背板、光晕、投影位于相机后方，前景半透明参数条与橙色角标叠于前方形成清晰纵深。"
    )

    # Slide 3 — Gradient & Shape Composition (macro full-bleed blended photo + directional cobalt-teal field)
    s3 = prs.slides.add_slide(blank)
    r3 = render_gradient_field_slide(
        s3,
        image_path=str(CAMERA_PHOTO),
        title=TITLE,
        subtitle=SUBTITLE,
        eyebrow="03 · GRADIENT & COLOR FIELD",
        tags=("高帧率稳定采集", "精密 C 接口光学"),
        photo_box=(3.40, 0.0, 9.933, 7.5),
        focal_x=0.49,
        focal_y=0.52,
        zoom=1.14,
        place_x=0.66,
        place_y=0.54,
        field_top_x=0.43,
        field_bot_x=0.36,
        theme=KEYNOTE_OBSIDIAN,
    )
    set_slide_transition(s3, "fade", duration_ms=700)
    s3.notes_slide.notes_text_frame.text = (
        "【方案三 · 渐变融合与方向色块】右下方大尺度特写原图经水平渐变自然融入暗场，"
        "左侧斜向深钴蓝至青色方向色块建立醒目的文字阅读区与视觉引导射线。"
    )

    print(f"[PASS] Built 3-slide static composition triptych: {r1} | {r2} | {r3}")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Saved editable 3-slide PPTX: {out_path}")
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=DEFAULT_PPTX)
    args = ap.parse_args()
    build_static_composition_triptych(args.out)


if __name__ == "__main__":
    main()
