"""
verify_multi_photo_components.py — Live 4-Slide Verification Deck for Components 01-04
"""

import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL_DIR))

from _fixtures import make_test_images, validate_schema
from components.multi_photo_layouts import (
    render_crescent_photo_cascade,
    render_perspective_3d_wall,
    render_radial_donut_gallery,
    render_tilted_mosaic_wall,
)

def verify(directory):
    photos = make_test_images(directory, 8)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: 样式一 — 弯月渐变弧带 × 透视缩进层叠画廊 × 倒影
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    render_crescent_photo_cascade(s1, photos[:5])

    # Slide 2: 样式二 — 倾斜阶梯多图拼接墙
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    render_tilted_mosaic_wall(s2, photos)

    # Slide 3: 样式三 — 真三维透视照片墙 (<a:scene3d> X=30°, FOV=85°)
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    render_perspective_3d_wall(s3, photos)

    # Slide 4: 样式四 — 扇环多图拼贴画廊 × 右侧圆心标题徽章
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    render_radial_donut_gallery(s4, photos[:4])

    output = directory / "multi_photo_components.pptx"
    prs.save(output)
    validate_schema(output)
    slides = Presentation(output).slides
    assert len(slides) == 4
    assert all(next(slide._element.iter(qn("a:blipFill")), None) is not None for slide in slides)
    assert next(slides[2]._element.iter(qn("a:scene3d")), None) is not None
    print("[PASS] Four native photo layouts and the perspective scene verified")


def main():
    with tempfile.TemporaryDirectory(prefix="pptx-multi-photo-") as directory:
        verify(Path(directory))


if __name__ == "__main__":
    main()
