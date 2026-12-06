"""
verify_section_dividers.py — Build & verify all 4 Section Divider components (14.jpg–21.jpg)
"""

import sys
import tempfile
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))

from _fixtures import make_test_images, validate_schema
from components import (
    apply_boolean_ops,
    render_diagonal_cutout_text_divider,
    render_frosted_step_curtain_divider,
    render_giant_number_split_divider,
    render_nested_diamond_window_divider,
)

def verify(directory):
    hero_image, = make_test_images(directory, 1)
    output = directory / "section_dividers.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    com_ops = []

    # Slide 1: Giant Number Boolean Fragment Divider (Template 1, 14-15)
    s1 = prs.slides.add_slide(blank)
    com_ops.append(
        render_giant_number_split_divider(
            s1,
            slide_index=1,
            image_path=hero_image,
            number_text="5",
            title="“爱山海，\n    爱落日”",
            subtitle="爱这世间永不褪色的暮色金辉",
            accent_color="B36A3E",
            left_transparency=0.20,
            num_transparency=0.20,
        )
    )

    # Slide 2: Diagonal Triangle + Rotated Text XOR Cutout Divider (Template 2, 16-17)
    s2 = prs.slides.add_slide(blank)
    com_ops.append(
        render_diagonal_cutout_text_divider(
            s2,
            slide_index=2,
            image_path=hero_image,
            cutout_text="PART 5",
            title="“爱山海，\n    爱落日”",
            subtitle="爱这世间永不褪色的暮色金辉",
            accent_color="B36A3E",
        )
    )

    # Slide 3: Nested 45° Diamonds with Native Slide Background Fill (Template 3, 18-19)
    s3 = prs.slides.add_slide(blank)
    render_nested_diamond_window_divider(
        s3,
        image_path=hero_image,
        chapter_num="05",
        title="“爱山海，\n    爱落日”",
        subtitle="爱这世间永不褪色的暮色金辉",
        accent_color="8C5638",
    )

    # Slide 4: Stepped Frosted-Glass Rounded-Corner Curtain (Template 4, 20-21)
    s4 = prs.slides.add_slide(blank)
    render_frosted_step_curtain_divider(
        s4,
        image_path=hero_image,
        chapter_num="05",
        title="“爱山海，\n    爱落日”",
        accent_color="B36A3E",
    )

    prs.save(output)
    apply_boolean_ops(str(output), com_ops)
    validate_schema(output)
    slides = Presentation(output).slides
    assert len(slides) == 4
    names = [{shape.name for shape in slide.shapes} for slide in slides]
    assert "SplitMaskRect" not in names[0] and "SplitGiantNum" not in names[0]
    assert "DiagTriangle" not in names[1] and "DiagCutoutText" not in names[1]
    print("[PASS] Four section dividers, including native PowerPoint MergeShapes")


def main():
    with tempfile.TemporaryDirectory(prefix="pptx-section-dividers-") as directory:
        verify(Path(directory))


if __name__ == "__main__":
    main()
