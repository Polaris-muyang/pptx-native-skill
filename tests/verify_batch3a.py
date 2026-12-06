"""Build and inspect the five-slide Batch 3A PowerPoint acceptance deck."""

import sys
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL_DIR))

from components import (
    ACADEMIC_MINIMAL,
    CULTURAL_XUAN_WARM,
    EXECUTIVE_SLATE_LIGHT,
    KEYNOTE_OBSIDIAN,
    apply_boolean_ops,
    apply_deck_theme_to_presentation,
    render_closing_summary_slide,
    render_comparison_columns_slide,
    render_gradient_mask_text_knockout,
    render_native_table_slide,
)


def build(deck_path):
    assets = SKILL_DIR / "examples" / "assets"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    apply_deck_theme_to_presentation(prs, EXECUTIVE_SLATE_LIGHT)
    operations = [
        render_gradient_mask_text_knockout(
            prs.slides.add_slide(blank),
            slide_index=1,
            image_path=str(assets / "industrial_camera" / "industrial_camera_hero.jpg"),
            knockout_text="看见细节",
            eyebrow="工业视觉  /  01",
            subtitle="从一束光到一次可靠判定",
            body="光学成像决定了缺陷是否可见。稳定的取像条件让后续判断有据可依。",
            title_font="Microsoft YaHei",
            focal_x=0.53,
            focal_y=0.48,
        ),
        render_gradient_mask_text_knockout(
            prs.slides.add_slide(blank),
            slide_index=2,
            image_path=str(assets / "machine_vision_qc" / "pcb_landscape.jpg"),
            knockout_text="TRACE",
            eyebrow="SURFACE INSPECTION  /  02",
            subtitle="在纹理中辨认异常",
            body="固定照明角度与视野，保留可追溯的缺陷细节。",
            gradient_direction="top_to_bottom",
            title_font="Microsoft YaHei",
            title_latin_font="Arial Black",
            title_size_pt=96,
            focal_x=0.56,
            focal_y=0.65,
            zoom=1.45,
            theme=KEYNOTE_OBSIDIAN,
        ),
    ]
    render_native_table_slide(
        prs.slides.add_slide(blank), title="四种照明方案的试点参数", eyebrow="03  /  试点对照",
        headers=("照明方案", "适用缺陷", "视野范围", "优先级"),
        rows=(
            ("同轴光", "反光表面划痕", "60 × 40 mm", "优先验证"),
            ("低角度环形光", "凸起、边缘毛刺", "70 × 50 mm", "并行对照"),
            ("漫射穹顶光", "不规则反光与压痕", "50 × 35 mm", "备选方案"),
            ("背光", "外轮廓与孔位偏差", "85 × 60 mm", "专项验证"),
        ),
        col_widths=(1.2, 2.05, 1.05, 1), highlight_row=0, highlight_col=3,
        footnote="视野范围为试点示例值，以实测标定结果为准。",
        theme=EXECUTIVE_SLATE_LIGHT,
    )
    render_comparison_columns_slide(
        prs.slides.add_slide(blank), title="以缺陷特征选择检测路径", eyebrow="04  /  方案比较",
        columns=(
            {"title": "规则检测", "subtitle": "适合边界和尺寸公差明确的工件",
             "items": ("投入小，调试周期短", "判定阈值容易追溯", "对复杂纹理与反光敏感")},
            {"title": "规则 + 视觉模型", "subtitle": "适合已知缺陷与多变背景",
             "items": ("先用规则锁定检测区域", "再用模型筛查异常纹理", "可按误检类型逐步扩展")},
            {"title": "模型主导", "subtitle": "适合工件形态变化明显的场景",
             "items": ("更容易覆盖多种纹理", "需要稳定的样本收集", "上线后持续回归验证")},
        ),
        recommended_index=1, takeaway="试点优先采用组合方案，在验证样本上同时跟踪漏检率和节拍。",
        theme=CULTURAL_XUAN_WARM,
    )
    render_closing_summary_slide(
        prs.slides.add_slide(blank), headline="从可见到可靠",
        subtitle="先收敛试点范围，再量化每一步的改进。",
        takeaways=("锁定两类关键缺陷", "用同一批样本验证对照方案", "用节拍与漏检率决定是否扩线"),
        contact="下一步  ·  安排一次现场取像与样本复核",
        theme=KEYNOTE_OBSIDIAN,
    )
    deck_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(deck_path)
    apply_boolean_ops(str(deck_path), operations)
    return operations


def verify_theme(deck_path):
    expected = EXECUTIVE_SLATE_LIGHT
    with ZipFile(deck_path) as package:
        root = etree.fromstring(package.read("ppt/theme/theme1.xml"))
    scheme = root.find(f".//{qn('a:clrScheme')}")
    assert root.get("name") == scheme.get("name") == expected.name
    colors = {
        "dk1": "0F172A", "lt1": "F8FAFC", "dk2": "475569", "lt2": "EFF4F9",
        "accent1": "1D4ED8", "accent2": "0284C7", "accent3": "64748B",
        "accent4": "0F766E", "accent5": "475569", "accent6": "D8E2EE",
        "hlink": "1D4ED8", "folHlink": "0284C7",
    }
    assert {node.tag for node in scheme} == {qn(f"a:{name}") for name in colors}
    for slot, color in colors.items():
        assert scheme.find(f"{qn(f'a:{slot}')}/{qn('a:srgbClr')}").get("val") == color
    assert root.find(f".//{qn('a:fontScheme')}").get("name") == expected.name
    for family_name, cjk in (("majorFont", expected.title_font), ("minorFont", expected.body_font)):
        family = root.find(f".//{qn('a:fontScheme')}/{qn(f'a:{family_name}')}")
        assert family.find(qn("a:latin")).get("typeface") == expected.latin_font
        assert family.find(qn("a:ea")).get("typeface") == cjk
    print("[PASS] Primary master theme colors and Latin/CJK fonts")


def verify_slide_xml(deck_path, operations):
    prs = Presentation(deck_path)
    assert len(prs.slides) == 5
    for slide, spec in zip(prs.slides, operations):
        shapes = {shape.name: shape for shape in slide.shapes}
        names = list(shapes)
        assert "KnockoutSourceText" not in names and "KnockoutSourceMask" not in names
        mask = shapes["GradientKnockoutMask"]._element.spPr
        assert mask.find(qn("a:custGeom")) is not None
        assert len(list(mask.find(qn("a:custGeom")).iter(qn("a:moveTo")))) >= 2
        assert mask.find(f"{qn('a:ln')}/{qn('a:noFill')}") is not None
        assert all(path.get("stroke") == "0" for path in mask.iter(qn("a:path")))
        assert shapes["GradientKnockoutMask"]._element.find(qn("p:style")) is None
        assert names.index("GradientKnockoutMask") == names.index("KnockoutBg") + 1
        assert shapes["KnockoutBg"].shape_type == MSO_SHAPE_TYPE.PICTURE
        for name in ("KnockoutSubtitle", "KnockoutBody"):
            assert shapes[name].has_text_frame and shapes[name].text.strip()
            assert names.index(name) > names.index("GradientKnockoutMask")
        gradient = mask.find(qn("a:gradFill"))
        assert int(gradient.find(qn("a:lin")).get("ang")) == round(spec["gradient_angle_deg"] % 360 * 60000)
        saved_stops = gradient.findall(f"{qn('a:gsLst')}/{qn('a:gs')}")
        assert len(saved_stops) == len(spec["gradient_stops"])
        for node, (position, color, opacity) in zip(saved_stops, spec["gradient_stops"]):
            rgb = node.find(qn("a:srgbClr"))
            alpha = rgb.find(qn("a:alpha"))
            assert int(node.get("pos")) == round(position * 1000)
            assert rgb.get("val") == color
            assert (int(alpha.get("val")) if alpha is not None else 100000) == round(opacity * 1000)

    native = next(shape.table for shape in prs.slides[2].shapes if shape.has_table)
    assert len(native.rows) == 5 and len(native.columns) == 4
    assert native.cell(1, 0).text == "同轴光"
    properties = native.cell(0, 0)._tc.tcPr
    assert properties.find(f"{qn('a:lnL')}/{qn('a:noFill')}") is not None
    assert properties.find(f"{qn('a:lnR')}/{qn('a:noFill')}") is not None
    assert properties.find(qn("a:lnB")).get("w") == "9525"
    recommended = next(shape for shape in prs.slides[3].shapes if shape.name == "ComparisonColumn2")
    assert recommended.line.width.pt == 1.5
    assert str(recommended.line.color.rgb) == CULTURAL_XUAN_WARM.accent
    assert sum(shape.name.startswith("ClosingNumber") for shape in prs.slides[4].shapes) == 3
    print("[PASS] Native knockout paths, gradient stops, layer order, table and closing")


def verify_optional_modes():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    apply_deck_theme_to_presentation(prs, ACADEMIC_MINIMAL)
    render_closing_summary_slide(slide, headline="Q&A", subtitle="Questions and discussion",
                                 mode="minimal_qa", theme=ACADEMIC_MINIMAL)
    assert next(shape for shape in slide.shapes if shape.name == "ClosingHeadline").text == "Q&A"


def main():
    deck = SKILL_DIR / ".test-output" / "batch3a" / "batch3a.pptx"
    verify_optional_modes()
    operations = build(deck)
    verify_theme(deck)
    verify_slide_xml(deck, operations)
    print(f"[PASS] Batch 3A acceptance deck: {deck}")


if __name__ == "__main__":
    main()
