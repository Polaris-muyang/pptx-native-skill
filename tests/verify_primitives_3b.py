"""Build, render and verify the Batch 3B primitive fixtures in PowerPoint."""

import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

SKILL_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from ooxml_motion_kit import SlideTimeline
from ooxml_visual_kit import (
    add_bezier_picture,
    add_editorial_grid,
    add_glass_card,
    add_picture_cover,
    add_styled_textbox,
    fade_image_alpha,
    polygon_commands,
    set_line_style,
)

W, H = 13.333, 7.5
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}


def make_images(directory):
    # Use a 3:2 source to exercise the card's centered 16:9 cover crop.
    y, x = np.ogrid[0:1:1200j, 0:1:1800j]
    wave = np.sin(10 * x + 3 * y)
    arr = np.stack(np.broadcast_arrays(24 + 115 * x + 33 * wave,
                                       43 + 58 * y + 24 * wave, 93 + 80 * (1 - x) + 0 * y), axis=2)
    background = Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8))
    draw = ImageDraw.Draw(background)
    for i in range(6):
        left = 205 + i * 255
        draw.polygon(((left, 600), (left + 490, 305), (left + 435, 840)),
                     fill=(35 + i * 22, 133 + i * 9, 201 - i * 15))
    for i in range(3):
        left = 920 + i * 193
        draw.ellipse((left, 530, left + 145, 675), fill=(254, 205 - i * 25, 128))
    bg_file = directory / "背景图.png"
    background.save(bg_file)

    source = directory / "半透明图.png"
    photo = background.crop((480, 350, 1440, 890)).convert("RGBA")
    photo.putalpha(186)
    photo.save(source)
    files = {}
    for direction, zero_at in (("left", (0, 270)), ("right", (959, 270)),
                               ("top", (480, 0)), ("bottom", (480, 539)), ("radial", (0, 0))):
        path = directory / f"{direction}.png"
        assert fade_image_alpha(source, path, direction, start_pct=0, end_pct=36) == str(path)
        with Image.open(path) as fade:
            assert fade.mode == "RGBA" and fade.size == (960, 540)
            assert fade.getpixel(zero_at)[3] == 0 and fade.getpixel((480, 270))[3] == 186
            assert fade.getpixel(zero_at)[:3] == photo.getpixel(zero_at)[:3]
            if direction == "left":
                assert 0 < fade.getpixel((150, 270))[3] < 186
        files[direction] = path
    return bg_file, files


def title(slide, text, fg="0F172A"):
    add_styled_textbox(slide, 0.68, 0.43, 11.9, 0.7,
                      [[{"text": text, "latin_font": "Segoe UI", "bold": True,
                         "size_pt": 27, "color": fg}]], name="FixtureTitle")


def card_label(slide, x, y, w, text, fg="FFFFFF"):
    add_styled_textbox(slide, x, y, w, 0.55,
                      [[{"text": text, "latin_font": "Segoe UI", "bold": True,
                         "size_pt": 14, "color": fg}]], name=text)


def rectangle(slide, x, y, w, h, name, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color)
    set_line_style(shape, None)
    return shape


def visual_slide(prs, background, fades):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_picture_cover(slide, str(background), 0, 0, W, H, name="StaticBackground")
    grid = add_editorial_grid(slide, color="DEE6FF")
    assert len(grid) == 20 and all(line.name.startswith("EditorialGrid_GridFrame_") for line in grid)
    title(slide, "Static primitives", "FFFFFF")
    add_glass_card(slide, 0.70, 1.32, 5.75, 2.02, bg_image_path=background,
                   tint_hex="D5E7FF", name="PhotoGlass")
    card_label(slide, 1.02, 1.60, 5.12, "Blurred cover crop and tint")
    add_glass_card(slide, 0.70, 3.75, 5.75, 2.35, tint_hex="DBEBFF",
                   tint_alpha_pct=24, shadow=False, name="GradientGlass")
    card_label(slide, 1.02, 4.03, 5.12, "Native gradient glass")
    triangle = polygon_commands(3, rotation_deg=180)
    hexagon = polygon_commands(6)
    custom = [(0, 0), (1, 0), (0.65, 1)]
    assert triangle[0] == ("M", 0.5, 1.0) and hexagon[-1][1:] == hexagon[0][1:]
    assert polygon_commands(vertices=custom)[-1] == ("L", 0.0, 0.0)
    for i, commands in enumerate((triangle, hexagon)):
        x = 7.06 + i * 2.85
        add_bezier_picture(slide, str(background), x, 1.27, 2.62, 2.62, commands,
                           stroke="EDFFFF", stroke_pt=1.1, name=("TriangleCrop", "HexagonCrop")[i])
    picture, _ = add_picture_cover(slide, str(fades["left"]), 7.08, 4.18, 5.50, 2.52, name="LeftAlphaFade")
    assert picture.image.content_type == "image/png"


def motion_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title(slide, "Motion and emphasis")
    tl = SlideTimeline(slide)
    shapes = (
        ("FloatUp", "Float up", "0284C7"), ("FloatDown", "Float down", "4F46E5"),
        ("FlyRight", "Fly right", "7C3AED"), ("DimSelection", "Dim to 35%", "0F766E"),
        ("FillChange", "Change fill", "B45309"), ("TextChange", "Change text", "0F172A"),
        ("SpinFinite", "Spin three times", "BE185D"), ("SpinLoop", "Start loop", "334155"),
    )
    objects = {}
    for i, (name, copy, color) in enumerate(shapes):
        x = 0.72 + (i % 4) * 3.02
        y = 1.60 + (i // 4) * 2.36
        # The motion target is a single shape, so its editable label moves with it.
        shape = rectangle(slide, x, y, 2.82, 1.82, name, color)
        shape.text = copy
        for run in shape.text_frame.paragraphs[0].runs:
            run.font.name = "Segoe UI"
            run.font.color.rgb = RGBColor.from_string("FFFFFF")
            run.font.size = Pt(17)
        objects[name] = shape
    tl.add(objects["FloatUp"], "float_out", direction="up", accel_pct=15, decel_pct=25)
    tl.add(objects["FloatDown"], "float_out", direction="down")
    tl.add(objects["FlyRight"], "fly_out", direction="right")
    tl.add(objects["DimSelection"], "dim_emphasis", to_alpha_pct=35)
    tl.add(objects["FillChange"], "color_emphasis", to_color="38BDF8")
    tl.add(objects["TextChange"], "color_emphasis", target_attr="style.color", to_color="FBBF24")
    tl.add(objects["SpinFinite"], "spin", scale_pct=360, dur_ms=900,
           repeat_count=3, accel_pct=20, decel_pct=30)
    tl.add_trigger(objects["SpinLoop"], objects["SpinLoop"], "spin", scale_pct=360, dur_ms=1200,
                   repeat_count="indefinite", accel_pct=0, decel_pct=0)
    tl.apply()


def chart_slide(prs, by):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title(slide, f"Native column chart by {by}")
    data = CategoryChartData()
    data.categories = ("Capture", "Locate", "Classify")
    data.add_series("Before", (11, 8, 12))
    data.add_series("Pilot", (7, 5, 8))
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,
                                   Inches(1.0), Inches(1.52), Inches(11.20), Inches(4.8), data)
    chart.name = f"Chart_{by}"
    chart.chart.has_legend = True
    chart.chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.chart.legend.include_in_layout = False
    for series, color in zip(chart.chart.series, ("64748B", "2563EB")):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = RGBColor.from_string(color)
    SlideTimeline(slide).animate_chart(chart, by=by).apply()


def build(path, scratch):
    background, fades = make_images(scratch)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    visual_slide(prs, background, fades)
    motion_slide(prs)
    for by in ("category", "series"):
        chart_slide(prs, by)
    prs.save(path)


def verify_xml(path):
    schema_dir = SKILL_DIR / "scripts/office/schemas/ISO-IEC29500-4_2016"
    schema = etree.XMLSchema(etree.parse(str(schema_dir / "pml.xsd")))
    with ZipFile(path) as package:
        slides = [etree.fromstring(package.read(f"ppt/slides/slide{i}.xml")) for i in range(1, 5)]
    for slide in slides:
        schema.assertValid(slide)
    visual, motion = slides[:2]
    for name, material in (("PhotoGlass", "blipFill"), ("GradientGlass", "gradFill")):
        shp = visual.xpath(".//p:sp[p:nvSpPr/p:cNvPr/@name=$name]/p:spPr", namespaces=NS, name=name)[0]
        assert shp.find(qn("a:prstGeom")).get("prst") == "roundRect" and shp.find(qn(f"a:{material}")) is not None
    assert len(visual.xpath(".//p:cxnSp", namespaces=NS)) == 20
    assert len(visual.xpath(".//p:sp[p:spPr/a:custGeom/a:pathLst/a:path/a:close]", namespaces=NS)) == 2

    def xpath(query, root=motion):
        return root.xpath(query, namespaces=NS)

    assert xpath(".//p:cTn[@presetClass='exit']/@presetID") == ["47", "42", "2"]
    assert xpath(".//p:cTn[@presetID='9']//p:set/p:to/p:strVal/@val") == ["0.35"]
    assert xpath(".//p:animClr/p:to/a:srgbClr/@val") == ["38BDF8", "FBBF24"]
    assert xpath(".//p:animClr//p:attrName/text()") == ["fillcolor", "style.color"]
    assert xpath(".//p:cTn[@repeatCount]/@repeatCount") == ["3000", "indefinite"]
    for repeat, accel, decel in (("3000", "20000", "30000"), ("indefinite", "0", "0")):
        node = xpath(f".//p:cTn[@repeatCount='{repeat}']")[0]
        assert (node.get("accel"), node.get("decel")) == (accel, decel)

    for slide, axis, size in ((slides[2], "category", 3), (slides[3], "series", 2)):
        assert xpath(".//p:bldGraphic/p:bldSub/a:bldChart/@bld", slide) == [axis]
        chart_nodes = xpath(".//p:graphicEl/a:chart", slide)
        assert len(chart_nodes) == size * 2  # visibility and fade per data unit
        assert all(node.get("bldStep") == axis for node in chart_nodes)
        assert {node.get(axis + "Idx") for node in chart_nodes} == set(map(str, range(size)))
    print("[PASS] ISO XSD, editable glass and polygon geometry, chart targets, and timing parameters")


def verify_com_report(report):
    assert report["ok"] and not report["qa_findings"]
    assert report["qa"]["native_charts"] == 2
    slides = report["powerpoint"]["animation_readback"]["slides"]
    effects = {effect["shape"]: effect for effect in slides[1]["main_effects"]}
    assert set(effects) == {"FloatUp", "FloatDown", "FlyRight", "DimSelection", "FillChange", "TextChange", "SpinFinite"}
    assert all(effects[name]["is_exit"] for name in ("FloatUp", "FloatDown", "FlyRight"))
    for name, expected in (("FloatUp", 42), ("FloatDown", 39), ("FlyRight", 2), ("DimSelection", 62),
                           ("FillChange", 54), ("TextChange", 56), ("SpinFinite", 61)):
        assert effects[name]["effect_type"] == expected, effects[name]
    triggered = slides[1]["interactive_sequences"]
    assert any(effect["target_shape"] == "SpinLoop" and effect["effect_type"] == 61
               for sequence in triggered for effect in sequence["effects"])
    for slide, axis, count in ((slides[2], "category", 3), (slides[3], "series", 2)):
        assert [e["shape"] for e in slide["main_effects"]] == [f"Chart_{axis}"] * count
        assert [e["effect_type"] for e in slide["main_effects"]] == [10] * count
        assert [e["trigger_type"] for e in slide["main_effects"]] == [1] + [3] * (count - 1)
    print("[PASS] PowerPoint recognized exits, dim and both colors, main and triggered spin, and both chart builds")


def powerpoint_processes():
    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", "(Get-Process POWERPNT -ErrorAction SilentlyContinue).Id"],
        capture_output=True, text=True,
    )
    return {int(line) for line in result.stdout.splitlines() if line.strip().isdigit()}


def main():
    output = SKILL_DIR / ".test-output" / "primitives_3b"
    output.mkdir(parents=True, exist_ok=True)
    deck = output / "primitives_3b.pptx"
    baseline = powerpoint_processes()
    with tempfile.TemporaryDirectory(prefix="pptx-3b-") as work:
        build(deck, Path(work))
    verify_xml(deck)
    result = subprocess.run(
        [sys.executable, str(SKILL_DIR / "scripts/verify_deck.py"), str(deck), "--strict",
         "--render-dir", str(output / "previews"), "--backend", "powerpoint", "--com"],
        capture_output=True, encoding="utf-8", errors="replace",
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},
    )
    (output / "verification.json").write_text(result.stdout, encoding="utf-8")
    if result.returncode:
        raise RuntimeError(result.stdout + result.stderr)
    verify_com_report(json.loads(result.stdout))
    assert not powerpoint_processes() - baseline, "A PowerPoint process started by the test did not exit"
    print(f"[PASS] Primitives acceptance deck: {deck}")


if __name__ == "__main__":
    main()
