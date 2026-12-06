"""Verify read-only environment diagnostics and native slide choreography."""

import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

SKILL_DIR = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(SKILL_DIR), str(SKILL_DIR / "scripts")]

from components.animation_choreographer import auto_choreograph_slide
from ooxml_visual_kit import add_editorial_grid, add_glass_card, place_shape_zorder


W, H = Inches(13.333), Inches(7.5)


def run_script(name, *args, cwd=SKILL_DIR, isolated=False):
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1", PYTHONIOENCODING="utf-8")
    flags = []
    if isolated:
        flags.append("-S")
        env.pop("PYTHONPATH", None)
    return subprocess.run([sys.executable, *flags, str(SKILL_DIR / "scripts" / name), *map(str, args)],
                          cwd=cwd, env=env, capture_output=True, encoding="utf-8", timeout=240)


def verify_doctor(directory):
    result = run_script("doctor.py", "--json", cwd=directory)
    assert result.returncode == 0, result.stdout + result.stderr
    report = json.loads(result.stdout)
    assert report["ok"]
    checks = report["checks"]
    assert set(checks) == {"python", "rendering", "route_2", "fonts"}
    packages = checks["python"]
    assert all(packages[name]["required"] and packages[name]["status"] == "ok"
               for name in ("Python", "python-pptx", "Pillow", "lxml", "defusedxml", "numpy", "fontTools"))
    assert not packages["opencv-python"]["required"]
    assert {"PowerPoint COM", "soffice", "pdftoppm"} <= checks["rendering"].keys()
    assert checks["rendering"]["PowerPoint COM"]["probe"] == "registry"
    assert {"node", "pptxgenjs"} <= checks["route_2"].keys()
    assert {"Microsoft YaHei", "STZhongsong", "Segoe UI"} <= checks["fonts"].keys()
    assert all(item["status"] == "advisory" for group in checks.values() for item in group.values()
               if not item["required"] and item["status"] != "ok")
    assert not list(directory.iterdir()), "doctor wrote files to its working directory"

    result = run_script("doctor.py", "--json", cwd=directory, isolated=True)
    assert result.returncode == 1, result.stdout + result.stderr
    missing = json.loads(result.stdout)
    assert not missing["ok"] and missing["checks"]["python"]["python-pptx"]["status"] == "missing"
    assert missing["checks"]["fonts"]["Microsoft YaHei"]["status"] == "advisory"
    print("[PASS] doctor JSON, advisory dependencies, and exit status for missing core packages", flush=True)
    return report


def text_shape(shapes, name, text, x, y, w, h, *, size=14, card=False):
    bounds = tuple(map(Inches, (x, y, w, h)))
    if card:
        shape = shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, *bounds)
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string("E5EEF8")
        shape.line.fill.background()
    else:
        shape = shapes.add_textbox(*bounds)
    shape.name = name
    paragraph = shape.text_frame.paragraphs[0]
    paragraph.font.size = Pt(size)
    run = paragraph.add_run()
    run.text = text
    run.font.color.rgb = RGBColor.from_string("172B46")
    return shape


def make_images(directory):
    bg = directory / "背景.png"
    Image.new("RGB", (960, 540), "#F4F7FB").save(bg)
    photo = directory / "视觉主体.png"
    image = Image.new("RGB", (720, 720), "#143F68")
    draw = ImageDraw.Draw(image)
    draw.ellipse((120, 150, 600, 630), fill="#65B9D3")
    draw.polygon(((130, 540), (360, 210), (620, 540)), fill="#B8DFEA")
    image.save(photo)
    return bg, photo


def mixed_slide(prs, background, photo):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(str(background), 0, 0, width=W, height=H).name = "画布底图"
    guides = add_editorial_grid(slide, cols=5, rows=3, color="64748B")
    guides[0].name = "EditorialGridReference"
    text_shape(slide.shapes, "文本框 1", "中文标题与内容编排", 0.65, 0.47, 10, 0.73, size=30)
    slide.shapes.add_picture(str(photo), Inches(8.70), Inches(1.34),
                             width=Inches(4.0), height=Inches(4.35)).name = "图片 2"
    data = CategoryChartData()
    data.categories = ("A", "B", "C")
    data.add_series("Series", (12, 8, 15))
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.68), Inches(1.47),
                                   Inches(7.50), Inches(2.73), data)
    chart.name = "图表 3"

    # Insert the second row first and slightly offset the two first-row cards.
    text_shape(slide.shapes, "矩形 9", "超过上限的卡片", 8.70, 5.85, 4.0, 0.70, card=True)
    text_shape(slide.shapes, "p01-region-brief", "第二行右侧", 4.53, 5.83, 3.5, 0.72, card=True)
    text_shape(slide.shapes, "Rounded Rectangle 4", "第一行右侧", 4.53, 4.55, 3.5, 0.72, card=True)
    group = slide.shapes.add_group_shape()
    group.name = "组合图形 6"
    text_shape(group.shapes, "TextBox 1", "第二行左侧", 0.68, 5.81, 3.5, 0.72, card=True)
    text_shape(slide.shapes, "矩形 3", "第一行左侧", 0.68, 4.63, 3.5, 0.72, card=True)
    glass = add_glass_card(slide, 8.70, 6.70, 4.0, 0.58, name="GlassCard参考层")
    glass.text = "静态参考"
    glass.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("172B46")

    result = auto_choreograph_slide(slide)
    expected = ["文本框 1", "图表 3", "图片 2", "矩形 3", "Rounded Rectangle 4", "组合图形 6", "p01-region-brief"]
    assert result["animated_count"] == 7
    assert [name for name, _, _ in result["animated"]] == expected, result
    assert [effect for _, effect, _ in result["animated"]] == ["fade_in", "fade_in"] + ["float_in"] * 5
    return expected


def export_style_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    title = slide.shapes.title
    title.name = "标题占位符"
    title.text = "标题占位符与原生表格"
    background = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
    background.name = "矩形 1"
    background.fill.solid()
    background.fill.fore_color.rgb = RGBColor.from_string("F4F7FB")
    background.line.fill.background()
    place_shape_zorder(background, title, position="behind")
    table = slide.shapes.add_table(2, 2, Inches(0.68), Inches(1.65), Inches(5.75), Inches(1.5))
    table.name = "Table 3"
    for index, text in enumerate(("项目", "状态", "原生表格", "通过")):
        table.table.cell(index // 2, index % 2).text = text
    text_shape(slide.shapes, "source-copy", "A retained SVG ID", 0.68, 3.63, 3.5, 0.78, card=True)
    result = auto_choreograph_slide(slide, max_animated_elements=3)
    expected = ["标题占位符", "Table 3", "source-copy"]
    assert [name for name, _, _ in result["animated"]] == expected, result
    return expected


def verify_legacy_order():
    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for index, name in enumerate(("CardRight", "CardLeft", "Hero", "DeckTitle", "CardText", "Auxiliary")):
        text_shape(slide.shapes, name, name, 10 - index, 0.62, 2.2, 0.70, size=26)
    assert not auto_choreograph_slide(slide, max_animated_elements=0)["animated"]
    assert auto_choreograph_slide(slide, max_animated_elements=1)["animated"] == [
        ("DeckTitle", "fade_in", "with_previous"),
    ]
    assert auto_choreograph_slide(slide)["animated"] == [
        ("DeckTitle", "fade_in", "with_previous"), ("Hero", "float_in", "with_previous"),
        ("CardRight", "float_in", "with_previous"), ("CardLeft", "float_in", "with_previous"),
    ]
    print("[PASS] Legacy English order and strict caps of zero and one", flush=True)


def verify_deck(output, scratch):
    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    expected = [mixed_slide(prs, *make_images(scratch)), export_style_slide(prs)]
    deck = output / "doctor_and_choreographer.pptx"
    prs.save(deck)
    result = run_script("verify_deck.py", deck, "--strict", "--render-dir", output / "previews",
                        "--backend", "powerpoint", "--com")
    (output / "verification.json").write_text(result.stdout, encoding="utf-8")
    assert result.returncode == 0, result.stdout + result.stderr
    report = json.loads(result.stdout)
    assert report["ok"] and report["structure"]["ok"] and not report["qa_findings"]
    assert report["qa"]["native_charts"] == report["qa"]["native_tables"] == 1
    assert report["render"]["backend"] == "powerpoint" and report["render"]["slide_count"] == 2
    assert report["powerpoint"]["ok"]
    slides = report["powerpoint"]["animation_readback"]["slides"]
    assert len(slides) == len(expected)
    for slide, names in zip(slides, expected):
        assert [effect["shape"] for effect in slide["main_effects"]] == names, slide
        assert all(not effect["is_exit"] for effect in slide["main_effects"])
    print(f"[PASS] Structural validation, strict QA, render and native animation readback: {deck}")


def main():
    output = SKILL_DIR / ".test-output" / "doctor_and_choreographer"
    output.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="pptx-choreography-") as work:
        scratch = Path(work)
        report = verify_doctor(scratch)
        (output / "doctor.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        verify_legacy_order()
        verify_deck(output, scratch)


if __name__ == "__main__":
    main()
