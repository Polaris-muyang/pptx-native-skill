"""Build, validate and render the four native environment lighting modes."""

import json
import math
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

SKILL_DIR = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(SKILL_DIR), str(SKILL_DIR / "scripts")]

from components.animation_choreographer import auto_choreograph_slide
from ooxml_visual_kit import add_environment_lighting, set_line_style


W, H = 13.333, 7.5
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
CASES = (
    ("diagonal_sunlight", "01   Diagonal sunlight", {},
     ("ShadowA", "ShadowB", "AmbientFalloff", "LightBand")),
    ("window_gobo", "02   Window gobo",
     {"light_angle_deg": 15.0, "window_mullion_in": 0.48, "soft_edge_pt": 14.0},
     ("WindowMask", "AmbientFalloff")),
    ("stage_spotlight", "03   Stage spotlight",
     {"direction": "top", "light_angle_deg": 18.0, "beam_center_x": 0.56, "beam_center_y": 0.60,
      "light_color": "FFF0AE", "light_opacity_pct": 48.0, "shadow_opacity_pct": 84.0},
     ("Vignette", "LightCone", "LightPool")),
    ("dual_ambient", "04   Dual ambient", {"light_color": "4BA8FF", "light_opacity_pct": 70.0,
                                           "secondary_light_color": "FF7742", "secondary_light_opacity_pct": 68.0},
     ("AmbientBase", "PrimaryGlow", "SecondaryGlow", "ColorBlend")),
)


def make_backdrop(path):
    height, width = 810, 1440
    y, x = np.ogrid[0:1:height * 1j, 0:1:width * 1j]
    grain = np.random.default_rng(18).normal(0, 2.2, (height, width))
    wave = 4 * np.sin(14 * (x + y))
    channels = (232 + 8 * x + wave + grain, 233 - 5 * y + wave + grain, 218 + 10 * y + wave + grain)
    image = Image.fromarray(np.clip(np.stack(channels, axis=-1), 0, 255).astype(np.uint8))
    draw = ImageDraw.Draw(image)
    for pos in range(0, width, 45):
        draw.line((pos, 0, pos, height), fill=(195, 202, 206), width=2 if pos % 180 == 0 else 1)
    for pos in range(0, height, 45):
        draw.line((0, pos, width, pos), fill=(195, 202, 206), width=2 if pos % 180 == 0 else 1)
    image.save(path)


def add_title(slide, copy):
    title = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.66), Inches(0.48),
                                   Inches(5.02), Inches(0.66))
    title.name = "FixtureTitle"
    title.fill.solid()
    title.fill.fore_color.rgb = RGBColor.from_string("14243B")
    set_line_style(title)
    title.shadow.inherit = False
    title.text_frame.margin_left = Inches(0.19)
    title.text_frame.margin_top = Inches(0.12)
    run = title.text_frame.paragraphs[0].add_run()
    run.text = copy
    run.font.name = "Segoe UI"
    run.font.size = Pt(20)
    run.font.bold = True
    run.font.color.rgb = RGBColor.from_string("FFFFFF")


def build_deck(path, scratch):
    backdrop = scratch / "浅色纹理网格.png"
    make_backdrop(backdrop)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    for mode, title, options, suffixes in CASES:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(str(backdrop), 0, 0, width=prs.slide_width, height=prs.slide_height).name = "BgFixture"
        layers = add_environment_lighting(slide, mode, slide_w=W, slide_h=H, **options)
        assert [shape.name for shape in layers] == [f"BgEnvLight_{suffix}" for suffix in suffixes]
        add_title(slide, title)
        assert [shape.name for shape in slide.shapes] == ["BgFixture", *(shape.name for shape in layers), "FixtureTitle"]
    prs.save(path)


def verify_options():
    prs = Presentation()
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    for invalid in (
        {"mode": "studio"}, {"direction": "below"}, {"shadow_opacity_pct": 101},
        {"light_opacity_pct": -1}, {"ambient_opacity_pct": float("nan")},
        {"secondary_light_opacity_pct": 101}, {"soft_edge_pt": -1}, {"beam_width_ratio": 0},
        {"beam_center_x": 1.01}, {"beam_center_y": -0.1}, {"light_angle_deg": float("inf")},
        {"ambient_angle_deg": float("nan")}, {"slide_h": 0}, {"window_rows": 1.5},
        {"window_cols": 0}, {"window_mullion_in": 0}, {"light_color": "FFFFF"},
        {"name_prefix": "Decor"}, {"ambient_falloff": "yes"},
        {"mode": "window_gobo", "window_rows": 4, "window_mullion_in": 2.1},
    ):
        try:
            add_environment_lighting(slide, **invalid)
        except ValueError:
            assert len(slide.shapes) == 0, invalid
        else:
            raise AssertionError(f"Invalid arguments were accepted: {invalid}")

    for direction, expected in (("top_left", -148), ("top_right", -32), ("top", -58), ("left_right", 148)):
        slide = prs.slides.add_slide(blank)
        layers = add_environment_lighting(slide, direction=direction, soft_edge_pt=0,
                                          light_opacity_pct=0, ambient_falloff=False, name_prefix="BgProbe")
        assert [shape.name for shape in layers] == ["BgProbe_ShadowA", "BgProbe_ShadowB"]
        assert all(not shape._element.xpath(".//a:softEdge") for shape in layers)
        assert all(abs(beam_heading(shape._element) - expected) < 0.01 for shape in layers)

    slide = prs.slides.add_slide(blank)
    slats = add_environment_lighting(slide, "window_gobo", direction="top_left", light_angle_deg=15,
                                     window_cols=1, window_rows=5, soft_edge_pt=0, ambient_angle_deg=123.5)
    assert [shape.name for shape in slats] == ["BgEnvLight_WindowMask", "BgEnvLight_AmbientFalloff"]
    verify_window_mask(slats[0]._element, cols=1, rows=5, angle_deg=-15, radius=101600, mullion=0.32)
    assert slats[-1]._element.xpath(".//a:lin/@ang") == ["7410000"]
    add_title(slide, "Editable foreground")
    assert [effect[0] for effect in auto_choreograph_slide(slide)["animated"]] == ["FixtureTitle"]

    slide = prs.slides.add_slide(blank)
    sun = add_environment_lighting(slide, ambient_angle_deg=-0.000001)
    assert sun[2]._element.xpath(".//a:lin/@ang") == ["0"]

    slide = prs.slides.add_slide(blank)
    dual = add_environment_lighting(slide, "dual_ambient", ambient_falloff=False)
    assert [shape.name for shape in dual] == ["BgEnvLight_PrimaryGlow", "BgEnvLight_SecondaryGlow",
                                             "BgEnvLight_ColorBlend"]
    print("[PASS] Argument validation, window slats, ambient switches and choreography exclusion", flush=True)


def shape_points(shape):
    offset = shape.find("p:spPr/a:xfrm/a:off", NS)
    extent = shape.find("p:spPr/a:xfrm/a:ext", NS)
    path = shape.find("p:spPr/a:custGeom/a:pathLst/a:path", NS)
    return [((int(offset.get("x")) + int(extent.get("cx")) * int(point.get("x")) / int(path.get("w"))) / Inches(1),
             (int(offset.get("y")) + int(extent.get("cy")) * int(point.get("y")) / int(path.get("h"))) / Inches(1))
            for point in path.findall("./*/a:pt", NS)]


def beam_heading(shape):
    points = shape_points(shape)
    x0, y0 = points[0]
    x1, y1 = points[1]
    return math.degrees(math.atan2(y1 - y0, x1 - x0))


def verify_native_layers(deck):
    with ZipFile(deck) as package:
        assert len([name for name in package.namelist() if name.startswith("ppt/media/")]) == 1
        for index, (_, _, _, suffixes) in enumerate(CASES, 1):
            root = etree.fromstring(package.read(f"ppt/slides/slide{index}.xml"))
            assert len(root.findall(".//p:pic", NS)) == 1
            by_name = {el.find("p:nvSpPr/p:cNvPr", NS).get("name"): el
                       for el in root.findall("p:cSld/p:spTree/p:sp", NS)}
            layers = {suffix: by_name[f"BgEnvLight_{suffix}"] for suffix in suffixes}
            assert len(layers) + 1 == len(by_name)
            for layer in layers.values():
                assert layer.find("p:spPr/a:ln/a:noFill", NS) is not None
                assert layer.find(".//a:blipFill", NS) is None
            if index == 1:
                verify_sun(layers)
            elif index == 2:
                verify_window_mask(layers["WindowMask"], cols=2, rows=2, angle_deg=15,
                                   radius=115570, mullion=0.48)
            elif index == 3:
                radial = layers["Vignette"].find(".//a:fillToRect", NS)
                assert dict(radial.attrib) == {"l": "56000", "t": "60000", "r": "44000", "b": "40000"}
                assert layers["Vignette"].xpath(".//a:gs/a:srgbClr/a:alpha/@val", namespaces=NS) == [
                    "0", "0", "52080", "84000",
                ]
                assert layers["LightCone"].find(".//a:lin", NS).get("scaled") == "0"
                assert layers["LightPool"].find(".//a:path[@path='circle']", NS) is not None
            else:
                for suffix in ("PrimaryGlow", "SecondaryGlow"):
                    assert layers[suffix].find(".//a:path[@path='circle']", NS) is not None
                assert all(int(alpha) <= 10000 for alpha in layers["ColorBlend"].xpath(
                    ".//a:alpha/@val", namespaces=NS))
    print("[PASS] Native editable freeforms, projected margins, feathers, radial focus and alpha stops", flush=True)


def verify_sun(layers):
    theta = math.radians(32)
    u, v = (math.cos(theta), -math.sin(theta)), (math.sin(theta), math.cos(theta))
    cx, cy = W * 0.44, H * 0.50

    def project(points, axis):
        return [(x - cx) * axis[0] + (y - cy) * axis[1] for x, y in points]

    canvas = ((0, 0), (W, 0), (W, H), (0, H))
    canvas_u, canvas_v = project(canvas, u), project(canvas, v)
    for name, inner_limit, outer_limit in (("ShadowA", max, min), ("ShadowB", min, max)):
        shadow = layers[name]
        assert shadow.find(".//a:close", NS) is not None
        assert shadow.find("p:spPr/a:solidFill/a:srgbClr/a:alpha", NS).get("val") == "72000"
        assert shadow.find(".//a:softEdge", NS).get("rad") == "355600"
        points = shape_points(shadow)
        along, across = project(points, u), project(points, v)
        assert min(along) <= min(canvas_u) - 2.2 and max(along) >= max(canvas_u) + 2.2
        sign = -1 if name == "ShadowA" else 1
        assert abs(inner_limit(across) - sign * 0.34 * W / 2) < 0.002
        assert sign * (outer_limit(across) - outer_limit(canvas_v)) >= 2.2
    assert layers["LightBand"].find(".//a:softEdge", NS).get("rad") == "444500"
    assert layers["AmbientFalloff"].find(".//a:lin", NS).get("ang") == "19680000"


def verify_window_mask(shape, *, cols, rows, angle_deg, radius, mullion):
    properties = shape.find("p:spPr", NS)
    paths = properties.findall("a:custGeom/a:pathLst/a:path", NS)
    assert len(paths) == 1
    commands = [etree.QName(command).localname for command in paths[0]]
    assert commands == ["moveTo", "lnTo", "lnTo", "lnTo", "close"] * (1 + cols * rows)
    assert [el.get("val") for el in properties.findall("a:solidFill/a:srgbClr/a:alpha", NS)] == ["72000"]
    assert [el.get("rad") for el in properties.findall("a:effectLst/a:softEdge", NS)] == [str(radius)]

    points = shape_points(shape)
    contours = [points[start:start + 4] for start in range(0, len(points), 4)]
    theta = math.radians(angle_deg)
    cx, cy = W * 0.44, H * 0.50

    def bounds(contour):
        u = [(x - cx) * math.cos(theta) + (y - cy) * math.sin(theta) for x, y in contour]
        v = [-(x - cx) * math.sin(theta) + (y - cy) * math.cos(theta) for x, y in contour]
        return min(u), max(u), min(v), max(v)

    for index, contour in enumerate(contours):
        signed_area = sum(x1 * y2 - x2 * y1
                          for (x1, y1), (x2, y2) in zip(contour, contour[1:] + contour[:1]))
        assert signed_area > 0 if index == 0 else signed_area < 0

    outer = bounds(contours[0])
    canvas = bounds([(0, 0), (W, 0), (W, H), (0, H)])
    assert all(sign * (mask - slide) >= 2.2
               for sign, mask, slide in zip((-1, 1, -1, 1), outer, canvas))
    half_w, half_h = W * 0.33, H * 0.37
    pane_w = (2 * half_w - (cols - 1) * mullion) / cols
    pane_h = (2 * half_h - (rows - 1) * mullion) / rows
    for index, contour in enumerate(contours[1:]):
        row, col = divmod(index, cols)
        left = -half_w + col * (pane_w + mullion)
        top = -half_h + row * (pane_h + mullion)
        expected = left, left + pane_w, top, top + pane_h
        assert all(abs(actual - want) < 0.002 for actual, want in zip(bounds(contour), expected))


def verify_rendered_light(previews):
    def color(image, x, y):
        px, py = round(image.width * x), round(image.height * y)
        return ImageStat.Stat(image.crop((px - 5, py - 5, px + 5, py + 5)).convert("RGB")).mean

    def luminance(image, x, y):
        return sum(weight * channel for weight, channel in zip((0.2126, 0.7152, 0.0722), color(image, x, y)))

    with Image.open(previews / "slide_01.png") as sun:
        bright = luminance(sun, 0.44, 0.50)
        assert bright > max(luminance(sun, 0.11, 0.28), luminance(sun, 0.88, 0.85)) + 45
    with Image.open(previews / "slide_02.png") as window:
        theta = math.radians(15)

        def pane(u, v):
            return (0.44 + (math.cos(theta) * u - math.sin(theta) * v) / W,
                    0.50 + (math.sin(theta) * u + math.cos(theta) * v) / H)

        bright = luminance(window, *pane(2, 1.2))
        assert bright > luminance(window, *pane(0, 1.2)) + 20
        assert bright > luminance(window, 0.90, 0.87) + 30
        # Frame corners, the mullion crossing and all four joins stay at the
        # same shadow level as neighboring points on the corresponding frame or bar.
        comparable = [
            ((0, 0), (0.75, 0)), ((0, 0), (0, 0.75)),
            ((5.1, -3.0), (5.1, -2.3)), ((-5.1, 3.0), (-5.1, 2.3)),
        ]
        half_w, half_h = W * 0.33, H * 0.37
        for sign in (-1, 1):
            comparable.append(((sign * (half_w + 0.05), 0), (sign * (half_w - 0.45), 0)))
            comparable.append(((0, sign * (half_h + 0.05)), (0, sign * (half_h - 0.45))))
        for target, nearby in comparable:
            levels = luminance(window, *pane(*target)), luminance(window, *pane(*nearby))
            assert abs(levels[0] - levels[1]) < 14, (target, nearby, levels)
    with Image.open(previews / "slide_03.png") as stage:
        assert luminance(stage, 0.56, 0.60) > max(luminance(stage, 0.08, 0.80),
                                                  luminance(stage, 0.92, 0.83)) + 45
    with Image.open(previews / "slide_04.png") as dual:
        cool, warm = color(dual, 0.79, 0.32), color(dual, 0.21, 0.68)
        assert cool[2] - cool[0] > 35 and warm[0] - warm[2] > 35
    print("[PASS] PowerPoint pixels show the sunlight lane, sash shadows, spotlight focus and two distinct hues")


def powerpoint_processes():
    result = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command",
         "Get-Process POWERPNT -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id; exit 0"],
        capture_output=True, text=True, check=True, timeout=15,
    )
    return {int(line) for line in result.stdout.splitlines() if line.strip().isdigit()}


def main():
    output = SKILL_DIR / ".test-output" / "env_lighting"
    output.mkdir(parents=True, exist_ok=True)
    deck, previews = output / "env_lighting_test.pptx", output / "previews"
    before = powerpoint_processes()
    verify_options()
    with tempfile.TemporaryDirectory(prefix="pptx-lighting-") as scratch:
        build_deck(deck, Path(scratch))
    verify_native_layers(deck)
    result = subprocess.run(
        [sys.executable, str(SKILL_DIR / "scripts" / "verify_deck.py"), str(deck), "--strict",
         "--render-dir", str(previews), "--backend", "powerpoint"],
        capture_output=True, encoding="utf-8", errors="replace", timeout=240,
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},
    )
    (output / "verification.json").write_text(result.stdout, encoding="utf-8")
    assert result.returncode == 0, result.stdout + result.stderr
    report = json.loads(result.stdout)
    assert report["structure"]["ok"] and "All validations PASSED" in report["structure"]["stdout"]
    assert report["ok"] and not report["qa_findings"], report
    assert report["render"]["backend"] == "powerpoint" and report["render"]["slide_count"] == 4
    verify_rendered_light(previews)
    assert not powerpoint_processes() - before, "A PowerPoint process started by the test did not exit"
    print(f"[PASS] Strict validation and four PowerPoint renders: {deck}")


if __name__ == "__main__":
    main()
