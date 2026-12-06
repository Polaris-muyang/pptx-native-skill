"""Build and verify the editorial showcase and Morph storytelling components."""

import argparse
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from _fixtures import make_test_images, validate_schema  # noqa: E402
from components import (  # noqa: E402
    CULTURAL_XUAN_WARM,
    EXECUTIVE_SLATE_LIGHT,
    KEYNOTE_OBSIDIAN,
    apply_deck_theme_to_presentation,
    render_geometric_collage_slide,
    render_glassmorphism_showcase_slide,
    render_magazine_interleave_slide,
    render_morph_card_expand_pair,
    render_morph_parallax_pair,
)
from ooxml_motion_kit import MorphManifest  # noqa: E402

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}


def make_offline_assets(directory: Path) -> dict:
    """Create procedural RGB and RGBA cutout fixtures so tests run offline."""
    scenes = make_test_images(directory, 3)
    cutout = directory / "cutout_subject.png"
    img = Image.new("RGBA", (900, 900), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.ellipse((140, 120, 760, 780), fill=(36, 42, 54, 255))
    draw.ellipse((230, 210, 670, 690), fill=(0, 0, 0, 0))
    draw.rounded_rectangle((310, 340, 690, 790), radius=90, fill=(196, 138, 90, 255))
    draw.ellipse((390, 420, 610, 640), fill=(28, 32, 40, 255))
    img.save(cutout, format="PNG")
    return {
        "glass_bg": scenes[0],
        "collage_imgs": [scenes[1], scenes[2], scenes[0]],
        "cutout": str(cutout),
    }


def resolve_assets(asset_dir: Path | None, scratch: Path) -> dict:
    if asset_dir is None:
        return make_offline_assets(scratch)
    glass = asset_dir / "glass_backdrop.png"
    arch = asset_dir / "arch_editorial.png"
    cutout = asset_dir / "hero_cutout.png"
    if not (glass.is_file() and arch.is_file() and cutout.is_file()):
        raise FileNotFoundError(f"Missing generated showcase assets in {asset_dir}")
    return {
        "glass_bg": str(glass),
        "collage_imgs": [str(arch)],
        "cutout": str(cutout),
    }


def build_deck(deck_path: Path, manifest_path: Path, assets: dict) -> list:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    apply_deck_theme_to_presentation(prs, KEYNOTE_OBSIDIAN)
    manifest = MorphManifest()

    # Slide 1: Glassmorphism dual-card showcase
    render_glassmorphism_showcase_slide(
        prs.slides.add_slide(blank),
        eyebrow="OPTICAL GLASSMORPHISM  ·  01",
        title="流体光学与实时毛玻璃渲染",
        subtitle="基于背景采样模糊与 1pt 晶体高光描边，在复杂流体光影上建立清晰的信息层级。",
        bg_image_path=assets["glass_bg"],
        layout="dual_cards",
        cards=(
            {
                "kicker": "REFRACTION ENGINE",
                "metric": "24 px",
                "metric_label": "实时高斯核采样半径",
                "title": "物理级景深通透感",
                "items": (
                    "卡片自动裁切并模糊底层对应像素区域",
                    "细腻微噪点抑制纯色渐变的色阶断层",
                    "1pt 顶部高光边框勾勒悬浮玻璃厚度",
                ),
            },
            {
                "kicker": "CONTRAST BUDGET",
                "metric": "30 %",
                "metric_label": "深色模式下烟熏磨砂玻璃遮罩",
                "title": "可读性优先的色彩克制",
                "items": (
                    "正文区保持 4.5:1 以上文本对比度",
                    "全部文本框、圆点与边框支持原生编辑",
                    "支持一键切换双卡或左文右卡单主卡构图",
                ),
            },
        ),
        theme=KEYNOTE_OBSIDIAN,
    )

    # Slide 2: Geometric Collage (triangle_x hourglass matrix)
    render_geometric_collage_slide(
        prs.slides.add_slide(blank),
        images=assets["collage_imgs"],
        eyebrow="GEOMETRIC MOSAIC  ·  02",
        title="光影切片与\n沙漏矩阵重构",
        body="以正反三角形交错切分建筑光束与材质肌理，在秩序感几何间隙中保留独立的视觉叙事。",
        metric_value="13 块",
        metric_label="独立可右键替换的矢量多边形图块",
        pattern="triangle_x",
        theme=CULTURAL_XUAN_WARM,
    )

    # Slide 3: Geometric Collage (hex_cluster honeycomb)
    render_geometric_collage_slide(
        prs.slides.add_slide(blank),
        images=assets["collage_imgs"],
        eyebrow="HEXAGONAL CLUSTER  ·  03",
        title="正六边形蜂巢\n多维视觉采样",
        body="利用正六边形密铺拓扑呈现同一空间的多视角细节切片，兼具模块化美学与编辑灵活性。",
        metric_value="10 格",
        metric_label="3-4-3 等比蜂巢阵列 · 零拉伸裁切",
        pattern="hex_cluster",
        theme=EXECUTIVE_SLATE_LIGHT,
    )

    # Slide 4: Swiss Grid + Interleaved Oversized Display + Hollow Foreground Stroke
    render_magazine_interleave_slide(
        prs.slides.add_slide(blank),
        cutout_path=assets["cutout"],
        back_text="PURE",
        front_text="FORM",
        eyebrow="ISSUE 04  ·  SWISS GRID",
        subtitle="极简声学雕塑与\n三层空间文字穿插",
        caption="实心大字置于前景主体的后方，空心描边字叠压于前景之上，构建海报级前后景深。",
        issue_tag="VOL. 2026 / 04",
        theme=CULTURAL_XUAN_WARM,
    )

    # Slides 5 -> 6: Morph Card Expand Pair
    render_morph_card_expand_pair(
        prs.slides.add_slide(blank),
        prs.slides.add_slide(blank),
        overview_eyebrow="MORPH EXPANSION  ·  05 → 06",
        overview_title="从三栏方案概览平滑延展至核心洞察",
        overview_subtitle="选中中栏聚焦卡片，在下一页无缝展开为完整的数据与技术拆解画布。",
        cards=(
            {
                "kicker": "01  ·  MATERIALS",
                "title": "阳极氧化铝声学腔体",
                "summary": "高精度 CNC 一体成型外壳，有效抑制高频谐振。",
                "metric": "0.02 mm",
                "metric_label": "装配公差",
            },
            {
                "kicker": "02  ·  CORE ACOUSTICS",
                "title": "双磁路平面振膜单元",
                "summary": "纳米级复合振膜结合低阻尼悬挂系统，还原瞬态细节。",
                "metric": "42 kHz",
                "metric_label": "高频响应上限",
            },
            {
                "kicker": "03  ·  ERGONOMICS",
                "title": "自适应记忆蛋白耳罩",
                "summary": "分散头梁夹持压力，兼顾被动隔噪与全天佩戴舒适度。",
                "metric": "285 g",
                "metric_label": "整机净重",
            },
        ),
        focus_index=1,
        detail_eyebrow="CORE ACOUSTICS  ·  06",
        detail_lead="在 PowerPoint 原生平滑切换（Morph）过程中，卡片边界与主标题同步放大铺展，补充技术指标与说明于过渡后柔和淡入。",
        detail_bullets=(
            "双面钕磁铁阵列将磁通密度提升至 1.8 Tesla，显著降低非线性失真",
            "2 微米超薄振膜有效消除分割振动，保持中频人声温润清澈",
            "开放式声学阻尼网罩精准调控低频下潜与声场宽度",
        ),
        detail_metric="0.08 %",
        detail_metric_label="总谐波失真（THD @ 1 kHz / 100 dB）",
        detail_specs=(
            ("灵敏度", "104 dB / mW"),
            ("阻抗匹配", "32 Ω 低阻直推"),
        ),
        morph_manifest=manifest,
        src_slide_num=5,
        dst_slide_num=6,
        theme=EXECUTIVE_SLATE_LIGHT,
    )

    # Slides 7 -> 8: Morph Parallax Pair
    render_morph_parallax_pair(
        prs.slides.add_slide(blank),
        prs.slides.add_slide(blank),
        foreground_image_path=assets["cutout"],
        bg_image_path=assets["glass_bg"],
        mid_display_text="DEPTH\nSHIFT",
        slide_a_eyebrow="PARALLAX MOTION  ·  07",
        slide_a_title="三景深平面协同推进",
        slide_a_body="背景微距漂移、中景巨型排印中速滑移、前景主体大跨度推进，模拟真实摄影机横摇视差。",
        slide_b_eyebrow="OPTICAL PARALLAX  ·  08",
        slide_b_title="近大远小的电影感景深",
        slide_b_body="每一图层独立携带 !!Parallax 标识，PowerPoint 原生 Morph 自动插值出自然的速度梯度差。",
        slide_b_specs=(
            ("远景层位移", "Δx ≈ -0.6\" （光晕与底图微漂）"),
            ("中景大字位移", "Δx = -2.85\" （中速横移）"),
            ("前景主体位移", "Δx = -5.80\" + 景别放大"),
        ),
        morph_manifest=manifest,
        src_slide_num=7,
        dst_slide_num=8,
        theme=KEYNOTE_OBSIDIAN,
    )

    report = manifest.validate(prs, strict=True)
    assert report["ok"] and report["checked_count"] == 6, report

    deck_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(deck_path)
    pairs = manifest._pairs
    manifest_path.write_text(json.dumps(pairs, indent=2), encoding="utf-8")
    return pairs


def verify_ooxml(deck_path: Path):
    validate_schema(deck_path)
    with ZipFile(deck_path) as zf:
        slides = [etree.fromstring(zf.read(f"ppt/slides/slide{i}.xml")) for i in range(1, 9)]

    # Slide 1: 2 backdrop-blurred glass cards with blipFill + 1pt border
    s1 = slides[0]
    for name in ("GlassCard1", "GlassCard2"):
        sp = s1.xpath(".//p:sp[p:nvSpPr/p:cNvPr/@name=$n]/p:spPr", namespaces=NS, n=name)[0]
        assert sp.find(qn("a:blipFill")) is not None
        assert sp.find(qn("a:ln")).get("w") == "12700"

    # Slides 2 & 3: 13 triangles + 10 hexagons as closed custGeom blipFill shapes
    assert len(slides[1].xpath(".//p:sp[p:spPr/a:custGeom/a:pathLst/a:path/a:close]", namespaces=NS)) == 13
    assert len(slides[2].xpath(".//p:sp[p:spPr/a:custGeom/a:pathLst/a:path/a:close]", namespaces=NS)) == 10

    # Slide 4: Swiss grid (20 cxnSp) + hollow front display + z-order back < cutout < front
    s4 = slides[3]
    assert len(s4.xpath(".//p:cxnSp", namespaces=NS)) == 20
    front = s4.xpath(".//p:sp[p:nvSpPr/p:cNvPr/@name='MagazineFrontHollowDisplay']", namespaces=NS)[0]
    assert front.find(f".//{qn('a:rPr')}/{qn('a:noFill')}") is not None
    assert front.find(f".//{qn('a:rPr')}/{qn('a:ln')}") is not None
    tree_names = [el.get("name") for el in s4.xpath(".//p:spTree/*/*[self::p:nvSpPr or self::p:nvPicPr]/p:cNvPr", namespaces=NS)]
    assert tree_names.index("MagazineBackDisplay") < tree_names.index("MagazineCutoutSubject") < tree_names.index("MagazineFrontHollowDisplay")

    # Slides 6 & 8: Morph transitions + timing fade-in
    for s in (slides[5], slides[7]):
        assert s.find(".//{http://schemas.microsoft.com/office/powerpoint/2015/09/main}morph") is not None
        assert s.find(f".//{qn('p:timing')}") is not None

    print("[PASS] Schema, glassmorphism, polygon collages, Swiss hollow interleave, and Morph XML")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--asset-dir", type=Path, help="Optional directory containing generated showcase assets")
    parser.add_argument("--showcase", action="store_true", help="Build showcase deck from .test-output/showcase_3c/assets")
    parser.add_argument("--out", type=Path, help="Output PPTX path")
    parser.add_argument("--com", action="store_true", help="Also run verify_deck.py --strict --com")
    args = parser.parse_args()

    asset_dir = args.asset_dir
    if args.showcase and asset_dir is None:
        asset_dir = SKILL_DIR / ".test-output" / "showcase_3c" / "assets"

    out_dir = SKILL_DIR / ".test-output" / ("showcase_3c" if args.showcase or asset_dir else "editorial_showcase")
    out_dir.mkdir(parents=True, exist_ok=True)
    deck = args.out or (out_dir / "editorial_showcase.pptx")
    manifest = out_dir / "morph_manifest.json"

    with tempfile.TemporaryDirectory(prefix="pptx-showcase-") as scratch:
        assets = resolve_assets(asset_dir, Path(scratch))
        build_deck(deck, manifest, assets)

    verify_ooxml(deck)

    verify_cmd = [
        sys.executable, str(SKILL_DIR / "scripts" / "verify_deck.py"), str(deck),
        "--strict", "--morph-manifest", str(manifest),
    ]
    if args.com:
        verify_cmd.extend(["--render-dir", str(out_dir / "previews"), "--backend", "powerpoint", "--com"])
    res = subprocess.run(
        verify_cmd, capture_output=True, encoding="utf-8", errors="replace",
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},
    )
    if res.returncode:
        raise RuntimeError(res.stdout + res.stderr)
    print(res.stdout)
    print(f"[PASS] Editorial showcase deck: {deck}")


if __name__ == "__main__":
    main()
