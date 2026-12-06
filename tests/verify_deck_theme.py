"""Verify P1 DeckTheme across 3 components (perspective_3d_wall, bento_kpi_grid, executive_chart_insight),
including real XML verification of custom latin_font ('Georgia') and explicit call-site overrides."""
import sys
import tempfile
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL_DIR))

from _fixtures import make_test_images, validate_schema
from components import (
    DeckTheme,
    KEYNOTE_OBSIDIAN,
    render_bento_kpi_grid,
    render_executive_chart_insight,
    render_perspective_3d_wall,
    resolve_theme_value,
)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

def _shape_latin_fonts(slide, shape_name: str):
    for sh in slide.shapes:
        if sh.name == shape_name:
            return [el.get("typeface") for el in sh._element.findall(f".//{{{A_NS}}}latin")]
    raise AssertionError(f"Shape {shape_name!r} not found")


def _shape_fill_colors(slide, shape_name: str):
    for sh in slide.shapes:
        if sh.name == shape_name:
            return [el.get("val") for el in sh._element.findall(f".//{{{A_NS}}}srgbClr")]
    raise AssertionError(f"Shape {shape_name!r} not found")


def verify_custom_font_and_override(photos, directory):
    """Directly inspect generated PPTX XML for Georgia theme propagation and explicit override."""
    georgia_theme = DeckTheme(
        name="GeorgiaCustom",
        dark_mode=True,
        bg_primary="0B1020",
        bg_secondary="141E36",
        surface="17233D",
        border="2A3E66",
        text_primary="F8FAFC",
        text_secondary="94A3B8",
        accent="38BDF8",
        accent_secondary="FBBF24",
        chart_palette=("38BDF8", "FBBF24", "818CF8"),
        title_font="Noto Sans SC Bold",
        body_font="Microsoft YaHei",
        latin_font="Georgia",
        title_size_pt=30.0,
        hero_title_size_pt=56.0,
    )

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1: 3D Wall with Georgia theme
    s1 = prs.slides.add_slide(blank)
    render_perspective_3d_wall(s1, images=photos, eyebrow="01 · ARCHIVE", rows=2, cols=3, theme=georgia_theme)

    # Slide 2: Bento KPI with Georgia theme
    s2 = prs.slides.add_slide(blank)
    render_bento_kpi_grid(
        s2,
        eyebrow="02 · KPI",
        title="Georgia Theme KPI Check",
        hero_card={"tag": "SPEED", "metric": "6.4x", "unit": "faster", "headline": "Headline", "desc": "Desc"},
        sub_cards=[
            {"metric": "100%", "title": "Sub1", "desc": "D1"},
            {"metric": "3x", "title": "Sub2", "desc": "D2"},
            {"metric": "0", "title": "Sub3", "desc": "D3"},
        ],
        theme=georgia_theme,
    )

    # Slide 3: Executive Chart with Georgia theme
    s3 = prs.slides.add_slide(blank)
    render_executive_chart_insight(
        s3,
        eyebrow="03 · CHART",
        title="Georgia Theme Chart Check",
        categories=["Q1", "Q2", "Q3"],
        series_list=[("A", [10, 20, 30]), ("B", [25, 35, 45])],
        insights=[{"kpi": "+120%", "title": "T1", "desc": "D1"}],
        theme=georgia_theme,
    )

    # Slide 4: Explicit override over Georgia theme (Consolas + EF4444)
    s4 = prs.slides.add_slide(blank)
    render_bento_kpi_grid(
        s4,
        eyebrow="04 · OVERRIDE",
        title="Explicit Override Check",
        hero_card={"tag": "OVERRIDE", "metric": "99%", "unit": "exact", "headline": "H", "desc": "D"},
        sub_cards=[{"metric": "1x", "title": "S1", "desc": "D1"}],
        theme=georgia_theme,
        latin_font="Consolas",
        accent_color="EF4444",
    )

    output = directory / "custom_font_check.pptx"
    prs.save(output)
    reloaded = Presentation(output)

    r1, r2, r3, r4 = reloaded.slides
    # 1. Verify Georgia on 3D Wall
    assert _shape_latin_fonts(r1, "WallTitle") == ["Georgia", "Georgia"]
    assert _shape_latin_fonts(r1, "WallEyebrow") == ["Georgia"]

    # 2. Verify Georgia on Bento Title, Hero Metric, Unit, and Sub Metrics
    assert _shape_latin_fonts(r2, "BentoTitle") == ["Georgia"]
    assert _shape_latin_fonts(r2, "BentoHeroMetric") == ["Georgia", "Georgia"]
    assert _shape_latin_fonts(r2, "BentoSubMetric_1") == ["Georgia"]
    assert _shape_latin_fonts(r2, "BentoSubMetric_2") == ["Georgia"]
    assert _shape_latin_fonts(r2, "BentoSubMetric_3") == ["Georgia"]

    # 3. Verify Georgia on Chart Title, Data Labels, Value Axis Ticks, and Insight KPI
    assert _shape_latin_fonts(r3, "ChartTitle") == ["Georgia"]
    assert _shape_latin_fonts(r3, "InsightKpi_1") == ["Georgia"]
    chart_sh = next(sh for sh in r3.shapes if sh.name == "NativeDataChart")
    assert chart_sh.chart.plots[0].data_labels.font.name == "Georgia"
    assert chart_sh.chart.value_axis.tick_labels.font.name == "Georgia"

    # 4. Verify explicit override (Consolas + EF4444) beats Georgia theme
    assert _shape_latin_fonts(r4, "BentoTitle") == ["Consolas"]
    assert _shape_latin_fonts(r4, "BentoHeroMetric") == ["Consolas", "Consolas"]
    assert "EF4444" in _shape_fill_colors(r4, "BentoEyebrow")
    assert "EF4444" in _shape_fill_colors(r4, "BentoHeroMetric")
    print("[PASS] Custom Georgia theme propagation & explicit Consolas/EF4444 override verified on actual PPTX XML")


def verify(directory):
    # 1. Unit check precedence helper
    assert resolve_theme_value("FF0000", KEYNOTE_OBSIDIAN, "accent", "000000") == "FF0000"
    assert resolve_theme_value(None, KEYNOTE_OBSIDIAN, "accent", "000000") == KEYNOTE_OBSIDIAN.accent
    assert resolve_theme_value(None, None, "accent", "000000") == "000000"
    print("[PASS] Parameter precedence helper verified")

    photos = make_test_images(directory, 8)
    verify_custom_font_and_override(photos, directory)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    render_perspective_3d_wall(
        prs.slides.add_slide(blank),
        images=photos,
        title_top="光影",
        title_bot="叙事",
        eyebrow="01 · VISUAL ARCHIVE",
        body_text="同一套 DeckTheme 自动统一深邃背景、青金强调色与中英字体栈，让 3D 照片墙无缝融入整本深色演讲稿。",
        rows=3,
        cols=4,
        theme=KEYNOTE_OBSIDIAN,
    )

    render_bento_kpi_grid(
        prs.slides.add_slide(blank),
        eyebrow="02 · CREATIVITY METRICS",
        title="AI 伙伴正在将个人创作效率推向全新量级",
        hero_card={
            "tag": "WORKFLOW ACCELERATION",
            "metric": "6.4×",
            "unit": "faster",
            "headline": "从灵感到可交付原型的周期大幅缩短",
            "desc": "人类聚焦问题定义与审美把关，AI 负责多维草稿探索与初版执行。",
        },
        sub_cards=[
            {"metric": "100%", "title": "原生可编辑输出", "desc": "文字、形状、原生图表与 Morph 动效全部保留在 PowerPoint 内可改。"},
            {"metric": "3×", "title": "创意方案探索深度", "desc": "同等时间内可对比更多视觉与叙事方向。"},
            {"metric": "0", "title": "模板割裂感", "desc": "通过 DeckTheme 在全套组件间共享色板与字体。"},
        ],
        theme=KEYNOTE_OBSIDIAN,
    )

    render_executive_chart_insight(
        prs.slides.add_slide(blank),
        eyebrow="03 · NATIVE DATA EVIDENCE",
        title="人机协同模式在创意产出与质量上全面领先",
        categories=["概念发散", "视觉原型", "迭代打磨", "最终交付"],
        series_list=[
            ("传统单人流程", [32, 28, 45, 40]),
            ("AI 共创工作流", [88, 92, 86, 95]),
        ],
        insights=[
            {"kpi": "+175%", "title": "概念探索广度跃升", "desc": "自然语言驱动的多路径试错显著拓宽创意边界。"},
            {"kpi": "原生图表", "title": "支持 PowerPoint 编辑数据", "desc": "图表配色与字体自动跟随 DeckTheme 保持全本统一。"},
            {"kpi": "人类把关", "title": "审美与判断决定上限", "desc": "后段迭代与交付质量仍由人类的审美判断主导。"},
        ],
        chart_type="column",
        theme=KEYNOTE_OBSIDIAN,
    )

    output = directory / "deck_theme_demo.pptx"
    prs.save(output)
    validate_schema(output)
    assert len(Presentation(output).slides) == 3
    print("[PASS] Three slides share the KEYNOTE_OBSIDIAN preset")


def main():
    with tempfile.TemporaryDirectory(prefix="pptx-deck-theme-") as directory:
        verify(Path(directory))


if __name__ == "__main__":
    main()
