"""
verify_advanced_components.py — Build & verify the 4 newly designed components:
  1. Interactive TOC & Click-Jump Nav Bar + Morph !!NavIndicator
  2. Asymmetric Bento KPI Grid (dark mode, native text gradients)
  3. Executive Native Chart (<c:chart>) + 3 Structured Insights
  4. Alternating Milestone Timeline + sequential native <p:timing> animations
"""

import sys
import tempfile
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from _fixtures import validate_schema
from components import (
    add_interactive_nav_bar,
    render_bento_kpi_grid,
    render_executive_chart_insight,
    render_interactive_toc_slide,
    render_milestone_timeline,
)
from components.qa_check import audit_pptx
from ooxml_motion_kit import SlideTimeline, set_slide_transition


def verify(directory):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Pre-create slides so hyperlinks can reference exact target slides!
    s1 = prs.slides.add_slide(blank)
    s2 = prs.slides.add_slide(blank)
    s3 = prs.slides.add_slide(blank)
    s4 = prs.slides.add_slide(blank)

    nav_items = [
        {"label": "目录", "target_slide": s1},
        {"label": "核心指标", "target_slide": s2},
        {"label": "增长数据", "target_slide": s3},
        {"label": "演进路线", "target_slide": s4},
    ]

    # Slide 1: Interactive TOC
    render_interactive_toc_slide(
        s1,
        items=[
            {"num": "01", "title": "Bento 非对称指标网格", "desc": "深色科技感模块化排版与原生渐变大数字", "target_slide": s2},
            {"num": "02", "title": "原生可编辑数据图表页", "desc": "去噪高管柱状图 + 右侧 3 条结构化洞察", "target_slide": s3},
            {"num": "03", "title": "交替式里程碑时间轴", "desc": "渐变进度轨、聚焦节点与顺序入场动画", "target_slide": s4},
            {"num": "04", "title": "交互式导航与 Morph 联动", "desc": "零宏超链接跳转 + !!NavIndicator 平滑滑移", "target_slide": s2},
        ],
        title="高级原生组件验证目录",
        eyebrow="INTERACTIVE NAVIGATION · PHASE 4",
        dark_mode=True,
        accent_color="38BDF8",
        accent_color_2="818CF8",
    )

    # Slide 2: Bento KPI Grid (Dark Mode) + Interactive Nav Bar
    render_bento_kpi_grid(
        s2,
        eyebrow="CORE PERFORMANCE · BENTO GRID",
        title="原生组件引擎将多页定制 PPT 的设计一致性提升至 98%",
        hero_card={
            "tag": "PRIMARY BENCHMARK",
            "metric": "98.4%",
            "unit": "原生可编辑率",
            "headline": "文字、矢量形状与数据图表全部独立可改",
            "desc": "拒绝整页栅格化截屏交付。每一项配色、渐变、字体与图表数据均遵循 ISO/IEC 29500 标准，在 PowerPoint 中打开即可二次精修。",
        },
        sub_cards=[
            {"metric": "12+", "title": "已验证跨领域组件模块", "desc": "覆盖多图排版、布尔过渡页、交互导航、原生图表与时间轴。"},
            {"metric": "0 宏", "title": "纯 OOXML 交互跳转", "desc": "原生超链接 + Morph 变体，无安全弹窗隐患。"},
            {"metric": "4×", "title": "视觉自检迭代闭环", "desc": "validate.py 校验 + PowerPoint 16.0 实机高清渲染。"},
        ],
        dark_mode=True,
        accent_color="38BDF8",
        accent_color_2="818CF8",
        top_offset=0.35,
    )
    add_interactive_nav_bar(s2, nav_items, active_index=1, brand_label="AI PPT DESIGNER", dark_mode=True,
                            accent_color="38BDF8", accent_color_2="818CF8")
    set_slide_transition(s2, "morph", duration_ms=700)

    # Slide 3: Executive Native Chart + Insights (Light Mode) + Interactive Nav Bar
    render_executive_chart_insight(
        s3,
        eyebrow="EXECUTIVE ANALYTICS · NATIVE CHART",
        title="核心业务连续四季度保持加速增长，Q4 营收同比提升 42%",
        categories=["Q1", "Q2", "Q3", "Q4"],
        series_list=[
            ("2025 营收 (百万)", [48, 56, 65, 76]),
            ("2026 营收 (百万)", [62, 78, 94, 108]),
        ],
        insights=[
            {"kpi": "+42.1%", "title": "Q4 同比增长领跑全年", "desc": "企业级订阅续费率突破 118%，带动单季营收首次破亿。"},
            {"kpi": "3.4×", "title": "AI 模块贡献度跃升", "desc": "智能工作流插件成为新客签约的首要驱动因素。"},
            {"kpi": "100%", "title": "图表支持右键编辑数据", "desc": "原生 <c:chart> 嵌入 Excel 数据表，随时替换真实财报。"},
        ],
        chart_type="column",
        dark_mode=False,
        palette=("2563EB", "38BDF8", "0F766E"),
        top_offset=0.35,
    )
    add_interactive_nav_bar(s3, nav_items, active_index=2, brand_label="AI PPT DESIGNER", dark_mode=False,
                            accent_color="2563EB", accent_color_2="38BDF8")
    set_slide_transition(s3, "morph", duration_ms=700)

    # Slide 4: Alternating Milestone Timeline + Sequential Native Entrance Animations
    cards = render_milestone_timeline(
        s4,
        eyebrow="ROADMAP · ALTERNATING TIMELINE",
        title="五阶段演进路线：从设计规律学习迈向自主跨主题创作",
        milestones=[
            {"date": "阶段 01", "title": "案例检索与筛选", "desc": "覆盖 5 大领域 20 套公开作品，提炼 Top 10 标杆。"},
            {"date": "阶段 02", "title": "深度解构与原理", "desc": "拆解字体层级、构图动线、布尔图形与 Morph 机制。"},
            {"date": "阶段 03", "title": "原生组件封装", "desc": "沉淀 12 个参数化组件与 6 大底层效果工具。"},
            {"date": "阶段 04", "title": "跨主题迁移验证", "desc": "商务 / AI 科技 / 传统文化三套多页演示实测。"},
            {"date": "阶段 05", "title": "持续自进化闭环", "desc": "结合视觉 QA 自动修正溢出、对比度与对齐瑕疵。"},
        ],
        focus_index=3,
        dark_mode=False,
        accent_color="2563EB",
        accent_color_2="38BDF8",
        top_offset=0.35,
    )
    add_interactive_nav_bar(s4, nav_items, active_index=3, brand_label="AI PPT DESIGNER", dark_mode=False,
                            accent_color="2563EB", accent_color_2="38BDF8")
    set_slide_transition(s4, "morph", duration_ms=700)

    # Attach native sequential entrance animations to timeline cards
    tl = SlideTimeline(s4)
    for idx, c in enumerate(cards):
        tl.add(c, effect="float_in", trigger="with_previous" if idx == 0 else "after_previous",
               dur_ms=450, delay_ms=100 if idx > 0 else 0, direction="up")
    tl.apply()

    output = directory / "advanced_components.pptx"
    prs.save(output)
    validate_schema(output)
    audit = audit_pptx(output)
    assert audit["slide_count"] == 4 and audit["native_charts"] == 1
    assert audit["hyperlinks"] >= 12 and audit["slides_with_morph"] == 3
    assert audit["slides_with_animations"] == 1 and not audit["animation_errors"]
    print("[PASS] Four advanced slides with native hyperlinks, chart, Morph and timeline effects")


def main():
    with tempfile.TemporaryDirectory(prefix="pptx-advanced-components-") as directory:
        verify(Path(directory))


if __name__ == "__main__":
    main()
