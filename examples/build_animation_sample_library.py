"""
build_animation_sample_library.py — Build & Verify the 6-Sample Native Animation Library
========================================================================================
Builds six playable PowerPoint files under `examples/output/animation_samples/`
and records native PowerPoint animation readback in a COM verification report.
"""

import json
import sys
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from components.animation_choreographer import auto_choreograph_slide
from components.data_viz_layouts import render_bento_kpi_grid, render_executive_chart_insight
from components.interactive_courseware import (
    render_hanzi_stroke_order_slide,
    render_morph_story_sequence,
    render_quiz_answer_reveal_slide,
)
from components.verify_animations_com import audit_animations_in_powerpoint
from ooxml_motion_kit import SlideTimeline, set_slide_transition
from ooxml_visual_kit import (
    add_gradient_scrim,
    add_styled_textbox,
    set_gradient_fill,
    set_line_style,
    set_shape_shadow,
)

W, H = 13.333, 7.5
SAMPLE_DIR = SKILL_DIR / "examples" / "output" / "animation_samples"


def _new_prs():
    SAMPLE_DIR.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    return prs, prs.slide_layouts[6]


def build_01_basic_entrance_exit_emphasis() -> Path:
    """Sample 1: Entrance (fade/fly/float/wipe/zoom), Emphasis (pulse/spin), Exit (fade_out), By-Paragraph."""
    prs, blank = _new_prs()
    s = prs.slides.add_slide(blank)
    add_gradient_scrim(s, 0, 0, W, H, stops=[(0, "F8FAFC", 100), (100, "EFF6FF", 100)], angle_deg=135)

    title = add_styled_textbox(
        s, 0.72, 0.55, 11.8, 0.75,
        [[{"text": "01 · 基础动画矩阵：入场 / 强调 / 退出 / 逐段出现", "ea_font": "Microsoft YaHei",
           "size_pt": 28, "bold": True, "color": "0F172A"}]],
        name="Sample1Title",
    )

    specs = [
        ("淡入 Fade", "2563EB", "fade_in", "bottom"),
        ("飞入 Fly", "0EA5E9", "fly_in", "bottom"),
        ("擦除 Wipe", "0D9488", "wipe_in", "left"),
        ("缩放 Zoom", "6366F1", "zoom_in", "bottom"),
    ]
    tl = SlideTimeline(s)
    tl.add(title, "float_in", trigger="with_previous", dur_ms=450, direction="up")

    cards = []
    for idx, (label, col, eff, direc) in enumerate(specs):
        cx = 0.72 + idx * 3.04
        c = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(1.65), Inches(2.76), Inches(1.85))
        c.name = f"AnimCard_{idx + 1}"
        c.adjustments[0] = 0.12
        set_gradient_fill(c, [(0, col, 100), (100, col, 85)], angle_deg=135)
        set_line_style(c, None)
        set_shape_shadow(c, blur_pt=12, dist_pt=4, angle_deg=90, color=col, alpha_pct=25)
        add_styled_textbox(
            s, cx, 2.30, 2.76, 0.55,
            [[{"text": label, "ea_font": "Microsoft YaHei", "size_pt": 18, "bold": True, "color": "FFFFFF"}]],
            align=PP_ALIGN.CENTER, name=f"AnimCardTxt_{idx + 1}",
        )
        tl.add(c, eff, trigger="after_previous", dur_ms=480, delay_ms=80, direction=direc)
        cards.append(c)

    # Emphasis (pulse + spin) & Exit (fade_out) on dedicated demo badges
    emph_badge = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.85), Inches(4.25), Inches(1.35), Inches(1.35))
    emph_badge.name = "EmphasisPulseBadge"
    set_gradient_fill(emph_badge, [(0, "F59E0B", 100), (100, "EA580C", 100)], angle_deg=135)
    set_line_style(emph_badge, None)
    tl.add(emph_badge, "pulse", trigger="on_click", dur_ms=550)

    exit_badge = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2.65), Inches(4.45), Inches(2.25), Inches(0.95))
    exit_badge.name = "ExitFadeOutBadge"
    exit_badge.adjustments[0] = 0.25
    set_gradient_fill(exit_badge, [(0, "EF4444", 100), (100, "DC2626", 100)], angle_deg=0)
    set_line_style(exit_badge, None)
    tl.add(exit_badge, "fade_out", trigger="after_previous", dur_ms=550, delay_ms=150)

    # By-paragraph sequential reveal textbox
    para_tb = add_styled_textbox(
        s, 5.45, 4.10, 7.15, 2.65,
        [
            [{"text": "• 第一点：点击时逐段呈现，避免听众提前分心", "ea_font": "Microsoft YaHei", "size_pt": 16, "color": "1E293B"}],
            [{"text": "• 第二点：全部基于 ISO/IEC 29500 <p:pRg> 原生段落动画", "ea_font": "Microsoft YaHei", "size_pt": 16, "color": "1E293B"}],
            [{"text": "• 第三点：可在 PowerPoint 动画窗格中直接拖拽调整顺序", "ea_font": "Microsoft YaHei", "size_pt": 16, "color": "1E293B"}],
        ],
        line_spacing=1.55, name="ByParagraphList",
    )
    tl.animate_by_paragraph(para_tb, effect="float_in", first_trigger="on_click",
                            subsequent_trigger="after_previous", dur_ms=420, stagger_delay_ms=150)
    tl.apply()

    out = SAMPLE_DIR / "01_basic_entrance_exit_emphasis.pptx"
    prs.save(str(out))
    return out


def build_02_motion_path_and_multi_sync() -> Path:
    """Sample 2: Cubic Bezier Motion Path + Multi-Element Synchronized Choreography."""
    prs, blank = _new_prs()
    s = prs.slides.add_slide(blank)
    add_gradient_scrim(s, 0, 0, W, H, stops=[(0, "0B1120", 100), (100, "1E293B", 100)], angle_deg=135)

    add_styled_textbox(
        s, 0.72, 0.55, 11.8, 0.75,
        [[{"text": "02 · 贝塞尔运动路径 × 多元素协同动画", "ea_font": "Microsoft YaHei",
           "size_pt": 28, "bold": True, "color": "F8FAFC"}]],
        name="Sample2Title",
    )

    # Moving satellite orb along cubic Bezier curve
    orb = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.10), Inches(3.30), Inches(0.85), Inches(0.85))
    orb.name = "BezierOrbitNode"
    set_gradient_fill(orb, [(0, "38BDF8", 100), (100, "818CF8", 100)], angle_deg=135)
    set_line_style(orb, "FFFFFF", width_pt=2.0)
    set_shape_shadow(orb, blur_pt=18, dist_pt=0, angle_deg=0, color="38BDF8", alpha_pct=65)

    # 3 synchronized milestone badges popping up along the flight path
    tl = SlideTimeline(s)
    tl.add(orb, "motion_path", trigger="with_previous", dur_ms=2200, delay_ms=200,
           path_str="M 0 0 C 0.22 -0.24 0.52 0.22 0.78 -0.06")

    milestones = [("节点 A · 启动", 1.10, 4.95), ("节点 B · 跃迁", 5.20, 4.95), ("节点 C · 抵达", 9.30, 4.95)]
    for idx, (lbl, mx, my) in enumerate(milestones):
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(mx), Inches(my), Inches(2.90), Inches(1.35))
        card.name = f"SyncMilestone_{idx + 1}"
        card.adjustments[0] = 0.14
        set_gradient_fill(card, [(0, "1E293B", 95), (100, "1E3A8A", 90)], angle_deg=135)
        set_line_style(card, "38BDF8", width_pt=1.25)
        add_styled_textbox(
            s, mx + 0.20, my + 0.42, 2.50, 0.52,
            [[{"text": lbl, "ea_font": "Microsoft YaHei", "size_pt": 17, "bold": True, "color": "F8FAFC"}]],
            align=PP_ALIGN.CENTER, name=f"SyncMilestoneTxt_{idx + 1}",
        )
        # Timed to appear right as the Bezier orb passes each station!
        tl.add(card, "zoom_in", trigger="with_previous", dur_ms=420, delay_ms=250 + idx * 780)
    tl.apply()

    out = SAMPLE_DIR / "02_motion_path_and_multi_sync.pptx"
    prs.save(str(out))
    return out


def build_03_click_trigger_answer_reveal() -> Path:
    """Sample 3: Interactive Courseware — Click-Triggered Quiz & Answer Reveal."""
    prs, blank = _new_prs()
    s = prs.slides.add_slide(blank)
    render_quiz_answer_reveal_slide(s)
    out = SAMPLE_DIR / "03_click_trigger_answer_reveal.pptx"
    prs.save(str(out))
    return out


def build_04_hanzi_stroke_order() -> Path:
    """Sample 4: Vector Chinese Character Stroke-Order Animation (汉字笔顺)."""
    prs, blank = _new_prs()
    # Slide 1: '永' (classic calligraphy 永字八法, fetched from hanzi-writer-data or fallback)
    s1 = prs.slides.add_slide(blank)
    render_hanzi_stroke_order_slide(
        s1, char="永", pinyin="yǒng",
        meaning="「永字八法」涵盖汉字点、横、竖、钩、挑、撇、短撇、捺八种基本笔法，是书法与小学识字教学的经典范字。",
        use_online_data=True,
    )
    # Slide 2: '水' (built-in offline verified vector strokes)
    s2 = prs.slides.add_slide(blank)
    render_hanzi_stroke_order_slide(s2, char="水", use_online_data=False)
    set_slide_transition(s2, "fade", duration_ms=550)

    out = SAMPLE_DIR / "04_hanzi_stroke_order.pptx"
    prs.save(str(out))
    return out


def build_05_morph_shape_and_story_scene() -> Path:
    """Sample 5: 3-Slide Morph Shape Transformation + Storytelling Scene."""
    prs, blank = _new_prs()
    render_morph_story_sequence(prs, blank)
    out = SAMPLE_DIR / "05_morph_shape_and_story_scene.pptx"
    prs.save(str(out))
    return out


def build_06_auto_choreographed_business() -> Path:
    """Sample 6: Zero-Manual-Setup Automated Choreography on Business & Bento Slides."""
    prs, blank = _new_prs()
    s1 = prs.slides.add_slide(blank)
    render_bento_kpi_grid(
        s1,
        eyebrow="AUTOMATED CHOREOGRAPHY · ZERO MANUAL SETUP",
        title="智能动画编排引擎自动识别语义角色，杜绝无意义动效堆砌",
        hero_card={
            "tag": "EFFICIENCY GAIN",
            "metric": "-75%",
            "unit": "人工调动画耗时",
            "headline": "从需求生成到动画编排全链路自动化",
            "desc": "自动识别标题、核心指标、图表与支撑卡片，跳过背景与装饰线，按商务演示节奏注入克制的入场与转场。",
        },
        sub_cards=[
            {"metric": "≤7", "title": "单页动画元素上限", "desc": "严格控制视觉负载，防止花哨堆砌。"},
            {"metric": "100%", "title": "原生可编辑时间轴", "desc": "全部动画直接在 PPT 动画窗格中可见可改。"},
            {"metric": "COM", "title": "实机对象模型验证", "desc": "自动在 PowerPoint 16.0 中回读校验。"},
        ],
        dark_mode=True,
    )
    auto_choreograph_slide(s1, style="business", transition="fade")

    s2 = prs.slides.add_slide(blank)
    render_executive_chart_insight(
        s2,
        eyebrow="AUTO-CHOREOGRAPHED ANALYTICS",
        title="自动化编排让原生数据图表与三条洞察按演讲节奏依次浮现",
        categories=["需求拆解", "版式生成", "动画编排", "视觉质检"],
        series_list=[
            ("传统手工 (分钟)", [30, 120, 60, 40]),
            ("AI 自动化 (分钟)", [5, 12, 3, 6]),
        ],
        insights=[
            {"kpi": "10×", "title": "制作周期大幅压缩", "desc": "常规 15 页定制汇报由 4 小时压缩至 25 分钟以内。"},
            {"kpi": "0 宏", "title": "纯标准 OOXML 交付", "desc": "无安全拦截弹窗，兼容企业内网与客户电脑。"},
            {"kpi": "100%", "title": "支持二次精修", "desc": "交付后设计师仍可直接微调文案、图表与动画时长。"},
        ],
        chart_type="bar",
        dark_mode=False,
    )
    auto_choreograph_slide(s2, style="business", transition="push")

    out = SAMPLE_DIR / "06_auto_choreographed_business.pptx"
    prs.save(str(out))
    return out


def main():
    builders = [
        ("01_basic_entrance_exit_emphasis", build_01_basic_entrance_exit_emphasis),
        ("02_motion_path_and_multi_sync", build_02_motion_path_and_multi_sync),
        ("03_click_trigger_answer_reveal", build_03_click_trigger_answer_reveal),
        ("04_hanzi_stroke_order", build_04_hanzi_stroke_order),
        ("05_morph_shape_and_story_scene", build_05_morph_shape_and_story_scene),
        ("06_auto_choreographed_business", build_06_auto_choreographed_business),
    ]

    all_reports = {}
    for key, fn in builders:
        pptx_path = fn()
        com_rep = audit_animations_in_powerpoint(str(pptx_path))
        com_rep["pptx"] = pptx_path.name
        all_reports[key] = com_rep
        total_main = sum(sl["main_seq_count"] for sl in com_rep["slides"])
        total_inter = sum(sl["interactive_seq_count"] for sl in com_rep["slides"])
        total_inter_eff = sum(
            sum(q["count"] for q in sl["interactive_sequences"])
            for sl in com_rep["slides"]
        )
        trans_list = [sl["transition_effect"] for sl in com_rep["slides"]]
        print(
            f"[COM VERIFIED] {key}: slides={com_rep['slide_count']}, "
            f"main_effects={total_main}, interactive_seqs={total_inter} (trigger_effects={total_inter_eff}), "
            f"transitions={trans_list} | PPT v{com_rep['powerpoint_version']}"
        )

    rep_path = SAMPLE_DIR / "com_verification_report.json"
    rep_path.write_text(json.dumps(all_reports, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Saved real PowerPoint COM verification report: {rep_path}")


if __name__ == "__main__":
    main()
