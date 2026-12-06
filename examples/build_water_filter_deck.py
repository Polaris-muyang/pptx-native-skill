"""
build_water_filter_deck.py — Repeatable Generator for 《净水器滤芯更换与检查》 (4-Slide Sample Deck)
====================================================================================================
Cross-domain, light-mode generalization test reusing existing components:
  - Slide 1: 4-step progressive click reveal via render_step_reveal_flow()
             (关闭进水 -> 拆下旧滤芯 -> 装入新滤芯 -> 恢复通水并检查; 5th click advances)
  - Slide 2-3: Portrait device overview -> native Morph zoom onto bottom-edge filter connector
               & sealing O-ring via render_image_morph_zoom_pair()
  - Slide 4: Single-source-of-truth duration comparison chart & copy via render_executive_chart_insight()
             (default: old=12 min, new=9 min -> 节省 3 分钟; verifies 9 -> 10 min syncs chart & copy to 节省 2 分钟)

Usage:
    python examples/build_water_filter_deck.py
"""

import argparse
import sys
import tempfile
from pathlib import Path
from typing import Optional, Tuple

from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from components import (  # noqa: E402
    DeckTheme,
    render_before_after_chart_takeaway,
    render_executive_chart_insight,
    render_image_morph_zoom_pair,
    render_step_reveal_flow,
)
from ooxml_motion_kit import MorphManifest, set_slide_transition  # noqa: E402

OUT_DIR = SKILL_DIR / "examples" / "output" / "water_filter_guide"
ASSETS_DIR = SKILL_DIR / "examples" / "assets" / "water_filter_guide"
DEFAULT_PPTX = OUT_DIR / "净水器滤芯更换与检查.pptx"
REVISED_PPTX = OUT_DIR / "净水器滤芯更换与检查_同侧缩放版.pptx"
FOCUSED_PPTX = OUT_DIR / "净水器滤芯更换与检查_聚焦结论版.pptx"
VERTICAL_IMG = ASSETS_DIR / "water_purifier_vertical.jpg"
ORING_POINTER_TARGET = (0.415, 0.763)  # normalized (x, y) on left rim of black rubber O-ring
ORANGE_OUTLINE_HEX = "EA580C"

# Light-mode clean-water engineering theme (validates DeckTheme light mode across all 3 components)
CLEAN_AQUA_LIGHT = DeckTheme(
    name="CleanAquaLight",
    dark_mode=False,
    bg_primary="F4F9FC",
    bg_secondary="E7F2F7",
    surface="FFFFFF",
    border="CBDCE6",
    text_primary="0F172A",
    text_secondary="475569",
    accent="0D9488",
    accent_secondary="D97706",
    chart_palette=("64748B", "0D9488", "D97706"),
    title_font="Noto Sans SC Bold",
    body_font="Microsoft YaHei",
    latin_font="Segoe UI",
    title_size_pt=28.0,
    hero_title_size_pt=56.0,
)


def build_water_filter_deck(
    old_minutes: int = 12,
    new_minutes: int = 9,
    out_path: Path = DEFAULT_PPTX,
    detail_image_side: str = "left",
    overview_title: Optional[str] = None,
    roi_color: Optional[str] = None,
    pointer_target: Optional[Tuple[float, float]] = None,
    slide4_mode: str = "cards",
) -> Path:
    """
    Build the 4-slide 《净水器滤芯更换与检查》 deck.
    Slide 4's native chart data AND all duration/savings text are derived from the exact
    same `(old_minutes, new_minutes)` source parameters.
    Set `detail_image_side="right"` for the same-side anchored Morph layout (Slide 2 & 3
    keep the product image in the exact same right-side stage while fading the callout on the left).
    Set `slide4_mode="focused_takeaway"` for the simplified Slide 4 with native zero-baseline
    chart visible from start + 1st-click fade-in of single takeaway and connecting bar annotation.
    """
    if not VERTICAL_IMG.exists():
        raise FileNotFoundError(f"Missing portrait water purifier image: {VERTICAL_IMG}")

    saved_minutes = old_minutes - new_minutes
    pct_saved = round((saved_minutes / float(old_minutes)) * 100) if old_minutes > 0 else 0

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    manifest = MorphManifest()

    # --------------------------------------------------------------------------
    # Slide 1: 4-Step Progressive Reveal Flow
    # --------------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    flow_res = render_step_reveal_flow(
        s1,
        eyebrow="01 · STANDARD REPLACEMENT SOP",
        title="净水器滤芯更换与检查四步流程",
        subtitle="每次点击依次呈现一组完整操作要点，四组全部完成后再次点击翻页",
        steps=[
            {
                "num": "01",
                "icon": "hex",
                "title": "关闭进水",
                "desc": "顺时针关闭进水三通球阀，打开净水龙头排空管路余压，防止拆装溅水。",
                "badge": "ISOLATE & DEPRESSURIZE",
            },
            {
                "num": "02",
                "icon": "camera",
                "title": "拆下旧滤芯",
                "desc": "逆时针旋松底部锁紧螺环，垂直平稳拔出旧滤芯并擦净接口腔体残水。",
                "badge": "REMOVE OLD CARTRIDGE",
            },
            {
                "num": "03",
                "icon": "target",
                "title": "装入新滤芯",
                "desc": "核对密封圈完好无偏移，将新滤芯对准底部接口插入并顺时针锁紧到位。",
                "badge": "INSTALL & LOCK SEAL",
            },
            {
                "num": "04",
                "icon": "check",
                "title": "恢复通水并检查",
                "desc": "缓慢开启进水阀，冲洗新滤芯 2 分钟并目视触摸底部接口，确认零渗漏。",
                "badge": "FLUSH & LEAK CHECK",
            },
        ],
        theme=CLEAN_AQUA_LIGHT,
        step_effect="float_in",
        step_dur_ms=480,
    )
    assert flow_res["step_count"] == 4
    set_slide_transition(s1, "fade", duration_ms=500)
    s1.notes_slide.notes_text_frame.text = (
        "【核心观点】滤芯更换按「关闭进水 → 拆下旧滤芯 → 装入新滤芯 → 恢复通水并检查」四步标准执行。\n"
        "【放映节奏】标题默认显示；第 1–4 次点击依次出现四组完整步骤，第 5 次点击正常翻到设备概览页。"
    )

    # --------------------------------------------------------------------------
    # Slides 2–3: Portrait Device Overview -> Native Morph Zoom onto Bottom Interface
    # --------------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    s3 = prs.slides.add_slide(blank)
    set_slide_transition(s2, "fade", duration_ms=600)

    is_same_side = (detail_image_side == "right")
    s2_title = overview_title or ("找到净水器底部接口" if is_same_side else "净水器竖向整机结构与底部接口位置")
    s2_bullets = (
        [
            "整机布局：上置出水双管路，中段复合滤芯腔体",
            "核心检查区：橙色细框标出底部接口、黑色 O 型密封圈与锁紧螺环",
            "下一步：点击在右侧原位平滑放大，查看密封圈贴合细节",
        ]
        if is_same_side
        else [
            "整机布局：上置出水双管路，中段复合滤芯腔体",
            "核心检查区：细框标示底部接口、黑色 O 型密封圈与锁紧螺环",
            "下一步：点击通过 Morph 平滑放大查看接口贴合细节",
        ]
    )

    zoom_info = render_image_morph_zoom_pair(
        overview_slide=s2,
        detail_slide=s3,
        image_path=str(VERTICAL_IMG),
        roi=(0.28, 0.73, 0.44, 0.25),  # near-bottom filter interface + black O-ring + locking collar
        overview_eyebrow="02 · UNIT STRUCTURE OVERVIEW",
        overview_title=s2_title,
        overview_body="本机型采用一体式竖向滤筒与底部快接锁紧结构，无需工具即可拆装；更换后的密封检查重点位于图片下缘的滤芯接口处。",
        overview_bullets=s2_bullets,
        detail_eyebrow="03 · BOTTOM INTERFACE INSPECTION",
        detail_title="底部滤芯接口放大检查",
        callout_title="确认接口与密封圈贴合",
        callout_desc="重点检查黑色橡胶 O 型密封圈是否平整落入凹槽、无扭曲或夹边；金属锁紧螺环需旋紧至限位，通水后接口边缘应保持干爽无水珠。",
        callout_meta="SEAL INTEGRITY CHECK  ·  ZERO LEAKAGE",
        roi_pad=0.25,
        detail_image_side=detail_image_side,
        pointer_target=pointer_target,
        roi_color=roi_color,
        morph_dur_ms=1100,
        callout_delay_ms=180,
        theme=CLEAN_AQUA_LIGHT,
        morph_manifest=manifest,
        src_slide_num=2,
        dst_slide_num=3,
    )
    assert not zoom_info["callout_occludes_roi"], "Callout must never occlude bottom connector ROI!"
    if is_same_side:
        ov_cx = zoom_info["overview_picture_center"][0]
        dt_cx = zoom_info["detail_picture_center"][0]
        assert abs(ov_cx - dt_cx) < 0.05, f"Expected minimal horizontal shift, got {ov_cx} -> {dt_cx}"
        print(
            f"[PASS] Same-side Morph anchor ({out_path.name}): "
            f"pic center {zoom_info['overview_picture_center']} -> {zoom_info['detail_picture_center']}, "
            f"pointer={zoom_info['pointer_point']}, occludes={zoom_info['callout_occludes_roi']}"
        )

    s2.notes_slide.notes_text_frame.text = (
        "【核心观点】竖版示意图清晰呈现整机结构，细框精准标出靠近下缘的底部滤芯接口。\n"
        "【衔接语】下面点击翻页，平滑放大到底部接口位置，确认密封圈与锁紧结构。"
    )
    s3.notes_slide.notes_text_frame.text = (
        "【核心观点】放大后完整可见黑色 O 型密封圈、金属螺环与底端快接头，确保贴合无漏水。\n"
        "【衔接语】最后用一组示例耗时数据，对比新旧更换流程的效率差异。"
    )

    # --------------------------------------------------------------------------
    # Slide 4: Single-Source-of-Truth Native Chart & Copy (Illustrative Demo Data)
    # --------------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    set_slide_transition(s4, "fade", duration_ms=650)

    if slide4_mode == "focused_takeaway":
        s4_info = render_before_after_chart_takeaway(
            s4,
            eyebrow="04 · ILLUSTRATIVE DEMO DATA（示例数据）",
            title="新旧滤芯更换流程耗时对比（示例数据）",
            old_label="旧流程（示例）",
            new_label="新流程（示例）",
            old_value=old_minutes,
            new_value=new_minutes,
            unit="分钟",
            series_name="单次更换耗时（分钟）",
            chart_note="单位：分钟（示例数据，纵轴从 0 起步，支持 PowerPoint 原生编辑数据）",
            takeaway_eyebrow="核心结论 · 示例数据",
            takeaway_meta="示例数据 · 图表与结论由同一组输入自动生成",
            reveal_on_click=True,
            reveal_dur_ms=480,
            highlight_color=ORANGE_OUTLINE_HEX,
            theme=CLEAN_AQUA_LIGHT,
        )
        headline = s4_info["summary"]["headline"]
        s4.notes_slide.notes_text_frame.text = (
            f"【核心观点】示例数据显示，单次滤芯更换耗时从 {old_minutes} 分钟降至 {new_minutes} 分钟，{headline}。\n"
            f"【放映节奏】进页先完整呈现 0 基线原生柱状图（{old_minutes} 分钟与 {new_minutes} 分钟）；"
            f"第 1 次点击同时淡入右侧单一结论「{headline}」与连接两柱的差值标注。"
        )
    else:
        # Legacy 3-card insight layout (kept for backward compatibility with original/same-side variants)
        duration_data = {
            "categories": ["单次更换总耗时（分钟）"],
            "series": [
                ("旧流程（示例）", [old_minutes]),
                ("新流程（示例）", [new_minutes]),
            ],
            "old_minutes": old_minutes,
            "new_minutes": new_minutes,
            "saved_minutes": saved_minutes,
            "pct_saved": pct_saved,
        }

        render_executive_chart_insight(
            s4,
            eyebrow="04 · ILLUSTRATIVE DEMO DATA（示例数据）",
            title=f"新旧滤芯更换流程耗时对比：单次节省 {duration_data['saved_minutes']} 分钟（示例数据）",
            categories=duration_data["categories"],
            series_list=duration_data["series"],
            insights=[
                {
                    "kpi": f"节省 {duration_data['saved_minutes']} 分钟",
                    "title": f"耗时降低 {duration_data['pct_saved']}%（示例数据）",
                    "desc": f"示例数据：单次滤芯更换与检漏由旧流程 {duration_data['old_minutes']} 分钟缩短至新流程 {duration_data['new_minutes']} 分钟。",
                },
                {
                    "kpi": f"{duration_data['new_minutes']} 分钟",
                    "title": "新流程快接标准耗时（示例）",
                    "desc": f"底部快接锁环免工具操作，对比旧流程 {duration_data['old_minutes']} 分钟大幅减少拆装与复检步骤。",
                },
                {
                    "kpi": "同源联动",
                    "title": "图表与文案共用同一份数据",
                    "desc": "图表为 PowerPoint 原生柱状图，修改输入参数或右键「编辑数据」均可实时更新。",
                },
            ],
            chart_type="column",
            theme=CLEAN_AQUA_LIGHT,
        )
        s4.notes_slide.notes_text_frame.text = (
            f"【核心观点】示例数据显示，新流程将单次更换耗时从 {old_minutes} 分钟降至 {new_minutes} 分钟，节省 {saved_minutes} 分钟。\n"
            "【交付说明】本页图表与右侧「节省分钟数」文案由同一份数据参数生成，图表支持在 PowerPoint 内直接编辑数据。"
        )

    rep = manifest.validate(prs, strict=True)
    print(f"[PASS] Morph validation ({out_path.name}): {rep['checked_count']} declared pairs verified")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Saved deck (old={old_minutes}m, new={new_minutes}m, saved={saved_minutes}m): {out_path}")
    return out_path


def build_revised_same_side_deck(
    old_minutes: int = 12,
    new_minutes: int = 9,
    out_path: Path = REVISED_PPTX,
) -> Path:
    """Build the revised same-side deck (Slide 2 short title + orange ROI + Slide 3 right-anchored zoom & left O-ring callout)."""
    return build_water_filter_deck(
        old_minutes=old_minutes,
        new_minutes=new_minutes,
        out_path=out_path,
        detail_image_side="right",
        overview_title="找到净水器底部接口",
        roi_color=ORANGE_OUTLINE_HEX,
        pointer_target=ORING_POINTER_TARGET,
    )


def build_focused_takeaway_deck(
    old_minutes: int = 12,
    new_minutes: int = 9,
    out_path: Path = FOCUSED_PPTX,
) -> Path:
    """Build the right-anchored Morph deck with focused single-takeaway click-reveal Slide 4."""
    return build_water_filter_deck(
        old_minutes=old_minutes,
        new_minutes=new_minutes,
        out_path=out_path,
        detail_image_side="right",
        overview_title="找到净水器底部接口",
        roi_color=ORANGE_OUTLINE_HEX,
        pointer_target=ORING_POINTER_TARGET,
        slide4_mode="focused_takeaway",
    )


def verify_data_sync_9_to_10():
    """Verify both 12->9 ('节省 3 分钟（25%）') and regenerated 12->10 ('节省 2 分钟（约 17%）') sync native chart XML & copy."""
    with tempfile.TemporaryDirectory(prefix="water_sync_") as td:
        p9 = Path(td) / "sync_9min.pptx"
        build_focused_takeaway_deck(old_minutes=12, new_minutes=9, out_path=p9)
        s4_9 = Presentation(str(p9)).slides[3]
        txt9 = "\n".join(sh.text_frame.text for sh in s4_9.shapes if sh.has_text_frame and sh.text_frame.text.strip())
        cxml9 = next(sh for sh in s4_9.shapes if sh.has_chart).chart._element.xml
        assert "节省 3 分钟（25%）" in txt9, f"Expected '节省 3 分钟（25%）', got:\n{txt9}"
        assert "-3 分钟" in txt9, f"Expected '-3 分钟' badge, got:\n{txt9}"
        assert "<c:v>12</c:v>" in cxml9 and "<c:v>9</c:v>" in cxml9, "Missing 12/9 in chart XML!"
        assert '<c:min val="0.0"/>' in cxml9, "Missing zero baseline in chart XML!"

        p10 = Path(td) / "sync_10min.pptx"
        build_focused_takeaway_deck(old_minutes=12, new_minutes=10, out_path=p10)
        s4_10 = Presentation(str(p10)).slides[3]
        txt10 = "\n".join(sh.text_frame.text for sh in s4_10.shapes if sh.has_text_frame and sh.text_frame.text.strip())
        cxml10 = next(sh for sh in s4_10.shapes if sh.has_chart).chart._element.xml

        assert "节省 2 分钟（约 17%）" in txt10, f"Expected '节省 2 分钟（约 17%）' in Slide 4 text, got:\n{txt10}"
        assert "-2 分钟" in txt10, f"Expected '-2 分钟' badge, got:\n{txt10}"
        assert "10 分钟" in txt10, f"Expected '10 分钟' in Slide 4 text, got:\n{txt10}"
        assert "节省 3 分钟" not in txt10 and "25%" not in txt10, "Stale 12->9 takeaway still present!"
        assert "<c:v>10</c:v>" in cxml10 and "<c:v>12</c:v>" in cxml10, "Chart XML missing 12/10!"
        assert "<c:v>9</c:v>" not in cxml10, "Stale chart value 9 still present after updating 9->10!"
        assert '<c:min val="0.0"/>' in cxml10, "Missing zero baseline in 12->10 chart XML!"
        print(
            "[PASS] Data-sync verified: "
            "12->9 => '节省 3 分钟（25%）' & '-3 分钟'; "
            "12->10 => '节省 2 分钟（约 17%）' & '-2 分钟' (native XML + zero baseline confirmed)"
        )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--variant", choices=["focused", "revised", "original", "all"], default="focused")
    ap.add_argument("--old-minutes", type=int, default=12)
    ap.add_argument("--new-minutes", type=int, default=9)
    ap.add_argument("--out", type=str, default=None)
    ap.add_argument("--skip-sync-test", action="store_true")
    args = ap.parse_args()

    if args.variant in ("original", "all"):
        orig_out = Path(args.out) if (args.out and args.variant == "original") else DEFAULT_PPTX
        build_water_filter_deck(
            old_minutes=args.old_minutes,
            new_minutes=args.new_minutes,
            out_path=orig_out,
        )
    if args.variant in ("revised", "all"):
        rev_out = Path(args.out) if (args.out and args.variant == "revised") else REVISED_PPTX
        build_revised_same_side_deck(
            old_minutes=args.old_minutes,
            new_minutes=args.new_minutes,
            out_path=rev_out,
        )
    if args.variant in ("focused", "all"):
        foc_out = Path(args.out) if (args.out and args.variant == "focused") else FOCUSED_PPTX
        build_focused_takeaway_deck(
            old_minutes=args.old_minutes,
            new_minutes=args.new_minutes,
            out_path=foc_out,
        )
    if not args.skip_sync_test:
        verify_data_sync_9_to_10()


if __name__ == "__main__":
    main()
