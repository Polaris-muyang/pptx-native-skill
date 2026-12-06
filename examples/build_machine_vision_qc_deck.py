"""
build_machine_vision_qc_deck.py — Repeatable Generator for 《机器视觉质检》 (4-Slide Sample Deck)
================================================================================================
Builds:
  1. 4-slide editable deck under examples/output/machine_vision_qc/
     - Slide 1: Progressive click-by-click flow (取像 -> 定位 -> 判定) via render_step_reveal_flow()
     - Slide 2-3: Overview -> Detail Morph zoom onto PCB surface scratch via render_image_morph_zoom_pair()
     - Slide 4: Native editable PowerPoint chart with clearly labeled illustrative demo data
                via render_executive_chart_insight()
  2. 2-slide portrait aspect-ratio Morph zoom verification deck: portrait_zoom_test.pptx

Usage:
    python examples/build_machine_vision_qc_deck.py
"""

import os
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

from components import (  # noqa: E402
    KEYNOTE_OBSIDIAN,
    render_executive_chart_insight,
    render_image_morph_zoom_pair,
    render_step_reveal_flow,
)
from ooxml_motion_kit import MorphManifest, set_slide_transition  # noqa: E402

OUT_DIR = SKILL_DIR / "examples" / "output" / "machine_vision_qc"
ASSETS_DIR = SKILL_DIR / "examples" / "assets" / "machine_vision_qc"
MAIN_PPTX = OUT_DIR / "机器视觉质检.pptx"
PORTRAIT_PPTX = OUT_DIR / "portrait_zoom_test.pptx"

LANDSCAPE_PCB = ASSETS_DIR / "pcb_landscape.jpg"
PORTRAIT_PCB = ASSETS_DIR / "pcb_portrait.jpg"


def build_main_deck(out_path: Path = MAIN_PPTX) -> Path:
    if not LANDSCAPE_PCB.exists():
        raise FileNotFoundError(f"Missing landscape PCB asset: {LANDSCAPE_PCB}")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    manifest = MorphManifest()

    # --------------------------------------------------------------------------
    # Slide 1: 流程逐步出现（标题即显，单击依次整组出现「取像」「定位」「判定」）
    # --------------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    render_step_reveal_flow(
        s1,
        eyebrow="01 · MACHINE VISION PIPELINE",
        title="机器视觉质检三步核心流程",
        subtitle="高节拍产线在线检测闭环：点击依次展开各工位核心任务",
        steps=[
            {
                "num": "01",
                "icon": "camera",
                "title": "取像",
                "desc": "工业面阵相机配合同轴与环形多角度光源，消除金属反光，稳定采集微米级高清电路板图像。",
                "badge": "OPTICAL CAPTURE · 12MP",
            },
            {
                "num": "02",
                "icon": "target",
                "title": "定位",
                "desc": "基于 Mark 点模板匹配与亚像素边缘对齐，实时校正工件平移与旋转偏差，锁定待检 ROI 区域。",
                "badge": "SUB-PIXEL ALIGNMENT",
            },
            {
                "num": "03",
                "icon": "check",
                "title": "判定",
                "desc": "融合规则测量与深度学习缺陷分割，自动识别表面划痕、虚焊与缺件，输出 OK / NG 实时分拣信号。",
                "badge": "OK / NG DECISION · <15ms",
            },
        ],
        theme=KEYNOTE_OBSIDIAN,
        step_effect="float_in",
        step_dur_ms=480,
    )
    set_slide_transition(s1, "fade", duration_ms=500)
    s1.notes_slide.notes_text_frame.text = (
        "【核心观点】机器视觉质检由「取像 → 定位 → 判定」三步构成闭环。\n"
        "【操作提示】标题默认显示；点击第 1 次出现取像，第 2 次出现定位，第 3 次出现判定，第 4 次翻至电路板全图概览。"
    )

    # --------------------------------------------------------------------------
    # Slides 2–3: 电路板概览 -> 原生 Morph 平滑放大到局部 -> 淡入「表面划痕」标注
    # --------------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    s3 = prs.slides.add_slide(blank)
    set_slide_transition(s2, "fade", duration_ms=600)

    zoom_info = render_image_morph_zoom_pair(
        overview_slide=s2,
        detail_slide=s3,
        image_path=str(LANDSCAPE_PCB),
        roi=(0.78, 0.13, 0.16, 0.25),  # exact diagonal metallic scratch in upper-right quadrant
        overview_eyebrow="02 · FULL-BOARD OVERVIEW",
        overview_title="全板光学取像与重点 ROI 锁定",
        overview_body="一次曝光覆盖整块 PCB 关键器件与走线区域，算法通过定位基准自动圈选右上角可疑反光区域进入高倍复判。",
        overview_bullets=[
            "视野覆盖：全板 16:9 正射高清成像",
            "自动定位：锁定右上角阻焊层异常反光区",
            "下一步：点击平滑放大至细框标注局部",
        ],
        detail_eyebrow="03 · MICRO-DEFECT INSPECTION",
        detail_title="局部平滑放大：阻焊层表面划痕定位",
        callout_title="表面划痕",
        callout_desc="阻焊绿油层出现斜向机械刮擦，局部露铜长度约 4.2 mm，存在后续氧化与相邻走线短路风险，系统直接判定为 NG。",
        callout_meta="CONFIDENCE 99.4%  ·  SEVERITY: CRITICAL",
        roi_pad=0.35,
        morph_dur_ms=1100,
        callout_delay_ms=180,
        theme=KEYNOTE_OBSIDIAN,
        morph_manifest=manifest,
        src_slide_num=2,
        dst_slide_num=3,
    )
    assert not zoom_info["callout_occludes_roi"], "Callout must never occlude zoomed ROI!"

    s2.notes_slide.notes_text_frame.text = (
        "【核心观点】全板取像先建立全局视野，用细框精确锁定待检异常区域。\n"
        "【衔接语】接下来点击翻页，通过平滑放大直击这处右上角异常的微观细节。"
    )
    s3.notes_slide.notes_text_frame.text = (
        "【核心观点】局部放大清晰暴露出阻焊层「表面划痕」及内部露铜风险。\n"
        "【衔接语】了解了单板检测过程，最后我们看一组示例数据，量化产线部署后的整体收益。"
    )

    # --------------------------------------------------------------------------
    # Slide 4: 可编辑原生数据图表（明确标记示例数据）
    # --------------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    set_slide_transition(s4, "fade", duration_ms=650)
    render_executive_chart_insight(
        s4,
        eyebrow="04 · ILLUSTRATIVE DEMO DATA（示例数据）",
        title="视觉质检上线后检出率与节拍对比（示例数据）",
        categories=["表面划痕", "焊点虚焊", "元器件偏移", "字符错印"],
        series_list=[
            ("人工目检检出率 %（示例）", [82, 79, 85, 88]),
            ("视觉质检检出率 %（示例）", [99, 97, 98, 99]),
        ],
        insights=[
            {
                "kpi": "+17 pts",
                "title": "划痕检出显著提升（示例）",
                "desc": "示例数据：细微斜向划痕检出率由 82% 提升至 99%，避免漏检流入下游。",
            },
            {
                "kpi": "24/7",
                "title": "稳定一致性（示例）",
                "desc": "示例数据：消除人工疲劳波动，全天候维持统一判定阈值。",
            },
            {
                "kpi": "原生图表",
                "title": "支持 PowerPoint 编辑数据",
                "desc": "右键图表点击「编辑数据」即可直接替换客户真实产线指标。",
            },
        ],
        chart_type="column",
        theme=KEYNOTE_OBSIDIAN,
    )
    s4.notes_slide.notes_text_frame.text = (
        "【核心观点】以示例数据收束全篇，展示视觉质检在四类典型缺陷上的检出率优势。\n"
        "【交付提示】本页图表为 PowerPoint 原生柱状图，客户可随时右键「编辑数据」替换为真实产线统计值。"
    )

    # Validate all declared Morph pairs before saving
    rep = manifest.validate(prs, strict=True)
    print(f"[PASS] Main deck Morph validation: {rep['checked_count']} declared pairs verified")

    out_dir = out_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Saved 4-slide deck: {out_path}")
    return out_path


def build_portrait_zoom_test(out_path: Path = PORTRAIT_PPTX) -> Path:
    """Verify render_image_morph_zoom_pair() on a tall 9:16 portrait image + variable 4-step flow."""
    if not PORTRAIT_PCB.exists():
        raise FileNotFoundError(f"Missing portrait PCB asset: {PORTRAIT_PCB}")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    manifest = MorphManifest()

    s1 = prs.slides.add_slide(blank)
    s2 = prs.slides.add_slide(blank)
    info = render_image_morph_zoom_pair(
        overview_slide=s1,
        detail_slide=s2,
        image_path=str(PORTRAIT_PCB),
        roi=(0.015, 0.73, 0.15, 0.11),  # exact lower-left diagonal scratch on vertical PCB
        overview_eyebrow="PORTRAIT TEST · 9:16 VERTICAL PCB",
        overview_title="竖图全板概览与左下角 ROI 锁定",
        overview_body="验证 9:16 竖幅图像在双栏概览页保持原始宽高比不裁切，细框精确贴合左下角划痕位置。",
        detail_eyebrow="PORTRAIT TEST · MORPH DETAIL ZOOM",
        detail_title="竖图平滑放大：左下角表面划痕",
        callout_title="表面划痕（竖图复测）",
        callout_desc="竖幅电路板左下角阻焊层出现露铜划痕；放大后落点精确居中于细框内，右侧标注卡片完全不遮挡细节。",
        callout_meta="ASPECT 9:16 VERIFIED  ·  ZERO OCCLUSION",
        roi_pad=0.40,
        morph_dur_ms=1100,
        callout_delay_ms=180,
        theme=KEYNOTE_OBSIDIAN,
        morph_manifest=manifest,
        src_slide_num=1,
        dst_slide_num=2,
    )
    assert not info["callout_occludes_roi"], "Portrait callout occluded ROI!"
    rep = manifest.validate(prs, strict=True)
    print(f"[PASS] Portrait Morph validation: {rep['checked_count']} declared pairs verified")

    # Also verify variable step count (4 steps) on Slide 3 of test deck
    s3 = prs.slides.add_slide(blank)
    res4 = render_step_reveal_flow(
        s3,
        eyebrow="VARIABLE STEP TEST · 4 STEPS",
        title="自定义 4 步骤扩展接口验证",
        steps=[
            {"num": "01", "icon": "camera", "title": "上料取像", "desc": "触发线扫相机高速采图。"},
            {"num": "02", "icon": "target", "title": "基准定位", "desc": "亚像素模板匹配纠偏。"},
            {"num": "03", "icon": "hex", "title": "AI 推理", "desc": "分割定位微米级表面缺陷。"},
            {"num": "04", "icon": "check", "title": "分拣回写", "desc": "联动 PLC 剔除并写入 MES。"},
        ],
        theme=KEYNOTE_OBSIDIAN,
    )
    assert res4["step_count"] == 4

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print(f"Saved portrait & 4-step test deck: {out_path}")
    return out_path


if __name__ == "__main__":
    build_main_deck()
    build_portrait_zoom_test()
