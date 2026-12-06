"""
verify_p0_features.py — Repeatable Verification Suite for P0 Upgrades
=====================================================================
Directly verifies:
  1. P0-2 measure_text_box() vs live Microsoft PowerPoint COM wrapping & BoundHeight:
     - CaseA_MixedLongTitle   (mixed CJK + Latin long title)
     - CaseB_NarrowDenseBody  (3.2" narrow column multi-paragraph dense body)
     - CaseC_RareCJKFallback  (STXingkai -> STKaiti fallback for rare CJK '祇')
     - CaseD_WidthOverflow48pt (0.45" wide box with 48pt '中' -> width_overflow=True)
     - CaseE_SmallText6pt     (6pt caption -> accurate ~0.11-0.14" height, no false overflow)
  2. P0-3 set_radial_gradient_fill() + set_soft_edge() + set_shape_shadow() coexistence
     + add_radial_glow() Morph pair + ISO XSD validate.py.
  3. P0-4 validate_morph_pairs() / MorphManifest 6-case suite:
     - valid pair, typo, duplicate same-slide name, incompatible object types (shape vs picture),
       undeclared adjacent pair, and undeclared single-sided deliberate exit.

Usage:
    python tests/verify_p0_features.py
"""

import subprocess
import sys
import tempfile
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SKILL_DIR / "scripts"))

import ooxml_visual_kit as vk
from ooxml_motion_kit import (
    MorphManifest,
    set_slide_transition,
    tag_morph_pair,
    validate_morph_pairs,
)


def verify_p0_2_and_3(out_dir: Path):
    out_pptx = out_dir / "verify_p0_2_3.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)

    cases = [
        (
            "CaseA_MixedLongTitle",
            0.6, 0.5, 6.2, 1.3, 1.22, 0.0, 0.0,
            [[{
                "text": "AI 时代下的 Generative Creativity：重新定义 2026 年的 Design Workflow 与人类审美边界",
                "ea_font": "Noto Sans SC Bold", "latin_font": "Segoe UI",
                "size_pt": 28, "bold": True, "color": "1E293B",
            }]],
        ),
        (
            "CaseB_NarrowDenseBody",
            0.6, 2.5, 3.2, 2.2, 1.38, 0.0, 8.0,
            [
                [{
                    "text": "在极窄栏宽（3.2 英寸）下，中英文混排正文包含 API、PowerPoint COM、1920x1080 等连续字符，容易因为行宽估算偏差导致底部裁切。",
                    "ea_font": "Microsoft YaHei", "latin_font": "Segoe UI",
                    "size_pt": 14, "color": "334155",
                }],
                [{
                    "text": "通过 measure_text_box() 提前计算预计行数与所需高度，生成器可在落笔前自动加高文本框或微调栏宽。",
                    "ea_font": "Microsoft YaHei", "latin_font": "Segoe UI",
                    "size_pt": 14, "color": "334155",
                }],
            ],
        ),
        (
            "CaseC_RareCJKFallback",
            4.5, 2.5, 4.6, 1.5, 1.30, 0.0, 0.0,
            [[{
                "text": "生僻字回退测试：祇园精舍荼蘼香，郁垒门神守岁寒（Fallback 字体真实宽度测量）",
                "ea_font": "STXingkai", "latin_font": "Segoe UI",
                "size_pt": 22, "color": "0F172A", "auto_fallback": True, "fallback_category": "calligraphy",
            }]],
        ),
        (
            "CaseD_WidthOverflow48pt",
            4.5, 4.5, 0.45, 1.2, 1.20, 0.0, 0.0,
            [[{
                "text": "中",
                "ea_font": "Microsoft YaHei", "latin_font": "Segoe UI",
                "size_pt": 48, "bold": True, "color": "DC2626",
            }]],
        ),
        (
            "CaseE_SmallText6pt",
            6.0, 4.5, 3.0, 0.20, 1.20, 0.0, 0.0,
            [[{
                "text": "Footnote 6pt sample text 小字号注释测试",
                "ea_font": "Microsoft YaHei", "latin_font": "Segoe UI",
                "size_pt": 6, "color": "475569",
            }]],
        ),
    ]

    measured = {}
    for name, x, y, w, h, ls, sb, sa, paras in cases:
        m = vk.measure_text_box(paras, w=w, h=h, line_spacing=ls, space_before_pt=sb, space_after_pt=sa)
        measured[name] = m
        vk.add_styled_textbox(
            s1, x, y, w, max(h, m["required_height_in"]), paras,
            line_spacing=ls, space_before_pt=sb, space_after_pt=sa, name=name,
        )

    # Assertions for new width-overflow & 6pt regression cases
    assert measured["CaseD_WidthOverflow48pt"]["width_overflow"] is True, (
        f"Expected width_overflow=True for 48pt '中' in 0.45in box, got {measured['CaseD_WidthOverflow48pt']}"
    )
    assert measured["CaseD_WidthOverflow48pt"]["overflow"] is True
    assert measured["CaseE_SmallText6pt"]["overflow"] is False, (
        f"Expected overflow=False for 6pt text in 0.20in box, got {measured['CaseE_SmallText6pt']}"
    )
    assert measured["CaseE_SmallText6pt"]["required_height_in"] < 0.16, (
        f"6pt required_height_in too large: {measured['CaseE_SmallText6pt']['required_height_in']}"
    )

    # P0-3 coexistence: set_soft_edge + set_shape_shadow on same shape
    coexist = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.8), Inches(1.2), Inches(2.4), Inches(2.4))
    coexist.name = "Coexist_SoftEdge_Shadow"
    vk.set_radial_gradient_fill(coexist, [(0, "FDE68A", 95), (60, "F59E0B", 55), (100, "F59E0B", 0)])
    vk.set_line_style(coexist, None)
    vk.set_soft_edge(coexist, 16.0)
    vk.set_shape_shadow(coexist, blur_pt=12.0, dist_pt=6.0, color="0F172A", alpha_pct=45.0)
    effLst = coexist._element.spPr.find(f"{{{vk.A_NS}}}effectLst")
    eff_tags = [eff.tag.split("}")[-1] for eff in effLst]
    assert eff_tags == ["outerShdw", "softEdge"], f"Expected ['outerShdw', 'softEdge'], got {eff_tags}"
    print("[PASS P0-3] Coexist effectLst children:", eff_tags)

    # Radial glow Morph pair
    s2 = prs.slides.add_slide(blank)
    g1 = vk.add_radial_glow(s1, cx=10.8, cy=5.4, diameter=1.4, core_hex="BAE6FD", edge_hex="38BDF8", alpha_core=55.0)
    tag_morph_pair(g1, "TestGlow")
    g2 = vk.add_radial_glow(s2, cx=6.66, cy=3.75, diameter=2.6, core_hex="FDE68A", edge_hex="F59E0B", alpha_core=55.0)
    tag_morph_pair(g2, "TestGlow")
    set_slide_transition(s2, "morph", duration_ms=1000)
    MorphManifest().declare(1, 2, "TestGlow").validate(prs, strict=True)

    prs.save(str(out_pptx))

    # Validate ISO OOXML
    val = subprocess.run(
        [sys.executable, str(SKILL_DIR / "scripts" / "office" / "validate.py"), str(out_pptx)],
        capture_output=True, text=True, check=True,
    )
    assert "PASSED" in val.stdout
    print("[PASS P0-3] validate.py PASSED")

    # Compare against live Microsoft PowerPoint COM wrapping & BoundHeight
    from office.powerpoint import run_powerpoint

    ps = r'''
      $s = $prs.Slides.Item(1)
      foreach ($sh in $s.Shapes) {
        if ($sh.Name -like "Case*") {
          $tr = $sh.TextFrame.TextRange
          $lc = $tr.Lines().Count
          $bh = [Math]::Round($tr.BoundHeight / 72.0, 3)
          $bw = [Math]::Round($tr.BoundWidth / 72.0, 3)
          Write-Output ("COM|" + $sh.Name + "|lines=" + $lc + "|height_in=" + $bh + "|width_in=" + $bw)
        }
      }
    '''
    output = run_powerpoint(out_pptx, ps)
    com_map = {}
    for line in output.splitlines():
        if line.startswith("COM|"):
            parts = line.split("|")
            com_map[parts[1]] = dict(kv.split("=") for kv in parts[2:])

    print("\n--- P0-2 Measurement vs PowerPoint COM Actual ---")
    for name, m in measured.items():
        cm = com_map.get(name, {})
        print(f"  {name}:")
        print(
            f"    measure_text_box -> lines={m['line_count']}, req_h={m['required_height_in']}in, "
            f"max_w={m['max_line_width_in']}in/{m['available_width_in']}in, "
            f"w_ovf={m['width_overflow']}, h_ovf={m['height_overflow']}, overflow={m['overflow']}"
        )
        print(
            f"    PowerPoint COM   -> lines={cm.get('lines')}, actual_h={cm.get('height_in')}in, "
            f"actual_w={cm.get('width_in')}in"
        )
        assert int(cm["lines"]) == m["line_count"], f"{name}: line_count mismatch ({m['line_count']} vs {cm['lines']})"


def verify_p0_4_morph(out_dir: Path):
    print("\n--- P0-4 Morph Validation Suite (6 cases) ---")

    def make_base():
        prs = Presentation()
        blank = prs.slide_layouts[6]
        return prs, prs.slides.add_slide(blank), prs.slides.add_slide(blank)

    picture = out_dir / "morph-picture.png"
    Image.new("RGB", (64, 64), (56, 189, 248)).save(picture)

    # 1. Valid declared pair (shape <-> shape)
    prs, s1, s2 = make_base()
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1), Inches(1), Inches(1), Inches(1)), "LumenOrb")
    tag_morph_pair(s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4), Inches(2), Inches(2), Inches(2)), "LumenOrb")
    set_slide_transition(s2, "morph")
    r1 = MorphManifest().declare(1, 2, "LumenOrb").validate(prs, strict=True)
    assert r1["ok"] and r1["checked_count"] == 1
    print("  [PASS 1] Valid shape<->shape pair")

    # 2. Misspelled declared pair
    prs, s1, s2 = make_base()
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1), Inches(1), Inches(1), Inches(1)), "LumenOrb")
    tag_morph_pair(s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(4), Inches(2), Inches(2), Inches(2)), "LumenOrbb")
    set_slide_transition(s2, "morph")
    try:
        validate_morph_pairs(prs, [(1, 2, "LumenOrb")], strict=True)
        raise AssertionError("Should fail on typo")
    except ValueError as e:
        assert "missing on destination slide 2" in str(e)
        print("  [PASS 2] Misspelled pair caught")

    # 3. Duplicate same-slide name
    prs, s1, s2 = make_base()
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1), Inches(1), Inches(1), Inches(1)), "LumenOrb")
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(2), Inches(1), Inches(1), Inches(1)), "LumenOrb")
    tag_morph_pair(s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(4), Inches(2), Inches(2), Inches(2)), "LumenOrb")
    set_slide_transition(s2, "morph")
    try:
        validate_morph_pairs(prs, [(1, 2, "LumenOrb")], strict=True)
        raise AssertionError("Should fail on duplicate")
    except ValueError as e:
        assert "duplicate" in str(e)
        print("  [PASS 3] Same-slide duplicate caught")

    # 4. Incompatible object types: rectangle (<p:sp>) vs picture (<p:pic>)
    prs, s1, s2 = make_base()
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(1), Inches(1)), "Hero")
    tag_morph_pair(s2.shapes.add_picture(str(picture), Inches(4), Inches(2), Inches(2), Inches(2)), "Hero")
    set_slide_transition(s2, "morph")
    try:
        validate_morph_pairs(prs, [(1, 2, "Hero")], strict=True)
        raise AssertionError("Should fail on rectangle vs picture")
    except ValueError as e:
        assert "incompatible Morph object types" in str(e) and "src=shape, dst=picture" in str(e)
        print("  [PASS 4] Incompatible shape<->picture pair caught")

    # 5 & 6. Undeclared adjacent pair vs undeclared single-sided exit
    prs, s1, s2 = make_base()
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1), Inches(1), Inches(1), Inches(1)), "LumenOrb")
    tag_morph_pair(s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(4), Inches(2), Inches(2), Inches(2)), "LumenOrb")
    # Undeclared object present on BOTH adjacent slides -> undeclared_adjacent_pairs (NOT single_sided!)
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(3), Inches(1), Inches(1)), "SharedBg")
    tag_morph_pair(s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2), Inches(3), Inches(1), Inches(1)), "SharedBg")
    # Truly single-sided object present only on Slide 1 -> undeclared_single_sided
    tag_morph_pair(s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3), Inches(1), Inches(1), Inches(1)), "TempBadge")
    set_slide_transition(s2, "morph")
    r5 = validate_morph_pairs(prs, [(1, 2, "LumenOrb")], strict=True)
    assert r5["ok"]
    assert (1, 2, "!!SharedBg") in r5["undeclared_adjacent_pairs"]
    assert (1, "!!SharedBg") not in r5["undeclared_single_sided"]
    assert (2, "!!SharedBg") not in r5["undeclared_single_sided"]
    assert r5["undeclared_single_sided"] == [(1, "!!TempBadge")]
    print("  [PASS 5] Undeclared adjacent pair separated:", r5["undeclared_adjacent_pairs"])
    print("  [PASS 6] Undeclared single-sided exit allowed:", r5["undeclared_single_sided"])


def main():
    with tempfile.TemporaryDirectory(prefix="pptx_p0_verify_") as td:
        verify_p0_2_and_3(Path(td))
        verify_p0_4_morph(Path(td))
    print("\nALL P0 VERIFICATIONS PASSED!")


if __name__ == "__main__":
    main()
