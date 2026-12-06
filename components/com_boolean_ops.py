"""
com_boolean_ops.py — Native PowerPoint COM Boolean Shape Operations (MergeShapes)
=================================================================================
Executes genuine PowerPoint MergeShapes (Union / Combine / Intersect / Subtract /
Fragment) on named shapes inside a generated .pptx file via built-in Windows
PowerShell COM automation (zero extra Python dependencies like pywin32 required),
producing 100% native editable <a:custGeom> vector shapes for any font, digit,
CJK/Latin text, or polygon.
"""

import os
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List

from pptx import Presentation
from pptx.oxml.ns import qn

# Office MsoMergeCmd enum constants
MSO_MERGE_UNION = 1
MSO_MERGE_COMBINE = 2      # XOR (组合): overlapping region becomes hollow cutout
MSO_MERGE_INTERSECT = 3    # 相交
MSO_MERGE_SUBTRACT = 4     # 剪除
MSO_MERGE_FRAGMENT = 5     # 拆分

_SCRIPTS_DIR = str(Path(__file__).resolve().parents[1] / "scripts")
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from office.powerpoint import run_powerpoint
from ooxml_visual_kit import place_shape_zorder, set_gradient_fill, set_line_style

_PS_HELPERS = r"""
function HexToBgr([string]$hex) {
    $h = $hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0,2), 16)
    $g = [Convert]::ToInt32($h.Substring(2,2), 16)
    $b = [Convert]::ToInt32($h.Substring(4,2), 16)
    return ($r + ($g * 256) + ($b * 65536))
}

function FindShape($slide, [string]$name) {
    for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
        $sh = $slide.Shapes.Item($i)
        if ($sh.Name -eq $name) { return $sh }
    }
    return $null
}

function SnapshotNames($slide) {
    $set = @{}
    for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
        $set[$slide.Shapes.Item($i).Name] = $true
    }
    return $set
}

function MoveAboveBg($slide, $shape, [string]$bgName) {
    $shape.ZOrder(1) # msoSendToBack
    if ($bgName) {
        $bg = FindShape $slide $bgName
        if ($null -ne $bg) { $bg.ZOrder(1) }
    }
}

"""

_PS_SCRIPT = r"""
    $slideW = [double]$prs.PageSetup.SlideWidth
    $slideH = [double]$prs.PageSetup.SlideHeight

    foreach ($spec in $cfg.ops) {
        $slideIdx = [int]$spec.slide_index
        $slide = $prs.Slides.Item($slideIdx)
        try { $prs.Windows.Item(1).View.GotoSlide($slideIdx) } catch {}
        $opType = [string]$spec.op

        if ($opType -eq 'giant_number_fragment') {
            $rectName = [string]$spec.rect_name
            $textName = [string]$spec.text_name
            $bgName = [string]$spec.bg_name

            $rectSh = FindShape $slide $rectName
            $textSh = FindShape $slide $textName
            if ($null -eq $rectSh -or $null -eq $textSh) {
                throw "Slide $($spec.slide_index): missing '$rectName' or '$textName'"
            }
            $rectRight = [double]$rectSh.Left + [double]$rectSh.Width

            $before = SnapshotNames $slide
            $before.Remove($rectName)
            $before.Remove($textName)

            $range = $slide.Shapes.Range(@($rectName, $textName))
            $range.MergeShapes(5, $rectSh) # msoMergeFragment = 5

            $fragments = @()
            for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
                $sh = $slide.Shapes.Item($i)
                if (-not $before.ContainsKey($sh.Name)) {
                    $fragments += $sh
                }
            }

            if ($fragments.Count -gt 0) {
                $leftMask = $null
                $bestArea = -1.0
                foreach ($f in $fragments) {
                    if ([double]$f.Left -le 18.0) {
                        $area = [double]$f.Width * [double]$f.Height
                        if ($area -gt $bestArea) {
                            $bestArea = $area
                            $leftMask = $f
                        }
                    }
                }

                $leftRgb = HexToBgr $spec.left_color
                $leftTrans = [single]$spec.left_transparency
                $numRgb = HexToBgr $spec.num_color
                $numTrans = [single]$spec.num_transparency

                $toDelete = @()
                $keptNum = @()

                foreach ($f in $fragments) {
                    if ($null -ne $leftMask -and $f.Name -eq $leftMask.Name) { continue }
                    $fLeft = [double]$f.Left
                    $fRight = $fLeft + [double]$f.Width
                    $fTop = [double]$f.Top
                    $fBot = $fTop + [double]$f.Height

                    $isRightSliver = (
                        ([Math]::Abs($fRight - $rectRight) -le 6.0) -and
                        ($fLeft -gt 18.0) -and
                        ($fTop -ge -3.0) -and
                        ($fBot -le ($slideH + 3.0)) -and
                        ($fRight -lt ($slideW - 20.0))
                    )
                    if ($isRightSliver) {
                        $toDelete += $f
                    } else {
                        $keptNum += $f
                    }
                }

                foreach ($d in $toDelete) { $d.Delete() }

                $idx = 1
                foreach ($nf in $keptNum) {
                    $nf.Name = "SplitDigitPart_$idx"
                    $nf.Fill.Solid()
                    $nf.Fill.ForeColor.RGB = $numRgb
                    $nf.Fill.Transparency = $numTrans
                    $nf.Line.Visible = 0
                    MoveAboveBg $slide $nf $bgName
                    $idx++
                }

                if ($null -ne $leftMask) {
                    $leftMask.Name = 'SplitLeftMask'
                    $leftMask.Fill.Solid()
                    $leftMask.Fill.ForeColor.RGB = $leftRgb
                    $leftMask.Fill.Transparency = $leftTrans
                    $leftMask.Line.Visible = 0
                    MoveAboveBg $slide $leftMask $bgName
                }
            }
        }
        elseif ($opType -eq 'diagonal_combine_cutout') {
            $baseName = [string]$spec.base_name
            $textName = [string]$spec.text_name
            $bgName = [string]$spec.bg_name

            $baseSh = FindShape $slide $baseName
            $textSh = FindShape $slide $textName
            if ($null -eq $baseSh -or $null -eq $textSh) {
                throw "Slide $($spec.slide_index): missing '$baseName' or '$textName'"
            }

            $before = SnapshotNames $slide
            $before.Remove($baseName)
            $before.Remove($textName)

            $range = $slide.Shapes.Range(@($baseName, $textName))
            $range.MergeShapes(2, $baseSh) # msoMergeCombine = 2 (XOR)

            $fillRgb = HexToBgr $spec.fill_color
            $trans = [single]$spec.transparency

            for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
                $sh = $slide.Shapes.Item($i)
                if (-not $before.ContainsKey($sh.Name)) {
                    $sh.Name = 'DiagCombinedCutout'
                    $sh.Fill.Solid()
                    $sh.Fill.ForeColor.RGB = $fillRgb
                    $sh.Fill.Transparency = $trans
                    $sh.Line.Visible = 0
                    MoveAboveBg $slide $sh $bgName
                }
            }
        }
        elseif ($opType -eq 'gradient_mask_knockout') {
            $maskName = [string]$spec.mask_name
            $textName = [string]$spec.text_name
            $maskSh = FindShape $slide $maskName
            $textSh = FindShape $slide $textName
            $bg = FindShape $slide ([string]$spec.bg_name)
            if ($null -eq $maskSh -or $null -eq $textSh -or $null -eq $bg) {
                throw "Slide $slideIdx requires the knockout mask, text and background"
            }
            $resultName = [string]$spec.result_name
            if (-not $resultName) { $resultName = 'GradientKnockoutMask' }
            $before = SnapshotNames $slide
            $before.Remove($maskName)
            $before.Remove($textName)
            if ($before.ContainsKey($resultName)) { throw "Slide $slideIdx already has '$resultName'" }

            $range = $slide.Shapes.Range(@($maskName, $textName))
            $range.MergeShapes(4, $maskSh) # msoMergeSubtract
            $merged = $null
            for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
                $shape = $slide.Shapes.Item($i)
                if (-not $before.ContainsKey($shape.Name)) {
                    if ($null -ne $merged) { throw "Slide $slideIdx produced multiple knockout shapes" }
                    $merged = $shape
                }
            }
            if ($null -eq $merged) { throw "Slide $slideIdx produced no knockout shape" }
            $merged.Name = $resultName
            $merged.Line.Visible = 0
            $merged.ZOrder(1) # msoSendToBack
            for ($i = 0; $i -lt $slide.Shapes.Count -and $merged.ZOrderPosition -lt $bg.ZOrderPosition; $i++) {
                $merged.ZOrder(2) # msoBringForward
            }
        }
        elseif ($opType -eq 'merge') {
            $names = @($spec.shape_names)
            $modeMap = @{ union = 1; combine = 2; intersect = 3; subtract = 4; fragment = 5 }
            $modeVal = $modeMap[([string]$spec.mode).ToLower()]
            if ($null -eq $modeVal) { throw "Unknown MergeShapes mode: $($spec.mode)" }
            $primary = FindShape $slide $names[0]
            $before = SnapshotNames $slide
            foreach ($n in $names) { $before.Remove($n) }
            $range = $slide.Shapes.Range($names)
            $range.MergeShapes($modeVal, $primary)
            if ($spec.bg_name) {
                for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
                    $sh = $slide.Shapes.Item($i)
                    if (-not $before.ContainsKey($sh.Name)) {
                        MoveAboveBg $slide $sh ([string]$spec.bg_name)
                    }
                }
            }
        }
        else { throw "Unknown MergeShapes operation: $opType" }
    }

    $prs.Save()
"""


def apply_boolean_ops(pptx_path: str, ops: List[Dict[str, Any]]) -> None:
    """Apply PowerPoint MergeShapes to a staged copy, then replace the input."""
    if not ops:
        return
    knockouts = [op for op in ops if op["op"] == "gradient_mask_knockout"]
    if not knockouts:
        run_powerpoint(pptx_path, _PS_SCRIPT, setup=_PS_HELPERS, edit=True, with_window=True, ops=ops)
        return

    source = Path(pptx_path).resolve(strict=True)
    before = source.stat()
    with tempfile.TemporaryDirectory(prefix=".pptx-knockout-", dir=source.parent) as work:
        staged = Path(work) / source.name
        shutil.copyfile(source, staged)
        run_powerpoint(staged, _PS_SCRIPT, setup=_PS_HELPERS, edit=True, with_window=True, ops=ops)
        prs = Presentation(staged)
        for spec in knockouts:
            slide = prs.slides[spec["slide_index"] - 1]
            shapes = {shape.name: shape for shape in slide.shapes}
            result_name = spec.get("result_name") or "GradientKnockoutMask"
            result = shapes[result_name]
            geometry = result._element.spPr.find(qn("a:custGeom"))
            if geometry is None or len(list(geometry.iter(qn("a:moveTo")))) < 2:
                raise RuntimeError(f"Slide {spec['slide_index']} has no native knockout geometry")
            set_gradient_fill(result, spec["gradient_stops"], spec["gradient_angle_deg"])
            set_line_style(result, None)
            # PowerPoint can otherwise draw the COM result's inherited accent outline.
            properties = result._element.spPr
            line = properties.find(qn("a:ln"))
            properties.find(qn("a:gradFill")).addnext(line)
            for path in geometry.iter(qn("a:path")):
                path.set("stroke", "0")
            style = result._element.find(qn("p:style"))
            if style is not None:
                result._element.remove(style)
            place_shape_zorder(result, shapes[spec["bg_name"]], position="in_front")
        prs.save(staged)
        after = source.stat()
        if (before.st_ino, before.st_mtime_ns, before.st_size) != (after.st_ino, after.st_mtime_ns, after.st_size):
            raise RuntimeError(f"{source} changed during the knockout operation")
        os.replace(staged, source)
