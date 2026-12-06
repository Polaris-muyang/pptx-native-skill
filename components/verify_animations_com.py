"""
verify_animations_com.py — Real Microsoft PowerPoint COM Animation & Trigger Auditor
====================================================================================
Opens a .pptx in real Microsoft PowerPoint via Windows PowerShell COM and reads back
PowerPoint's own live parsed object model:
  - Slide.TimeLine.MainSequence (EffectType, Exit, Shape.Name, TriggerType, Duration)
  - Slide.TimeLine.InteractiveSequences (TriggerShape.Name, Shape.Name, EffectType, Exit)
  - Slide.SlideShowTransition.EntryEffect (Morph=3954, Fade=3849, etc.) & Duration

The report records what PowerPoint loaded in its object model. Inspect Slide
Show to check the appearance and timing of motion.
"""

import json
import sys
from pathlib import Path
from typing import Any, Dict

_SCRIPTS_DIR = str(Path(__file__).resolve().parents[1] / "scripts")
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from office.powerpoint import run_powerpoint

_PS_AUDIT = r"""
    $slidesOut = @()

    for ($si = 1; $si -le $prs.Slides.Count; $si++) {
        $s = $prs.Slides.Item($si)
        $mainEffs = @()
        $ms = $s.TimeLine.MainSequence
        for ($ei = 1; $ei -le $ms.Count; $ei++) {
            $ef = $ms.Item($ei)
            $shName = ""
            try { $shName = [string]$ef.Shape.Name } catch {}
            $mainEffs += [ordered]@{
                index = $ei
                shape = $shName
                effect_type = [int]$ef.EffectType
                is_exit = ([int]$ef.Exit -ne 0)
                trigger_type = [int]$ef.Timing.TriggerType
                duration_s = [Math]::Round([double]$ef.Timing.Duration, 3)
            }
        }

        $interSeqs = @()
        $iseqs = $s.TimeLine.InteractiveSequences
        for ($qi = 1; $qi -le $iseqs.Count; $qi++) {
            $q = $iseqs.Item($qi)
            $qEffs = @()
            for ($ei = 1; $ei -le $q.Count; $ei++) {
                $ef = $q.Item($ei)
                $shName = ""
                $trigName = ""
                try { $shName = [string]$ef.Shape.Name } catch {}
                try { $trigName = [string]$ef.Timing.TriggerShape.Name } catch {}
                $qEffs += [ordered]@{
                    index = $ei
                    trigger_shape = $trigName
                    target_shape = $shName
                    effect_type = [int]$ef.EffectType
                    is_exit = ([int]$ef.Exit -ne 0)
                    trigger_type = [int]$ef.Timing.TriggerType
                    duration_s = [Math]::Round([double]$ef.Timing.Duration, 3)
                }
            }
            $interSeqs += [ordered]@{
                seq_index = $qi
                count = $q.Count
                effects = $qEffs
            }
        }

        $slidesOut += [ordered]@{
            slide_index = $si
            shape_count = $s.Shapes.Count
            transition_effect = [int]$s.SlideShowTransition.EntryEffect
            transition_duration_s = [Math]::Round([double]$s.SlideShowTransition.Duration, 3)
            main_seq_count = $ms.Count
            main_effects = $mainEffs
            interactive_seq_count = $iseqs.Count
            interactive_sequences = $interSeqs
        }
    }

    $result = [ordered]@{
        pptx = [string]$cfg.source_path
        powerpoint_version = [string]$ppt.Version
        powerpoint_build = [string]$ppt.Build
        slide_count = $prs.Slides.Count
        slides = $slidesOut
    }
    $result | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $cfg.report_path -Encoding UTF8
"""


def audit_animations_in_powerpoint(pptx_path: str) -> Dict[str, Any]:
    result = run_powerpoint(pptx_path, _PS_AUDIT)
    if not isinstance(result, dict):
        raise RuntimeError("PowerPoint did not return an animation audit")
    return result


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python verify_animations_com.py <deck.pptx>")
        sys.exit(1)
    rep = audit_animations_in_powerpoint(sys.argv[1])
    print(json.dumps(rep, ensure_ascii=False, indent=2))
