"""Run PowerPoint COM work against a private copy of a presentation."""

import json
import os
import shutil
import subprocess
import tempfile
from pathlib import Path


_SESSION = r"""
param([string]$ConfigPath)
$ErrorActionPreference = 'Stop'
$cfg = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
$ppt = $null
$prs = $null
$quittingProcesses = $null
$hadPpt = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $prs = $ppt.Presentations.Open([string]$cfg.pptx_path, [int]$cfg.read_only, 0, [int]$cfg.with_window)
    if ([int]$cfg.with_window -eq -1) {
        try { $ppt.WindowState = 2 } catch {}
    }
    # Keep temporary slide and shape references local to the action.
    & {
        try {
            __ACTION__
        }
        finally {
            if (-not $hadPpt) {
                foreach ($variable in (Get-Variable -Scope Local)) {
                    $value = $variable.Value
                    if ($null -ne $value -and [Runtime.InteropServices.Marshal]::IsComObject($value) -and
                        -not [object]::ReferenceEquals($value, $prs) -and
                        -not [object]::ReferenceEquals($value, $ppt)) {
                        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value) } catch {}
                    }
                }
            }
        }
    }
}
finally {
    try {
        if ($null -ne $prs) {
            try { $prs.Close() } finally {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($prs)
            }
        }
    }
    finally {
        if ($null -ne $ppt) {
            try {
                if ((-not $hadPpt) -and ($ppt.Presentations.Count -eq 0)) {
                    $quittingProcesses = Get-Process POWERPNT -ErrorAction SilentlyContinue
                    $ppt.Quit()
                }
            } finally {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)
            }
        }
        if ($null -ne $quittingProcesses) {
            [GC]::Collect()
            foreach ($process in $quittingProcesses) {
                try { [void]$process.WaitForExit(4000) } catch {}
            }
        }
    }
}
"""


def run_powerpoint(presentation, action, *, setup="", edit=False, with_window=False, **options):
    if os.name != "nt":
        raise RuntimeError("PowerPoint COM requires Windows and desktop PowerPoint")
    powershell = shutil.which("powershell.exe")
    if not powershell:
        raise RuntimeError("Windows PowerShell was not found")
    source = Path(presentation).resolve(strict=True)
    before = source.stat() if edit else None
    with tempfile.TemporaryDirectory(
        prefix="pptx-com-", dir=source.parent if edit else None
    ) as directory:
        scratch = Path(directory)
        copy = scratch / ("input" + source.suffix)
        shutil.copyfile(source, copy)
        script = scratch / "office.ps1"
        script.write_text(_SESSION.replace("__ACTION__", setup + "\n" + action), encoding="utf-8-sig")
        config = scratch / "config.json"
        report = scratch / "report.json"
        config.write_text(
            json.dumps({
                **options,
                "pptx_path": str(copy),
                "source_path": str(source),
                "report_path": str(report),
                "read_only": 0 if edit else -1,
                "with_window": -1 if with_window else 0,
            }),
            encoding="utf-8",
        )
        try:
            run = subprocess.run(
                [powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                 "-File", str(script), str(config)],
                capture_output=True,
                timeout=180,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError("PowerPoint COM did not finish within 180 seconds") from exc
        if run.returncode:
            detail = (run.stderr or run.stdout).decode(errors="replace").strip()
            raise RuntimeError(f"PowerPoint COM failed (exit {run.returncode}): {detail}")
        if edit:
            after = source.stat()
            if (after.st_size, after.st_mtime_ns, after.st_ino) != (
                before.st_size, before.st_mtime_ns, before.st_ino
            ):
                raise RuntimeError(f"{source} changed during the PowerPoint operation")
            os.replace(copy, source)
        if report.is_file():
            return json.loads(report.read_text(encoding="utf-8-sig"))
        return run.stdout.decode(errors="replace")
