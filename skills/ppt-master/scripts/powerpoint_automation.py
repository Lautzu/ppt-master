#!/usr/bin/env python3
"""
PPT Master - PowerPoint Automation Helper

Run a Windows PowerShell script that drives the installed PowerPoint
application through COM. Shared by the scripts that hand a finished PPTX to
PowerPoint itself: native video export and slide rendering.

A script is composed as ``PS_PRELUDE``, then ``try {`` + ``PS_ATTACH`` + the
job body + ``} catch { ... } finally {`` + ``PS_RELEASE`` + ``}``. The body
assigns ``$presentation`` when it opens one.

Usage:
    from powerpoint_automation import PS_ATTACH, PS_PRELUDE, PS_RELEASE, run_powershell

Examples:
    run_powershell(SCRIPT, env=os.environ.copy(), timeout=60)

Dependencies:
    None (only uses standard library); Windows PowerShell at run time
"""

from __future__ import annotations

import base64
import shutil
import subprocess
import sys


PS_PRELUDE = r"""
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
$powerPoint = $null
$presentation = $null
$ownsApplication = $false
$ownedProcesses = @()
"""

# Attach to the user's running PowerPoint, or start one this script owns.
PS_ATTACH = r"""
    $existingIds = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id)
    try {
        $powerPoint = [Runtime.InteropServices.Marshal]::GetActiveObject(
            "PowerPoint.Application"
        )
    }
    catch {
        $powerPoint = New-Object -ComObject PowerPoint.Application
        $ownsApplication = $true
        $ownedProcesses = @(
            Get-Process POWERPNT -ErrorAction SilentlyContinue |
                Where-Object { $existingIds -notcontains $_.Id }
        )
    }

    $version = [version]$powerPoint.Version
    if ($version.Major -lt 16) {
        throw "PowerPoint $version is older than the supported Office 2016 baseline."
    }
"""

# A windowless PowerPoint can stay alive after Quit(); its COM proxies then
# block finalization and PowerShell never exits. Stop only the copy this
# script started, before releasing the proxies; the user's own PowerPoint is
# never quit or stopped.
PS_RELEASE = r"""
    if ($null -ne $presentation) {
        try { $presentation.Close() } catch {}
    }
    if ($ownsApplication -and $null -ne $powerPoint) {
        try { $powerPoint.Quit() } catch {}
    }
    foreach ($process in $ownedProcesses) {
        try {
            if (-not $process.WaitForExit(5000)) {
                $process.Kill()
                [void]$process.WaitForExit(5000)
            }
        }
        catch {}
    }
    foreach ($comObject in @($presentation, $powerPoint)) {
        if ($null -ne $comObject) {
            try {
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject(
                    $comObject
                )
            }
            catch {}
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
"""


def find_powershell() -> str | None:
    """Return the local Windows PowerShell executable."""
    return shutil.which("powershell.exe") or shutil.which("powershell")


def run_powershell(script: str, *, env: dict[str, str], timeout: int) -> int:
    """Run an encoded PowerShell automation script and return its exit code."""
    executable = find_powershell()
    if executable is None:
        print(
            "PowerPoint automation requires Windows PowerShell. "
            "Install or restore powershell.exe, then retry.",
            file=sys.stderr,
        )
        return 1

    encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    try:
        completed = subprocess.run(
            [
                executable,
                "-NoLogo",
                "-NoProfile",
                "-NonInteractive",
                "-STA",
                "-OutputFormat",
                "Text",
                "-EncodedCommand",
                encoded,
            ],
            check=False,
            env=env,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        print(
            "PowerPoint automation exceeded the command timeout. "
            "Close any PowerPoint dialog and retry.",
            file=sys.stderr,
        )
        return 1
    return completed.returncode


if __name__ == "__main__" and any(arg in {"-h", "--help", "help"} for arg in sys.argv[1:]):
    print(__doc__)
    raise SystemExit(0)

if __name__ == "__main__":
    print("Use via powerpoint_video.py or render_slides.py.", file=sys.stderr)
    raise SystemExit(1)
