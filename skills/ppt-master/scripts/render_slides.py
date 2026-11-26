#!/usr/bin/env python3
"""
PPT Master - PowerPoint Slide Render

Open an exported PPTX in the installed Windows PowerPoint application and save
one PNG per slide, so the delivered deck is inspected as the audience sees it:
real PowerPoint text layout, installed fonts, and native shapes. The
svg_output/ preview cannot show export-side differences such as a weight that
collapsed to bold or a substituted font.

See scripts/docs/svg-pipeline.md (render_slides.py) for the contract.

Usage:
    python3 scripts/render_slides.py <pptx> [-o <dir>] [--width 1920] [--force]

Examples:
    python3 scripts/render_slides.py projects/demo/exports/demo_20260101_120000.pptx
    python3 scripts/render_slides.py deck.pptx -o renders --width 2560 --force

Dependencies:
    None (only uses standard library); Windows PowerPoint 2016+ at run time
"""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from console_encoding import configure_utf8_stdio
from powerpoint_automation import PS_ATTACH, PS_PRELUDE, PS_RELEASE, run_powershell

configure_utf8_stdio()


_RENDER_SCRIPT = PS_PRELUDE + r"""
$inputPath = [Environment]::GetEnvironmentVariable("PPT_MASTER_RENDER_INPUT")
$outputDir = [Environment]::GetEnvironmentVariable("PPT_MASTER_RENDER_OUTPUT")
$width = [int][Environment]::GetEnvironmentVariable("PPT_MASTER_RENDER_WIDTH")

try {
""" + PS_ATTACH + r"""
    # ReadOnly=-1, Untitled=0, WithWindow=0.
    $presentation = $powerPoint.Presentations.Open($inputPath, -1, 0, 0)
    $setup = $presentation.PageSetup
    $height = [int][Math]::Round($width * $setup.SlideHeight / $setup.SlideWidth)
    $count = $presentation.Slides.Count
    $digits = [Math]::Max(2, "$count".Length)
    for ($index = 1; $index -le $count; $index++) {
        $name = "slide_{0}.png" -f $index.ToString().PadLeft($digits, "0")
        $path = Join-Path $outputDir $name
        $presentation.Slides.Item($index).Export($path, "PNG", $width, $height)
        if (-not (Test-Path -LiteralPath $path)) {
            throw "PowerPoint did not write $name."
        }
        [Console]::Out.WriteLine($path)
    }
    [Console]::Error.WriteLine(
        "Rendered {0} slide(s) at {1}x{2} with PowerPoint {3}." -f @(
            $count, $width, $height, $version
        )
    )
}
catch {
    $errorMessage = (
        "PowerPoint slide render failed: {0} " +
        "Close any PowerPoint dialog and retry."
    ) -f $_.Exception.Message
    [Console]::Error.WriteLine($errorMessage)
    exit 1
}
finally {
""" + PS_RELEASE + r"""
}
"""


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Render every slide of a PPTX to PNG through Windows PowerPoint."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("pptx", help="Input PPTX file.")
    parser.add_argument(
        "-o",
        "--output",
        help="Output directory. Default: <pptx_dir>/<pptx_stem>_slides/.",
    )
    parser.add_argument(
        "--width",
        type=int,
        default=1920,
        help="PNG width in pixels; height follows the slide ratio (default: 1920).",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=600,
        help="Maximum seconds to wait for PowerPoint (default: 600).",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Replace slide PNGs left by an earlier render in the output directory.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.width < 320 or args.width > 8192:
        parser.error("width must be from 320 through 8192")
    if args.timeout <= 0:
        parser.error("timeout must be greater than 0")

    if sys.platform != "win32":
        print(
            "Slide rendering requires Windows PowerPoint. "
            "Open the PPTX in PowerPoint on another machine and inspect it there.",
            file=sys.stderr,
        )
        return 1

    input_path = Path(args.pptx).expanduser().resolve()
    if not input_path.is_file():
        print(f"Input PPTX does not exist: {input_path}", file=sys.stderr)
        return 1
    if input_path.suffix.lower() != ".pptx":
        print(f"Input must be a .pptx file: {input_path}", file=sys.stderr)
        return 1

    output_dir = (
        Path(args.output).expanduser().resolve()
        if args.output
        else input_path.with_name(f"{input_path.stem}_slides")
    )
    previous = sorted(output_dir.glob("slide_*.png")) if output_dir.is_dir() else []
    if previous and not args.force:
        print(
            f"Output already holds slide PNGs: {output_dir}. "
            "Use --force to replace them.",
            file=sys.stderr,
        )
        return 1
    output_dir.mkdir(parents=True, exist_ok=True)
    for stale in previous:
        stale.unlink()

    env = os.environ.copy()
    env.update(
        {
            "PPT_MASTER_RENDER_INPUT": str(input_path),
            "PPT_MASTER_RENDER_OUTPUT": str(output_dir),
            "PPT_MASTER_RENDER_WIDTH": str(args.width),
        }
    )
    return run_powershell(_RENDER_SCRIPT, env=env, timeout=args.timeout)


if __name__ == "__main__":
    raise SystemExit(main())
