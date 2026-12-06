"""
render_slides.py — High-Fidelity PPTX Visual QA Renderer & Contact Sheet Builder
================================================================================
Renders every slide of a .pptx to high-res PNGs using Microsoft PowerPoint COM
on Windows (preserving 100% native Bezier curves, text gradients, shadows & CJK
fonts), with automatic fallback to LibreOffice (soffice.py) on non-Windows hosts.
Also builds a combined contact sheet PNG for rapid side-by-side visual review.

Usage:
    python render_slides.py deck.pptx --out previews/ --width 1920 --sheet overview.png
"""

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

if __package__:
    from .office.powerpoint import run_powerpoint
    from .office.soffice import run_soffice
else:
    from office.powerpoint import run_powerpoint
    from office.soffice import run_soffice


_EXPORT_SLIDES = r"""
    for ($i = 1; $i -le $prs.Slides.Count; $i++) {
        $output = Join-Path $cfg.output_dir ('slide_{0:D2}.png' -f $i)
        $prs.Slides.Item($i).Export($output, 'PNG', [int]$cfg.width, [int]$cfg.height)
    }
    ConvertTo-Json -InputObject ([int]$prs.Slides.Count) | Set-Content -LiteralPath $cfg.report_path -Encoding UTF8
"""


def render_with_powerpoint_com(pptx_path: str, out_dir: str, width: int = 1920, height: int = 1080) -> list:
    output = Path(out_dir).resolve()
    output.mkdir(parents=True, exist_ok=True)
    count = run_powerpoint(
        pptx_path, _EXPORT_SLIDES, output_dir=str(output), width=width, height=height
    )
    if not isinstance(count, int):
        raise RuntimeError("PowerPoint did not report its rendered slide count")
    return [str(output / f"slide_{i:02d}.png") for i in range(1, count + 1)]


def render_with_libreoffice(source: Path, output: Path, width: int, height: int) -> list:
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        raise FileNotFoundError("Poppler pdftoppm was not found on PATH")
    pdf = output / f"{source.stem}.pdf"
    pdf_filter = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
    result = run_soffice(
        ["--headless", "--convert-to", pdf_filter, "--outdir", str(output), str(source)],
        capture_output=True, timeout=180,
    )
    if result.returncode or not pdf.is_file():
        detail = (result.stderr or result.stdout).decode(errors="replace").strip()
        raise RuntimeError(f"LibreOffice PDF conversion failed: {detail or 'no PDF produced'}")
    result = subprocess.run(
        [pdftoppm, "-png", "-scale-to-x", str(width), "-scale-to-y", str(height),
         str(pdf), str(output / "page")],
        capture_output=True, timeout=180,
    )
    if result.returncode:
        detail = result.stderr.decode(errors="replace").strip()
        raise RuntimeError(f"Poppler PDF rasterization failed: {detail}")
    return sorted(output.glob("page-*.png"), key=lambda path: int(path.stem.rsplit("-", 1)[-1]))


def render_deck(source, out_dir, width=1920, height=1080, *, backend="auto"):
    source = Path(source).resolve(strict=True)
    if source.suffix.lower() not in {".pptx", ".potx"} or not source.is_file():
        raise ValueError("Expected an existing .pptx or .potx file")
    if min(width, height) < 1:
        raise ValueError("Render width and height must be positive")
    backends = {"powerpoint": render_with_powerpoint_com, "libreoffice": render_with_libreoffice}
    if backend == "auto":
        requested = tuple(backends) if os.name == "nt" else ("libreoffice",)
    elif backend in backends:
        requested = (backend,)
    else:
        raise ValueError(f"Unknown render backend: {backend}")

    output = Path(out_dir).resolve()
    output.mkdir(parents=True, exist_ok=True)
    failures = []
    for name in requested:
        with tempfile.TemporaryDirectory(prefix=".render-", dir=output) as temporary:
            try:
                pages = [Path(p) for p in backends[name](source, Path(temporary), width, height)]
                if not pages or not all(page.is_file() for page in pages):
                    raise RuntimeError("No complete set of slide images was produced")
            except (OSError, RuntimeError, subprocess.SubprocessError) as error:
                failures.append(f"{name}: {error}")
                continue
            paths = [output / f"slide_{i:02d}.png" for i in range(1, len(pages) + 1)]
            for page, target in zip(pages, paths):
                page.replace(target)
            for failure in failures:
                print(f"Render fallback: {failure}", file=sys.stderr)
            return name, paths
    raise RuntimeError("Could not render slides. " + " | ".join(failures))


def build_contact_sheet(png_paths: list, sheet_path: str, cols: int = 2,
                        thumb_w: int = 960, thumb_h: int = 540):
    if not png_paths:
        return
    n = len(png_paths)
    cols = min(cols, n)
    rows = (n + cols - 1) // cols
    pad, gap = 44, 32
    W = cols * thumb_w + (cols - 1) * gap + 2 * pad
    H = rows * thumb_h + (rows - 1) * gap + 2 * pad
    canvas = Image.new("RGBA", (W, H), (26, 24, 22, 255))

    for idx, p in enumerate(png_paths):
        im = Image.open(p).convert("RGBA").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        r, c = divmod(idx, cols)
        x = pad + c * (thumb_w + gap)
        y = pad + r * (thumb_h + gap)
        sh = Image.new("RGBA", (thumb_w + 26, thumb_h + 26), (0, 0, 0, 0))
        ImageDraw.Draw(sh).rectangle([13, 13, thumb_w + 13, thumb_h + 13], fill=(0, 0, 0, 145))
        sh = sh.filter(ImageFilter.GaussianBlur(9))
        canvas.alpha_composite(sh, (x - 9, y - 7))
        canvas.alpha_composite(im, (x, y))

    os.makedirs(os.path.dirname(os.path.abspath(sheet_path)), exist_ok=True)
    canvas.convert("RGB").save(sheet_path, optimize=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", help="Path to input .pptx or .potx")
    ap.add_argument("--out", default="previews", help="Directory for slide PNGs")
    ap.add_argument("--width", type=int, default=1920)
    ap.add_argument("--height", type=int, default=1080)
    ap.add_argument("--sheet", default="", help="Optional path for combined contact sheet PNG")
    ap.add_argument("--cols", type=int, default=2)
    ap.add_argument("--backend", choices=("auto", "powerpoint", "libreoffice"), default="auto")
    args = ap.parse_args()

    if args.cols < 1:
        ap.error("--cols must be positive")
    try:
        backend, paths = render_deck(args.pptx, args.out, args.width, args.height, backend=args.backend)
    except (OSError, RuntimeError, ValueError) as exc:
        ap.exit(1, f"Error: {exc}\n")

    print(f"Rendered {len(paths)} slide(s) with {backend} to {os.path.abspath(args.out)}")
    for p in paths:
        print(" ", p)

    if args.sheet:
        build_contact_sheet(paths, args.sheet, cols=args.cols)
        print("Saved contact sheet:", os.path.abspath(args.sheet))


if __name__ == "__main__":
    main()
