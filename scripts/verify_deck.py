"""Run structural, editable-content and optional render checks for a PowerPoint file."""

import argparse
import json
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

from office.powerpoint import run_powerpoint
from office.pptx_package import CONTENT_TYPES, check_format, xml
from render_slides import _EXPORT_SLIDES, build_contact_sheet, render_deck
from thumbnail import get_slide_info

_SCRIPTS = Path(__file__).resolve().parent
_COMPONENTS = str(_SCRIPTS.parent / "components")
if _COMPONENTS not in sys.path:
    sys.path.insert(0, _COMPONENTS)

from qa_check import audit_pptx, morph_manifest, qa_arguments, strict_failures
from verify_animations_com import _PS_AUDIT, audit_animations_in_powerpoint


def run_stage(script, arguments):
    result = subprocess.run(
        [sys.executable, "-X", "utf8", str(_SCRIPTS / script), *map(str, arguments)],
        capture_output=True, encoding="utf-8", errors="replace",
    )
    return result.returncode, result.stdout, result.stderr


def verify(args):
    deck = args.deck.resolve(strict=True)
    with zipfile.ZipFile(deck) as package:
        check_format(deck.suffix.lower(), xml(package.read(CONTENT_TYPES)))
    pairs = morph_manifest(args.morph_manifest)
    report = {"file": str(deck), "ok": False}
    validation_args = [deck]
    if args.original is not None:
        validation_args.extend(("--original", args.original.resolve(strict=True)))
    code, stdout, stderr = run_stage("office/validate.py", validation_args)
    report["structure"] = {"ok": code == 0, "stdout": stdout.strip(), "stderr": stderr.strip()}
    if code:
        return report, 1 if code == 1 else 2

    audit = audit_pptx(deck, min_image_px=args.min_image_px, morph_pairs=pairs)
    report["qa"] = audit
    report["qa_findings"] = strict_failures(audit, allow_no_editable_text=args.allow_no_editable_text)
    ok = not (args.strict and report["qa_findings"])

    if args.text_out is not None:
        code, stdout, stderr = run_stage("slide_text.py", [deck])
        report["text_output"] = {"ok": code == 0, "file": str(args.text_out), "stderr": stderr.strip()}
        if code == 0:
            args.text_out.parent.mkdir(parents=True, exist_ok=True)
            args.text_out.write_text(stdout, encoding="utf-8")
        ok = ok and code == 0

    native = None
    shared_com = args.com and args.render_dir is not None and args.backend == "powerpoint"
    if args.render_dir is not None:
        try:
            expected = len(get_slide_info(deck))
            if shared_com:
                # Run the export and animation readback against the same open copy.
                backend = "powerpoint"
                destination = args.render_dir.resolve()
                destination.mkdir(parents=True, exist_ok=True)
                with tempfile.TemporaryDirectory(prefix=".render-", dir=destination) as temporary:
                    native = run_powerpoint(deck, _EXPORT_SLIDES + "\n" + _PS_AUDIT,
                                            output_dir=temporary, width=1920, height=1080)
                    if not isinstance(native, dict) or native.get("slide_count") != expected:
                        raise RuntimeError("PowerPoint and package audit disagree on slide count")
                    pages = [Path(temporary) / f"slide_{i:02d}.png" for i in range(1, expected + 1)]
                    if not pages or not all(page.is_file() for page in pages):
                        raise RuntimeError("PowerPoint did not export all slides")
                    images = [page.replace(destination / page.name) for page in pages]
            else:
                backend, images = render_deck(deck, args.render_dir, backend=args.backend)
            if len(images) != expected:
                raise RuntimeError(f"Rendered {len(images)} images for {expected} slides")
            sheet = args.render_dir / "overview.png"
            build_contact_sheet(images, str(sheet))
            report["render"] = {"ok": True, "backend": backend, "slide_count": len(images), "overview": str(sheet)}
        except (OSError, ValueError, RuntimeError) as error:
            report["render"] = {"ok": False, "error": str(error)}
            ok = False

    if args.com:
        try:
            if not shared_com:
                native = audit_animations_in_powerpoint(deck)
            elif not isinstance(native, dict):
                raise RuntimeError(report["render"]["error"])
            if native["slide_count"] != audit["slide_count"]:
                raise RuntimeError("PowerPoint and package audit disagree on slide count")
            report["powerpoint"] = {"ok": True, "animation_readback": native}
        except (OSError, RuntimeError) as error:
            report["powerpoint"] = {"ok": False, "error": str(error)}
            ok = False
    report["ok"] = bool(ok)
    return report, 0 if ok else 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("--original", type=Path, help="Reference deck for existing schema findings")
    parser.add_argument("--text-out", type=Path, help="Extract slide text and notes to Markdown")
    parser.add_argument("--render-dir", type=Path, help="Render all slides and a contact sheet into this directory")
    parser.add_argument("--backend", choices=("auto", "powerpoint", "libreoffice"), default="auto")
    parser.add_argument("--com", action="store_true", help="Require native PowerPoint animation/transition readback")
    qa_arguments(parser)
    args = parser.parse_args()
    if args.min_image_px < 0:
        parser.error("--min-image-px must be non-negative")
    if args.text_out is not None and args.text_out.resolve() in {
        args.deck.resolve(), args.original.resolve() if args.original else None,
    }:
        parser.error("--text-out must differ from both source files")
    try:
        report, code = verify(args)
    except (OSError, RuntimeError, ValueError, KeyError, zipfile.BadZipFile, etree.XMLSyntaxError) as error:
        parser.exit(2, f"Error: {error}\n")
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return code


if __name__ == "__main__":
    sys.exit(main())
