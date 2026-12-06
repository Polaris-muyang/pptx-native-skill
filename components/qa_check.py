"""
qa_check.py — Automated Editability, Hyperlink, Chart, & Font QA Auditor for PPTX
==================================================================================
Programmatically inspects a generated .pptx to verify:
  1. Native editable textboxes/shapes count (no full-slide rasterized screenshot cheating)
  2. Native editable charts (<c:chart>) count
  3. Native click-jump hyperlinks (<a:hlinkClick>) count
  4. Native animations (<p:timing>) & transitions (<p:transition> / Morph) presence
  5. Image resolution audit (flags any low-res embedded images < 400px)
  6. Rare-CJK missing-glyph check via fontTools
"""

import argparse
import io
import json
import sys
import zipfile
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from office.helpers.pptx_slide import stranded_animation_targets
from office.pptx_package import as_pptx_stream
from ooxml_motion_kit import validate_morph_pairs
from ooxml_visual_kit import _is_cjk_char, check_font_coverage

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def _walk_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _walk_shapes(shape.shapes)


def strict_failures(report, *, allow_no_editable_text=False):
    fields = ["missing_glyphs", "low_res_images", "animation_errors", "morph_errors", "media_errors"]
    if not allow_no_editable_text:
        fields.append("warnings")
    return {field: len(report[field]) for field in fields if report[field]}


def audit_pptx(pptx_path: str, *, min_image_px=400, morph_pairs=()) -> dict:
    p = Path(pptx_path)
    prs = Presentation(as_pptx_stream(p) if p.suffix.lower() == ".potx" else str(p))

    report = {
        "file": str(p),
        "slide_count": len(prs.slides),
        "editable_text_shapes": 0,
        "total_shapes": 0,
        "native_charts": 0,
        "native_tables": 0,
        "hyperlinks": 0,
        "slides_with_morph": 0,
        "slides_with_animations": 0,
        "low_res_images": [],
        "missing_glyphs": [],
        "media_errors": [],
        "animation_errors": [],
        "morph_errors": [],
        "warnings": [],
    }

    for s_idx, slide in enumerate(prs.slides, 1):
        sld_el = slide._element
        if sld_el.find(f".//{{{P159_NS}}}morph") is not None:
            report["slides_with_morph"] += 1
        if sld_el.find(f".//{{{P_NS}}}timing") is not None:
            report["slides_with_animations"] += 1
        report["animation_errors"].extend(
            f"Slide {s_idx}: {message}" for message in stranded_animation_targets(sld_el)
        )

        hl_list = sld_el.findall(f".//{{{A_NS}}}hlinkClick")
        report["hyperlinks"] += len(hl_list)

        slide_text_shapes = 0
        for sh in _walk_shapes(slide.shapes):
            report["total_shapes"] += 1
            if sh.has_chart:
                report["native_charts"] += 1
            frames = [sh.text_frame] if sh.has_text_frame else []
            if sh.has_table:
                report["native_tables"] += 1
                frames.extend(cell.text_frame for cell in sh.table.iter_cells() if not cell.is_spanned)
            nonempty = [frame for frame in frames if frame.text.strip()]
            if nonempty:
                report["editable_text_shapes"] += 1
                slide_text_shapes += 1
            for frame in nonempty:
                for para in frame.paragraphs:
                    for run in para.runs:
                        if not run.text.strip():
                            continue
                        rPr = run._r.find(f"{{{A_NS}}}rPr")
                        ea = rPr.find(f"{{{A_NS}}}ea") if rPr is not None else None
                        latin = run.font.name
                        cjk = (ea.get("typeface") if ea is not None else None) or latin
                        by_font = {}
                        for char in run.text:
                            font = cjk if _is_cjk_char(char) else latin
                            if font and not font.startswith("+"):
                                by_font.setdefault(font, []).append(char)
                        for fname, chars in by_font.items():
                            miss = check_font_coverage("".join(chars), fname)
                            if miss:
                                report["missing_glyphs"].append({
                                    "slide": s_idx, "font": fname, "chars": miss
                                })
        if slide_text_shapes == 0:
            report["warnings"].append(f"Slide {s_idx}: no editable text shapes found (check for rasterization)")

    # Check embedded media resolution
    with zipfile.ZipFile(str(p), "r") as zf:
        for name in zf.namelist():
            if name.startswith("ppt/media/") and name.lower().endswith((".png", ".jpg", ".jpeg", ".webp")):
                try:
                    with Image.open(io.BytesIO(zf.read(name))) as im:
                        w, h = im.size
                        if min_image_px and max(w, h) < min_image_px:
                            report["low_res_images"].append({"media": name, "size": f"{w}x{h}"})
                except (OSError, ValueError) as error:
                    report["media_errors"].append({"media": name, "error": str(error)})

    if morph_pairs:
        report["morph_errors"] = validate_morph_pairs(prs, morph_pairs, strict=False)["errors"]

    return report


def qa_arguments(parser):
    parser.add_argument("--strict", action="store_true", help="Return 1 for audit findings")
    parser.add_argument("--min-image-px", type=int, default=400,
                        help="Minimum longest image dimension (default 400; 0 disables)")
    parser.add_argument("--allow-no-editable-text", action="store_true",
                        help="Keep image-only and blank slides advisory in strict mode")
    parser.add_argument("--morph-manifest", type=Path,
                        help='JSON array of [source slide, destination slide, "object name"] triples')


def morph_manifest(path):
    if path is None:
        return ()
    manifest = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(manifest, list) or any(
        not isinstance(pair, list) or len(pair) != 3
        or any(type(number) is not int for number in pair[:2])
        or not isinstance(pair[2], str) or not pair[2].strip()
        for pair in manifest
    ):
        raise ValueError("Morph manifest must contain [source, destination, name] entries")
    return manifest


def main():
    parser = argparse.ArgumentParser(description="Audit native features of a .pptx or .potx")
    parser.add_argument("deck")
    qa_arguments(parser)
    args = parser.parse_args()
    if args.min_image_px < 0:
        parser.error("--min-image-px must be non-negative")
    try:
        report = audit_pptx(args.deck, min_image_px=args.min_image_px,
                            morph_pairs=morph_manifest(args.morph_manifest))
    except Exception as error:
        parser.exit(2, f"Error: {error}\n")
    failures = strict_failures(report, allow_no_editable_text=args.allow_no_editable_text)
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return int(args.strict and bool(failures))


if __name__ == "__main__":
    sys.exit(main())
