"""Select or merge native PowerPoint slides while keeping their related parts."""

import argparse
import posixpath
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import quote

from lxml import etree

from office.helpers import opc_target
from office.pptx_package import (
    CONTENT_TYPES, CT, FORMATS, OFFICE_REL, PML, PRESENTATION, REL, R_ID,
    presentation_override, read_presentation_dir, repack_presentation,
    unpack_presentation, xml, xml_bytes,
)

DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
SUPPORTED_LINKS = {f"{DRAWING}hlinkClick", f"{DRAWING}hlinkMouseOver"}


def rels_name(part):
    folder, name = posixpath.split(part)
    return posixpath.join(folder, "_rels", name + ".rels")


def rel_type(name):
    return f"{OFFICE_REL}/{name}"


def target_of(rel, part):
    return opc_target(rel.get("Target"), part, rel.get("TargetMode", ""))


def write_xml(path, root):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(xml_bytes(root))


class Deck:
    def __init__(self, root):
        self.root = root
        self.types = read_presentation_dir(root)
        self.presentation = xml((root / PRESENTATION).read_bytes())
        if self.presentation.tag != f"{PML}presentation":
            raise ValueError("Only transitional-format PowerPoint presentations are supported")
        self.presentation_rels = self.rels(PRESENTATION)
        self.names = {p.relative_to(root).as_posix().casefold() for p in root.rglob("*") if p.is_file()}

    def rels(self, part):
        path = self.root / rels_name(part)
        return xml(path.read_bytes()) if path.is_file() else etree.Element(f"{REL}Relationships", nsmap={None: REL[1:-1]})

    def slides(self):
        slide_list = self.presentation.find(f"{PML}sldIdLst")
        if slide_list is None:
            return []
        by_id = {rel.get("Id"): rel for rel in self.presentation_rels}
        result = []
        for slide in slide_list:
            relation = by_id.get(slide.get(R_ID))
            part = target_of(relation, PRESENTATION) if relation is not None else None
            if not part or relation.get("Type") != rel_type("slide") or not (self.root / part).is_file():
                raise ValueError("Presentation contains an unresolved slide relationship")
            result.append((slide, part))
        return result

    def find_part(self, kind):
        for rel in self.presentation_rels:
            if rel.get("Type") == rel_type(kind):
                return target_of(rel, PRESENTATION)
        return None

    def add_relation(self, part, kind):
        taken = {rel.get("Id") for rel in self.presentation_rels}
        number = len(taken) + 1
        while f"rId{number}" in taken:
            number += 1
        rid = f"rId{number}"
        etree.SubElement(self.presentation_rels, f"{REL}Relationship", {
            "Id": rid, "Type": rel_type(kind),
            "Target": quote(posixpath.relpath(part, "ppt"), safe="/"),
        })
        return rid

    def content_type(self, part):
        extension = part.rsplit(".", 1)[-1].lower()
        for item in self.types:
            if item.get("PartName") == "/" + part:
                return item.get("ContentType")
        for item in self.types:
            if item.get("Extension", "").lower() == extension:
                return item.get("ContentType")
        raise ValueError(f"No content type for {part}")

    def reserve(self, part, source_index):
        available = part
        stem, ext = posixpath.splitext(part)
        numbered = re.fullmatch(r"(.*?)(\d+)", stem)
        prefix = numbered[1] if numbered else f"{stem}_d{source_index}_"
        version = int(numbered[2]) + 1 if numbered else 1
        while available.casefold() in self.names or rels_name(available).casefold() in self.names:
            available = f"{prefix}{version}{ext}"
            version += 1
        self.names.update({available.casefold(), rels_name(available).casefold()})
        return available

    def save(self, suffix):
        if suffix not in FORMATS:
            raise ValueError("Output must end in .pptx or .potx")
        presentation_override(self.types).set("ContentType", FORMATS[suffix])
        write_xml(self.root / CONTENT_TYPES, self.types)
        write_xml(self.root / PRESENTATION, self.presentation)
        write_xml(self.root / rels_name(PRESENTATION), self.presentation_rels)


def parse_selection(expression, count):
    positions = []
    for token in expression.split(","):
        match = re.fullmatch(r"\s*(\d+)\s*(?:-\s*(\d+)\s*)?", token)
        if not match:
            raise ValueError(f"Invalid slide selection: {token!r}")
        start, end = int(match[1]), int(match[2] or match[1])
        if not 1 <= start <= end <= count:
            raise ValueError(f"Selection {token!r} is outside slides 1-{count} or is reversed")
        positions.extend(range(start - 1, end))
    if len(set(positions)) != len(positions):
        raise ValueError("A split selection cannot contain the same slide twice")
    return positions


def update_sections(presentation, retained_ids=None):
    for ext in presentation.findall(f"{PML}extLst/{PML}ext"):
        sections = ext.find(f"{P14}sectionLst")
        if sections is None:
            continue
        if retained_ids is not None:
            for section in list(sections):
                ids = section.find(f"{P14}sldIdLst")
                if ids is None:
                    continue
                for child in list(ids):
                    if child.get("id") not in retained_ids:
                        ids.remove(child)
                if not len(ids):
                    sections.remove(section)
        if retained_ids is None or not len(sections):
            ext.getparent().remove(ext)


def retain_slides(deck, positions):
    slides = deck.slides()
    selected = [slides[index][0] for index in positions]
    keep_ids = {slide.get(R_ID) for slide in selected}
    keep_parts = {slides[index][1] for index in positions}
    excluded = {part for _, part in slides} - keep_parts
    slide_list = deck.presentation.find(f"{PML}sldIdLst")
    slide_list[:] = selected
    for rel in list(deck.presentation_rels):
        if rel.get("Type") == rel_type("slide") and rel.get("Id") not in keep_ids:
            deck.presentation_rels.remove(rel)
    for show in deck.presentation.findall(f"{PML}custShowLst/{PML}custShow/{PML}sldLst"):
        for entry in list(show):
            if entry.get(R_ID) not in keep_ids:
                show.remove(entry)
    # Section membership follows file order. Drop sections when selecting out of order.
    update_sections(deck.presentation, {slide.get("id") for slide in selected}
                    if positions == sorted(positions) else None)
    drop_links_and_prune(deck, excluded)


def drop_links_and_prune(deck, excluded):
    retained = {CONTENT_TYPES}
    seen = set()
    pending = [""]
    while pending:
        part = pending.pop()
        if part in seen:
            continue
        seen.add(part)
        if part:
            retained.add(part)
        rels_path = deck.root / rels_name(part)
        if not rels_path.is_file():
            continue
        retained.add(rels_name(part))
        rels = deck.presentation_rels if part == PRESENTATION else deck.rels(part)
        removed_ids = set()
        for rel in list(rels):
            target = target_of(rel, part)
            if target in excluded:
                removed_ids.add(rel.get("Id"))
                rels.remove(rel)
            elif target:
                pending.append(target)
        if removed_ids:
            owner = deck.root / part
            if owner.is_file() and part.endswith(".xml") and part != PRESENTATION:
                root = xml(owner.read_bytes())
                for element in list(root.iter()):
                    linked = any(key.startswith("{" + OFFICE_REL + "}") and rid in removed_ids
                                 for key, rid in element.attrib.items())
                    if linked:
                        if element.tag not in SUPPORTED_LINKS:
                            raise ValueError(f"{part} has a slide reference beyond a normal hyperlink")
                        element.getparent().remove(element)
                write_xml(owner, root)
            write_xml(rels_path, rels)

    for path in deck.root.rglob("*"):
        if path.is_file() and path.relative_to(deck.root).as_posix() not in retained:
            path.unlink()
    for item in list(deck.types.findall(f"{CT}Override")):
        if item.get("PartName", "").lstrip("/") not in retained:
            deck.types.remove(item)


class ImportSlides:
    def __init__(self, source, destination, index):
        self.source = source
        self.destination = destination
        self.index = index
        self.parts = {}
        self.masters = []
        self.next_master_id = self.master_id_start()

    def master_id_start(self):
        ids = [int(item.get("id")) for item in
               self.destination.presentation.findall(f"{PML}sldMasterIdLst/{PML}sldMasterId")]
        for path in (self.destination.root / "ppt/slideMasters").glob("*.xml"):
            ids.extend(int(item.get("id")) for item in xml(path.read_bytes()).iter(f"{PML}sldLayoutId"))
        return max(ids, default=2147483647) + 1

    def copy_part(self, part, kind):
        if part in self.parts:
            return self.parts[part]
        if not (self.source.root / part).is_file():
            raise ValueError(f"Missing source dependency: {part}")
        if kind == "notesMaster" and (existing := self.destination.find_part(kind)):
            self.parts[part] = existing
            return existing
        new_part = self.destination.reserve(part, self.index)
        self.parts[part] = new_part
        new_path = self.destination.root / new_part
        new_path.parent.mkdir(parents=True, exist_ok=True)
        if kind == "slideMaster":
            master = xml((self.source.root / part).read_bytes())
            master_id = self.next_master_id
            self.next_master_id += 1
            self.masters.append((new_part, master_id))
            for layout in master.iter(f"{PML}sldLayoutId"):
                layout.set("id", str(self.next_master_id))
                self.next_master_id += 1
            write_xml(new_path, master)
        else:
            shutil.copyfile(self.source.root / part, new_path)
        etree.SubElement(self.destination.types, f"{CT}Override", {
            "PartName": f"/{new_part}", "ContentType": self.source.content_type(part),
        })
        if kind == "notesMaster":
            self.register_master(new_part, "notesMaster")
        rels = self.source.rels(part)
        for rel in rels:
            if target := target_of(rel, part):
                imported = self.copy_part(target, rel.get("Type").rsplit("/", 1)[-1])
                relative = posixpath.relpath(imported, posixpath.dirname(new_part))
                rel.set("Target", quote(relative, safe="/"))
        if len(rels):
            write_xml(self.destination.root / rels_name(new_part), rels)
        return new_part

    def register_master(self, part, kind, master_id=None):
        root = self.destination.presentation
        name = "sldMasterId" if kind == "slideMaster" else "notesMasterId"
        container = root.find(f"{PML}{name}Lst")
        if container is None:
            container = etree.Element(f"{PML}{name}Lst")
            root.insert(1 if kind == "notesMaster" and root.find(f"{PML}sldMasterIdLst") is not None else 0, container)
        attributes = {R_ID: self.destination.add_relation(part, kind)}
        if master_id is not None:
            attributes["id"] = str(master_id)
        etree.SubElement(container, f"{PML}{name}", attributes)

    def merge_table_styles(self):
        source_part = self.source.find_part("tableStyles")
        if source_part is None:
            return
        target = self.destination.find_part("tableStyles")
        if target is None:
            new = self.copy_part(source_part, "tableStyles")
            self.destination.add_relation(new, "tableStyles")
            return
        source_styles = xml((self.source.root / source_part).read_bytes())
        path = self.destination.root / target
        result = xml(path.read_bytes())
        styles = {item.get("styleId"): item for item in result.findall(f"{DRAWING}tblStyle")}
        for item in source_styles.findall(f"{DRAWING}tblStyle"):
            existing = styles.get(item.get("styleId"))
            if existing is None:
                result.append(item)
            elif not same_tree(existing, item):
                raise ValueError(f"Different custom table styles use the ID {item.get('styleId')}")
        write_xml(path, result)

    def append(self):
        target = self.destination.presentation.find(f"{PML}sldIdLst")
        if target is None:
            target = etree.Element(f"{PML}sldIdLst")
            headers = {f"{PML}{name}IdLst" for name in ("sldMaster", "notesMaster", "handoutMaster")}
            root = self.destination.presentation
            index = next((i for i, child in enumerate(root) if child.tag not in headers), len(root))
            root.insert(index, target)
        number = max((int(slide.get("id")) for slide in target), default=255) + 1
        for _, part in self.source.slides():
            new = self.copy_part(part, "slide")
            etree.SubElement(target, f"{PML}sldId", {
                "id": str(number), R_ID: self.destination.add_relation(new, "slide"),
            })
            number += 1
        for part, master_id in self.masters:
            self.register_master(part, "slideMaster", master_id)
        self.merge_table_styles()


def same_tree(left, right):
    return (
        left.tag == right.tag and left.attrib == right.attrib
        and (left.text or "").strip() == (right.text or "").strip()
        and len(left) == len(right) and all(same_tree(a, b) for a, b in zip(left, right))
    )


def dimensions(deck):
    size = deck.presentation.find(f"{PML}sldSz")
    return (size.get("cx"), size.get("cy")) if size is not None else ("9144000", "6858000")


def split(source, output, selection, each, force):
    if source.resolve() == output.resolve():
        raise ValueError("Output cannot overwrite the source deck")
    with tempfile.TemporaryDirectory(prefix="pptx-split-") as temporary:
        work = Path(temporary)
        original = Deck(unpack_presentation(source, work / "source"))
        count = len(original.slides())
        if not count:
            raise ValueError("Source deck has no slides")
        if each:
            if output.exists():
                raise FileExistsError(f"Output directory already exists: {output}")
            output.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.TemporaryDirectory(prefix=".pptx-split-", dir=output.parent) as staging:
                ready = Path(staging) / "slides"
                ready.mkdir()
                for index in range(count):
                    with tempfile.TemporaryDirectory(prefix="selection-", dir=work) as selection_dir:
                        deck = Deck(shutil.copytree(original.root, Path(selection_dir) / "package"))
                        retain_slides(deck, [index])
                        deck.save(".pptx")
                        repack_presentation(deck.root, ready / f"slide_{index + 1:02d}.pptx")
                ready.rename(output)
            return
        retain_slides(original, parse_selection(selection, count))
        original.save(output.suffix.lower())
        repack_presentation(original.root, output, replace=force)


def merge(sources, output, force):
    if any(source.resolve() == output.resolve() for source in sources):
        raise ValueError("Output cannot overwrite an input deck")
    with tempfile.TemporaryDirectory(prefix="pptx-merge-") as temporary:
        work = Path(temporary)
        base = Deck(unpack_presentation(sources[0], work / "base"))
        for index, source in enumerate(sources[1:], 2):
            incoming = Deck(unpack_presentation(source, work / f"deck{index}"))
            if dimensions(base) != dimensions(incoming):
                raise ValueError(f"Slide size differs in {source}")
            ImportSlides(incoming, base, index).append()
        update_sections(base.presentation)
        base.save(output.suffix.lower())
        repack_presentation(base.root, output, replace=force)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    split_parser = commands.add_parser("split", help="Select an ordered range or write one deck per slide")
    split_parser.add_argument("source", type=Path)
    split_parser.add_argument("output", type=Path)
    selection = split_parser.add_mutually_exclusive_group(required=True)
    selection.add_argument("--slides", help="1-based selection, e.g. 1,3-5")
    selection.add_argument("--each", action="store_true", help="Output one .pptx per slide to a new directory")
    split_parser.add_argument("--force", action="store_true")
    merge_parser = commands.add_parser("merge", help="Append decks in the specified order")
    merge_parser.add_argument("output", type=Path)
    merge_parser.add_argument("sources", type=Path, nargs="+")
    merge_parser.add_argument("--force", action="store_true")
    args = parser.parse_args()
    try:
        if args.command == "split":
            if args.each and args.force:
                parser.error("--each creates a new directory and cannot use --force")
            split(args.source, args.output, args.slides, args.each, args.force)
        else:
            if len(args.sources) < 2:
                parser.error("merge needs at least two source decks")
            merge(args.sources, args.output, args.force)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, etree.XMLSyntaxError) as error:
        parser.exit(1, f"Error: {error}\n")
    print(args.output)


if __name__ == "__main__":
    main()
