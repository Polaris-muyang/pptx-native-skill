"""Common package operations for editable PowerPoint presentations and templates."""

import io
import os
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

from .helpers import rezip, safe_extract

CONTENT_TYPES = "[Content_Types].xml"
PRESENTATION = "ppt/presentation.xml"
PRESENTATION_RELS = "ppt/_rels/presentation.xml.rels"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
PML = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
R_ID = f"{{{OFFICE_REL}}}id"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
FORMATS = {
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    ".potx": "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
}


def xml(data):
    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError("Office package XML must not contain a document type declaration")
    return root


def xml_bytes(root):
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def presentation_override(types):
    for override in types.findall(f"{CT}Override"):
        if override.get("PartName") == f"/{PRESENTATION}":
            return override
    raise ValueError(f"Missing content type for {PRESENTATION}")


def check_format(suffix, types):
    if suffix not in FORMATS:
        raise ValueError("Expected a .pptx or .potx path")
    actual = presentation_override(types).get("ContentType")
    if actual != FORMATS[suffix]:
        raise ValueError(f"Package content type does not match {suffix}: {actual}")


def read_presentation_dir(folder):
    types = xml((folder / CONTENT_TYPES).read_bytes())
    if not (folder / PRESENTATION).is_file() or not (folder / "_rels/.rels").is_file():
        raise ValueError("Missing required PowerPoint presentation or root relationships part")
    return types


def unpack_presentation(source, destination):
    source = Path(source).resolve(strict=True)
    destination = Path(destination).absolute()
    if destination.exists() or destination.is_symlink():
        raise FileExistsError(f"Unpack destination already exists: {destination}")
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".pptx-unpack-", dir=destination.parent) as temporary:
        stage = Path(temporary) / "package"
        stage.mkdir()
        with zipfile.ZipFile(source) as package:
            safe_extract(package, stage)
        check_format(source.suffix.lower(), read_presentation_dir(stage))
        os.rename(stage, destination)
    return destination


def repack_presentation(folder, destination, *, replace=False):
    folder = Path(folder).resolve(strict=True)
    destination = Path(destination).absolute()
    if destination.resolve().is_relative_to(folder):
        raise ValueError("Repack output must be outside the unpacked package")
    if not replace and (destination.exists() or destination.is_symlink()):
        raise FileExistsError(f"Output file already exists: {destination}")
    for item in folder.rglob("*"):
        if item.is_symlink() or getattr(item, "is_junction", lambda: False)():
            raise ValueError(f"Linked package entries are unsupported: {item}")
    check_format(destination.suffix.lower(), read_presentation_dir(folder))
    destination.parent.mkdir(parents=True, exist_ok=True)
    rezip(folder, destination, replace=replace)
    return destination


def as_pptx_stream(source):
    """Read a .potx through python-pptx by converting the main part type in memory."""
    with zipfile.ZipFile(source) as package:
        types = xml(package.read(CONTENT_TYPES))
        check_format(".potx", types)
        presentation_override(types).set("ContentType", FORMATS[".pptx"])
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w") as converted:
            for member in package.infolist():
                data = xml_bytes(types) if member.filename == CONTENT_TYPES else package.read(member)
                converted.writestr(member, data)
        output.seek(0)
        return output
