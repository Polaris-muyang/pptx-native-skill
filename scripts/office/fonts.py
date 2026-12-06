"""Find installed TrueType and OpenType faces by the names stored in the font."""

import os
import sys
from functools import lru_cache
from pathlib import Path

from fontTools.ttLib import TTCollection, TTFont, TTLibError


def font_directories():
    home = Path.home()
    if os.name == "nt":
        local = Path(os.environ.get("LOCALAPPDATA", home / "AppData/Local"))
        system = Path(os.environ.get("WINDIR", "C:/Windows"))
        return (local / "Microsoft/Windows/Fonts", system / "Fonts")
    if sys.platform == "darwin":
        return (home / "Library/Fonts", Path("/Library/Fonts"), Path("/System/Library/Fonts"))
    data = Path(os.environ.get("XDG_DATA_HOME", home / ".local/share"))
    roots = os.environ.get("XDG_DATA_DIRS", "/usr/local/share:/usr/share").split(os.pathsep)
    return (data / "fonts", home / ".fonts", *(Path(root) / "fonts" for root in roots if root))


def _key(name):
    return " ".join(name.casefold().split())


def _read_faces(path):
    collection = None
    single = None
    try:
        if path.suffix.lower() in {".ttc", ".otc"}:
            collection = TTCollection(path, lazy=True)
            fonts = collection.fonts
        else:
            single = TTFont(path, lazy=True)
            fonts = [single]
        for index, font in enumerate(fonts):
            names = set()
            for record in font["name"].names:
                if record.nameID in {1, 4, 6, 16, 21}:
                    try:
                        names.add(_key(record.toUnicode()))
                    except UnicodeError:
                        continue
            os2 = font.get("OS/2")
            weight = int(getattr(os2, "usWeightClass", 400))
            italic = bool(getattr(os2, "fsSelection", 0) & 1)
            yield names, (path, index, weight, italic)
    except (OSError, TTLibError, KeyError, ValueError):
        return
    finally:
        if collection is not None:
            collection.close()
        if single is not None:
            single.close()


@lru_cache(maxsize=1)
def _installed_faces():
    result = {}
    for directory in font_directories():
        for path in sorted(directory.rglob("*")):
            if path.suffix.lower() not in {".ttf", ".otf", ".ttc", ".otc"} or not path.is_file():
                continue
            for names, face in _read_faces(path):
                for name in names:
                    result.setdefault(name, []).append(face)
    return result


@lru_cache(maxsize=256)
def find_font_face(name, *, bold=False, known_filename=None):
    key = _key(name)
    candidates = []
    if known_filename:
        family, _, style = key.rpartition(" ")
        family_aliases = {key}
        if style in {"black", "bold", "heavy", "light", "medium", "regular", "semibold"}:
            family_aliases.add(family)
        for directory in font_directories():
            path = directory / known_filename
            if not path.is_file():
                continue
            faces = list(_read_faces(path))
            candidates = [face for names, face in faces if key in names]
            if not candidates:
                candidates = [face for names, face in faces if names & family_aliases]
            if candidates:
                break
    if not candidates:
        candidates = _installed_faces().get(key, ())
    if candidates:
        weight = 700 if bold else 400
        path, index, actual_weight, _ = min(
            candidates, key=lambda face: (face[3], abs(face[2] - weight))
        )
        return path, index, bold and actual_weight >= 650
    return None
