"""Check the PPTX environment without installing packages or launching Office."""

import argparse
import json
import os
import platform
import re
import shutil
import subprocess
import sys
from contextlib import redirect_stderr, redirect_stdout
from importlib import import_module, metadata
from io import StringIO
from pathlib import Path


SKILL_DIR = Path(__file__).resolve().parents[1]
CORE_PACKAGES = {
    "python-pptx": "pptx",
    "Pillow": "PIL.Image",
    "lxml": "lxml.etree",
    "defusedxml": "defusedxml.ElementTree",
    "numpy": "numpy",
    "fontTools": "fontTools.ttLib",
}
FONTS = {
    "Microsoft YaHei": "msyh.ttc",
    "STZhongsong": "STZHONGS.TTF",
    "SimSun": "simsun.ttc",
    "Segoe UI": "segoeui.ttf",
    "Arial": "arial.ttf",
}


def status(available, *, required=False, **details):
    return {"status": "ok" if available else ("missing" if required else "advisory"),
            "required": required, **details}


def python_package(distribution, module_name, *, required=False):
    try:
        with redirect_stdout(StringIO()), redirect_stderr(StringIO()):
            module = import_module(module_name)
    except Exception as exc:
        # Missing modules and extensions that fail to load need separate diagnostics.
        return status(False, required=required, detail=f"{type(exc).__name__}: {exc}")
    try:
        version = metadata.version(distribution)
    except metadata.PackageNotFoundError:
        version = getattr(module, "__version__", None)
    return status(True, required=required, version=version)


def powerpoint_com():
    if os.name != "nt":
        return status(False, detail="Windows desktop PowerPoint is required for COM.")
    if not shutil.which("powershell.exe"):
        return status(False, detail="Windows PowerShell is missing from PATH.")

    # Inspect COM registration with read access. Activation can start Office and
    # can change first-run state, so leave it to verify_deck.py --com.
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID") as key:
            clsid, _ = winreg.QueryValueEx(key, None)
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32") as key:
            try:
                executable, _ = winreg.QueryValueEx(key, "ServerExecutable")
            except FileNotFoundError:
                command, _ = winreg.QueryValueEx(key, None)
                match = re.match(r'\s*"?(.+?\.exe)(?:"|\s|$)', command, re.IGNORECASE)
                executable = match[1] if match else ""
        path = Path(os.path.expandvars(executable.strip('" '))) if executable else None
        if path is not None and path.is_file():
            return status(True, path=str(path), probe="registry",
                          detail="Registered local server. Activation requires verify_deck.py --com.")
    except OSError as exc:
        return status(False, probe="registry", detail=f"PowerPoint COM registration unavailable: {exc}")
    return status(False, probe="registry", detail="The registered PowerPoint executable was not found.")


def path_command(name):
    path = shutil.which(name)
    return status(bool(path), **({"path": path} if path else {"detail": "Not found on PATH."}))


def rendering_checks():
    from office.soffice import find_soffice

    try:
        libreoffice = status(True, path=find_soffice())
    except OSError as exc:
        libreoffice = status(False, detail=str(exc))
    return {"PowerPoint COM": powerpoint_com(), "soffice": libreoffice,
            "pdftoppm": path_command("pdftoppm")}


def route_2_checks():
    node = path_command("node")
    pptxgenjs = status(False, detail="An available Node.js runtime is required.")
    if node["status"] != "ok":
        return {"node": node, "pptxgenjs": pptxgenjs}

    env = dict(os.environ, NODE_DISABLE_COMPILE_CACHE="1")
    env.pop("NODE_OPTIONS", None)
    options = dict(cwd=SKILL_DIR / "scripts", env=env, capture_output=True,
                   encoding="utf-8", errors="replace", timeout=5, check=True)
    try:
        version = subprocess.run([node["path"], "--version"], **options)
        node["version"] = version.stdout.strip()
    except (OSError, subprocess.SubprocessError) as exc:
        return {"node": status(False, path=node["path"], detail=str(exc)), "pptxgenjs": pptxgenjs}

    try:
        resolved = subprocess.run([node["path"], "-p", "require.resolve('pptxgenjs')"], **options)
        pptxgenjs = status(True, path=resolved.stdout.strip())
    except subprocess.CalledProcessError as exc:
        if "MODULE_NOT_FOUND" in exc.stderr:
            pptxgenjs = status(False, detail="Node.js could not resolve pptxgenjs from the skill's scripts directory.")
        else:
            pptxgenjs = status(False, detail=f"Node.js resolution failed: {exc}")
    except (OSError, subprocess.TimeoutExpired) as exc:
        pptxgenjs = status(False, detail=f"Node.js resolution failed: {exc}")
    return {"node": node, "pptxgenjs": pptxgenjs}


def font_checks(fonttools_available):
    if not fonttools_available:
        return {name: status(False, detail="Font inspection requires fontTools.") for name in FONTS}

    from office.fonts import find_font_face

    checks = {}
    for name, filename in FONTS.items():
        try:
            face = find_font_face(name, known_filename=filename)
        except OSError as exc:
            checks[name] = status(False, detail=f"Could not inspect fonts: {exc}")
            continue
        checks[name] = (status(True, path=str(face[0]), face_index=face[1])
                        if face else status(False, detail="Font face not found."))
    return checks


def check_environment():
    python = {"Python": status(sys.version_info >= (3, 10), required=True,
                               version=platform.python_version(), minimum="3.10",
                               path=sys.executable)}
    python.update({name: python_package(name, module, required=True)
                   for name, module in CORE_PACKAGES.items()})
    python["opencv-python"] = python_package("opencv-python", "cv2")
    checks = {"python": python, "rendering": rendering_checks(), "route_2": route_2_checks(),
              "fonts": font_checks(python["fontTools"]["status"] == "ok")}
    ok = all(item["status"] == "ok" for group in checks.values() for item in group.values() if item["required"])
    return {"ok": ok, "checks": checks}


def print_summary(report):
    print("PPTX environment ready." if report["ok"] else "PPTX environment has missing core requirements.")
    for heading, checks in report["checks"].items():
        print(f"\n{heading.replace('_', ' ').title()}")
        for name, check in checks.items():
            details = [check.get(key) for key in ("version", "path", "detail") if check.get(key)]
            if check["status"] == "missing" and check.get("minimum"):
                details.append(f"requires {check['minimum']} or newer")
            text = f" ({' · '.join(details)})" if details else ""
            print(f"  [{check['status']}] {name}{text}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--json", action="store_true", help="Output a UTF-8 JSON report")
    args = parser.parse_args()
    sys.dont_write_bytecode = True
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    report = check_environment()
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print_summary(report)
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
