"""
effects_3d.py — Native DrawingML Reflection (<a:reflection>) & 3D Perspective (<a:scene3d>)
============================================================================================
Extends ooxml_visual_kit with reusable native PowerPoint reflection and 3D rotation
effects, following strict ISO/IEC 29500 DrawingML schema element order.
"""

from lxml import etree

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def set_shape_reflection(shape, transparency_pct: float = 48.0, size_pct: float = 27.0,
                         blur_pt: float = 2.0, dist_pt: float = 0.0,
                         dir_deg: float = 90.0, fade_dir_deg: float = 90.0):
    """
    Apply native PowerPoint Reflection (<a:reflection>) to a shape or picture.
    Matches PowerPoint UI parameters directly:
      - transparency_pct (0..100): UI '透明度' (48% -> stA=52000)
      - size_pct         (0..100): UI '大小'   (27% -> endPos=27000)
      - blur_pt                  : UI '模糊'   (2pt -> blurRad=25400)
      - dist_pt                  : UI '距离'   (0pt -> dist=0)
    """
    spPr = shape._element.spPr
    eff = spPr.find(f"{{{A_NS}}}effectLst")
    if eff is None:
        eff = etree.SubElement(spPr, f"{{{A_NS}}}effectLst")
    for ex in eff.findall(f"{{{A_NS}}}reflection"):
        eff.remove(ex)

    stA = int(round((100.0 - max(0.0, min(100.0, transparency_pct))) * 1000))
    endPos = int(round(max(1.0, min(100.0, size_pct)) * 1000))
    blurRad = int(round(max(0.0, blur_pt) * 12700))
    dist = int(round(max(0.0, dist_pt) * 12700))

    refl = etree.Element(
        f"{{{A_NS}}}reflection",
        blurRad=str(blurRad),
        stA=str(stA),
        endA="300",
        endPos=str(endPos),
        dist=str(dist),
        dir=str(int(round(dir_deg * 60000))),
        fadeDir=str(int(round(fade_dir_deg * 60000))),
        sy="-100000",
        algn="bl",
        rotWithShape="0",
    )
    # In DrawingML <a:effectLst>, <a:reflection> comes after <a:outerShdw>
    eff.append(refl)


def set_scene3d_perspective(target_el, rot_x_deg: float = 30.0, rot_y_deg: float = 0.0,
                            rot_z_deg: float = 0.0, fov_deg: float = 85.0,
                            camera_prst: str = "perspectiveFront"):
    """
    Apply native PowerPoint 3D Rotation (<a:scene3d>) to a shape's spPr OR a group's grpSpPr.
    PowerPoint UI mapping:
      - X Rotation -> lon (longitude around vertical Y axis in DrawingML)
      - Y Rotation -> lat (latitude around horizontal X axis)
      - Z Rotation -> rev (revolution around Z axis)
      - Perspective (透视) -> fov (in 60,000ths of a degree, 0..120 deg)
    """
    for ex in target_el.findall(f"{{{A_NS}}}scene3d"):
        target_el.remove(ex)

    scene3d = etree.Element(f"{{{A_NS}}}scene3d")
    cam = etree.SubElement(
        scene3d, f"{{{A_NS}}}camera",
        prst=camera_prst,
        fov=str(int(round(max(0.0, min(120.0, fov_deg)) * 60000))),
    )
    etree.SubElement(
        cam, f"{{{A_NS}}}rot",
        lat=str(int(round((rot_y_deg % 360) * 60000))),
        lon=str(int(round((rot_x_deg % 360) * 60000))),
        rev=str(int(round((rot_z_deg % 360) * 60000))),
    )
    etree.SubElement(scene3d, f"{{{A_NS}}}lightRig", rig="threePt", dir="t")

    # Insert right after effectLst (or at end before extLst)
    insert_idx = len(target_el)
    for i, ch in enumerate(target_el):
        if ch.tag == f"{{{A_NS}}}extLst":
            insert_idx = i
            break
    target_el.insert(insert_idx, scene3d)
