"""ooxml_verify.py -- verify the inheritance chain in the saved pptx package.

A deck can look right and still be a pile of floating text boxes. This module
opens the OPC package itself and walks:

    ppt/slides/slideN.xml
        -> ppt/slideLayouts/slideLayoutM.xml
        -> ppt/slideMasters/slideMasterK.xml
        -> ppt/theme/themeL.xml

It also checks that every slide carries a native `a:fld type="slidenum"` and
that the theme still declares latin/ea/cs typefaces for both major and minor
fonts. The output is machine-readable and the CLI prints the pass count:

    python ooxml_verify.py presentation.pptx --out ooxml_chain.json

The check is deliberately structural: it does not claim the rendering is good,
only that the relationships and the native field are really present.
"""

from __future__ import annotations

import argparse
import json
import posixpath
import sys
import zipfile
from xml.etree import ElementTree as ET

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _read(zf, name):
    with zf.open(name) as handle:
        return handle.read()


def _root(zf, name):
    return ET.fromstring(_read(zf, name))


def _rels_path(part):
    folder, filename = posixpath.split(part)
    return posixpath.join(folder, "_rels", filename + ".rels")


def _rels(zf, part):
    path = _rels_path(part)
    if path not in zf.namelist():
        return {}
    root = _root(zf, path)
    result = {}
    for node in root.findall(f"{REL_NS}Relationship"):
        result[node.get("Id")] = {
            "type": node.get("Type") or "",
            "target": node.get("Target") or "",
            "target_mode": node.get("TargetMode") or "Internal",
        }
    return result


def _resolve(source_part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _first_rel(rels, suffix):
    for rel in rels.values():
        if rel["type"].endswith(suffix):
            return rel
    return None


def _theme_font_slots(zf, theme_part):
    root = _root(zf, theme_part)
    slots = {}
    for key, tag in (("major", "majorFont"), ("minor", "minorFont")):
        node = root.find(f".//a:fontScheme/a:{tag}", NS)
        for slot in ("latin", "ea", "cs"):
            element = node.find(f"a:{slot}", NS) if node is not None else None
            slots[f"{key}.{slot}"] = {
                "present": element is not None,
                "typeface": (element.get("typeface") if element is not None else None) or "",
            }
    return slots


def _slide_parts(zf):
    presentation = "ppt/presentation.xml"
    root = _root(zf, presentation)
    rels = _rels(zf, presentation)
    parts = []
    for node in root.findall(".//p:sldIdLst/p:sldId", NS):
        rel_id = node.get(f"{{{NS['r']}}}id")
        rel = rels.get(rel_id)
        if rel and rel["target_mode"] == "Internal":
            parts.append(_resolve(presentation, rel["target"]))
    return parts


def _native_field(slide_xml):
    return bool(slide_xml.findall(".//a:fld[@type='slidenum']", NS))


def verify(path):
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        slides = []
        failures = []
        for index, slide_part in enumerate(_slide_parts(zf), start=1):
            record = {
                "page": index,
                "slide_part": slide_part,
                "slide_exists": slide_part in names,
                "layout_part": None,
                "master_part": None,
                "theme_part": None,
                "chain": {"slide_to_layout": False, "layout_to_master": False,
                          "master_to_theme": False},
                "native_slide_number": False,
            }
            if slide_part not in names:
                failures.append({"page": index, "check": "slide_part_missing", "detail": slide_part})
                slides.append(record)
                continue
            slide_xml = _root(zf, slide_part)
            record["native_slide_number"] = _native_field(slide_xml)

            layout_rel = _first_rel(_rels(zf, slide_part), "/slideLayout")
            if layout_rel is None:
                failures.append({"page": index, "check": "slide_to_layout", "detail": "no slideLayout relationship"})
            else:
                layout_part = _resolve(slide_part, layout_rel["target"])
                record["layout_part"] = layout_part
                record["chain"]["slide_to_layout"] = layout_part in names
                if not record["chain"]["slide_to_layout"]:
                    failures.append({"page": index, "check": "slide_to_layout",
                                     "detail": f"target missing: {layout_part}"})
                master_rel = _first_rel(_rels(zf, layout_part), "/slideMaster") if layout_part in names else None
                if master_rel is None:
                    failures.append({"page": index, "check": "layout_to_master", "detail": "no slideMaster relationship"})
                else:
                    master_part = _resolve(layout_part, master_rel["target"])
                    record["master_part"] = master_part
                    record["chain"]["layout_to_master"] = master_part in names
                    if not record["chain"]["layout_to_master"]:
                        failures.append({"page": index, "check": "layout_to_master",
                                         "detail": f"target missing: {master_part}"})
                    theme_rel = _first_rel(_rels(zf, master_part), "/theme") if master_part in names else None
                    if theme_rel is None:
                        failures.append({"page": index, "check": "master_to_theme", "detail": "no theme relationship"})
                    else:
                        theme_part = _resolve(master_part, theme_rel["target"])
                        record["theme_part"] = theme_part
                        record["chain"]["master_to_theme"] = theme_part in names
                        if not record["chain"]["master_to_theme"]:
                            failures.append({"page": index, "check": "master_to_theme",
                                             "detail": f"target missing: {theme_part}"})
            slides.append(record)

        theme_slots = {}
        if slides and slides[0].get("theme_part"):
            theme_slots = _theme_font_slots(zf, slides[0]["theme_part"])
        slot_present = sum(1 for item in theme_slots.values() if item["present"])
        slot_non_empty = sum(1 for item in theme_slots.values()
                             if item["present"] and item["typeface"])
        empty_slots = sorted(key for key, item in theme_slots.items()
                             if item["present"] and not item["typeface"])

        slide_chain_passed = sum(sum(1 for value in slide["chain"].values() if value) for slide in slides)
        native_passed = sum(1 for slide in slides if slide["native_slide_number"])
        total = len(slides) * 4 + len(theme_slots)
        # Presence is the structural contract; an empty ea/cs slot is legal in
        # the theme and is filled from latin at run level. It is counted
        # separately so "present" is never confused with "non-empty".
        passed = slide_chain_passed + native_passed + slot_present
        all_pass = bool(slides) and passed == total and not failures
        return {
            "schema": "ppt-template-fitter/ooxml-chain-v1",
            "package": ".",
            "slides": slides,
            "theme": {"part": slides[0].get("theme_part") if slides else None,
                      "slots": theme_slots, "present": slot_present,
                      "non_empty": slot_non_empty, "empty_slots": empty_slots,
                      "total": len(theme_slots)},
            "counts": {
                "slide_chain_passed": slide_chain_passed,
                "slide_chain_total": len(slides) * 3,
                "native_slide_number_passed": native_passed,
                "native_slide_number_total": len(slides),
                "theme_font_slots_passed": slot_present,
                "theme_font_slots_total": len(theme_slots),
                "theme_font_slots_non_empty": slot_non_empty,
            },
            "passed_checks": passed,
            "total_checks": total,
            "ratio": round(passed / total, 4) if total else 0.0,
            "all_pass": all_pass,
            "failures": failures,
            "definition": ("Each slide contributes slide->layout, layout->master, master->theme and a native "
                           "a:fld type=slidenum check; the theme contributes major/minor x latin/ea/cs "
                           "typeface slots. The theme slot counts as passed when the element exists; "
                           "non-empty is reported separately because an empty ea/cs slot is legal and is "
                           "filled from latin at run level."),
        }


def main(argv=None):
    parser = argparse.ArgumentParser(description="verify the pptx inheritance chain")
    parser.add_argument("deck")
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)
    try:
        report = verify(args.deck)
    except Exception as exc:
        print(f"cannot verify package: {exc}")
        return 2
    if args.out:
        parent = __import__("os").path.dirname(__import__("os").path.abspath(args.out))
        if parent:
            __import__("os").makedirs(parent, exist_ok=True)
        with open(args.out, "w", encoding="utf-8", newline="\n") as handle:
            json.dump(report, handle, ensure_ascii=False, indent=2, sort_keys=True)
            handle.write("\n")
    print(f"OOXML chain: {report['passed_checks']}/{report['total_checks']} checks passed; "
          f"slide_number={report['counts']['native_slide_number_passed']}/"
          f"{report['counts']['native_slide_number_total']}; "
          f"theme_fonts={report['counts']['theme_font_slots_passed']}/"
          f"{report['counts']['theme_font_slots_total']}")
    return 0 if report["all_pass"] else 1


if __name__ == "__main__":
    sys.exit(main())