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


def _placeholder_type(element):
    """OOXML ph/@type with the schema defaults made explicit."""
    return (element.get("type") or "obj") if element is not None else "obj"


def _placeholder_idx(element):
    """OOXML ph/@idx default is 0; python-pptx reports it as 0 too."""
    raw = element.get("idx") if element is not None else None
    try:
        return int(raw) if raw is not None else 0
    except (TypeError, ValueError):
        return None


def _placeholder_list(zf, part):
    """Read every p:ph in a slide/layout/master shape tree.

    This is deliberately read from the saved OPC XML rather than from the
    in-memory objects, so the audit can be run on a deck handed over by someone
    else. Each entry records idx, type and whether its own xfrm is present.
    """
    if not part or part not in zf.namelist():
        return []
    root = _root(zf, part)
    rows = []
    tree = root.find(".//p:cSld/p:spTree", NS)
    if tree is None:
        return rows
    for shape in list(tree):
        tag = shape.tag.split("}")[-1]
        if tag == "sp":
            ph = shape.find("./p:nvSpPr/p:nvPr/p:ph", NS)
            xfrm = shape.find("./p:spPr/a:xfrm", NS)
        elif tag == "pic":
            ph = shape.find("./p:nvPicPr/p:nvPr/p:ph", NS)
            xfrm = shape.find("./p:spPr/a:xfrm", NS)
        elif tag == "graphicFrame":
            ph = shape.find("./p:nvGraphicFramePr/p:nvPr/p:ph", NS)
            xfrm = shape.find("./p:xfrm", NS)
        else:
            continue
        if ph is None:
            continue
        name_node = shape.find(".//p:cNvPr", NS)
        rows.append({
            "idx": _placeholder_idx(ph),
            "type": _placeholder_type(ph),
            "explicit_xfrm": xfrm is not None,
            "name": name_node.get("name") if name_node is not None else None,
        })
    return rows


def _master_key(kind):
    """Map a layout placeholder type to the matching master placeholder type.

    OOXML layouts inherit text styles from master placeholders by type; the
    ctrTitle/subTitle/obj variants map to the master's title/body slots.
    """
    mapping = {
        "title": "title", "ctrTitle": "title",
        "body": "body", "obj": "body", "subTitle": "body",
        "dt": "dt", "ftr": "ftr", "sldNum": "sldNum",
        "hdr": "hdr", "pic": "body", "tbl": "body", "chart": "body",
    }
    return mapping.get(kind or "obj", kind or "obj")


def _duplicate_indices(rows):
    seen, dup = {}, []
    for row in rows:
        idx = row.get("idx")
        if idx is None:
            continue
        if idx in seen:
            dup.append(idx)
        seen[idx] = True
    return sorted(set(dup))


def _placeholder_audit(zf, slides):
    """Placeholder/master/layout inheritance audit; warnings are advisory.

    For each slide: duplicate idx check, slide->layout match by idx,
    layout->master match by type, and whether the slide carries its own xfrm
    (a missing xfrm means geometry comes from the layout). Findings are
    recorded as non-blocking warnings/degradations; the structural
    slide->layout->master->theme chain remains blocking in verify().
    """
    slide_rows, warnings = [], []
    totals = {"slide_placeholders": 0, "matched_layout": 0,
              "matched_master": 0, "geometry_from_layout": 0}
    for slide in slides:
        page = slide.get("page")
        slide_part = slide.get("slide_part")
        layout_part = slide.get("layout_part")
        master_part = slide.get("master_part")
        slide_phs = _placeholder_list(zf, slide_part) if slide_part else []
        layout_phs = _placeholder_list(zf, layout_part) if layout_part else []
        master_phs = _placeholder_list(zf, master_part) if master_part else []
        layout_by_idx = {}
        for item in layout_phs:
            layout_by_idx.setdefault(item.get("idx"), item)
        master_by_key = {}
        for item in master_phs:
            master_by_key.setdefault(_master_key(item.get("type")), item)

        duplicate_slide = _duplicate_indices(slide_phs)
        duplicate_layout = _duplicate_indices(layout_phs)
        duplicate_master = _duplicate_indices(master_phs)
        if duplicate_slide:
            warnings.append({"page": page, "check": "duplicate_slide_placeholder_idx",
                             "detail": duplicate_slide})
        if duplicate_layout:
            warnings.append({"page": page, "check": "duplicate_layout_placeholder_idx",
                             "detail": duplicate_layout})
        if duplicate_master:
            warnings.append({"page": page, "check": "duplicate_master_placeholder_idx",
                             "detail": duplicate_master})

        entries = []
        for ph in slide_phs:
            totals["slide_placeholders"] += 1
            layout_match = layout_by_idx.get(ph.get("idx"))
            matched_layout = layout_match is not None
            master_match = (master_by_key.get(_master_key(layout_match.get("type")))
                            if layout_match is not None else None)
            matched_master = master_match is not None
            geometry_from_layout = bool(matched_layout and not ph.get("explicit_xfrm"))
            if matched_layout:
                totals["matched_layout"] += 1
            if matched_master:
                totals["matched_master"] += 1
            if geometry_from_layout:
                totals["geometry_from_layout"] += 1
            entry = {
                "idx": ph.get("idx"),
                "type": ph.get("type"),
                "name": ph.get("name"),
                "explicit_xfrm": bool(ph.get("explicit_xfrm")),
                "layout_match": matched_layout,
                "layout_type": layout_match.get("type") if layout_match else None,
                "master_match": matched_master,
                "master_type": master_match.get("type") if master_match else None,
                "geometry_from_layout": geometry_from_layout,
            }
            entries.append(entry)
            if not matched_layout:
                warnings.append({"page": page, "check": "slide_placeholder_without_layout_match",
                                 "detail": {"idx": ph.get("idx"), "type": ph.get("type")}})
            elif not matched_master:
                warnings.append({"page": page, "check": "layout_placeholder_without_master_match",
                                 "detail": {"idx": ph.get("idx"), "type": layout_match.get("type")}})
        slide_rows.append({
            "page": page,
            "slide_part": slide_part,
            "layout_part": layout_part,
            "master_part": master_part,
            "slide_placeholders": slide_phs,
            "layout_placeholder_count": len(layout_phs),
            "master_placeholder_count": len(master_phs),
            "duplicate_slide_idx": duplicate_slide,
            "duplicate_layout_idx": duplicate_layout,
            "duplicate_master_idx": duplicate_master,
            "entries": entries,
            "all_slide_placeholders_matched": bool(slide_phs) and all(
                item["layout_match"] and item["master_match"] for item in entries),
        })
    total = totals["slide_placeholders"]
    return {
        "schema": "ppt-template-fitter/placeholder-audit-v1",
        "effect": "warning_nonblocking",
        "diagnostic_only": True,
        "gate": "placeholder/master/layout warnings are recorded as degradations and do not block all_pass",
        "slides": slide_rows,
        "summary": {
            **totals,
            "slides_with_placeholders": sum(1 for row in slide_rows if row["slide_placeholders"]),
            "all_slide_placeholders_matched": bool(total) and totals["matched_layout"] == total
                                               and totals["matched_master"] == total,
            "duplicate_idx_pages": sorted({w["page"] for w in warnings
                                           if w["check"].startswith("duplicate_")}),
            "warnings_count": len(warnings),
        },
        "warnings": warnings,
        "definition": ("Each p:ph is read from the saved OPC XML: slide placeholders are matched to the layout "
                       "by idx, layout placeholders to the master by normalized type (ctrTitle/subTitle/obj → "
                       "title/body), and a slide placeholder without its own xfrm is reported as geometry "
                       "inherited from the layout. Warnings are advisory: they are recorded as "
                       "degradations and do not fail the structural OOXML gate."),
    }


def _run_fonts(zf, slide_part):
    if not slide_part or slide_part not in zf.namelist():
        return []
    root = _root(zf, slide_part)
    values = set()
    for tag in ("latin", "ea", "cs"):
        for node in root.findall(f".//a:{tag}", NS):
            face = (node.get("typeface") or "").strip()
            if face and not face.startswith("+"):
                values.add(face)
    return sorted(values)


def _theme_font_audit(zf, slides, theme_slots):
    """Run-font vs theme-slot audit; mismatches are non-blocking warnings."""
    theme_faces = sorted({item["typeface"].strip() for item in theme_slots.values()
                          if item["present"] and (item.get("typeface") or "").strip()})
    slide_rows, warnings, observed = [], [], set()
    for slide in slides:
        fonts = _run_fonts(zf, slide.get("slide_part"))
        observed.update(fonts)
        unmatched = [face for face in fonts if face not in theme_faces]
        slide_rows.append({"page": slide.get("page"), "run_fonts": fonts,
                           "unmatched_to_theme": unmatched})
        if unmatched:
            warnings.append({"page": slide.get("page"), "check": "run_font_not_in_theme",
                             "detail": unmatched})
    observed_sorted = sorted(observed)
    return {
        "schema": "ppt-template-fitter/theme-font-audit-v1",
        "effect": "warning_nonblocking",
        "diagnostic_only": True,
        "gate": "run fonts outside the theme declaration are recorded as warnings and do not block all_pass",
        "theme_part": slides[0].get("theme_part") if slides else None,
        "declared_theme_typefaces": theme_faces,
        "observed_run_fonts": observed_sorted,
        "matched": [face for face in observed_sorted if face in theme_faces],
        "not_in_theme": [face for face in observed_sorted if face not in theme_faces],
        "slides": slide_rows,
        "warnings": warnings,
        "summary": {
            "theme_typefaces": len(theme_faces),
            "run_font_families": len(observed_sorted),
            "run_fonts_not_in_theme": len([face for face in observed_sorted if face not in theme_faces]),
            "warnings_count": len(warnings),
            "all_run_fonts_declared_in_theme": not any(face not in theme_faces for face in observed_sorted),
        },
        "definition": ("Theme slots are the non-empty typefaces in majorFont/minorFont × latin/ea/cs; "
                       "observed faces are the typefaces written on runs in the saved slide XML. A face "
                       "not present in the theme is a non-blocking warning/degradation: the "
                       "structural inheritance chain still passes and the finding remains visible."),
    }


def _table_audit(zf, slides):
    """Diagnostic native-table audit read from saved slide XML."""
    rows = []
    total_tables = total_cells = 0
    for slide in slides:
        page = slide.get("page")
        part = slide.get("slide_part")
        tables = []
        if part and part in zf.namelist():
            root = _root(zf, part)
            for frame in root.findall(".//p:graphicFrame", NS):
                table = frame.find("./a:graphic/a:graphicData/a:tbl", NS)
                if table is None:
                    table = frame.find(".//a:tbl", NS)
                if table is None:
                    continue
                tr_nodes = table.findall("./a:tr", NS)
                grid = table.find("./a:tblGrid", NS)
                cols = len(grid.findall("./a:gridCol", NS)) if grid is not None else 0
                cells = table.findall("./a:tr/a:tc", NS)
                name_node = frame.find("./p:nvGraphicFramePr/p:cNvPr", NS)
                tables.append({
                    "name": name_node.get("name") if name_node is not None else None,
                    "id": name_node.get("id") if name_node is not None else None,
                    "rows": len(tr_nodes),
                    "cols": cols or max((len(tr.findall("./a:tc", NS)) for tr in tr_nodes), default=0),
                    "cells": len(cells),
                })
        total_tables += len(tables)
        total_cells += sum(item["cells"] for item in tables)
        rows.append({"page": page, "tables": tables, "table_count": len(tables)})
    return {
        "schema": "ppt-template-fitter/table-audit-v1",
        "effect": "diagnostic_only",
        "slides": rows,
        "summary": {"table_count": total_tables, "cell_count": total_cells,
                    "pages_with_tables": sum(1 for row in rows if row["table_count"])},
        "definition": "native DrawingML a:tbl graphicFrame read from saved slide XML; "
                      "counts rows, columns and cells without changing status",
    }


def _notes_audit(zf, slides):
    """Diagnostic speaker-notes audit read from saved slide relationships."""
    rows = []
    for slide in slides:
        page = slide.get("page")
        part = slide.get("slide_part")
        notes_part = None
        text_chars = 0
        if part and part in zf.namelist():
            rel = _first_rel(_rels(zf, part), "/notesSlide")
            if rel is not None:
                notes_part = _resolve(part, rel["target"])
                if notes_part in zf.namelist():
                    root = _root(zf, notes_part)
                    text = "".join(node.text or "" for node in root.findall(".//a:t", NS)).strip()
                    text_chars = len(text)
        rows.append({"page": page, "notes_part": notes_part,
                     "has_notes": bool(notes_part and notes_part in zf.namelist()),
                     "text_chars": text_chars})
    return {
        "schema": "ppt-template-fitter/notes-audit-v1",
        "effect": "diagnostic_only",
        "slides": rows,
        "summary": {"pages_with_notes": sum(1 for row in rows if row["has_notes"]),
                    "pages_with_text": sum(1 for row in rows if row["text_chars"] > 0),
                    "speaker_notes_slides": sum(1 for row in rows if row["has_notes"])},
        "definition": "slide .rels -> /notesSlide part; text is the count of a:t characters in saved notes XML",
    }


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
        placeholder_audit = _placeholder_audit(zf, slides)
        theme_font_audit = _theme_font_audit(zf, slides, theme_slots)
        table_audit = _table_audit(zf, slides)
        notes_audit = _notes_audit(zf, slides)
        audit_warnings = [
            {"page": item.get("page"), "check": f"placeholder_audit:{item.get('check')}",
             "level": "warning", "detail": item.get("detail")}
            for item in (placeholder_audit.get("warnings") or [])
        ] + [
            {"page": item.get("page"), "check": f"theme_font_audit:{item.get('check')}",
             "level": "warning", "detail": item.get("detail")}
            for item in (theme_font_audit.get("warnings") or [])
        ]
        audit_failures = []
        all_pass = bool(slides) and passed == total and not failures
        return {
            "schema": "ppt-template-fitter/ooxml-chain-v1",
            "package": ".",
            "slides": slides,
            "theme": {"part": slides[0].get("theme_part") if slides else None,
                      "slots": theme_slots, "present": slot_present,
                      "non_empty": slot_non_empty, "empty_slots": empty_slots,
                      "total": len(theme_slots)},
            "placeholder_audit": placeholder_audit,
            "theme_font_audit": theme_font_audit,
            "table_audit": table_audit,
            "notes_audit": notes_audit,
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
            "structural_failures": failures,
            "audit_failures": audit_failures,
            "audit_warnings": audit_warnings,
            "warning_count": len(audit_warnings),
            "definition": ("Each slide contributes slide->layout, layout->master, master->theme and a native "
                           "a:fld type=slidenum check; the theme contributes major/minor x latin/ea/cs "
                           "typeface slots. The theme slot counts as passed when the element exists; "
                           "non-empty is reported separately because an empty ea/cs slot is legal and is "
                           "filled from latin at run level. Structural chain failures block all_pass; "
                           "placeholder and theme-font audit warnings are advisory."),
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