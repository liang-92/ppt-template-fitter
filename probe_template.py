"""probe_template.py -- describe a pptx template so later steps can trust it.

CLI
    python probe_template.py <template.pptx> [--out template_map.json]

Output (template_map.json)
    slide_size_in     page box from the package, not from a guess
    theme             major/minor typeface and the full colour scheme, read
                      from theme1.xml
    masters[]         every master with its layout indexes
    layouts[]         index, master, name, placeholders (idx, type, name, box)
    roles             the four roles the filler needs, each resolved by
                      name + placeholder types, with the rule that matched and
                      the index used only as a fallback
"""

from __future__ import annotations

import argparse
import os
import sys

from pptx import Presentation
from pptx.util import Emu

import pptlib

ROLE_RULES = [
    ("cover", "封面|cover|title slide|标题幻灯片", {"CENTER_TITLE", "SUBTITLE"}),
    ("section", "章节|section|divider|过渡", {"TITLE"}),
    ("picture", "图片|picture|figure|图表", {"TITLE", "PICTURE"}),
    ("content", "正文|content|content and|列表|bullets|text", {"TITLE", "OBJECT"}),
    ("table", "表格|table|数据表", {"TITLE", "TABLE"}),
]

# Structure first, name last. A platform template may call its layouts anything
# ("Slide 1", "Titelfolie", "内容页 2"); what it cannot hide is which placeholder
# types exist and where they sit. The name is therefore a tie-breaker worth 0.5,
# not the primary key it used to be.
def layout_flags(entry):
    types = set(entry["types"])
    flags = {
        "center_title": any("CENTER_TITLE" in kind for kind in types),
        "title": any("TITLE" in kind for kind in types),
        "subtitle": any("SUBTITLE" in kind for kind in types),
        "body": any("BODY" in kind or "OBJECT" in kind for kind in types),
        "picture": any("PICTURE" in kind for kind in types),
        "table": any("TABLE" in kind for kind in types),
    }
    boxes = entry.get("placeholders") or []
    width = max([box["left_in"] + box["width_in"] for box in boxes] or [0]) or 1.0
    height = max([box["top_in"] + box["height_in"] for box in boxes] or [0]) or 1.0
    page_area = max(width * height, 1.0)
    picture_area = sum(box["width_in"] * box["height_in"] for box in boxes if box.get("is_picture"))
    flags["picture_share"] = round(picture_area / page_area, 3)
    title_boxes = [box for box in boxes if box.get("is_title")]
    flags["title_top_share"] = round(min((box["top_in"] for box in title_boxes), default=1.0) / height, 3)
    body_area = sum(box["width_in"] * box["height_in"] for box in boxes if box.get("is_body"))
    flags["body_share"] = round(body_area / page_area, 3)
    table_area = sum(box["width_in"] * box["height_in"] for box in boxes if box.get("is_table"))
    flags["table_share"] = round(table_area / page_area, 3)
    return flags


def structure_score(role, entry):
    flags = layout_flags(entry)
    title = flags["center_title"] or flags["title"]
    score, why = 0.0, []
    if role == "cover":
        if flags["center_title"] and flags["subtitle"]:
            score += 5
            why.append("CENTER_TITLE+SUBTITLE")
        elif title and flags["subtitle"]:
            score += 3
            why.append("TITLE+SUBTITLE")
        if flags["title_top_share"] <= 0.35:
            score += 1
            why.append("title in upper third")
        if flags["body"]:
            score -= 2
    elif role == "section":
        if title and not flags["body"] and not flags["picture"]:
            score += 4
            why.append("title only")
        if flags["center_title"]:
            score += 1
        if flags["subtitle"]:
            score -= 3
    elif role == "picture":
        if title and flags["picture"]:
            score += 5
            why.append("TITLE+PICTURE")
            if flags["picture_share"] >= 0.15:
                score += 1
                why.append(f"picture area {flags['picture_share']}")
    elif role == "content":
        if title and flags["body"] and not flags["picture"]:
            score += 5
            why.append("TITLE+BODY")
            if 0.2 <= flags["body_share"] <= 0.9:
                score += 1
                why.append(f"body area {flags['body_share']}")
        elif title and flags["body"]:
            score += 3
            why.append("TITLE+BODY (picture also present)")
    elif role == "table":
        if title and flags["table"]:
            score += 6
            why.append("TITLE+TABLE")
            if flags["table_share"] >= 0.15:
                score += 1
                why.append(f"table area {flags['table_share']}")
        elif title and flags["body"] and not flags["picture"]:
            score += 3
            why.append("TITLE+BODY (table fallback)")
    return score, why, flags


def describe_placeholder(placeholder):
    frame = placeholder.placeholder_format
    kind = str(frame.type)
    return {
        "idx": frame.idx,
        "type": kind,
        "type_code": int(getattr(frame.type, "value", 0) or 0) if hasattr(frame.type, "value") else None,
        "name": placeholder.name,
        "left_in": pptlib.inches(placeholder.left),
        "top_in": pptlib.inches(placeholder.top),
        "width_in": pptlib.inches(placeholder.width),
        "height_in": pptlib.inches(placeholder.height),
        "is_picture": "PICTURE" in kind,
        "is_title": "TITLE" in kind,
        "is_body": "BODY" in kind or "OBJECT" in kind,
        "is_table": "TABLE" in kind,
    }


def layout_types(layout):
    return {str(placeholder.placeholder_format.type).split(" (")[0]
            for placeholder in layout.placeholders}


def resolve_roles(layouts):
    roles = {}
    for role, name_pattern, needed in ROLE_RULES:
        candidates = []
        for entry in layouts:
            structural, why, flags = structure_score(role, entry)
            if structural <= 0:
                # a name is not evidence. Without at least one structural point a
                # layout called "Picture with Caption" but holding no picture is
                # not a picture layout, and the role must stay empty.
                continue
            name_hit = bool(pptlib.re.search(name_pattern, entry["name"], pptlib.re.IGNORECASE))
            score = structural + (0.5 if name_hit else 0.0)
            if score > 0:
                candidates.append({"score": score, "layout": entry, "name_hit": name_hit,
                                   "why": why, "flags": flags,
                                   "types_ok": needed.issubset(set(entry["types"]))})
        if not candidates:
            roles[role] = {"layout_index": None, "layout_name": None,
                           "rule": f"no layout matched structurally for '{role}'",
                           "fallback": True}
            continue
        candidates.sort(key=lambda item: (-item["score"], item["layout"]["index"]))
        best = candidates[0]
        roles[role] = {
            "layout_index": best["layout"]["index"],
            "layout_name": best["layout"]["name"],
            "rule": (f"structure {best['score'] - (0.5 if best['name_hit'] else 0):.1f} "
                     f"({', '.join(best['why']) or 'weak match'}), "
                     f"name pattern '{name_pattern}' matched={best['name_hit']} (tie-breaker only)"),
            "name_hit": best["name_hit"],
            "fallback": not best["types_ok"],
            "structure": best["flags"],
            "alternatives": [item["layout"]["name"] for item in candidates[1:4]],
        }
    return roles


def probe(path):
    prs = Presentation(path)
    layouts = []
    masters = []
    for master_index, master in enumerate(prs.slide_masters):
        masters.append({"index": master_index, "name": f"master{master_index}",
                        "layout_indexes": []})
        for layout in master.slide_layouts:
            index = len(layouts)
            placeholders = [describe_placeholder(item) for item in layout.placeholders]
            entry = {
                "index": index,
                "master_index": master_index,
                "name": layout.name,
                "placeholder_count": len(placeholders),
                "placeholders": placeholders,
                "types": sorted(str(item["type"]).split(" (")[0] for item in placeholders),
                "picture_placeholder": any(item["is_picture"] for item in placeholders),
                "title_placeholder": any(item["is_title"] for item in placeholders),
            }
            layouts.append(entry)
            masters[master_index]["layout_indexes"].append(index)

    payload = {
        "template": os.path.abspath(path),
        "sha256": pptlib.sha256_file(path),
        "slide_size_in": {"width": pptlib.inches(prs.slide_width),
                          "height": pptlib.inches(prs.slide_height)},
        "slide_count": len(prs.slides),
        "theme": {"fonts": pptlib.theme_fonts(prs), "colors": pptlib.theme_colors(prs)},
        "masters": masters,
        "layouts": layouts,
        "layout_name_index": {entry["name"]: entry["index"] for entry in layouts},
    }
    payload["roles"] = resolve_roles(layouts)
    payload["probe_rules"] = {
        "role_matching": "structure first: placeholder types and geometry; the name is a 0.5 tie-breaker and cannot create a candidate on its own; layout index only breaks ties",
        "placeholders": "idx, type, name and the geometry in inches, read from the template itself",
        "theme": "major/minor latin typeface and clrScheme read from theme1.xml",
    }
    return payload


def main(argv=None):
    parser = argparse.ArgumentParser(description="probe a pptx template")
    parser.add_argument("template")
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)

    if not os.path.isfile(args.template):
        print(f"template not found: {args.template}")
        return 2
    payload = probe(args.template)
    if args.out:
        pptlib.write_json(args.out, payload)
    else:
        import json
        print(json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True))
    return 0


if __name__ == "__main__":
    sys.exit(main())