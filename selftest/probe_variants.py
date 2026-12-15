"""Three hostile template variants, probed to see whether structure-first role
resolution still lands on the same layouts.

Why these three:
  dup_body     the platform layout may carry two BODY placeholders (a title
               column and a body column); a resolver that takes "the first body"
               silently fills the wrong one
  no_picture    a template without any PICTURE placeholder: the picture role has
               to come back empty rather than steal the body layout
  empty_all     every placeholder empty, layouts still present: this is what a
               real master looks like before anyone types into it

CLI
    python selftest/probe_variants.py [--out /tmp/ppt-template-fitter-template_variants.json]

Each variant is written next to the report; the report records roles, their
indexes and the structural score, so a regression is visible without opening
PowerPoint.
"""

from __future__ import annotations

import argparse
import copy
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
PACKAGE = os.path.dirname(HERE)
sys.path.insert(0, PACKAGE)
sys.path.insert(0, os.path.join(PACKAGE, "examples"))

from pptx import Presentation  # noqa: E402

import build_example_template  # noqa: E402
import probe_template  # noqa: E402
import pptlib  # noqa: E402


def build_base(path):
    return build_example_template.build_template(path)


def find_layout(prs, predicate):
    for layout in prs.slide_layouts:
        if predicate(layout):
            return layout
    return None


def variant_dup_body(base, target):
    prs = Presentation(base)
    layout = find_layout(prs, lambda item: any(
        "BODY" in str(ph.placeholder_format.type) for ph in item.placeholders))
    if layout is None:
        raise RuntimeError("no layout with a BODY placeholder")
    body = next(ph for ph in layout.placeholders
                if "BODY" in str(ph.placeholder_format.type))
    clone = copy.deepcopy(body._element)
    body._element.addnext(clone)
    from pptx.oxml.ns import qn
    for ph in clone.findall(".//" + qn("p:ph")):
        ph.set("idx", "99")
    prs.save(target)
    return target


def variant_no_picture(base, target):
    prs = Presentation(base)
    layout = find_layout(prs, lambda item: any(
        "PICTURE" in str(ph.placeholder_format.type) for ph in item.placeholders))
    if layout is None:
        raise RuntimeError("no layout with a PICTURE placeholder")
    for ph in list(layout.placeholders):
        if "PICTURE" in str(ph.placeholder_format.type):
            ph._element.getparent().remove(ph._element)
    prs.save(target)
    return target


def variant_empty_all(base, target):
    prs = Presentation(base)
    for layout in prs.slide_layouts:
        for ph in layout.placeholders:
            if ph.has_text_frame:
                ph.text_frame.clear()
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                shape.text_frame.clear()
    prs.save(target)
    return target


def role_indexes(map_data):
    return {role: (data.get("layout_index"), data.get("name_hit"),
                   data.get("rule"))
            for role, data in map_data["roles"].items()}


def run(out_path=None, workdir=None):
    workdir = workdir or os.path.join(tempfile.gettempdir(), "ppt-probe-variants")
    os.makedirs(workdir, exist_ok=True)
    base = os.path.join(workdir, "base.pptx")
    build_base(base)

    variants = [
        ("dup_body", variant_dup_body),
        ("no_picture", variant_no_picture),
        ("empty_all", variant_empty_all),
    ]
    rows = []
    for name, builder in variants:
        path = os.path.join(workdir, name + ".pptx")
        builder(base, path)
        map_data = probe_template.probe(path)
        indexes = role_indexes(map_data)
        rows.append({
            "variant": name,
            "file": os.path.abspath(path),
            "roles": indexes,
            "cover": indexes["cover"][0],
            "content": indexes["content"][0],
            "picture": indexes["picture"][0],
        })

    by_name = {row["variant"]: row for row in rows}
    checks = {
        "dup_body_keeps_cover_content": (by_name["dup_body"]["cover"] == 0
                                         and by_name["dup_body"]["content"] == 1),
        "no_picture_has_no_picture_role": by_name["no_picture"]["picture"] is None,
        "no_picture_keeps_cover_content": (by_name["no_picture"]["cover"] == 0
                                           and by_name["no_picture"]["content"] == 1),
        "empty_all_keeps_all_three": (by_name["empty_all"]["cover"] == 0
                                      and by_name["empty_all"]["content"] == 1
                                      and by_name["empty_all"]["picture"] == 8),
    }
    payload = {
        "definition": "structure-first role resolution (placeholder types + geometry, name only a 0.5 "
                      "tie-breaker) must survive duplicate body placeholders, a missing picture "
                      "placeholder and an all-empty master",
        "variants": rows,
        "checks": checks,
        "ok": all(checks.values()),
    }
    if out_path:
        pptlib.write_json(out_path, payload)
    return payload


def main(argv=None):
    parser = argparse.ArgumentParser(description="probe three hostile template variants")
    parser.add_argument("--out", default=os.path.join(tempfile.gettempdir(),
                                                      "ppt-template-fitter-template_variants.json"))
    args = parser.parse_args(argv)
    payload = run(args.out)
    for row in payload["variants"]:
        print(f"{row['variant']}: cover={row['cover']} content={row['content']} "
              f"picture={row['picture']}")
    print("ok=" + str(payload["ok"]), payload["checks"])
    return 0 if payload["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())