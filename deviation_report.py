"""deviation_report.py -- one independent record per page.

The deck check answers "is it correct?". This report answers "what did this page
actually inherit, what type size is effective, and what geometry did it land
on?" so a reviewer can point at a page number and see the evidence.

Per page:
    format_fit          page size, layout name match, placement and blocking count
    inheritance_chain   slide -> layout -> master -> theme, native vs added shapes
    effective_font_pt   explicit or inherited run sizes, with the source of each
    geometry_audit      boxes, page bounds, overflow and title/body overlap
    deviations          the blocking/warning rows from batch_check, unchanged

CLI
    python deviation_report.py <deck.pptx> --plan page_plan.json --map template_map.json \
        --log fill_log.json --out page_deviations.json

The output is deliberately separate from result.json: result.json carries the
path plus a page index, and this file carries the detail.
"""

from __future__ import annotations

import argparse
import os
import sys

from pptx import Presentation
from pptx.oxml.ns import qn

import batch_check
import ooxml_verify
import pptlib

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _pt_from_element(element):
    if element is None:
        return None
    value = element.get("sz")
    if not value:
        return None
    try:
        return round(float(value) / 100.0, 2)
    except ValueError:
        return None


def _first_size(element):
    """Find a size in an XML subtree, in schema order of authority."""
    if element is None:
        return None
    for tag in ("rPr", "defRPr", "endParaRPr"):
        for node in element.iter(A + tag):
            size = _pt_from_element(node)
            if size is not None:
                return size
    return None


def _placeholder_by_idx(container, idx):
    for placeholder in container.placeholders:
        if placeholder.placeholder_format.idx == idx:
            return placeholder
    return None


def _effective_sizes(slide, shape):
    """Return per-run sizes plus the inheritance source that supplied each."""
    if not shape.has_text_frame:
        return [], None
    layout = slide.slide_layout
    master = layout.slide_master
    shape_idx = shape.placeholder_format.idx if shape.is_placeholder else None
    layout_ph = _placeholder_by_idx(layout, shape_idx) if shape_idx is not None else None
    master_ph = _placeholder_by_idx(master, shape_idx) if shape_idx is not None else None
    rows = []
    for paragraph in shape.text_frame.paragraphs:
        paragraph_size = _first_size(paragraph._p.find(A + "pPr"))
        for run in paragraph.runs:
            size = _first_size(run._r.find(A + "rPr"))
            source = "run"
            if size is None:
                size = paragraph_size
                source = "paragraph"
            if size is None:
                size = _first_size(shape._element.find(".//" + A + "txBody/" + A + "lstStyle"))
                source = "shape-list-style"
            if size is None and layout_ph is not None:
                size = _first_size(layout_ph._element.find(".//" + A + "txBody/" + A + "lstStyle"))
                source = "layout-placeholder"
            if size is None and master_ph is not None:
                size = _first_size(master_ph._element.find(".//" + A + "txBody/" + A + "lstStyle"))
                source = "master-placeholder"
            if size is None:
                source = "not-specified"
            rows.append({"text": run.text[:40], "size_pt": size, "source": source})
    return rows, (min((row["size_pt"] for row in rows if row["size_pt"] is not None), default=None))


def _box(shape):
    try:
        return {"left": round(float(shape.left), 1), "top": round(float(shape.top), 1),
                "width": round(float(shape.width), 1), "height": round(float(shape.height), 1)}
    except TypeError:
        return None


def _overlap_ratio(a, b):
    if not a or not b:
        return 0.0
    left = max(a["left"], b["left"])
    top = max(a["top"], b["top"])
    right = min(a["left"] + a["width"], b["left"] + b["width"])
    bottom = min(a["top"] + a["height"], b["top"] + b["height"])
    if right <= left or bottom <= top:
        return 0.0
    inter = (right - left) * (bottom - top)
    smaller = min(a["width"] * a["height"], b["width"] * b["height"])
    return round(inter / smaller, 4) if smaller else 0.0


def _geometry(slide, width, height, page_check):
    boxes = []
    for shape in slide.shapes:
        box = _box(shape)
        if not box:
            continue
        boxes.append({
            "name": shape.name,
            "is_placeholder": bool(shape.is_placeholder),
            "box": box,
            "inside_page": (box["left"] >= -1 and box["top"] >= -1
                            and box["left"] + box["width"] <= width + 1
                            and box["top"] + box["height"] <= height + 1),
        })
    title = slide.shapes.title
    overlaps = []
    if title is not None:
        title_box = _box(title)
        for shape in slide.shapes:
            if shape.shape_id == title.shape_id or not shape.has_text_frame:
                continue
            ratio = _overlap_ratio(title_box, _box(shape))
            if ratio > 0.10:
                overlaps.append({"shape": shape.name, "ratio": ratio})
    checks = {item["check"]: item["level"] for item in (page_check or {}).get("deviations", [])}
    return {
        "boxes": boxes,
        "inside_page": all(item["inside_page"] for item in boxes),
        "title_body_overlap": overlaps,
        "overflow": checks.get("overflow"),
        "inside_page_check": checks.get("inside_page"),
        "pass": not overlaps and checks.get("overflow") is None and checks.get("inside_page") is None,
    }


def build(deck_path, plan_path=None, map_path=None, log_path=None):
    prs = Presentation(deck_path)
    check = batch_check.check(deck_path, plan_path, map_path, log_path)
    ooxml = ooxml_verify.verify(deck_path)
    plan = pptlib.read_json(plan_path) if plan_path and os.path.isfile(plan_path) else {}
    map_data = pptlib.read_json(map_path) if map_path and os.path.isfile(map_path) else {}
    fill_log = pptlib.read_json(log_path) if log_path and os.path.isfile(log_path) else {}
    fill_pages = {row.get("page"): row for row in fill_log.get("slides", []) if isinstance(row, dict)}
    planned = {page["page"]: page for page in plan.get("pages", [])}
    ooxml_pages = {row["page"]: row for row in ooxml.get("slides", [])}
    width = pptlib.inches(prs.slide_width)
    height = pptlib.inches(prs.slide_height)
    template_size = map_data.get("slide_size_in") or {}

    pages = []
    for index, slide in enumerate(prs.slides, start=1):
        page_check = next((row for row in check["pages"] if row["page"] == index), {})
        expected = planned.get(index, {})
        fonts = []
        min_sizes = []
        for shape in slide.shapes:
            rows, minimum = _effective_sizes(slide, shape)
            if rows:
                fonts.extend([dict(row, shape=shape.name) for row in rows])
                if minimum is not None:
                    min_sizes.append(minimum)
        chain = ooxml_pages.get(index, {})
        fill_row = fill_pages.get(index, {})
        placeholders = sum(1 for shape in slide.shapes if shape.is_placeholder)
        added = len(slide.shapes) - placeholders
        title_decision = fill_row.get("title") or {}
        body_decision = fill_row.get("body") or {}
        overflow_audits = page_check.get("overflow_audits") or []
        compression = fill_row.get("compression") or {
            "title": None, "body": None, "total_steps_dropped": 0, "any_compressed": False,
        }
        overflow_compression = {
            "effect": "diagnostic_only",
            "title": {
                "size_pt": title_decision.get("size_pt"),
                "requested_pt": title_decision.get("requested_pt"),
                "chosen_pt": title_decision.get("chosen_pt", title_decision.get("size_pt")),
                "steps_dropped": title_decision.get("steps_dropped", 0),
                "compressed": title_decision.get("compressed", False),
                "compression_ratio": title_decision.get("compression_ratio"),
                "estimated_height_in": title_decision.get("estimated_height_in"),
                "box_in": title_decision.get("box_in"),
                "fits": title_decision.get("fits"),
                "total_lines": title_decision.get("total_lines"),
            },
            "body": {
                "size_pt": body_decision.get("size_pt"),
                "requested_pt": body_decision.get("requested_pt"),
                "chosen_pt": body_decision.get("chosen_pt", body_decision.get("size_pt")),
                "steps_dropped": body_decision.get("steps_dropped", 0),
                "compressed": body_decision.get("compressed", False),
                "compression_ratio": body_decision.get("compression_ratio"),
                "estimated_height_in": body_decision.get("estimated_height_in"),
                "box_in": body_decision.get("box_in"),
                "fits": body_decision.get("fits"),
                "total_lines": body_decision.get("total_lines"),
            },
            "compression_steps_total": int(compression.get("total_steps_dropped") or 0),
            "compressed": bool(compression.get("any_compressed")),
            "fill_overflow_risk": bool(fill_row.get("overflow_risk")),
            "overflow_audits": overflow_audits,
            "estimated_overflow": any(item.get("would_overflow") for item in overflow_audits),
            "max_fill_ratio": max((item.get("fill_ratio") or 0 for item in overflow_audits), default=None),
        }
        page = {
            "page": index,
            "role": expected.get("role"),
            "source_has_figures_unavailable": bool(expected.get("source_has_figures_unavailable")),
            "source_figure_anchors": expected.get("source_figure_anchors") or [],
            "planned_layout": expected.get("layout_name"),
            "actual_layout": slide.slide_layout.name,
            "format_fit": {
                "slide_size_in": {"width": width, "height": height},
                "template_size_in": template_size,
                "size_match": (not template_size or
                               (abs(width - template_size.get("width", width)) <= 0.01
                                and abs(height - template_size.get("height", height)) <= 0.01)),
                "layout_name_match": slide.slide_layout.name == expected.get("layout_name"),
                "placement_ok": page_check.get("placement_ok"),
                "blocking": page_check.get("blocking"),
                "pass": (slide.slide_layout.name == expected.get("layout_name")
                         and page_check.get("placement_ok") is not False
                         and page_check.get("blocking", 0) == 0),
            },
            "inheritance_chain": {
                "slide_part": chain.get("slide_part"),
                "layout_part": chain.get("layout_part"),
                "master_part": chain.get("master_part"),
                "theme_part": chain.get("theme_part"),
                "chain": chain.get("chain"),
                "native_slide_number": chain.get("native_slide_number"),
                "native_placeholders": placeholders,
                "added_shapes": added,
                "pass": bool(chain.get("chain") and all(chain["chain"].values())
                             and chain.get("native_slide_number")),
            },
            "effective_font_pt": {
                "min": min(min_sizes) if min_sizes else None,
                "max": max(min_sizes) if min_sizes else None,
                "runs": fonts,
                "definition": "explicit run size first, then paragraph/list-style/layout/master inheritance; "
                              "not-specified is reported as null, not guessed",
            },
            "geometry_audit": _geometry(slide, prs.slide_width, prs.slide_height, page_check),
            "overflow_compression": overflow_compression,
            "deviations": page_check.get("deviations", []),
        }
        page["format_fit"]["pass"] = bool(page["format_fit"]["pass"] and page["format_fit"]["size_match"])
        pages.append(page)

    return {
        "schema": "ppt-template-fitter/page-deviations-v1",
        "package": ".",
        "deck": os.path.basename(deck_path),
        "slides": len(prs.slides),
        "ooxml": {"passed": ooxml["passed_checks"], "total": ooxml["total_checks"],
                  "all_pass": ooxml["all_pass"]},
        "source_has_figures_unavailable": bool(plan.get("source_has_figures_unavailable")),
        "source_figure_anchors": plan.get("source_figure_anchors") or [],
        "source_table_anchors": plan.get("source_table_anchors") or [],
        "pages": pages,
        "summary": {
            "pages": len(pages),
            "format_fit_pass": sum(1 for page in pages if page["format_fit"]["pass"]),
            "inheritance_pass": sum(1 for page in pages if page["inheritance_chain"]["pass"]),
            "native_slide_number": sum(1 for page in pages
                                       if page["inheritance_chain"]["native_slide_number"]),
            "geometry_pass": sum(1 for page in pages if page["geometry_audit"]["pass"]),
            "blocking": sum(len([item for item in page["deviations"] if item["level"] == "blocking"])
                            for page in pages),
            "source_figure_anchor_pages": [page["page"] for page in pages
                                            if page.get("source_has_figures_unavailable")],
            "compression_pages": [page["page"] for page in pages
                                  if page["overflow_compression"]["compressed"]],
            "compression_steps_total": sum(page["overflow_compression"]["compression_steps_total"]
                                           for page in pages),
            "overflow_estimated_pages": [page["page"] for page in pages
                                          if page["overflow_compression"]["estimated_overflow"]],
            "fill_model_risk_pages": [page["page"] for page in pages
                                       if page["overflow_compression"]["fill_overflow_risk"]],
        },
        "definition": ("One row per page. `format_fit` checks the page box and layout/placement; "
                       "`inheritance_chain` walks the saved OOXML relationships and counts native placeholders; "
                       "`effective_font_pt` resolves the run size through paragraph/list-style/layout/master; "
                       "`geometry_audit` records boxes, page bounds, overflow and title/body overlap; "
                       "`overflow_compression` records the font-ladder rungs chosen and the per-shape overflow "
                       "estimates as diagnostic evidence only, never as a status gate."),
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="per-page deviation and inheritance report")
    parser.add_argument("deck")
    parser.add_argument("--plan", default=None)
    parser.add_argument("--map", default=None)
    parser.add_argument("--log", default=None)
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)
    if not os.path.isfile(args.deck):
        print(f"deck not found: {args.deck}")
        return 2
    report = build(args.deck, args.plan, args.map, args.log)
    if args.out:
        pptlib.write_json(args.out, report)
    print(f"pages={report['summary']['pages']} format_fit={report['summary']['format_fit_pass']} "
          f"inheritance={report['summary']['inheritance_pass']} "
          f"native_slide_number={report['summary']['native_slide_number']} "
          f"geometry={report['summary']['geometry_pass']} blocking={report['summary']['blocking']}")
    return 0 if report["summary"]["blocking"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())