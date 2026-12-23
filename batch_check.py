"""batch_check.py -- audit the whole deck, page by page, against the plan.

CLI
    python batch_check.py <deck.pptx> [--plan page_plan.json] [--map template_map.json]
                          [--log fill_log.json] [--out deck_check.json]

Checks per page
    layout_name        equal to the planned layout (index and name both reported)
    title_text         non-empty and equal to the planned title
    inheritance        how many shapes are layout placeholders vs added boxes
    font_range         smallest / largest size actually applied
    overflow           re-estimated block height vs placeholder box
    picture_aspect     placed ratio vs the source image ratio
    caption_number     figure numbering sequence across the deck
    footer             footer text and page number present
    empty_placeholder  a placeholder that exists but carries no text

Checks deck wide
    page_count, missing_pages, numbering_gaps, duplicate_titles, font_outliers

Exit codes: 0 clean, 1 blocking deviations, 2 unusable input.
"""

from __future__ import annotations

import argparse
import os
import re
import sys

from pptx import Presentation
from pptx.util import Emu

import fit_text
import pptlib

MIN_FONT_PT = 9
FIGURE_NUMBER = re.compile(r"(?:图|Figure|Fig\.?)\s*(\d+)")


def _text(shapes):
    chunks = []
    for shape in shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            chunks.append(shape.text_frame.text.strip())
    return chunks


def _font_sizes(slide):
    sizes = []
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.font.size is not None and run.text.strip():
                    sizes.append(round(run.font.size.pt, 2))
    return sizes


def _placeholder_stats(slide):
    placeholders, textboxes = [], []
    for shape in slide.shapes:
        if shape.is_placeholder:
            # insert_picture() fills a picture placeholder in place: the shape stays
            # a p:sp placeholder and carries the image in a:blipFill, so shape_type
            # alone reports "no picture" (defect D-13)
            has_blip = bool(shape.element.findall(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
            placeholders.append({"idx": shape.placeholder_format.idx,
                                 "type": str(shape.placeholder_format.type).split(" (")[0],
                                 "has_text": bool(shape.text_frame.text.strip()) if shape.has_text_frame else None,
                                 "has_picture": has_blip or (shape.shape_type is not None
                                                             and "PICTURE" in str(shape.shape_type))})
        elif shape.has_text_frame:
            textboxes.append({"name": shape.name, "chars": len(shape.text_frame.text)})
    return placeholders, textboxes


def _box(shape):
    try:
        return {"left": float(shape.left), "top": float(shape.top),
                "width": float(shape.width), "height": float(shape.height)}
    except TypeError:
        return None


def _overlap_ratio(box_a, box_b):
    if not box_a or not box_b:
        return 0.0
    left = max(box_a["left"], box_b["left"])
    top = max(box_a["top"], box_b["top"])
    right = min(box_a["left"] + box_a["width"], box_b["left"] + box_b["width"])
    bottom = min(box_a["top"] + box_a["height"], box_b["top"] + box_b["height"])
    if right <= left or bottom <= top:
        return 0.0
    intersection = (right - left) * (bottom - top)
    smaller = min(box_a["width"] * box_a["height"], box_b["width"] * box_b["height"])
    return round(intersection / smaller, 4) if smaller else 0.0


def _is_picture(shape):
    """A filled picture placeholder is a <p:pic> with a blip, not a PICTURE shape type."""
    tag = shape.element.tag
    if tag.endswith("}pic"):
        return True
    return bool(shape.element.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))


def _slot_fill_rate(pages):
    total = sum(page.get("placeholder_slots", {}).get("total", 0) for page in pages)
    filled = sum(page.get("placeholder_slots", {}).get("filled", 0) for page in pages)
    return round(filled / total, 3) if total else None


# Regions used to judge *where* content landed. They mirror fill_slots.BOX_FRACTIONS
# on purpose: the same table places and audits, so a placement rule cannot drift
# from the placement code without both changing.
REGIONS = {
    "title": (0.045, 0.047, 0.910, 0.133),
    "body": (0.056, 0.207, 0.885, 0.693),
    "picture": (0.067, 0.227, 0.860, 0.533),
    "caption": (0.067, 0.780, 0.860, 0.093),
}


def _region_of(shape, width, height):
    """Which planned region holds the shape's centre (fallback: biggest overlap)."""
    box = _box(shape)
    if not box or not width or not height:
        return None
    centre_x = (box["left"] + box["width"] / 2) / width
    centre_y = (box["top"] + box["height"] / 2) / height
    for name, (left, top, span_x, span_y) in REGIONS.items():
        if left <= centre_x <= left + span_x and top <= centre_y <= top + span_y:
            return name
    overlaps = {}
    for name, (left, top, span_x, span_y) in REGIONS.items():
        left_px, top_px = left * width, top * height
        right_px, bottom_px = (left + span_x) * width, (top + span_y) * height
        inter_x = max(0.0, min(box["left"] + box["width"], right_px) - max(box["left"], left_px))
        inter_y = max(0.0, min(box["top"] + box["height"], bottom_px) - max(box["top"], top_px))
        overlaps[name] = inter_x * inter_y
    best = max(overlaps, key=overlaps.get) if overlaps else None
    return best if overlaps.get(best, 0) > 0 else None


def _paragraphs(shape):
    if not shape.has_text_frame:
        return []
    return [pptlib.plain_text(paragraph.text).strip() for paragraph in shape.text_frame.paragraphs
            if pptlib.plain_text(paragraph.text).strip()]


def _is_furniture(shape, height):
    """Footer and page-number band: excluded, they legitimately repeat the title."""
    box = _box(shape)
    return bool(box and height and box["top"] > 0.90 * height)


def _layout_picture_rect(slide):
    for placeholder in slide.slide_layout.placeholders:
        if "PICTURE" in str(placeholder.placeholder_format.type):
            return _box(placeholder)
    return None


def placement_report(slide, planned, width, height):
    """Check that each kind of content sits in the slot it belongs to.

    A layout name proves nothing on its own: a title typed into the body frame
    keeps the layout name and still ruins the page. Two rules, both
    template-independent:

      text     the planned title must be in the title placeholder, the planned
               bullets must not be; text found in the other one is reported
      picture  the picture must sit inside the layout's own picture placeholder,
               so a figure dragged down into the caption band is caught even
               though its shape type never changed
    """
    findings = []
    title_shape = slide.shapes.title
    title_text = (pptlib.plain_text(title_shape.text_frame.text).strip()
                  if title_shape is not None and title_shape.has_text_frame else "")
    body_shapes = [shape for shape in slide.shapes
                   if shape._element is not (title_shape._element if title_shape is not None else None)
                   and shape.has_text_frame and shape.text_frame.text.strip()]

    planned_title = (planned or {}).get("title") or ""
    if planned_title:
        wanted = planned_title.strip()
        for shape in body_shapes:
            if _is_furniture(shape, height):
                continue
            if wanted in _paragraphs(shape):
                findings.append({
                    "check": "content_placement", "level": "blocking",
                    "detail": f"title text sits in '{shape.name}' (placeholder idx "
                              f"{shape.placeholder_format.idx if shape.is_placeholder else 'none'}) "
                              f"while the title placeholder is {'empty' if not title_text else 'expected to hold it'}",
                })
                break

    planned_bullets = (planned or {}).get("bullets") or []
    if planned_bullets:
        wanted = planned_bullets[0]["text"].strip()
        if title_shape is not None and wanted in _paragraphs(title_shape):
            findings.append({
                "check": "content_placement", "level": "blocking",
                "detail": f"planned bullet text landed in the title slot ('{title_shape.name}') instead of body",
            })
        for shape in body_shapes:
            if wanted in _paragraphs(shape) and _is_picture(shape):
                findings.append({
                    "check": "content_placement", "level": "blocking",
                    "detail": f"planned bullet text landed in a picture placeholder ('{shape.name}')",
                })
                break

    pictures = [shape for shape in slide.shapes if _is_picture(shape)]
    planned_figure = (planned or {}).get("figure")
    if planned_figure and pictures:
        slot = _layout_picture_rect(slide)
        if slot:
            margin = slot["height"] * 0.05
            for shape in pictures:
                box = _box(shape)
                if not box:
                    continue
                centre_x = box["left"] + box["width"] / 2
                centre_y = box["top"] + box["height"] / 2
                inside = (slot["left"] - margin <= centre_x <= slot["left"] + slot["width"] + margin
                          and slot["top"] - margin <= centre_y <= slot["top"] + slot["height"] + margin)
                if not inside:
                    findings.append({
                        "check": "content_placement", "level": "blocking",
                        "detail": f"figure sits outside its picture placeholder: centre at "
                                  f"{round(centre_y / pptlib.EMU_PER_INCH, 2)} in, slot "
                                  f"{round(slot['top'] / pptlib.EMU_PER_INCH, 2)}-"
                                  f"{round((slot['top'] + slot['height']) / pptlib.EMU_PER_INCH, 2)} in",
                    })
    elif planned is not None and pictures:
        slot = _layout_picture_rect(slide)
        if slot:
            for shape in pictures:
                box = _box(shape)
                if not box:
                    continue
                centre_y = box["top"] + box["height"] / 2
                if not (slot["top"] <= centre_y <= slot["top"] + slot["height"]):
                    findings.append({
                        "check": "content_placement", "level": "warning",
                        "detail": f"unplanned picture outside the picture slot ('{shape.name}')",
                    })
    return findings


def check(deck_path, plan_path=None, map_path=None, log_path=None):
    prs = Presentation(deck_path)
    plan = pptlib.read_json(plan_path) if plan_path and os.path.isfile(plan_path) else None
    map_data = pptlib.read_json(map_path) if map_path and os.path.isfile(map_path) else None
    fill_log = pptlib.read_json(log_path) if log_path and os.path.isfile(log_path) else None

    planned_pages = {page["page"]: page for page in (plan or {}).get("pages", [])}
    deviations = []
    pages = []
    figure_numbers = []

    for index, slide in enumerate(prs.slides, start=1):
        planned = planned_pages.get(index)
        record = {"page": index, "layout_name": slide.slide_layout.name,
                  "shape_count": len(slide.shapes), "deviations": []}
        placeholders, textboxes = _placeholder_stats(slide)
        record["placeholders"] = placeholders
        record["added_textboxes"] = textboxes
        record["inheritance_ratio"] = round(len(placeholders) / max(len(slide.shapes), 1), 3)

        title_shape = slide.shapes.title
        title_text = (pptlib.plain_text(title_shape.text_frame.text).strip()
                      if title_shape is not None and title_shape.has_text_frame else "")
        record["title_text"] = title_text
        if not title_text:
            record["deviations"].append({"check": "title_text", "level": "blocking",
                                         "detail": "slide has no filled title"})
        if planned and title_text and title_text != planned["title"]:
            record["deviations"].append({"check": "title_text", "level": "warning",
                                         "detail": f"title '{title_text}' != planned '{planned['title']}'"})
        if planned and record["layout_name"] != planned["layout_name"]:
            record["deviations"].append({"check": "layout_name", "level": "warning",
                                         "detail": f"layout '{record['layout_name']}' != planned '{planned['layout_name']}'"})

        sizes = _font_sizes(slide)
        record["font_sizes"] = {"min": min(sizes) if sizes else None,
                                "max": max(sizes) if sizes else None, "distinct": sorted(set(sizes))}
        if sizes and min(sizes) < MIN_FONT_PT:
            record["deviations"].append({"check": "font_size", "level": "warning",
                                         "detail": f"font size {min(sizes)} pt below the {MIN_FONT_PT} pt floor"})

        # overflow re-estimation from what is actually on the slide; the full
        # per-shape measurements are retained as diagnostic evidence
        overflow_audits = []
        for shape in slide.shapes:
            if not shape.has_text_frame or not shape.text_frame.text.strip():
                continue
            paragraphs = [paragraph.text for paragraph in shape.text_frame.paragraphs if paragraph.text.strip()]
            if not paragraphs:
                continue
            width_in = float(shape.width or 0) / pptlib.EMU_PER_INCH
            height_in = float(shape.height or 0) / pptlib.EMU_PER_INCH
            size_pt = max([run.font.size.pt for paragraph in shape.text_frame.paragraphs
                           for run in paragraph.runs if run.font.size] or [18])
            font_family = next((run.font.name for paragraph in shape.text_frame.paragraphs
                                for run in paragraph.runs if run.font.name), None)
            needed = pptlib.block_height_in(paragraphs, width_in, size_pt, family=font_family)
            would_overflow = needed > height_in * 1.02
            overflow_audits.append({
                "shape": shape.name,
                "size_pt": round(float(size_pt), 2),
                "font_family": font_family,
                "measurement": pptlib.font_measurement_metadata(font_family),
                "box_in": {"width": round(width_in, 3), "height": round(height_in, 3)},
                "needed_in": round(needed, 3),
                "fill_ratio": round(needed / height_in, 3) if height_in else None,
                "would_overflow": bool(would_overflow),
                "rule": "estimated block height (real font advance/bbox when resolvable) > box height * 1.02",
            })
            if would_overflow:
                record["deviations"].append({
                    "check": "overflow", "level": "blocking",
                    "detail": f"'{shape.name}' needs {round(needed, 2)} in but the box is {round(height_in, 2)} in at {size_pt} pt",
                })
        record["overflow_audits"] = overflow_audits
        record["overflow_checked"] = True

        # inside the page: a shape that leaves the slide is clipped on export,
        # which shows up as "missing text" only after a PDF round trip (D-08),
        # so it is caught here from the geometry alone
        for shape in slide.shapes:
            box = _box(shape)
            if not box:
                continue
            right = box["left"] + box["width"]
            bottom = box["top"] + box["height"]
            over = {"left": round(-box["left"] / pptlib.EMU_PER_INCH, 3) if box["left"] < 0 else 0,
                    "top": round(-box["top"] / pptlib.EMU_PER_INCH, 3) if box["top"] < 0 else 0,
                    "right": round((right - prs.slide_width) / pptlib.EMU_PER_INCH, 3)
                    if right > prs.slide_width else 0,
                    "bottom": round((bottom - prs.slide_height) / pptlib.EMU_PER_INCH, 3)
                    if bottom > prs.slide_height else 0}
            if any(value > 0.05 for value in over.values()):
                record["deviations"].append({
                    "check": "inside_page", "level": "blocking",
                    "detail": f"'{shape.name}' extends past the slide by {over} in; export will clip it",
                })

        # picture aspect and caption numbering
        for shape in slide.shapes:
            if not _is_picture(shape):
                continue
            placed_ratio = None
            if shape.width and shape.height:
                placed_ratio = round(float(shape.width) / float(shape.height), 4)
            crop = pptlib.picture_crop_info(shape)
            record["picture"] = {"placed_ratio": placed_ratio,
                                 "width_in": round(float(shape.width) / pptlib.EMU_PER_INCH, 3),
                                 "height_in": round(float(shape.height) / pptlib.EMU_PER_INCH, 3),
                                 "crop": crop}
            source_ratio = None
            if fill_log:
                for slide_log in fill_log.get("slides", []):
                    if slide_log["page"] == index and slide_log.get("picture"):
                        source_ratio = slide_log["picture"]["source_ratio"]
                        if placed_ratio and abs(placed_ratio - source_ratio) / source_ratio > 0.01:
                            record["deviations"].append({
                                "check": "picture_aspect", "level": "blocking",
                                "detail": f"placed ratio {placed_ratio} vs source {source_ratio}",
                            })
                        record["picture"]["source_ratio"] = source_ratio
            if crop["applied"]:
                visible_ratio = None
                if source_ratio and crop["visible_height_fraction"] > 0:
                    visible_ratio = round(source_ratio * crop["visible_width_fraction"]
                                          / crop["visible_height_fraction"], 4)
                    record["picture"]["visible_ratio"] = visible_ratio
                record["deviations"].append({
                    "check": "picture_crop", "level": "blocking",
                    "detail": "non-zero a:srcRect crop cuts the source image; contain fit must "
                              f"show the full frame (visible ratio {visible_ratio}, placed {placed_ratio})",
                })
        for text in _text(slide.shapes):
            match = FIGURE_NUMBER.search(text)
            if match:
                figure_numbers.append({"page": index, "number": int(match.group(1))})
                break

        # empty placeholders
        for placeholder in placeholders:
            if placeholder["has_text"] is False and not placeholder["has_picture"]:
                record["deviations"].append({"check": "empty_placeholder", "level": "warning",
                                             "detail": f"placeholder idx {placeholder['idx']} ({placeholder['type']}) is empty"})

        # a planned figure page that carries no picture: the plan asked for an
        # image and the deck has none, so the paper's evidence is gone
        if planned and planned.get("figure") and not record.get("picture"):
            record["deviations"].append({"check": "picture_missing", "level": "blocking",
                                         "detail": f"page {index} is planned as a figure page "
                                                   f"({planned.get('figure', {}).get('path')}) but carries no picture"})

        # footer / page number
        page_number_found = False
        footer_found = False
        native_field_found = bool(slide.element.findall(
            ".//{http://schemas.openxmlformats.org/drawingml/2006/main}fld[@type='slidenum']"))
        for text in _text(slide.shapes):
            if text.strip() == str(index):
                page_number_found = True
            if len(text.strip()) > 8:
                footer_found = True
        record["footer"] = {"page_number": page_number_found, "footer_text": footer_found,
                            "page_number_field": native_field_found}
        if not page_number_found:
            record["deviations"].append({"check": "footer", "level": "warning",
                                         "detail": "no page number text on the slide"})
        if page_number_found and not native_field_found:
            record["deviations"].append({"check": "footer_field", "level": "warning",
                                         "detail": "page number is literal text, not a native a:fld slidenum field"})

        # title / body overlap
        if title_shape is not None:
            title_box = _box(title_shape)
            title_id = title_shape.shape_id
            for shape in slide.shapes:
                if shape.shape_id == title_id or not shape.has_text_frame:
                    continue
                ratio = _overlap_ratio(title_box, _box(shape))
                if ratio > 0.10:
                    record["deviations"].append({"check": "overlap", "level": "blocking",
                                                 "detail": f"title overlaps '{shape.name}' by {ratio * 100:.1f} %"})

        record["placeholder_slots"] = {
            "total": len(placeholders),
            "filled": sum(1 for item in placeholders
                          if item["has_text"] or item["has_picture"]),
        }
        record["slot_fill_rate"] = (
            round(record["placeholder_slots"]["filled"] / record["placeholder_slots"]["total"], 3)
            if record["placeholder_slots"]["total"] else None)

        # layout name AND content placement: a name-only match is a free pass
        placement = placement_report(slide, planned, prs.slide_width, prs.slide_height)
        record["deviations"].extend(placement)
        record["layout_name_match"] = bool(planned and record["layout_name"] == planned["layout_name"])
        record["placement_ok"] = not any(item["check"] == "content_placement" and item["level"] == "blocking"
                                         for item in placement)
        record["layout_match"] = bool(planned and record["layout_name_match"] and record["placement_ok"])

        record["blocking"] = sum(1 for item in record["deviations"] if item["level"] == "blocking")
        record["warnings"] = sum(1 for item in record["deviations"] if item["level"] == "warning")
        deviations.extend([dict(item, page=index) for item in record["deviations"]])
        pages.append(record)

    numbers = [item["number"] for item in figure_numbers]
    numbering_gaps = [numbers[i] for i in range(1, len(numbers)) if numbers[i] != numbers[i - 1] + 1]
    titles = [page["title_text"] for page in pages if page["title_text"]]
    duplicate_titles = sorted({title for title in titles if titles.count(title) > 1})
    missing_pages = sorted(set(planned_pages) - {page["page"] for page in pages}) if planned_pages else []

    summary = {
        "deck": os.path.abspath(deck_path),
        "slides": len(prs.slides),
        "planned_pages": len(planned_pages) if planned_pages else None,
        "pages_with_blocking": sum(1 for page in pages if page["blocking"]),
        "pages_with_warnings": sum(1 for page in pages if page["warnings"]),
        "blocking": sum(1 for item in deviations if item["level"] == "blocking"),
        "warnings": sum(1 for item in deviations if item["level"] == "warning"),
        "missing_pages": missing_pages,
        "figure_numbers": numbers,
        "numbering_gaps": numbering_gaps,
        "duplicate_titles": duplicate_titles,
        "min_font_pt": min([page["font_sizes"]["min"] for page in pages
                            if page["font_sizes"]["min"] is not None] or [0]) or None,
        "inheritance_ratio_mean": round(sum(page["inheritance_ratio"] for page in pages) / max(len(pages), 1), 3),
        "slot_fill_rate": _slot_fill_rate(pages),
        "slot_fill_definition": "filled placeholders / existing placeholders; it says nothing about whether the "
                                "content is right, only that no slot was left empty",
        "layout_match_rate": (round(sum(1 for page in pages if page.get("layout_match"))
                                    / len([page for page in pages if page.get("layout_name_match") is not None]), 3)
                              if any(page.get("layout_name_match") is not None for page in pages) else None),
        "layout_match_definition": "layout name equal to the plan AND no content-placement violation; "
                                   "name-only agreement is reported separately as layout_name_match",
        "placement_violations": sum(1 for item in deviations
                                    if item["check"] == "content_placement" and item["level"] == "blocking"),
        "blocking_checks": sorted({item["check"] for item in deviations if item["level"] == "blocking"}),
        "warning_checks": sorted({item["check"] for item in deviations if item["level"] == "warning"}),
        "severity_policy": "content placement, overflow, page bounds, picture aspect/crop/missing and "
                           "overlap are blocking; layout_name, font_size, empty_placeholder and footer "
                           "findings are non-blocking warnings",
        "ok": not missing_pages and not numbering_gaps and not duplicate_titles
              and all(page["blocking"] == 0 for page in pages),
    }
    return {"summary": summary, "deviations": deviations, "pages": pages,
            "thresholds": {"min_font_pt": MIN_FONT_PT, "overlap_blocking_ratio": 0.10,
                           "picture_aspect_tolerance": 0.01}}


def main(argv=None):
    parser = argparse.ArgumentParser(description="audit a filled deck against its plan")
    parser.add_argument("deck")
    parser.add_argument("--plan", default=None)
    parser.add_argument("--map", default=None)
    parser.add_argument("--log", default=None)
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)

    if not os.path.isfile(args.deck):
        print(f"deck not found: {args.deck}")
        return 2
    report = check(args.deck, args.plan, args.map, args.log)
    if args.out:
        pptlib.write_json(args.out, report)
    import json
    print(json.dumps(report["summary"], ensure_ascii=False, indent=2, sort_keys=True))
    return 0 if report["summary"]["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())