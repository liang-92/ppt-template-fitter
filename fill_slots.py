"""fill_slots.py -- put the paper into the template, keeping the template alive.

CLI
    python fill_slots.py <template.pptx> <paper.md> <out.pptx> [--plan page_plan.json]
                         [--map template_map.json] [--workdir DIR] [--keep-template-slides]

What "keeping the template alive" means here:
  * slides are created with `slides.add_slide(layout)`, so every shape is a
    layout placeholder - the master/ layout inheritance chain is real, not a
    text box that merely looks similar;
  * fonts are taken from the theme (major for titles, minor for body), not from
    a hard-coded family;
  * when a placeholder is missing, a text box is created and the deviation is
    recorded in fill_log.json instead of being hidden.

Outputs (next to out.pptx): template_map.json, page_plan.json, fill_log.json
"""

from __future__ import annotations

import argparse
import copy
import os
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

import fit_text
import plan_pages
import pptlib
import probe_template

SUB_FONT_FALLBACK = "Microsoft YaHei"

# Fallback boxes are expressed as fractions of the slide, never as absolute
# inches: a 16:9 template is 13.33 in wide and a 4:3 one only 10 in, so a
# hard-coded 11.8 in box would hang off the right edge of the 4:3 page and the
# exported PDF would silently clip half of every line (defect D-08).
BOX_FRACTIONS = {
    "title": (0.045, 0.047, 0.910, 0.133),
    "subtitle": (0.045, 0.212, 0.910, 0.060),
    "body": (0.056, 0.207, 0.885, 0.693),
    "picture": (0.067, 0.227, 0.860, 0.533),
    "caption": (0.067, 0.780, 0.860, 0.093),
    "footer": (0.041, 0.927, 0.690, 0.047),
    "page_number": (0.890, 0.927, 0.075, 0.047),
}


def box_for(kind, slide_width_emu, slide_height_emu):
    """Inches inside the slide, so a fallback shape can never leave the page."""
    width_in = float(slide_width_emu) / pptlib.EMU_PER_INCH
    height_in = float(slide_height_emu) / pptlib.EMU_PER_INCH
    left, top, width, height = BOX_FRACTIONS[kind]
    return {
        "left": Inches(round(width_in * left, 3)),
        "top": Inches(round(height_in * top, 3)),
        "width": Inches(round(width_in * width, 3)),
        "height": Inches(round(height_in * height, 3)),
        "left_in": round(width_in * left, 3),
        "top_in": round(height_in * top, 3),
        "width_in": round(width_in * width, 3),
        "height_in": round(height_in * height, 3),
    }


def _title_box_in(slide, sizes):
    """Actual title bounding box on the target slide, in inches."""
    title = slide.shapes.title
    if title is not None:
        left = pptlib.inches(title.left)
        top = pptlib.inches(title.top)
        width = pptlib.inches(title.width)
        height = pptlib.inches(title.height)
        if None not in (left, top, width, height) and width > 0 and height > 0:
            return {"left": left, "top": top, "width": width, "height": height,
                    "right": round(left + width, 3), "bottom": round(top + height, 3),
                    "source": "title_placeholder_bbox"}
    box = box_for("title", sizes["width"], sizes["height"])
    return {"left": box["left_in"], "top": box["top_in"],
            "width": box["width_in"], "height": box["height_in"],
            "right": round(box["left_in"] + box["width_in"], 3),
            "bottom": round(box["top_in"] + box["height_in"], 3),
            "source": "title_fallback_box"}


def fallback_body_box(slide, slide_width_emu, slide_height_emu):
    """Fallback body box that stays below the actual title and inside the page.

    A centred title (for example the Title Slide layout of a minimal template)
    occupies the middle of the page. The old fixed body fractions started at
    0.207 x height, which sat directly on top of that title and made a valid
    fallback deck fail the real overlap check. The returned box keeps the old
    geometry whenever it is already clear of the title, otherwise moves its top
    below the title bbox with a safety gap, stays inside the title's horizontal
    safety bounds, and stops above the footer band.
    """
    width_in = float(slide_width_emu) / pptlib.EMU_PER_INCH
    height_in = float(slide_height_emu) / pptlib.EMU_PER_INCH
    default = box_for("body", slide_width_emu, slide_height_emu)
    title = _title_box_in(slide, {"width": slide_width_emu, "height": slide_height_emu})
    gap_in = round(max(0.15, height_in * 0.025), 3)

    footer_tops = [BOX_FRACTIONS["footer"][1] * height_in]
    seen = set()
    for source in (slide.placeholders, slide.slide_layout.placeholders):
        for placeholder in source:
            marker = id(placeholder._element)
            if marker in seen:
                continue
            seen.add(marker)
            kind = str(placeholder.placeholder_format.type)
            if any(token in kind for token in ("FOOTER", "SLIDE_NUMBER", "DATE")):
                top = pptlib.inches(placeholder.top)
                if top is not None:
                    footer_tops.append(top)
    footer_ceiling = min(footer_tops) - gap_in
    canvas_bottom = height_in - max(height_in * 0.04, 0.2)
    default_bottom = round(default["top_in"] + default["height_in"], 3)
    bottom = round(min(default_bottom, footer_ceiling, canvas_bottom), 3)

    side_margin = max(width_in * 0.04, 0.2)
    title_left = min(max(title["left"], side_margin), width_in - side_margin)
    title_right = max(min(title["right"], width_in - side_margin), title_left)
    default_left = default["left_in"]
    default_right = round(default_left + default["width_in"], 3)
    left = round(max(default_left, title_left, side_margin), 3)
    right = round(min(default_right, title_right, width_in - side_margin), 3)
    if right - left < 0.5:
        left = round(max(side_margin, min(default_left, width_in - side_margin - 0.5)), 3)
        right = round(min(default_right, width_in - side_margin), 3)
    width = round(max(right - left, 0.5), 3)
    top = round(max(default["top_in"], title["bottom"] + gap_in), 3)
    height = round(max(bottom - top, 0.1), 3)
    box = {
        "left": Inches(left), "top": Inches(top),
        "width": Inches(width), "height": Inches(height),
        "left_in": left, "top_in": top, "width_in": width, "height_in": height,
        "geometry": {
            "title_box_in": {key: title[key] for key in ("left", "top", "width", "height", "right", "bottom")},
            "title_source": title["source"],
            "gap_in": gap_in,
            "body_box_in": {"left": left, "top": top, "width": width, "height": height,
                            "right": round(left + width, 3), "bottom": round(top + height, 3)},
            "footer_ceiling_in": round(footer_ceiling, 3),
            "canvas_bottom_in": round(canvas_bottom, 3),
        },
    }
    return box


def clear_slides(prs):
    xml_slides = prs.slides._sldIdLst
    removed = 0
    for slide_id in list(xml_slides):
        rel_id = slide_id.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        prs.part.drop_rel(rel_id)
        xml_slides.remove(slide_id)
        removed += 1
    return removed


def find_placeholder(slide, predicate):
    for placeholder in slide.placeholders:
        if predicate(placeholder):
            return placeholder
    return None


def _families(value):
    """Normalise a theme family entry to latin/ea/cs.

    `value` may be the new dict or the old single string; ea/cs fall back to
    latin only for the run, and the fallback is recorded in fill_log.json.
    """
    if isinstance(value, dict):
        latin = value.get("latin") or value.get("ea") or value.get("cs") or SUB_FONT_FALLBACK
        return {"latin": latin, "ea": value.get("ea") or latin, "cs": value.get("cs") or latin}
    latin = value or SUB_FONT_FALLBACK
    return {"latin": latin, "ea": latin, "cs": latin}


def apply_font(run, family, size_pt, bold=False, color=None):
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    families = _families(family)
    run.font.name = families["latin"]
    if color is not None:
        run.font.color.rgb = color
    # East Asian and complex-script typefaces must be set explicitly or
    # PowerPoint falls back for those runs. The theme's three slots are written
    # separately; an empty slot is filled from latin at run level, never by
    # rewriting theme1.xml.
    rpr = run._r.get_or_add_rPr()
    for tag, key in (("latin", "latin"), ("ea", "ea"), ("cs", "cs")):
        element = rpr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}" + tag)
        if element is None:
            from lxml import etree
            element = etree.SubElement(
                rpr, "{http://schemas.openxmlformats.org/drawingml/2006/main}" + tag)
        element.set("typeface", families[key])
    return families


def _add_line_break(paragraph):
    if hasattr(paragraph, "add_line_break"):
        paragraph.add_line_break()
        return
    from lxml import etree
    br = etree.SubElement(paragraph._p, "{http://schemas.openxmlformats.org/drawingml/2006/main}br")
    br.set("type", "soft")


def write_title_lines(frame, lines, family, size_pt):
    """Write the title as explicit lines, so the renderer cannot re-break it
    inside a word. Without this, LibreOffice chose '定量表 / 征' on page 1."""
    frame.word_wrap = True
    frame.text = ""
    paragraph = frame.paragraphs[0]
    for index, line in enumerate(lines):
        if index:
            _add_line_break(paragraph)
        run = paragraph.add_run()
        run.text = line
        apply_font(run, family, size_pt, bold=True)


def _compression_meta(decision, estimated_height_in=None):
    """Record which rung of the size ladder was chosen and how many were skipped.

    This is evidence only: it explains a reduced font size without changing the
    fitting rule or the acceptance decision.
    """
    ladder = list(decision.get("ladder") or [])
    chosen = decision.get("size_pt")
    requested = ladder[0] if ladder else chosen
    steps = 0
    if ladder and chosen is not None:
        for index, value in enumerate(ladder):
            if abs(float(value) - float(chosen)) < 1e-6:
                steps = index
                break
        else:
            steps = max(0, len(ladder) - 1)
    estimated = estimated_height_in
    if estimated is None and chosen is not None:
        estimated = round(decision.get("total_lines", 0) * chosen * 1.22 / 72.0, 3)
    return {
        "requested_pt": requested,
        "chosen_pt": chosen,
        "ladder": ladder,
        "steps_dropped": steps,
        "compressed": bool(steps > 0),
        "compression_ratio": round(float(chosen) / float(requested), 4) if requested and chosen else None,
        "estimated_height_in": estimated,
        "box_in": decision.get("box_in"),
        "fits": decision.get("fits"),
        "total_lines": decision.get("total_lines"),
        "measurement": decision.get("measurement"),
    }


def set_title(slide, text, theme, log, page, sizes):
    title = slide.shapes.title
    if title is None:
        box = box_for("title", sizes["width"], sizes["height"])
        shape = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
        frame = shape.text_frame
        frame.word_wrap = True
        log["fallbacks"].append({"page": page, "slot": "title", "kind": "missing_placeholder",
                                 "detail": f"layout has no title placeholder; text box created at "
                                           f"{box['left_in']}/{box['top_in']} in"})
        width_in, height_in = box["width_in"], box["height_in"]
    else:
        frame = title.text_frame
        width_in = pptlib.inches(title.width) or 12.0
        height_in = pptlib.inches(title.height) or 1.0
    decision = fit_text.choose_title(text, width_in, height_in,
                                     family=theme["major"]["latin"])
    write_title_lines(frame, decision["lines"], theme["major"], decision["size_pt"])
    meta = _compression_meta(decision)
    log["title"] = {"size_pt": decision["size_pt"], "total_lines": decision["total_lines"],
                    "lines": decision["lines"], "cuts_ok": decision["cuts_ok"],
                    "box_in": decision["box_in"], "fits": decision["fits"], **meta}
    return decision


def set_body(slide, bullets, theme, log, page, role, sizes):
    if not bullets:
        return None
    body = find_placeholder(slide, lambda ph: ph.placeholder_format.idx != 0 and
                            ("BODY" in str(ph.placeholder_format.type) or
                             "OBJECT" in str(ph.placeholder_format.type)))
    fallback_geometry = None
    if body is None:
        box = fallback_body_box(slide, sizes["width"], sizes["height"])
        fallback_geometry = box.get("geometry")
        body = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
        # `shape.placeholder_format` raises ValueError on a text box, so the
        # origin has to be remembered here instead of probed afterwards (D-07)
        origin = "textbox"
        log["fallbacks"].append({"page": page, "slot": "body", "kind": "missing_placeholder",
                                 "detail": f"layout has no body/content placeholder; text box created at "
                                           f"{box['left_in']}/{box['top_in']} in "
                                           f"({box['width_in']}x{box['height_in']} in), "
                                           f"below title bbox with {fallback_geometry['gap_in']} in gap",
                                 "geometry": fallback_geometry})
    else:
        origin = "placeholder"
    width_in = pptlib.inches(body.width) or 11.8
    height_in = pptlib.inches(body.height) or 5.2
    texts = [item["text"] for item in bullets]
    ladder = None
    minimum = fit_text.MINIMUM_BODY
    if origin == "textbox":
        ladder = list(fit_text.DEFAULT_LADDER) + [11, 10, 9]
        minimum = 9
    decision = fit_text.choose(texts, width_in, height_in, ladder=ladder, minimum=minimum,
                               family=theme["minor"]["latin"])
    write_texts = list(texts)
    trimmed = False
    if origin == "textbox" and not decision.get("fits"):
        # Very short remaining space below a large centred title: trim the longest
        # bullet from the end (keeping its leading text) until the honest model
        # fits, instead of extending the box up into the title.
        for _ in range(240):
            index = max(range(len(write_texts)), key=lambda item_index: len(write_texts[item_index]))
            if len(write_texts[index]) <= 10:
                break
            cut = max(10, len(write_texts[index]) - max(1, len(write_texts[index]) // 10))
            write_texts[index] = write_texts[index][:cut].rstrip() + "…"
            trimmed = True
            decision = fit_text.choose(write_texts, width_in, height_in, ladder=ladder,
                                       minimum=minimum, family=theme["minor"]["latin"])
            if decision.get("fits"):
                break
    frame = body.text_frame
    frame.word_wrap = True
    frame.text = ""
    for index, item in enumerate(bullets):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.level = 0
        run = paragraph.add_run()
        run.text = write_texts[index]
        apply_font(run, theme["minor"], decision["size_pt"])
        paragraph.space_after = Pt(round(decision["size_pt"] * 0.35, 1))
    meta = _compression_meta(decision, decision.get("estimated_height_in"))
    log["body"] = {"size_pt": decision["size_pt"], "total_lines": decision["total_lines"],
                   "box_in": decision["box_in"], "fits": decision["fits"],
                   "origin": origin, **meta}
    if fallback_geometry:
        log["body"]["fallback_geometry"] = fallback_geometry
    if trimmed:
        log["body"]["fallback_text_trimmed"] = True
    return decision


def _table_box(slide, sizes):
    """Prefer a native table placeholder, else the body placeholder, else fallback."""
    table_ph = find_placeholder(slide, lambda ph: "TABLE" in str(ph.placeholder_format.type))
    if table_ph is not None:
        return {"left": table_ph.left, "top": table_ph.top, "width": table_ph.width,
                "height": table_ph.height, "origin": "table_placeholder",
                "inherited_placeholder": True,
                "left_in": pptlib.inches(table_ph.left), "top_in": pptlib.inches(table_ph.top),
                "width_in": pptlib.inches(table_ph.width), "height_in": pptlib.inches(table_ph.height)}
    body_ph = find_placeholder(slide, lambda ph: ph.placeholder_format.idx != 0 and
                               ("BODY" in str(ph.placeholder_format.type) or
                                "OBJECT" in str(ph.placeholder_format.type)))
    if body_ph is not None:
        return {"left": body_ph.left, "top": body_ph.top, "width": body_ph.width,
                "height": body_ph.height, "origin": "body_placeholder",
                "inherited_placeholder": True,
                "left_in": pptlib.inches(body_ph.left), "top_in": pptlib.inches(body_ph.top),
                "width_in": pptlib.inches(body_ph.width), "height_in": pptlib.inches(body_ph.height)}
    box = fallback_body_box(slide, sizes["width"], sizes["height"])
    return {"left": box["left"], "top": box["top"], "width": box["width"], "height": box["height"],
            "origin": "fallback_body_box", "inherited_placeholder": False,
            "left_in": box["left_in"], "top_in": box["top_in"],
            "width_in": box["width_in"], "height_in": box["height_in"],
            "fallback_geometry": box.get("geometry")}


def _remove_empty_content_placeholders(slide):
    """Keep a table page clean: remove the now-unused body/object placeholder."""
    removed = []
    for placeholder in list(slide.placeholders):
        kind = str(placeholder.placeholder_format.type)
        if placeholder.placeholder_format.idx == 0 or "TITLE" in kind or "SLIDE_NUMBER" in kind \
                or "FOOTER" in kind or "DATE" in kind:
            continue
        if placeholder.has_text_frame and placeholder.text_frame.text.strip():
            continue
        if placeholder.element.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            continue
        placeholder._element.getparent().remove(placeholder._element)
        removed.append({"idx": placeholder.placeholder_format.idx, "type": kind})
    return removed


def add_table(slide, table, theme, log, page, sizes):
    """Insert a native DrawingML table bound to the planned markdown rows."""
    header = [str(item) for item in (table.get("header") or [])]
    rows = [[str(item) for item in row] for row in (table.get("rows") or [])]
    if not header:
        return None
    cols = max(len(header), max((len(row) for row in rows), default=0))
    header = (header + [""] * cols)[:cols]
    rows = [(row + [""] * cols)[:cols] for row in rows]
    row_count = len(rows) + 1
    box = _table_box(slide, sizes)
    width_in = float(box["width_in"])
    height_in = float(box["height_in"])
    usable_col_in = max(width_in / cols - 0.12, 0.2)
    max_cell_chars = max([len(cell) for cell in header] + [len(cell) for row in rows for cell in row] or [1])
    ladder = [16, 15, 14, 13, 12, 11, 10, 9, 8]
    size_pt = ladder[-1]
    for candidate in ladder:
        fits_height = row_count * candidate * 1.55 / 72.0 <= max(height_in, 0.5)
        fits_width = max_cell_chars * candidate * 0.58 / 72.0 <= usable_col_in
        if fits_height and fits_width:
            size_pt = candidate
            break
    width_in = max(width_in, cols * 0.25)
    height_in = max(height_in, row_count * 0.22)
    row_h_in = min(0.62, height_in / row_count)
    row_h_in = max(row_h_in, min(height_in / row_count, 0.22))
    table_shape = slide.shapes.add_table(row_count, cols, box["left"], box["top"],
                                         Inches(width_in), Inches(row_h_in * row_count))
    table_obj = table_shape.table
    for index in range(cols):
        table_obj.columns[index].width = Inches(width_in / cols)
    for index in range(row_count):
        table_obj.rows[index].height = Inches(row_h_in)
    all_rows = [header] + rows
    for row_index, values in enumerate(all_rows):
        is_header = row_index == 0
        for col_index, value in enumerate(values):
            cell = table_obj.cell(row_index, col_index)
            cell.text = ""
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            try:
                cell.margin_left = Inches(0.05)
                cell.margin_right = Inches(0.05)
                cell.margin_top = Inches(0.03)
                cell.margin_bottom = Inches(0.03)
            except Exception:
                pass
            cell.fill.solid()
            if is_header:
                cell.fill.fore_color.rgb = RGBColor(0x1F, 0x4E, 0x79)
            else:
                cell.fill.fore_color.rgb = RGBColor(0xF2, 0xF5, 0xF8) if row_index % 2 == 0 \
                    else RGBColor(0xFF, 0xFF, 0xFF)
            frame = cell.text_frame
            frame.word_wrap = True
            paragraph = frame.paragraphs[0]
            paragraph.alignment = PP_ALIGN.LEFT
            run = paragraph.add_run()
            run.text = value
            apply_font(run, theme["minor"], size_pt, bold=is_header,
                       color=RGBColor(0xFF, 0xFF, 0xFF) if is_header else RGBColor(0x1A, 0x1A, 0x1A))
    meta = {
        "shape_id": table_shape.shape_id,
        "shape_name": table_shape.name,
        "rows": row_count,
        "cols": cols,
        "data_rows": len(rows),
        "cells": row_count * cols,
        "header": header,
        "row_values": rows,
        "size_pt": size_pt,
        "origin": box["origin"],
        "inherited_placeholder": bool(box["inherited_placeholder"]),
        "fallback_box_used": not bool(box["inherited_placeholder"]),
        "fallback_geometry": box.get("fallback_geometry"),
        "box_in": {"left": round(box["left_in"] or 0.0, 3), "top": round(box["top_in"] or 0.0, 3),
                   "width": round(width_in, 3), "height": round(row_h_in * row_count, 3)},
        "source_line": table.get("source_line"),
        "caption": table.get("caption"),
        "binding": "native DrawingML table (a:tbl) placed in the planned template area",
    }
    log["table"] = meta
    log["table"]["unused_placeholders_removed"] = _remove_empty_content_placeholders(slide)
    return table_shape


def write_notes(slide, page, log):
    """Write paper-derived speaker notes onto the slide's notes page."""
    text = str(page.get("notes") or "").strip()
    if not text:
        return None
    frame = slide.notes_slide.notes_text_frame
    frame.text = text
    meta = {"present": bool(frame.text.strip()), "chars": len(frame.text),
            "source": "page_plan.notes", "effect": "diagnostic_only"}
    log["notes"] = meta
    return meta


def place_picture(slide, figure, base_dir, theme, log, page, sizes):
    path = figure["path"]
    if not os.path.isabs(path):
        candidate = os.path.join(base_dir, path)
        path = candidate if os.path.isfile(candidate) else path
    if not os.path.isfile(path):
        log["fallbacks"].append({"page": page, "slot": "picture",
                                 "kind": "missing_image",
                                 "detail": f"image not found: {figure['path']}; page left without the figure"})
        log.setdefault("invalid_media", []).append({
            "page": page, "source": figure.get("path"), "kind": "missing_image",
            "detail": f"image file does not exist: {figure.get('path')}"})
        return None

    from PIL import Image
    try:
        with Image.open(path) as image:
            image.verify()
        with Image.open(path) as image:
            source_ratio = image.width / image.height
    except Exception as exc:
        detail = f"invalid image source {figure['path']}: {type(exc).__name__}: {exc}"
        log["fallbacks"].append({"page": page, "slot": "picture", "kind": "invalid_image",
                                 "detail": detail + "; page left without the figure"})
        log.setdefault("invalid_media", []).append({
            "page": page, "source": figure.get("path"), "kind": "invalid_image",
            "detail": detail})
        return None

    target = find_placeholder(slide, lambda ph: "PICTURE" in str(ph.placeholder_format.type))
    if target is None:
        # a PICTURE placeholder is not cloned onto new slides by python-pptx
        target = pptlib.ensure_picture_placeholder(slide)
    if target is not None:
        left, top = target.left, target.top
        box_w, box_h = target.width, target.height
        # insert_picture() returns the placeholder picture; slide.shapes[-1] is a
        # different shape (defect D-02), so the returned object must be used
        picture = target.insert_picture(path)
        # insert_picture() auto-crops the image to fill the placeholder box
        # (a:srcRect). We immediately contain-fit and centre it ourselves, so
        # keeping that crop would cut the figure and stretch the visible strip.
        removed_insert_crop = pptlib.clear_picture_crop(picture)
        inherited = True
    else:
        box = box_for("picture", sizes["width"], sizes["height"])
        left, top = box["left"], box["top"]
        box_w, box_h = box["width"], box["height"]
        picture = slide.shapes.add_picture(path, left, top, width=box_w)
        removed_insert_crop = None
        inherited = False
        log["fallbacks"].append({"page": page, "slot": "picture", "kind": "missing_placeholder",
                                 "detail": f"layout has no picture placeholder; image box placed at "
                                           f"{box['left_in']}/{box['top_in']} in"})

    box_w_in = float(box_w) / pptlib.EMU_PER_INCH
    box_h_in = float(box_h) / pptlib.EMU_PER_INCH
    # contain, never stretch or crop: pick the axis that fills the box without
    # overflow, then centre the shorter axis inside the placeholder box
    if source_ratio >= box_w_in / box_h_in:
        width_in = box_w_in
        height_in = box_w_in / source_ratio
    else:
        height_in = box_h_in
        width_in = box_h_in * source_ratio
    left_in = float(left) / pptlib.EMU_PER_INCH + (box_w_in - width_in) / 2.0
    top_in = float(top) / pptlib.EMU_PER_INCH + (box_h_in - height_in) / 2.0
    picture.left = Inches(left_in)
    picture.top = Inches(top_in)
    picture.width = Inches(width_in)
    picture.height = Inches(height_in)

    log["picture"] = {
        "source": os.path.abspath(path),
        "box_in": {"width": round(box_w_in, 3), "height": round(box_h_in, 3)},
        "placed_in": {"width": round(width_in, 3), "height": round(height_in, 3)},
        "placed_at_in": {"left": round(left_in, 3), "top": round(top_in, 3)},
        "source_ratio": round(source_ratio, 4),
        "placed_ratio": round(width_in / height_in, 4),
        "aspect_preserved": abs(source_ratio - width_in / height_in) < 0.01,
        "inherited_placeholder": inherited,
        "insert_crop_removed": removed_insert_crop,
        "crop_free": not pptlib.picture_crop_info(picture)["applied"],
    }
    if figure.get("caption"):
        caption_box = find_placeholder(slide, lambda ph: ph.placeholder_format.idx != 0 and
                                       "BODY" in str(ph.placeholder_format.type))
        if caption_box is None:
            box = box_for("caption", sizes["width"], sizes["height"])
            caption_box = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
            caption_box.text_frame.word_wrap = True
            log["fallbacks"].append({"page": page, "slot": "caption", "kind": "missing_placeholder",
                                     "detail": f"no caption body placeholder; text box created at "
                                               f"{box['left_in']}/{box['top_in']} in"})
        frame = caption_box.text_frame
        frame.word_wrap = True
        frame.text = ""
        paragraph = frame.paragraphs[0]
        run = paragraph.add_run()
        number = figure.get("number")
        run.text = f"图 {number}. {figure['caption']}" if number else figure["caption"]
        apply_font(run, theme["minor"], 12)
        log["caption"] = {"chars": len(figure["caption"]), "size_pt": 12}
    return picture


def _add_native_slide_number(paragraph, page_index, family, size_pt, color=None):
    """Append a real DrawingML slide-number field, not the literal text.

    The field is `<a:fld type="slidenum">`; PowerPoint updates it when pages are
    inserted or reordered. A plain text box would freeze the number and is the
    defect this replaces.
    """
    families = _families(family)
    paragraph.alignment = PP_ALIGN.RIGHT
    field = paragraph._p.makeelement(qn("a:fld"), {})
    field.set("id", "{00000000-0000-0000-0000-%012d}" % int(page_index))
    field.set("type", "slidenum")
    rpr = field.makeelement(qn("a:rPr"), {})
    rpr.set("lang", "en-US")
    rpr.set("sz", str(int(round(size_pt * 100))))
    if color is not None:
        fill = rpr.makeelement(qn("a:solidFill"), {})
        srgb = fill.makeelement(qn("a:srgbClr"), {"val": str(color)})
        fill.append(srgb)
        rpr.append(fill)
    for tag, key in (("a:latin", "latin"), ("a:ea", "ea"), ("a:cs", "cs")):
        node = rpr.makeelement(qn(tag), {"typeface": families[key]})
        rpr.append(node)
    field.append(rpr)
    text = field.makeelement(qn("a:t"), {})
    text.text = str(page_index)
    field.append(text)
    paragraph._p.append(field)
    return field


def _placeholder_of_type(slide, marker):
    for placeholder in slide.placeholders:
        if marker in str(placeholder.placeholder_format.type):
            return placeholder
    return None


def add_page_number(slide, page_index, theme, log, sizes):
    """Place only the native slide-number field; no footer sentence."""
    number_placeholder = _placeholder_of_type(slide, "SLIDE_NUMBER")
    if number_placeholder is not None:
        number_box = number_placeholder
        number_origin = "placeholder"
    else:
        number = box_for("page_number", sizes["width"], sizes["height"])
        number_box = slide.shapes.add_textbox(number["left"], number["top"],
                                               number["width"], number["height"])
        number_origin = "textbox"
    number_frame = number_box.text_frame
    number_frame.word_wrap = True
    number_frame.text = ""
    _add_native_slide_number(number_frame.paragraphs[0], page_index, theme["minor"], 10,
                             color=RGBColor(0x70, 0x70, 0x70))
    log["page_number"] = {"page": page_index, "source": number_origin,
                          "field": "a:fld type=slidenum", "size_pt": 10}
    return number_box


def add_footer(slide, page_index, paper_title, theme, log, sizes):
    footer = box_for("footer", sizes["width"], sizes["height"])
    footer_placeholder = _placeholder_of_type(slide, "FOOTER")
    if footer_placeholder is not None:
        box = footer_placeholder
        origin = "placeholder"
    else:
        box = slide.shapes.add_textbox(footer["left"], footer["top"], footer["width"], footer["height"])
        origin = "textbox"
    frame = box.text_frame
    frame.word_wrap = True
    frame.text = ""
    run = frame.paragraphs[0].add_run()
    run.text = paper_title[:48]
    apply_font(run, theme["minor"], 10, color=RGBColor(0x70, 0x70, 0x70))

    number_placeholder = _placeholder_of_type(slide, "SLIDE_NUMBER")
    number_origin = "placeholder" if number_placeholder is not None else "textbox"
    add_page_number(slide, page_index, theme, log, sizes)
    log["footer"] = {"text": paper_title[:48], "page_number": page_index,
                     "size_pt": 10, "footer_source": origin,
                     "page_number_source": number_origin,
                     "page_number_field": "a:fld type=slidenum"}


def fill(template_path, paper_path, out_path, map_path=None, plan_path=None, keep_template_slides=False):
    workdir = os.path.dirname(os.path.abspath(out_path)) or "."
    os.makedirs(workdir, exist_ok=True)
    if not map_path:
        map_path = os.path.join(workdir, "template_map.json")
        pptlib.write_json(map_path, probe_template.probe(template_path))
    map_data = pptlib.read_json(map_path)

    if not plan_path:
        paper = pptlib.parse_paper(paper_path)
        plan_path = os.path.join(workdir, "page_plan.json")
        pptlib.write_json(plan_path, plan_pages.build_plan(paper, map_data))
    plan = pptlib.read_json(plan_path)

    prs = Presentation(template_path)
    removed = 0
    if not keep_template_slides:
        removed = clear_slides(prs)

    theme_fonts = map_data["theme"]["fonts"]
    theme = {
        "major": theme_fonts.get("major_families") or {"latin": theme_fonts.get("major") or SUB_FONT_FALLBACK,
                                                       "ea": theme_fonts.get("major") or SUB_FONT_FALLBACK,
                                                       "cs": theme_fonts.get("major") or SUB_FONT_FALLBACK},
        "minor": theme_fonts.get("minor_families") or {"latin": theme_fonts.get("minor") or SUB_FONT_FALLBACK,
                                                       "ea": theme_fonts.get("minor") or SUB_FONT_FALLBACK,
                                                       "cs": theme_fonts.get("minor") or SUB_FONT_FALLBACK},
    }
    theme = {key: _families(value) for key, value in theme.items()}

    log = {"template": os.path.abspath(template_path), "paper": os.path.abspath(paper_path),
           "output": os.path.abspath(out_path), "template_slides_removed": removed,
           "theme_fonts_used": theme,
           "font_availability": {
               "major": pptlib.font_availability(theme["major"]["latin"]),
               "minor": pptlib.font_availability(theme["minor"]["latin"]),
           },
           "slides": [], "fallbacks": [], "invalid_media": [],
           "rules": {
               "slide_creation": "slides.add_slide(layout) so placeholders inherit from the layout",
               "fonts": "major typeface for titles, minor for body, both read from theme1.xml",
               "pictures": "contain fit, aspect ratio preserved to within 1 %",
               "overflow": "font ladder from fit_text.py using real FreeType advance for the resolved "
                           "font (em model only when unavailable) and font-bbox line factor; "
                           "font substitution is recorded as a warning/degradation without downgrading a valid deck",
               "tables": "native DrawingML table from markdown pipe rows, placed in table/body placeholder geometry",
               "notes": "speaker notes derived from the same source lines stored on each slide notes page",
           }}

    layout_by_index = {entry["index"]: entry for entry in map_data["layouts"]}
    sizes = {"width": prs.slide_width, "height": prs.slide_height}
    for page in plan["pages"]:
        entry = layout_by_index.get(page["layout_index"])
        if entry is None:
            raise RuntimeError(f"page {page['page']}: layout index {page['layout_index']} not in template map")
        layout = prs.slide_layouts[page["layout_index"]]
        name_matches = layout.name == page["layout_name"]
        slide = prs.slides.add_slide(layout)

        page_log = {"page": page["page"], "role": page["role"],
                    "layout_name": layout.name, "layout_name_matches_plan": name_matches,
                    "layout_index": page["layout_index"],
                    "placeholder_types": [str(ph.placeholder_format.type).split(" (")[0]
                                          for ph in slide.placeholders],
                    "fallbacks": []}
        local_log = {"fallbacks": page_log["fallbacks"]}
        if not name_matches:
            local_log["fallbacks"].append({"page": page["page"], "slot": "layout",
                                           "kind": "layout_name_mismatch",
                                           "detail": f"planned layout '{page['layout_name']}' has index "
                                                     f"{page['layout_index']} which is now '{layout.name}'; index wins, deviation recorded"})

        title_decision = set_title(slide, page["title"], theme, local_log, page["page"], sizes)
        page_log["title"] = local_log.get("title")
        if page["role"] == "cover":
            subtitle = find_placeholder(slide, lambda ph: "SUBTITLE" in str(ph.placeholder_format.type))
            if subtitle is not None and page.get("subtitle"):
                frame = subtitle.text_frame
                frame.text = page["subtitle"]
                run = frame.paragraphs[0].runs[0] if frame.paragraphs[0].runs else frame.paragraphs[0].add_run()
                run.text = page["subtitle"]
                apply_font(run, theme["minor"], 18)
                page_log["subtitle"] = {"chars": len(page["subtitle"]), "size_pt": 18}
            elif page.get("subtitle"):
                box = box_for("subtitle", sizes["width"], sizes["height"])
                shape = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
                frame = shape.text_frame
                frame.word_wrap = True
                frame.text = ""
                run = frame.paragraphs[0].add_run()
                run.text = page["subtitle"]
                apply_font(run, theme["minor"], 18)
                local_log["fallbacks"].append({"page": page["page"], "slot": "subtitle",
                                               "kind": "missing_placeholder",
                                               "detail": f"cover layout has no subtitle placeholder; text box created at "
                                                         f"{box['left_in']}/{box['top_in']} in"})
                page_log["subtitle"] = {"chars": len(page["subtitle"]), "size_pt": 18,
                                        "fallback_box": True}

        body_decision = set_body(slide, page["bullets"], theme, local_log, page["page"], page["role"], sizes)
        page_log["body"] = local_log.get("body")

        if page.get("figure"):
            place_picture(slide, page["figure"], os.path.dirname(os.path.abspath(paper_path)),
                          theme, local_log, page["page"], sizes)
            page_log["picture"] = local_log.get("picture")
            page_log["caption"] = local_log.get("caption")

        if page.get("table"):
            add_table(slide, page["table"], theme, local_log, page["page"], sizes)
            page_log["table"] = local_log.get("table")

        write_notes(slide, page, local_log)
        page_log["notes"] = local_log.get("notes")

        add_footer(slide, page["page"], plan["title"] or "", theme, local_log, sizes)
        page_log["footer"] = local_log.get("footer")
        title_meta = _compression_meta(title_decision or {})
        body_meta = _compression_meta(body_decision or {}, (body_decision or {}).get("estimated_height_in")) \
            if body_decision else None
        page_log["compression"] = {
            "title": title_meta if title_decision else None,
            "body": body_meta,
            "total_steps_dropped": int((title_meta or {}).get("steps_dropped", 0))
                                  + int((body_meta or {}).get("steps_dropped", 0)),
            "any_compressed": bool((title_meta or {}).get("compressed")
                                   or (body_meta or {}).get("compressed")),
            "table": ({"font_pt": page_log["table"]["size_pt"],
                       "rows": page_log["table"]["rows"], "cols": page_log["table"]["cols"],
                       "effect": "diagnostic_only"} if page_log.get("table") else None),
            "note": "font ladder rung chosen by fit_text; recorded for audit, not a separate gate",
        }
        page_log["overflow_risk"] = bool((title_decision and not title_decision["fits"]) or
                                         (body_decision and not body_decision["fits"]))
        log["slides"].append(page_log)
        log["fallbacks"].extend(local_log["fallbacks"])

    prs.save(out_path)
    pptlib.normalise_package(out_path)
    log["output_sha256"] = pptlib.sha256_file(out_path)
    log["slide_count"] = len(prs.slides)
    log["deviations"] = [{"page": item["page"], "slot": item["slot"], "detail": item["detail"]}
                         for item in log["fallbacks"]]
    pptlib.write_json(os.path.join(workdir, "fill_log.json"), log)
    return {"output": os.path.abspath(out_path),
            "slides": len(prs.slides),
            "map_path": os.path.abspath(map_path),
            "plan_path": os.path.abspath(plan_path),
            "log_path": os.path.abspath(os.path.join(workdir, "fill_log.json")),
            "deviations": len(log["deviations"])}


def main(argv=None):
    parser = argparse.ArgumentParser(description="fill a pptx template from a paper")
    parser.add_argument("template")
    parser.add_argument("paper")
    parser.add_argument("out")
    parser.add_argument("--plan", default=None)
    parser.add_argument("--map", default=None)
    parser.add_argument("--keep-template-slides", action="store_true")
    args = parser.parse_args(argv)
    for path in (args.template, args.paper):
        if not os.path.isfile(path):
            print(f"input missing: {path}")
            return 2
    summary = fill(args.template, args.paper, args.out, args.map, args.plan,
                   args.keep_template_slides)
    print(f"wrote {summary['output']} ({summary['slides']} slides, {summary['deviations']} deviations)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
