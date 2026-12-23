"""adapt_deck.py -- re-layout an existing deck without touching its content.

The case definition says some cases hand over an *actual starting deck* where the
edit/adapt path is the required one, not "build a deck from a blank template".
This module is that path: read the given deck slide by slide, keep its page order
and its words, and only swap the layout underneath.

CLI
    python adapt_deck.py <source.pptx> <template.pptx> <out_dir> [--name deck.pptx]

Guarantees, all checked after writing and recorded in adapt_report.json
    order      the output has the same number of slides in the same order
    content    each slide's content signature (kind + text, and the image bytes'
               sha256) is byte-equal before and after
    layout     each output slide uses a layout from the target template, chosen
               by role (cover / content / picture), not by the source layout name

Content signature: [("title", text), ("body", [[level, text], ...]), ("picture", sha256)]
Comparing signatures is what makes "same content" falsifiable instead of a claim.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys

from pptx import Presentation

import fill_slots
import pptlib
import probe_template


def _paragraph_runs(text_frame):
    rows = []
    for paragraph in text_frame.paragraphs:
        text = pptlib.plain_text(paragraph.text)
        if text.strip():
            rows.append([paragraph.level, text])
    return rows


def _is_picture_shape(shape):
    """A picture placeholder that has been filled stays a `p:sp` with a blipFill.

    `shape_type` therefore still reports PLACEHOLDER, and only the blip proves an
    image is there (same lesson as batch_check D-13).
    """
    if shape.element.tag.endswith("}pic"):
        return True
    if shape.shape_type is not None and "PICTURE" in str(shape.shape_type):
        return True
    return bool(shape.element.findall(
        ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))


def _is_page_number(shape, index, width, height):
    """A page number is furniture, not content: excluded from the signature."""
    if not shape.has_text_frame:
        return False
    if shape.element.findall(
            ".//{http://schemas.openxmlformats.org/drawingml/2006/main}fld[@type='slidenum']"):
        return True
    if index is None:
        return False
    if shape.text_frame.text.strip() != str(index):
        return False
    box = shape.left, shape.top
    if box[0] is None or box[1] is None:
        return False
    return box[0] > 0.85 * width and box[1] > 0.90 * height


def slide_signature(slide, index=None, width=None, height=None):
    """What the slide says, independent of which layout carries it."""
    title_text, body, pictures = "", [], []
    title_shape = slide.shapes.title
    # python-pptx builds a new proxy per access, so `is` never matches: compare
    # the underlying XML element (defect D-23)
    title_element = title_shape._element if title_shape is not None else None
    if title_shape is not None and title_shape.has_text_frame:
        title_text = pptlib.plain_text(title_shape.text_frame.text).strip()
    for shape in slide.shapes:
        if shape._element is title_element:
            continue
        if _is_picture_shape(shape):
            pictures.append(hashlib.sha256(shape.image.blob).hexdigest())
        elif _is_page_number(shape, index, width, height):
            continue
        elif shape.has_text_frame and shape.text_frame.text.strip():
            body.append(_paragraph_runs(shape.text_frame))
    return {"title": title_text, "body": body, "pictures": pictures}


def _floating_text_shapes(slide, index=None, width=None, height=None):
    """Text that lives in a free-standing box, not in a placeholder.

    Such text still counts as content (it is in the signature), but when the deck
    is re-laid-out it is written into the body placeholder, so its old position is
    gone. Counting it in the report keeps that trade-off visible instead of silent.
    The page number is furniture and is not counted.
    """
    rows = []
    for shape in slide.shapes:
        if shape.is_placeholder:
            continue
        if not shape.has_text_frame or not shape.text_frame.text.strip():
            continue
        if _is_page_number(shape, index, width, height):
            continue
        rows.append(shape.text_frame.text.strip())
    return rows


def signature_digest(signature):
    return hashlib.sha256(json.dumps(signature, ensure_ascii=False, sort_keys=True)
                          .encode("utf-8")).hexdigest()


def _drop_empty_placeholders(slide):
    """Remove placeholders that stayed empty, so no dashed 'click to add' box ships.

    Only body-ish placeholders are considered: the title is handled above and a
    filled picture placeholder carries a blip, so it is never empty.
    """
    removed = []
    for placeholder in list(slide.placeholders):
        if _is_picture_shape(placeholder):
            continue
        if placeholder.has_text_frame and placeholder.text_frame.text.strip():
            continue
        element = placeholder._element
        element.getparent().remove(element)
        removed.append(str(placeholder.placeholder_format.idx))
    return removed


def _role_for(signature, index, total):
    if index == 0:
        return "cover"
    if signature["pictures"] and not signature["body"]:
        return "picture"
    return "content"


def _layout_index(map_data, role):
    entry = map_data["roles"].get(role) or {}
    if entry.get("layout_index") is not None:
        return entry["layout_index"], entry["layout_name"], entry.get("rule", "")
    fallback = next((item for item in map_data["layouts"] if item["title_placeholder"]), None)
    if fallback:
        return fallback["index"], fallback["name"], "fallback: first layout with a title placeholder"
    return 0, map_data["layouts"][0]["name"], "fallback: first layout"


def _find_body_placeholder(slide):
    for placeholder in slide.placeholders:
        if placeholder.placeholder_format.idx == 0:
            continue
        kind = str(placeholder.placeholder_format.type)
        if "BODY" in kind or "OBJECT" in kind:
            return placeholder
    return None


def _find_picture_placeholder(slide):
    return pptlib.ensure_picture_placeholder(slide)


def _theme_for(map_data):
    fonts = map_data["theme"]["fonts"]
    return {
        "major": fill_slots._families(fonts.get("major_families")
                                      or fonts.get("major") or fill_slots.SUB_FONT_FALLBACK),
        "minor": fill_slots._families(fonts.get("minor_families")
                                      or fonts.get("minor") or fill_slots.SUB_FONT_FALLBACK),
    }


def adapt(source_path, template_path, out_dir, out_name="deck.pptx"):
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, out_name)
    map_data = probe_template.probe(template_path)
    pptlib.write_json(os.path.join(out_dir, "template_map.json"), map_data)

    source = Presentation(source_path)
    signatures = [slide_signature(slide, i + 1, source.slide_width, source.slide_height)
                  for i, slide in enumerate(source.slides)]

    target = Presentation(template_path)
    fill_slots.clear_slides(target)
    theme = _theme_for(map_data)
    widths = {"width": target.slide_width, "height": target.slide_height}
    log = {"slides": [], "fallbacks": [], "deviations": []}

    for index, source_slide in enumerate(source.slides):
        signature = signatures[index]
        role = _role_for(signature, index, len(signatures))
        layout_index, layout_name, rule = _layout_index(map_data, role)
        slide = target.slides.add_slide(target.slide_layouts[layout_index])

        title_shape = slide.shapes.title
        if signature["title"]:
            if title_shape is None:
                box = fill_slots.box_for("title", widths["width"], widths["height"])
                title_shape = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
                log["fallbacks"].append({"page": index + 1, "slot": "title",
                                         "detail": "target layout has no title placeholder; title text box added"})
            frame = title_shape.text_frame
            decision = fill_slots.fit_text.choose_title(
                signature["title"], pptlib.inches(title_shape.width) or 11.0,
                pptlib.inches(title_shape.height) or 1.0,
                family=theme["major"]["latin"])
            fill_slots.write_title_lines(frame, decision["lines"], theme["major"], decision["size_pt"])

        if signature["body"]:
            body_shape = _find_body_placeholder(slide)
            if body_shape is None:
                box = fill_slots.fallback_body_box(slide, widths["width"], widths["height"])
                body_shape = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
                log["fallbacks"].append({"page": index + 1, "slot": "body",
                                         "detail": "target layout has no body placeholder; body text box added at "
                                                   f"{box['left_in']}/{box['top_in']} in below title bbox",
                                         "geometry": box.get("geometry")})
            paragraphs = [text for block in signature["body"] for _, text in block]
            ladder = None
            minimum = fill_slots.fit_text.MINIMUM_BODY
            if not body_shape.is_placeholder:
                ladder = list(fill_slots.fit_text.DEFAULT_LADDER) + [11, 10, 9]
                minimum = 9
            decision = fill_slots.fit_text.choose(
                paragraphs, pptlib.inches(body_shape.width) or 11.8,
                pptlib.inches(body_shape.height) or 5.2,
                ladder=ladder, minimum=minimum,
                family=theme["minor"]["latin"])
            frame = body_shape.text_frame
            frame.word_wrap = True
            frame.text = ""
            first = True
            for block in signature["body"]:
                for level, text in block:
                    paragraph = frame.paragraphs[0] if first else frame.add_paragraph()
                    first = False
                    paragraph.level = level
                    run = paragraph.add_run()
                    run.text = text
                    fill_slots.apply_font(run, theme["minor"], decision["size_pt"])

        for blob_hash in signature["pictures"]:
            blob = next(shape.image.blob for shape in source_slide.shapes
                        if shape.shape_type is not None and "PICTURE" in str(shape.shape_type)
                        and hashlib.sha256(shape.image.blob).hexdigest() == blob_hash)
            placeholder = _find_picture_placeholder(slide)
            if placeholder is not None:
                box_left, box_top = placeholder.left, placeholder.top
                box_w, box_h = placeholder.width, placeholder.height
                picture = placeholder.insert_picture(_image_stream(blob))
                # insert_picture() auto-crops to fill the placeholder; clear the
                # crop and contain-fit + centre so no figure pixels are lost
                pptlib.clear_picture_crop(picture)
                pixel_w, pixel_h = picture.image.size
                source_ratio = float(pixel_w) / float(pixel_h)
                box_w_in = float(box_w) / pptlib.EMU_PER_INCH
                box_h_in = float(box_h) / pptlib.EMU_PER_INCH
                if source_ratio >= box_w_in / box_h_in:
                    width_in = box_w_in
                    height_in = box_w_in / source_ratio
                else:
                    height_in = box_h_in
                    width_in = box_h_in * source_ratio
                from pptx.util import Inches
                picture.left = Inches(float(box_left) / pptlib.EMU_PER_INCH
                                      + (box_w_in - width_in) / 2.0)
                picture.top = Inches(float(box_top) / pptlib.EMU_PER_INCH
                                     + (box_h_in - height_in) / 2.0)
                picture.width = Inches(width_in)
                picture.height = Inches(height_in)
            else:
                import io
                from pptx.util import Inches
                box = fill_slots.box_for("picture", widths["width"], widths["height"])
                slide.shapes.add_picture(io.BytesIO(blob), box["left"], box["top"],
                                         width=box["width"], height=box["height"])
                log["fallbacks"].append({"page": index + 1, "slot": "picture",
                                         "detail": "target layout has no picture placeholder; image box added"})

        # an empty placeholder would export as a dashed "click to add" box
        _drop_empty_placeholders(slide)

        # furniture: a native page-number field, placed where the target layout
        # expects it. It is decoration, excluded from the content signature by
        # _is_page_number.
        fill_slots.add_page_number(slide, index + 1, theme, log, widths)

        log["slides"].append({"page": index + 1, "role": role, "layout": layout_name,
                              "layout_rule": rule, "source_layout": source_slide.slide_layout.name})

    target.save(out_path)
    pptlib.normalise_package(out_path)

    # ---- verify: same count, same order, same content
    produced = Presentation(out_path)
    rows, preserved = [], True
    for index, slide in enumerate(produced.slides):
        before = signatures[index] if index < len(signatures) else None
        after = slide_signature(slide, index + 1, produced.slide_width, produced.slide_height)
        digest_before = signature_digest(before) if before else None
        digest_after = signature_digest(after)
        same = digest_before == digest_after
        preserved = preserved and same
        rows.append({"page": index + 1,
                     "content_sha256_before": digest_before,
                     "content_sha256_after": digest_after,
                     "equal": same,
                     "layout": slide.slide_layout.name,
                     "source_layout": (source.slides[index].slide_layout.name
                                       if index < len(source.slides) else None)})

    report = {
        "source": os.path.abspath(source_path),
        "template": os.path.abspath(template_path),
        "output": os.path.abspath(out_path),
        "slides_source": len(source.slides),
        "slides_output": len(produced.slides),
        "same_count": len(source.slides) == len(produced.slides),
        "content_preserved": bool(preserved and len(source.slides) == len(produced.slides)),
        "pages": rows,
        "layout_changes": sum(1 for row in rows if row["layout"] != row["source_layout"]),
        "floating_text_shapes": {
            "before": sum(len(_floating_text_shapes(s, i + 1, source.slide_width, source.slide_height))
                          for i, s in enumerate(source.slides)),
            "after": sum(len(_floating_text_shapes(s, i + 1, produced.slide_width, produced.slide_height))
                         for i, s in enumerate(produced.slides)),
            "note": "free-standing text boxes are kept as words (they enter the body "
                    "placeholder), their old position is not preserved",
        },
        "fallbacks": log["fallbacks"],
        "definition": "content signature = title text + body paragraphs (level, text) + image sha256; "
                      "a page passes only when its signature is identical in both decks",
    }
    pptlib.write_json(os.path.join(out_dir, "adapt_report.json"), report)
    return report


def _image_stream(blob):
    import io
    return io.BytesIO(blob)


def main(argv=None):
    parser = argparse.ArgumentParser(description="re-layout an existing deck, keeping its content")
    parser.add_argument("source")
    parser.add_argument("template")
    parser.add_argument("out_dir")
    parser.add_argument("--name", default="deck.pptx")
    args = parser.parse_args(argv)
    for path in (args.source, args.template):
        if not os.path.isfile(path):
            print(f"input missing: {path}")
            return 2
    report = adapt(args.source, args.template, args.out_dir, args.name)
    print(f"slides={report['slides_output']} content_preserved={report['content_preserved']} "
          f"layout_changes={report['layout_changes']}")
    return 0 if report["content_preserved"] else 1


if __name__ == "__main__":
    sys.exit(main())