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


def set_title(slide, text, theme, log, page, sizes):
    title = slide.shapes.title
    if title is None:
        box = box_for("title", sizes["width"], sizes["height"])
        shape = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
        frame = shape.text_frame
        frame.word_wrap = True
        log["fallbacks"].append({"page": page, "slot": "title",
                                 "detail": f"layout has no title placeholder; text box created at "
                                           f"{box['left_in']}/{box['top_in']} in"})
        width_in, height_in = box["width_in"], box["height_in"]
    else:
        frame = title.text_frame
        width_in = pptlib.inches(title.width) or 12.0
        height_in = pptlib.inches(title.height) or 1.0
    decision = fit_text.choose_title(text, width_in, height_in)
    write_title_lines(frame, decision["lines"], theme["major"], decision["size_pt"])
    log["title"] = {"size_pt": decision["size_pt"], "total_lines": decision["total_lines"],
                    "lines": decision["lines"], "cuts_ok": decision["cuts_ok"],
                    "box_in": decision["box_in"], "fits": decision["fits"]}
    return decision


def set_body(slide, bullets, theme, log, page, role, sizes):
    if not bullets:
        return None
    body = find_placeholder(slide, lambda ph: ph.placeholder_format.idx != 0 and
                            ("BODY" in str(ph.placeholder_format.type) or
                             "OBJECT" in str(ph.placeholder_format.type)))
    if body is None:
        box = box_for("body", sizes["width"], sizes["height"])
        body = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
        # `shape.placeholder_format` raises ValueError on a text box, so the
        # origin has to be remembered here instead of probed afterwards (D-07)
        origin = "textbox"
        log["fallbacks"].append({"page": page, "slot": "body",
                                 "detail": f"layout has no body/content placeholder; text box created at "
                                           f"{box['left_in']}/{box['top_in']} in"})
    else:
        origin = "placeholder"
    width_in = pptlib.inches(body.width) or 11.8
    height_in = pptlib.inches(body.height) or 5.2
    texts = [item["text"] for item in bullets]
    decision = fit_text.choose(texts, width_in, height_in)
    frame = body.text_frame
    frame.word_wrap = True
    frame.text = ""
    for index, item in enumerate(bullets):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.level = 0
        run = paragraph.add_run()
        run.text = item["text"]
        apply_font(run, theme["minor"], decision["size_pt"])
        paragraph.space_after = Pt(round(decision["size_pt"] * 0.35, 1))
    log["body"] = {"size_pt": decision["size_pt"], "total_lines": decision["total_lines"],
                   "box_in": decision["box_in"], "fits": decision["fits"],
                   "origin": origin}
    return decision


def place_picture(slide, figure, base_dir, theme, log, page, sizes):
    path = figure["path"]
    if not os.path.isabs(path):
        candidate = os.path.join(base_dir, path)
        path = candidate if os.path.isfile(candidate) else path
    if not os.path.isfile(path):
        log["fallbacks"].append({"page": page, "slot": "picture",
                                 "detail": f"image not found: {figure['path']}; page left without the figure"})
        return None

    from PIL import Image
    with Image.open(path) as image:
        source_ratio = image.width / image.height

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
        inherited = True
    else:
        box = box_for("picture", sizes["width"], sizes["height"])
        left, top = box["left"], box["top"]
        box_w, box_h = box["width"], box["height"]
        picture = slide.shapes.add_picture(path, left, top, width=box_w)
        inherited = False
        log["fallbacks"].append({"page": page, "slot": "picture",
                                 "detail": f"layout has no picture placeholder; image box placed at "
                                           f"{box['left_in']}/{box['top_in']} in"})

    box_w_in = float(box_w) / pptlib.EMU_PER_INCH
    box_h_in = float(box_h) / pptlib.EMU_PER_INCH
    # contain, never stretch: pick the axis that fills the box without overflow
    if source_ratio >= box_w_in / box_h_in:
        width_in = box_w_in
        height_in = box_w_in / source_ratio
    else:
        height_in = box_h_in
        width_in = box_h_in * source_ratio
    picture.left = left
    picture.top = top
    picture.width = Inches(width_in)
    picture.height = Inches(height_in)

    log["picture"] = {
        "source": os.path.abspath(path),
        "box_in": {"width": round(box_w_in, 3), "height": round(box_h_in, 3)},
        "placed_in": {"width": round(width_in, 3), "height": round(height_in, 3)},
        "source_ratio": round(source_ratio, 4),
        "placed_ratio": round(width_in / height_in, 4),
        "aspect_preserved": abs(source_ratio - width_in / height_in) < 0.01,
        "inherited_placeholder": inherited,
    }
    if figure.get("caption"):
        caption_box = find_placeholder(slide, lambda ph: ph.placeholder_format.idx != 0 and
                                       "BODY" in str(ph.placeholder_format.type))
        if caption_box is None:
            box = box_for("caption", sizes["width"], sizes["height"])
            caption_box = slide.shapes.add_textbox(box["left"], box["top"], box["width"], box["height"])
            caption_box.text_frame.word_wrap = True
            log["fallbacks"].append({"page": page, "slot": "caption",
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

    paper = pptlib.parse_paper(paper_path)
    if not plan_path:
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
           "theme_fonts_used": theme, "slides": [], "fallbacks": [],
           "rules": {
               "slide_creation": "slides.add_slide(layout) so placeholders inherit from the layout",
               "fonts": "major typeface for titles, minor for body, both read from theme1.xml",
               "pictures": "contain fit, aspect ratio preserved to within 1 %",
               "overflow": "font ladder from fit_text.py, estimated lines recorded per page",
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
                local_log["fallbacks"].append({"page": page["page"], "slot": "subtitle",
                                               "detail": "cover layout has no subtitle placeholder; subtitle text dropped from the slide body"})

        body_decision = set_body(slide, page["bullets"], theme, local_log, page["page"], page["role"], sizes)
        page_log["body"] = local_log.get("body")

        if page.get("figure"):
            place_picture(slide, page["figure"], os.path.dirname(os.path.abspath(paper_path)),
                          theme, local_log, page["page"], sizes)
            page_log["picture"] = local_log.get("picture")
            page_log["caption"] = local_log.get("caption")

        add_footer(slide, page["page"], plan["title"] or "", theme, local_log, sizes)
        page_log["footer"] = local_log.get("footer")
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
