"""negative_control.py -- prove the checks are still armed.

The gain numbers claim "baseline 15 warnings -> 0". The fair question is whether
the checks were switched off instead of the problems being fixed. This script
answers it: it takes the deck the skill just produced (which scores 0 warnings),
damages exactly one thing at a time, re-runs the same batch_check.check(), and
requires the matching deviation to appear.

CLI
    python negative_control.py <template.pptx> <paper.md> <workdir> [--out negative_control.json]

Each row is one mutation: what was broken, which check must fire, what fired.
A row with ok=false means the ruler is short, not that the deck is good.
"""

from __future__ import annotations

import argparse
import os
import sys

from pptx import Presentation
from pptx.util import Inches, Pt

import batch_check
import fill_slots
import pptlib


def _copy(prs, path):
    prs.save(path)
    return path


def _checks(report):
    return [item["check"] for item in report["deviations"]]


def _clear_page_number(slide):
    hits = 0
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip().isdigit():
            shape.text_frame.text = ""
            hits += 1
    return hits


def _push_off_slide(slide):
    body = None
    for shape in slide.shapes:
        if shape.is_placeholder and shape.placeholder_format.idx not in (0, 10, 11, 12):
            body = shape
            break
    if body is None:
        return 0
    body.left = Inches(-2)
    return 1


def _overfill_body(slide):
    body = None
    for shape in slide.shapes:
        if shape.is_placeholder and shape.placeholder_format.idx not in (0, 10, 11, 12):
            body = shape
            break
    if body is None or not body.has_text_frame:
        return 0
    frame = body.text_frame
    for _ in range(12):
        paragraph = frame.add_paragraph()
        run = paragraph.add_run()
        run.text = "用于制造溢出的长段落，重复若干次以超出文本框高度。" * 2
        run.font.size = Pt(24)
    return 1


def _drop_picture(slide):
    for shape in list(slide.shapes):
        if shape.element.tag.endswith("}pic") or shape.element.findall(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            shape.element.getparent().remove(shape.element)
            return 1
    return 0


def _title_into_body(slide):
    """Layout name stays correct; the title text is typed into the body frame.

    This is the counterexample that a name-only layout check cannot see: the
    slide still says "正文页", so only a placement check can catch it.
    """
    title = slide.shapes.title
    body = None
    for shape in slide.shapes:
        if shape.is_placeholder and shape.placeholder_format.idx not in (0, 10, 11, 12):
            body = shape
            break
    if title is None or body is None or not body.has_text_frame:
        return 0
    text = title.text_frame.text
    if not text.strip():
        return 0
    body.text_frame.text = text
    title.text_frame.text = ""
    return 1


def _crop_picture(slide):
    """Re-introduce the placeholder insert_picture() auto-crop on the figure."""
    from lxml import etree
    from pptx.oxml.ns import qn
    for shape in list(slide.shapes):
        blip_fill = shape.element.find(
            ".//{http://schemas.openxmlformats.org/presentationml/2006/main}blipFill")
        if blip_fill is None:
            blip_fill = shape.element.find(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blipFill")
        if blip_fill is None:
            continue
        rect = etree.Element(qn("a:srcRect"))
        rect.set("l", "23333")
        rect.set("r", "23333")
        stretch = blip_fill.find(qn("a:stretch"))
        if stretch is not None:
            stretch.addprevious(rect)
        else:
            blip_fill.append(rect)
        return 1
    return 0


def _picture_into_caption(slide):
    """Move the picture down into the caption band, keeping its size sane."""
    slide_height = 7.5
    for shape in list(slide.shapes):
        if shape.element.tag.endswith("}pic") or shape.element.findall(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            ratio = float(shape.width) / float(shape.height)
            shape.height = Inches(0.62)
            shape.width = Inches(round(0.62 * ratio, 3))
            shape.top = Inches(round(slide_height * 0.805, 3))
            return 1
    return 0


def run(template, paper_path, workdir, out_path=None):
    os.makedirs(workdir, exist_ok=True)
    clean_path = os.path.join(workdir, "clean.pptx")
    summary = fill_slots.fill(template, paper_path, clean_path)
    plan_path, map_path, log_path = summary["plan_path"], summary["map_path"], summary["log_path"]

    clean = batch_check.check(summary["output"], plan_path, map_path, log_path)
    base = {"target": "clean deck", "expected": None, "fired": _checks(clean),
            "ok": clean["summary"]["warnings"] == 0 and clean["summary"]["blocking"] == 0}

    rows = [base]
    mutations = [
        ("wrong title on page 3", "title_text", lambda prs: _retitle(prs.slides[2], "这是一个错误的标题")),
        ("page number cleared on page 2", "footer", lambda prs: _clear_page_number(prs.slides[1])),
        ("body pushed off the slide on page 3", "inside_page", lambda prs: _push_off_slide(prs.slides[2])),
        ("body overfilled on page 4", "overflow", lambda prs: _overfill_body(prs.slides[3])),
        ("picture dropped on page 5", "picture_missing", lambda prs: _drop_picture(prs.slides[4])),
        ("title typed into the body frame on page 2", "content_placement",
         lambda prs: _title_into_body(prs.slides[1])),
        ("picture moved into the caption band on page 5", "content_placement",
         lambda prs: _picture_into_caption(prs.slides[4])),
        ("picture auto-cropped on page 5", "picture_crop",
         lambda prs: _crop_picture(prs.slides[4])),
    ]
    for label, expected, mutate in mutations:
        prs = Presentation(summary["output"])
        changed = mutate(prs)
        path = _copy(prs, os.path.join(workdir, f"mutated_{expected}.pptx"))
        report = batch_check.check(path, plan_path, map_path, None)
        fired = _checks(report)
        rows.append({
            "target": label,
            "expected": expected,
            "mutated_shapes": changed,
            "fired": fired,
            "ok": expected in fired,
        })

    result = {
        "deck": summary["output"],
        "rows": rows,
        "summary": {
            "mutations": len(mutations),
            "detected": sum(1 for row in rows[1:] if row["ok"]),
            "clean_deck_clean": base["ok"],
            "ok": base["ok"] and all(row["ok"] for row in rows[1:]),
        },
        "reading": "each mutation breaks one thing and the same batch_check must fire the matching check; "
                   "a miss means the ruler is short and every 0-warning claim is void",
    }
    if out_path:
        pptlib.write_json(out_path, result)
    return result


def _retitle(slide, text):
    if slide.shapes.title is None:
        return 0
    slide.shapes.title.text = text
    return 1


def main(argv=None):
    parser = argparse.ArgumentParser(description="negative control for batch_check")
    parser.add_argument("template")
    parser.add_argument("paper")
    parser.add_argument("workdir")
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)
    for path in (args.template, args.paper):
        if not os.path.isfile(path):
            print(f"input missing: {path}")
            return 2
    result = run(args.template, args.paper, args.workdir, args.out)
    for row in result["rows"]:
        print(f"{row['ok']}  {row['target']:<40} expected={row['expected']} fired={row['fired']}")
    return 0 if result["summary"]["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())