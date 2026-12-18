"""content_map.py -- does every planned item actually reach the deck?

CLI
    python content_map.py <deck.pptx> <page_plan.json> [--out content_map.json]

Why this exists next to render_diff
    `text_coverage` in render_diff compares the pptx text with the PDF text: it
    proves nothing was lost in export, but it says nothing about whether the
    paper's points made it into the deck in the first place. A deck that fills
    every slot with the wrong words also scores 1.0 there.

    This map goes the other way: from the plan to the deck. For each planned page
    it checks the title, every planned bullet, the caption and the picture, and
    reports one row per item. Slot fill rate answers "was a slot filled"; this
    answers "was this sentence delivered".
"""

from __future__ import annotations

import argparse
import os
import re
import sys

from pptx import Presentation

import pptlib

SPACE = re.compile(r"\s+")


def normalise(text):
    return SPACE.sub("", text or "")


def page_text(slide):
    chunks = []
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            chunks.append(shape.text_frame.text)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        chunks.append(cell.text)
    return normalise("\n".join(chunks))


def table_shapes(slide):
    rows = []
    for shape in slide.shapes:
        if getattr(shape, "has_table", False):
            rows.append({"shape_id": shape.shape_id, "rows": len(shape.table.rows),
                         "cols": len(shape.table.columns)})
    return rows


def picture_count(slide):
    total = 0
    for shape in slide.shapes:
        if shape.element.tag.endswith("}pic"):
            total += 1
        elif shape.element.findall(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            total += 1
    return total


def build(deck_path, plan_path):
    plan = pptlib.read_json(plan_path)
    prs = Presentation(deck_path)
    slides = list(prs.slides)
    rows = []
    for planned in plan["pages"]:
        index = planned["page"]
        slide = slides[index - 1] if index - 1 < len(slides) else None
        text = page_text(slide) if slide is not None else ""
        items = []

        title = normalise(planned.get("title"))
        items.append({"kind": "title", "text": planned.get("title"),
                      "found": bool(slide is not None and title and title in text)})

        for bullet in planned.get("bullets") or []:
            needle = normalise(bullet["text"]).rstrip("…")
            # the plan may carry a truncated bullet; compare its first 10 chars
            probe = needle[:10]
            items.append({"kind": "bullet", "text": bullet["text"],
                          "line": bullet.get("line"),
                          "found": bool(probe and probe in text)})

        figure = planned.get("figure")
        if figure:
            items.append({"kind": "figure", "text": figure.get("path"),
                          "found": bool(slide is not None and picture_count(slide) > 0)})
            caption = figure.get("caption")
            if caption:
                probe = normalise(caption)[:10]
                items.append({"kind": "caption", "text": caption,
                              "found": bool(probe and probe in text)})

        table = planned.get("table")
        if table:
            shapes = table_shapes(slide) if slide is not None else []
            expected_rows = (1 + len(table.get("rows") or [])) if (table.get("header") or []) else 0
            items.append({"kind": "table_shape",
                          "text": f"{expected_rows} rows x {len(table.get('header') or [])} cols",
                          "found": bool(shapes and any(item["rows"] >= expected_rows for item in shapes))})
            values = list(table.get("header") or [])
            for row in table.get("rows") or []:
                values.extend(row)
            for value in values:
                probe = normalise(value)[:10]
                if probe:
                    items.append({"kind": "table_cell", "text": value,
                                  "found": bool(probe in text)})

        rows.append({
            "page": index,
            "role": planned["role"],
            "title": planned.get("title"),
            "items": items,
            "found": sum(1 for item in items if item["found"]),
            "total": len(items),
        })

    total = sum(row["total"] for row in rows)
    found = sum(row["found"] for row in rows)
    return {
        "deck": os.path.abspath(deck_path),
        "plan": os.path.abspath(plan_path),
        "pages": rows,
        "summary": {
            "pages": len(rows),
            "items": total,
            "found": found,
            "missing": total - found,
            "content_delivery_rate": round(found / total, 4) if total else None,
            "ok": total > 0 and found == total,
        },
        "definition": {
            "title": "planned title appears in the slide text",
            "bullet": "first 10 characters of the planned bullet appear in the slide text",
            "figure": "the planned picture page carries at least one picture",
            "caption": "first 10 characters of the caption appear in the slide text",
            "table": "a native table shape exists on the planned table page; first 10 characters of "
                     "every header/data cell appear in the slide text",
            "note": "this is content delivery, not typography: layout correctness is batch_check's job",
        },
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="map planned content onto the finished deck")
    parser.add_argument("deck")
    parser.add_argument("plan")
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)
    for path in (args.deck, args.plan):
        if not os.path.isfile(path):
            print(f"input missing: {path}")
            return 2
    report = build(args.deck, args.plan)
    if args.out:
        pptlib.write_json(args.out, report)
    print(f"pages={report['summary']['pages']} items={report['summary']['items']} "
          f"found={report['summary']['found']} missing={report['summary']['missing']}")
    return 0 if report["summary"]["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())