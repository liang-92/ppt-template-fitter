"""plan_pages.py -- turn a paper into a page plan bound to a probed template.

CLI
    python plan_pages.py <paper.md> <template_map.json> --out page_plan.json
    python plan_pages.py <paper.md> <template_map.json> --stdout

Every page records which layout it claims, which paper lines feed it, and (for
figure pages) which image plus which caption. Nothing is invented: if a section
has no explicit bullets, sentences are lifted verbatim from the paragraph, and
the source line travels with them.
"""

from __future__ import annotations

import argparse
import os
import re
import sys

import pptlib

SENTENCE_PUNCT = "。！？；;!?"
CONCLUSION_PATTERN = re.compile(r"结论|小结|总结|conclusion|summary", re.IGNORECASE)
MAX_BULLETS = 5
MAX_BULLET_CHARS = 78


def split_sentences(text):
    """Split sentences without breaking decimal numbers or units.

    A full stop surrounded by digits (10.6, 0.87) is part of the number, not a
    sentence boundary. Other sentence punctuation, including a trailing full
    stop after digits, still ends a sentence.
    """
    parts = []
    start = 0
    index = 0
    length = len(text)
    while index < length:
        char = text[index]
        boundary = char in SENTENCE_PUNCT
        if char == ".":
            previous = text[index - 1] if index > 0 else ""
            following = text[index + 1] if index + 1 < length else ""
            boundary = not (previous.isdigit() and following.isdigit())
        if boundary:
            piece = text[start:index + 1].strip()
            if piece:
                parts.append(piece)
            index += 1
            while index < length and text[index].isspace():
                index += 1
            start = index
            continue
        index += 1
    tail = text[start:].strip()
    if tail:
        parts.append(tail)
    return parts


def _shorten(text, limit=MAX_BULLET_CHARS):
    text = text.strip()
    return text if len(text) <= limit else text[: limit - 1].rstrip() + "…"


def section_bullets(section):
    """Explicit bullets win; otherwise take the leading sentences verbatim."""
    if section["bullets"]:
        return [{"text": _shorten(item["text"]), "line": item["line"], "origin": "bullet"}
                for item in section["bullets"][:MAX_BULLETS]]
    bullets = []
    for paragraph in section["paragraphs"]:
        for sentence in split_sentences(paragraph["text"]):
            sentence = sentence.strip()
            if len(sentence) < 6:
                continue
            bullets.append({"text": _shorten(sentence), "line": paragraph["line"], "origin": "sentence"})
            if len(bullets) >= MAX_BULLETS:
                return bullets
    return bullets


def _layout_for(map_data, role, fallback_role=None):
    entry = map_data["roles"].get(role) or {}
    if entry.get("layout_index") is None:
        if fallback_role:
            fallback_entry = map_data["roles"].get(fallback_role) or {}
            if fallback_entry.get("layout_index") is not None:
                return (fallback_entry["layout_name"], fallback_entry["layout_index"],
                        f"{fallback_entry.get('rule', '')}; fallback from missing role '{role}' "
                        f"to '{fallback_role}'")
        # last resort: the first layout that carries a title placeholder
        fallback = next((item for item in map_data["layouts"] if item["title_placeholder"]), None)
        return (fallback["name"], fallback["index"], "fallback:first layout with a title placeholder") \
            if fallback else (None, None, "no layout available")
    return entry["layout_name"], entry["layout_index"], entry["rule"]


def _notes_for(section, bullets, role, extra=None):
    """Speaker notes derived only from paper text, never invented claims."""
    source = []
    if extra:
        source.extend(str(item) for item in extra if item)
    if section:
        if section.get("line"):
            source.append(f"来源行 {section['line']}")
        paragraphs = [item["text"] for item in section.get("paragraphs") or [] if item.get("text")]
        if paragraphs:
            source.extend(paragraphs[:2])
        if not paragraphs and bullets:
            source.append("要点：" + "；".join(item["text"] for item in bullets[:3]))
    text = "；".join(part.strip().rstrip("。；;") for part in source if str(part).strip())
    if len(text) > 520:
        text = text[:519].rstrip() + "…"
    return text or f"{role}页（无额外讲解备注）"


def resize(pages, target, max_bullets=MAX_BULLETS):
    """Force the plan to exactly `target` pages, or report that it cannot.

    Priority, as the case format requires: a count fixed by the case wins over
    what the template can hold, and the template wins over the length formula.
    Growing splits a bullet block into "<title>（续）"; shrinking first merges a
    continuation back, then drops the outline page, then merges two adjacent
    sections whose combined bullets still fit under `max_bullets`. Nothing is
    invented and no bullet is dropped silently: every adjustment is listed in
    `adjustments`; if the target is still unreachable, `feasible` is false.
    """
    pages = [dict(page, bullets=list(page["bullets"])) for page in pages]
    adjustments = []
    while len(pages) < target:
        candidates = [(len(page["bullets"]), index) for index, page in enumerate(pages)
                      if page["role"] in ("content", "conclusion") and len(page["bullets"]) >= 2]
        if not candidates:
            break
        _, index = max(candidates)
        page = pages[index]
        half = (len(page["bullets"]) + 1) // 2
        continuation = dict(page)
        continuation["bullets"] = page["bullets"][half:]
        page["bullets"] = page["bullets"][:half]
        continuation["title"] = page["title"] + "（续）"
        continuation["role"] = "content"
        continuation["evidence"] = dict(page["evidence"], split_from=page["title"])
        pages.insert(index + 1, continuation)
        adjustments.append({"action": "split", "page": page["title"],
                            "bullets_before": half * 2, "bullets_after": [half, half * 2 - half]})

    while len(pages) > target:
        merged = False
        # 1. put a continuation page back into the page it was split from
        for index in range(len(pages) - 1):
            first, second = pages[index], pages[index + 1]
            if not (first["role"] in ("content", "conclusion")
                    and second["role"] in ("content", "conclusion")
                    and not first.get("figure") and not second.get("figure")):
                continue
            total_bullets = len(first["bullets"]) + len(second["bullets"])
            if (second["title"].startswith(first["title"])
                    and total_bullets <= max_bullets):
                first["bullets"] = first["bullets"] + second["bullets"]
                del pages[index + 1]
                adjustments.append({"action": "merge", "into": first["title"],
                                    "bullets_after": len(first["bullets"])})
                merged = True
                break
        if merged:
            continue

        # 2. the outline is a navigation page, not paper content: drop it before
        #    collapsing two real sections together
        outline = next((index for index, page in enumerate(pages) if page["role"] == "outline"), None)
        if outline is not None:
            adjustments.append({"action": "drop_outline", "page": pages[outline]["title"]})
            del pages[outline]
            continue

        # 3. two different sections can share one page when every bullet still
        #    fits under the same cap. The title keeps both headings separated by
        #    a slash; no bullet is dropped and the merge is recorded.
        for index in range(len(pages) - 1):
            first, second = pages[index], pages[index + 1]
            if not (first["role"] in ("content", "conclusion")
                    and second["role"] in ("content", "conclusion")
                    and not first.get("figure") and not second.get("figure")):
                continue
            total_bullets = len(first["bullets"]) + len(second["bullets"])
            if total_bullets > max_bullets:
                continue
            first_title, second_title = first["title"], second["title"]
            merged_title = f"{first_title} / {second_title}"
            first["bullets"] = first["bullets"] + second["bullets"]
            first["title"] = merged_title
            evidence = dict(first.get("evidence") or {})
            merged_from = list(evidence.get("merged_from") or [first_title])
            if second_title not in merged_from:
                merged_from.append(second_title)
            evidence["merged_from"] = merged_from
            evidence["merge_note"] = "adjacent sections share one page; all bullets preserved"
            first["evidence"] = evidence
            del pages[index + 1]
            adjustments.append({"action": "merge_sections", "into": merged_title,
                                "from": [first_title, second_title],
                                "bullets_after": len(first["bullets"])})
            merged = True
            break
        if merged:
            continue

        # 4. when a figure section's key-results page sits behind its picture
        #    page, move the text page before the picture so a later merge can
        #    use the remaining bullet capacity without dropping any result or
        #    touching the picture page itself.
        for index in range(len(pages) - 1):
            picture, following = pages[index], pages[index + 1]
            if (picture["role"] == "picture" and following["role"] in ("content", "conclusion")
                    and "关键结果" in following["title"]):
                pages.insert(index, pages.pop(index + 1))
                adjustments.append({"action": "reorder_before_picture",
                                    "title": following["title"],
                                    "before": picture["title"]})
                merged = True
                break
        if merged:
            continue
        if not merged:
            break

    for number, page in enumerate(pages, start=1):
        page["page"] = number
    return pages, adjustments, len(pages) == target



def collect_template_gaps(pages, map_data):
    """Separate missing target layouts from layouts that lack a target placeholder.

    A missing layout means a page cannot even inherit a title placeholder (the
    template has no usable layout). A missing placeholder means the layout
    exists and can be inherited, but a role-specific slot (subtitle, body,
    picture) is absent and a fallback box would be needed. Both are explicit
    gate inputs; neither is allowed to disappear into a silent pass.
    """
    layouts = {entry.get("index"): entry for entry in (map_data.get("layouts") or [])}
    missing_layouts, placeholder_gaps = [], []
    seen_layouts, seen_gaps = set(), set()

    def add_layout(role, page, reason, layout_index=None):
        key = (role, reason)
        if key in seen_layouts:
            return
        seen_layouts.add(key)
        missing_layouts.append({"role": role, "page": page, "layout_index": layout_index,
                                "reason": reason})

    def add_gap(role, page, slot, layout_index, layout_name, detail):
        key = (role, slot)
        if key in seen_gaps:
            return
        seen_gaps.add(key)
        placeholder_gaps.append({"role": role, "page": page, "slot": slot,
                                 "layout_index": layout_index, "layout_name": layout_name,
                                 "detail": detail})

    for page in pages:
        role = page.get("role")
        index = page.get("layout_index")
        layout = layouts.get(index)
        if index is None or layout is None:
            add_layout(role or "unknown", page.get("page"),
                       "no layout available for this page role", index)
            continue
        if not layout.get("title_placeholder"):
            add_layout(role or "unknown", page.get("page"),
                       f"chosen layout '{layout.get('name')}' has no title placeholder", index)
            continue
        placeholders = layout.get("placeholders") or []
        types = set(layout.get("types") or [])
        has_subtitle = any("SUBTITLE" in kind for kind in types)
        has_body = any(item.get("is_body") for item in placeholders) or bool(
            types.intersection({"BODY", "OBJECT"}))
        has_picture = bool(layout.get("picture_placeholder"))
        has_table = any(item.get("is_table") for item in placeholders) or has_body
        if role == "cover" and page.get("subtitle") and not has_subtitle:
            add_gap(role, page.get("page"), "subtitle", index, layout.get("name"),
                    "cover layout has no subtitle placeholder; subtitle cannot be inherited")
        if role in ("outline", "content", "conclusion") and page.get("bullets") and not has_body:
            add_gap(role, page.get("page"), "body", index, layout.get("name"),
                    "layout has no body/content placeholder; body needs a fallback text box")
        if role == "picture" and page.get("figure") and not has_picture:
            add_gap(role, page.get("page"), "picture", index, layout.get("name"),
                    "layout has no picture placeholder; image needs a fallback box")
        if role == "table" and page.get("table") and not has_table:
            add_gap(role, page.get("page"), "table", index, layout.get("name"),
                    "layout has no table or body placeholder; table needs a fallback box")
    return {"missing_layouts": missing_layouts, "placeholder_gaps": placeholder_gaps}

def build_plan(paper, map_data, slide_count=None):
    empty_code, empty_detail = pptlib.empty_paper_reason(paper)
    figure_anchors = list(paper.get("figure_anchors") or [])
    table_anchors = list(paper.get("table_anchors") or [])
    source_anchor_fields = {
        "source_has_figures_unavailable": bool(figure_anchors),
        "source_figure_anchors": figure_anchors,
        "source_table_anchors": table_anchors,
    }
    if empty_code:
        return {
            "paper": paper.get("path"),
            "template": map_data.get("template"),
            "title": paper.get("title"),
            "pages": [],
            "slide_count_target": int(slide_count) if slide_count else None,
            "slide_count_actual": 0,
            "slide_count_source": "case (fixed by the case definition)" if slide_count
                                  else "formula (one page per section, bounded by template per-page capacity)",
            "slide_count_feasible": False,
            "slide_count_adjustments": [],
            "empty_paper": {"check": empty_code, "detail": empty_detail},
            "template_gaps": {"missing_layouts": [], "placeholder_gaps": []},
            **source_anchor_fields,
            "stats": {
                "pages": 0,
                "sections": len(paper.get("sections") or []),
                "figure_pages": 0,
                "table_pages": 0,
                "tables": 0,
                "bullets": 0,
                "paper_lines": paper.get("source_lines"),
            },
        }
    pages = []
    content_layout, content_index, content_rule = _layout_for(map_data, "content")
    cover_layout, cover_index, cover_rule = _layout_for(map_data, "cover")
    picture_layout, picture_index, picture_rule = _layout_for(map_data, "picture")
    table_layout, table_index, table_rule = _layout_for(map_data, "table", fallback_role="content")

    pages.append({
        "page": 1,
        "role": "cover",
        "layout_name": cover_layout,
        "layout_index": cover_index,
        "title": paper["title"] or "untitled",
        "subtitle": paper["subtitle"] or "",
        "bullets": [],
        "figure": None,
        "table": None,
        "notes": "；".join(item for item in [paper["title"] or "", paper["subtitle"] or ""] if item),
        "evidence": {"title_line": 1, "subtitle_line": 3, "layout_rule": cover_rule},
    })

    section_headings = [section["heading"] for section in paper["sections"] if section["heading"]]
    if section_headings:
        pages.append({
            "page": len(pages) + 1,
            "role": "outline",
            "layout_name": content_layout,
            "layout_index": content_index,
            "title": "报告结构",
            "bullets": [{"text": only, "line": next(section["line"] for section in paper["sections"]
                                                     if section["heading"] == only),
                         "origin": "heading"} for only in section_headings],
            "figure": None,
            "table": None,
            "notes": "报告结构：" + "；".join(section_headings),
            "evidence": {"source": "section headings", "layout_rule": content_rule},
        })

    for section_index, section in enumerate(paper["sections"]):
        if not section["heading"]:
            continue
        bullets = section_bullets(section)
        is_conclusion = bool(CONCLUSION_PATTERN.search(section["heading"]))
        section_figure_anchors = [
            anchor for anchor in figure_anchors
            if anchor.get("section_index") == section_index
            or (anchor.get("section_index") is None
                and anchor in (section.get("anchors") or []))
        ]
        section_anchor_fields = {}
        if section_figure_anchors:
            section_anchor_fields = {
                "source_has_figures_unavailable": True,
                "source_figure_anchors": section_figure_anchors,
            }
        if section["figures"]:
            figure = section["figures"][0]
            pages.append({
                "page": len(pages) + 1,
                "role": "picture",
                "layout_name": picture_layout,
                "layout_index": picture_index,
                "title": section["heading"],
                "subtitle": None,
                "bullets": [],
                "figure": {"path": figure["path"], "alt": figure.get("alt"),
                           "caption": figure.get("caption"),
                           "number": figure.get("number"),
                           "source_line": figure["line"]},
                "table": None,
                **section_anchor_fields,
                "notes": _notes_for(section, [], "picture", extra=[
                    figure.get("caption") or figure.get("alt") or ""
                ]),
                "evidence": {"heading_line": section["line"], "layout_rule": picture_rule,
                             "note": "figure page carries the image and its caption; key points go to the next page "
                                     "so the two never fight for the same placeholder"},
            })
            if bullets:
                pages.append({
                    "page": len(pages) + 1,
                    "role": "content",
                    "layout_name": content_layout,
                    "layout_index": content_index,
                    "title": section["heading"] + "：关键结果",
                    "bullets": bullets[:MAX_BULLETS],
                    "figure": None,
                    "table": None,
                    **section_anchor_fields,
                    "notes": _notes_for(section, bullets, "content"),
                    "evidence": {"heading_line": section["line"], "layout_rule": content_rule,
                                 "note": "key points of the figure section, kept off the picture page on purpose"},
                })
        elif bullets or not section.get("tables"):
            pages.append({
                "page": len(pages) + 1,
                "role": "conclusion" if is_conclusion else "content",
                "layout_name": content_layout,
                "layout_index": content_index,
                "title": section["heading"],
                "bullets": bullets,
                "figure": None,
                "table": None,
                **section_anchor_fields,
                "notes": _notes_for(section, bullets, "conclusion" if is_conclusion else "content"),
                "evidence": {"heading_line": section["line"], "layout_rule": content_rule},
            })
        section_tables = section.get("tables") or []
        for table_no, table in enumerate(section_tables, start=1):
            suffix = "（表格）" if len(section_tables) == 1 else f"（表格 {table_no}）"
            pages.append({
                "page": len(pages) + 1,
                "role": "table",
                "layout_name": table_layout,
                "layout_index": table_index,
                "title": section["heading"] + suffix,
                "subtitle": None,
                "bullets": [],
                "figure": None,
                "table": {"header": list(table["header"]), "rows": [list(row) for row in table["rows"]],
                          "caption": table.get("caption"),
                          "source_line": table.get("line"),
                          "source_lines": table.get("source_lines")},
                **section_anchor_fields,
                "notes": _notes_for(section, [], "table", extra=[
                    table.get("caption") or "",
                    "表格 " + str(table.get("line") or ""),
                ]),
                "evidence": {"heading_line": section["line"], "table_line": table.get("line"),
                             "layout_rule": table_rule,
                             "note": "native PowerPoint table bound to the body area; values come from markdown rows"},
            })

    summary_pages = pages
    adjustments = []
    feasible = True
    if slide_count:
        summary_pages, adjustments, feasible = resize(pages, int(slide_count))
        pages = summary_pages

    gaps = collect_template_gaps(pages, map_data)
    return {
        "paper": paper["path"],
        "template": map_data["template"],
        "title": paper["title"],
        "pages": pages,
        "template_gaps": gaps,
        "slide_count_target": int(slide_count) if slide_count else None,
        "slide_count_actual": len(pages),
        "slide_count_source": "case (fixed by the case definition)" if slide_count
                              else "formula (one page per section, bounded by template per-page capacity)",
        "slide_count_feasible": feasible,
        "slide_count_adjustments": adjustments,
        **source_anchor_fields,
        "stats": {
            "pages": len(pages),
            "sections": len([section for section in paper["sections"] if section["heading"]]),
            "figure_pages": sum(1 for page in pages if page["role"] == "picture"),
            "table_pages": sum(1 for page in pages if page["role"] == "table"),
            "tables": sum(1 for page in pages if page.get("table")),
            "bullets": sum(len(page["bullets"]) for page in pages),
            "paper_lines": paper.get("source_lines"),
        },
        "planning_rules": {
            "cover": "paper title + authors line from the markdown header block",
            "outline": "one bullet per section heading",
            "content": "explicit markdown bullets win, otherwise leading sentences are lifted verbatim",
            "picture": "a section carrying an image gets a picture page; leftover bullets spill to a continuation page",
            "table": "each markdown pipe table gets a native table page; values stay cell-for-cell",
            "notes": "speaker notes are derived from the same source lines and stored on each slide",
            "bullet_cap": f"{MAX_BULLETS} bullets per page, {MAX_BULLET_CHARS} characters each",
        },
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="plan slides from a paper and a template map")
    parser.add_argument("paper")
    parser.add_argument("template_map")
    parser.add_argument("--out", default=None)
    parser.add_argument("--stdout", action="store_true")
    parser.add_argument("--slide-count", type=int, default=None,
                        help="page count fixed by the case; the plan is resized to exactly this")
    args = parser.parse_args(argv)

    for path in (args.paper, args.template_map):
        if not os.path.isfile(path):
            print(f"input missing: {path}")
            return 2
    paper = pptlib.parse_paper(args.paper)
    map_data = pptlib.read_json(args.template_map)
    plan = build_plan(paper, map_data, args.slide_count)
    if args.out:
        pptlib.write_json(args.out, plan)
    if args.stdout or not args.out:
        import json
        print(json.dumps(plan, ensure_ascii=False, indent=2, sort_keys=True))
    return 1 if plan.get("empty_paper") else 0


if __name__ == "__main__":
    sys.exit(main())