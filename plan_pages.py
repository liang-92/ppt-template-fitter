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

SENTENCE_SPLIT = re.compile(r"(?<=[。！？；;.!?])\s*")
CONCLUSION_PATTERN = re.compile(r"结论|小结|总结|conclusion|summary", re.IGNORECASE)
MAX_BULLETS = 5
MAX_BULLET_CHARS = 78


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
        for sentence in SENTENCE_SPLIT.split(paragraph["text"]):
            sentence = sentence.strip()
            if len(sentence) < 6:
                continue
            bullets.append({"text": _shorten(sentence), "line": paragraph["line"], "origin": "sentence"})
            if len(bullets) >= MAX_BULLETS:
                return bullets
    return bullets


def _layout_for(map_data, role):
    entry = map_data["roles"].get(role) or {}
    if entry.get("layout_index") is None:
        # last resort: the first layout that carries a title placeholder
        fallback = next((item for item in map_data["layouts"] if item["title_placeholder"]), None)
        return (fallback["name"], fallback["index"], "fallback:first layout with a title placeholder") \
            if fallback else (None, None, "no layout available")
    return entry["layout_name"], entry["layout_index"], entry["rule"]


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
        if not merged:
            break

    for number, page in enumerate(pages, start=1):
        page["page"] = number
    return pages, adjustments, len(pages) == target


def build_plan(paper, map_data, slide_count=None):
    pages = []
    content_layout, content_index, content_rule = _layout_for(map_data, "content")
    cover_layout, cover_index, cover_rule = _layout_for(map_data, "cover")
    picture_layout, picture_index, picture_rule = _layout_for(map_data, "picture")

    pages.append({
        "page": 1,
        "role": "cover",
        "layout_name": cover_layout,
        "layout_index": cover_index,
        "title": paper["title"] or "untitled",
        "subtitle": paper["subtitle"] or "",
        "bullets": [],
        "figure": None,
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
            "evidence": {"source": "section headings", "layout_rule": content_rule},
        })

    for section in paper["sections"]:
        if not section["heading"]:
            continue
        bullets = section_bullets(section)
        is_conclusion = bool(CONCLUSION_PATTERN.search(section["heading"]))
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
                    "evidence": {"heading_line": section["line"], "layout_rule": content_rule,
                                 "note": "key points of the figure section, kept off the picture page on purpose"},
                })
            continue
        pages.append({
            "page": len(pages) + 1,
            "role": "conclusion" if is_conclusion else "content",
            "layout_name": content_layout,
            "layout_index": content_index,
            "title": section["heading"],
            "bullets": bullets,
            "figure": None,
            "evidence": {"heading_line": section["line"], "layout_rule": content_rule},
        })

    summary_pages = pages
    adjustments = []
    feasible = True
    if slide_count:
        summary_pages, adjustments, feasible = resize(pages, int(slide_count))
        pages = summary_pages

    return {
        "paper": paper["path"],
        "template": map_data["template"],
        "title": paper["title"],
        "pages": pages,
        "slide_count_target": int(slide_count) if slide_count else None,
        "slide_count_actual": len(pages),
        "slide_count_source": "case (fixed by the case definition)" if slide_count
                              else "formula (one page per section, bounded by template per-page capacity)",
        "slide_count_feasible": feasible,
        "slide_count_adjustments": adjustments,
        "stats": {
            "pages": len(pages),
            "sections": len([section for section in paper["sections"] if section["heading"]]),
            "figure_pages": sum(1 for page in pages if page["role"] == "picture"),
            "bullets": sum(len(page["bullets"]) for page in pages),
            "paper_lines": paper.get("source_lines"),
        },
        "planning_rules": {
            "cover": "paper title + authors line from the markdown header block",
            "outline": "one bullet per section heading",
            "content": "explicit markdown bullets win, otherwise leading sentences are lifted verbatim",
            "picture": "a section carrying an image gets a picture page; leftover bullets spill to a continuation page",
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
    return 0


if __name__ == "__main__":
    sys.exit(main())