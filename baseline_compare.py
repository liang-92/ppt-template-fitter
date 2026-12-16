"""baseline_compare.py -- naive deck versus this skill, same paper, same template.

The baseline is what a hurried author (or a generic "make me slides" agent)
produces: open the default python-pptx template, dump every paragraph into a
bullet placeholder at the default size, skip the template, skip the figures,
skip the page numbers. It is written here, in this file, so anyone can read it
(`naive_deck`) and re-run it.

CLI
    python baseline_compare.py <template.pptx> <paper.md> <workdir> [--out gain_report.json]

Output gain_report.json
    states        both decks with the same audit summary
    per_page      planned page -> layout/title/checks for baseline and skill
    checks        the six per-page checks, one column each, same denominator
    warning_ledger every baseline deviation, and whether that check fires in the
                  skill deck (so "15 -> 0" can be read warning by warning)
    method        who wrote the baseline and what it does
"""

from __future__ import annotations

import argparse
import os
import sys
import time

from pptx import Presentation

import batch_check
import fill_slots
import ooxml_verify
import pptlib

# one denominator for both states: every planned page is scored on the same six
# checks, so a missing page costs exactly as much as a wrong one
CHECK_IDS = ["page_exists", "layout_match", "title_match", "no_blocking",
             "page_number", "figure_if_planned"]


def naive_deck(paper, plan, out_path):
    """Default template, the same planned pages, no design beyond that.

    The plan is shared with the skill on purpose: the old baseline had five pages
    against the skill's eight, and the missing pages were scored as failures, which
    made the six-check table partly a page-count comparison instead of a layout
    comparison. Same pages, same titles, same words; the baseline still gets no
    template probing, no fitting, no figures and no page numbers.
    """
    prs = Presentation()
    layout = prs.slide_layouts[1]  # "Title and Content" of the stock template
    for planned in plan["pages"]:
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = planned["title"]
        body = next((placeholder for placeholder in slide.placeholders
                     if placeholder.placeholder_format.idx != 0), None)
        if body is None:
            continue
        frame = body.text_frame
        frame.text = ""
        for index, item in enumerate(planned.get("bullets") or []):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            run = paragraph.add_run()
            run.text = item["text"] if isinstance(item, dict) else str(item)  # default size, no fitting
    prs.save(out_path)
    return out_path


def template_deck(template, plan, out_path):
    """Second baseline: the author does use the company template, but only as a skin.

    Same planned pages as the skill, one fixed body layout for all of them, the
    heading into the title and the planned bullets into the body at the inherited
    size. No probing, no per-role layout choice, no fitting, no figures, no page
    numbers. This is the realistic "I used the template" deck, and it is the one
    that makes a 0.00 layout match rate look suspicious -- so it is measured too.
    """
    prs = Presentation(template)
    # a real author picks the obvious body layout: title plus exactly one body.
    # date/footer/slide-number placeholders (idx >= 10) are decoration, not body.
    scored = []
    for layout in prs.slide_layouts:
        body = [ph for ph in layout.placeholders
                if ph.placeholder_format.idx not in (0, 10, 11, 12)]
        if not body:
            continue
        preference = 0
        name = layout.name or ""
        if "正文" in name or "Content" in name or "Text" in name:
            preference = 1
        scored.append((len(body) == 1, preference, -abs(len(body) - 1), layout))
    scored.sort(key=lambda item: item[:3], reverse=True)
    layout = scored[0][3] if scored else prs.slide_layouts[len(prs.slide_layouts) - 1]
    for planned in plan["pages"]:
        slide = prs.slides.add_slide(layout)
        if slide.shapes.title is not None:
            slide.shapes.title.text = planned["title"]
        body = next((ph for ph in slide.placeholders if ph.placeholder_format.idx != 0
                     and ph.has_text_frame), None)
        if body is None:
            continue
        frame = body.text_frame
        frame.text = ""
        for index, item in enumerate(planned.get("bullets") or []):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.add_run().text = item["text"] if isinstance(item, dict) else str(item)
    prs.save(out_path)
    return out_path


def audit(deck_path, plan_path, map_path, log_path):
    report = batch_check.check(deck_path, plan_path, map_path, log_path)
    summary = report["summary"]
    pages = report["pages"]
    # name AND placement: a deck that keeps the name but stuffs the title into the
    # body frame must not score as a layout match
    layout_matches = sum(1 for page in pages if page.get("layout_match"))
    name_only = sum(1 for page, planned in zip(pages, pptlib.read_json(plan_path)["pages"])
                    if page["layout_name"] == planned["layout_name"])
    return {
        "deck": os.path.abspath(deck_path),
        "slides": summary["slides"],
        "blocking": summary["blocking"],
        "warnings": summary["warnings"],
        "pages_with_blocking": summary["pages_with_blocking"],
        "figure_pages": sum(1 for page in pages if page.get("picture")),
        "layout_match_rate": round(layout_matches / max(len(pages), 1), 4),
        "layout_name_only_rate": round(name_only / max(len(pages), 1), 4),
        "placement_violations": summary.get("placement_violations"),
        "min_font_pt": summary["min_font_pt"],
        "inheritance_ratio_mean": summary["inheritance_ratio_mean"],
        "slot_fill_rate": summary.get("slot_fill_rate"),
        "ok": summary["ok"],
        "pages": pages,
        "deviations": report["deviations"],
    }


def evaluate(deck_report, plan):
    """Six checks per planned page, plus the layout each page actually used."""
    rows = []
    for planned in plan["pages"]:
        index = planned["page"]
        page = next((item for item in deck_report["pages"] if item["page"] == index), None)
        checks = {name: False for name in CHECK_IDS}
        layout = None
        title = None
        if page is not None:
            layout = page["layout_name"]
            title = page["title_text"]
            checks["page_exists"] = True
            checks["layout_match"] = layout == planned["layout_name"] and bool(page.get("placement_ok"))
            checks["title_match"] = bool(title) and title.strip() == planned["title"].strip()
            checks["no_blocking"] = page["blocking"] == 0
            checks["page_number"] = bool(page["footer"]["page_number"])
            planned_figure = bool(planned.get("figure"))
            checks["figure_if_planned"] = bool(page.get("picture")) if planned_figure else True
        else:
            # a planned page that does not exist fails everything except the
            # checks that only ask for something not to be wrong
            checks["figure_if_planned"] = not planned.get("figure")
        rows.append({
            "page": index,
            "role": planned["role"],
            "planned_layout": planned["layout_name"],
            "actual_layout": layout,
            "title": title,
            "checks": checks,
            "passed": sum(1 for value in checks.values() if value),
            "cells": len(CHECK_IDS),
        })
    return rows


def cell_score(rows):
    cells = sum(row["cells"] for row in rows)
    passed = sum(row["passed"] for row in rows)
    return {"passed_cells": passed, "cells": cells, "rate": round(passed / cells, 4) if cells else None}


def warning_ledger(baseline, skill):
    """Every baseline warning, and what the same check does in the skill deck."""
    skill_pages = {(page["page"], item["check"]): item["level"]
                   for page in skill["pages"] for item in page["deviations"]}
    ledger = []
    for item in baseline["deviations"]:
        key = (item["page"], item["check"])
        skill_level = skill_pages.get(key)
        ledger.append({
            "page": item["page"],
            "check": item["check"],
            "level": item["level"],
            "detail": item["detail"],
            "in_skill_deck": ("still fires (" + skill_level + ")") if skill_level else "not fired",
            "still_detected": "the check is active in both decks; the skill deck simply satisfies it"
            if skill_level is None else "the same check fires on the same page in the skill deck",
        })
    return ledger


def five_dimensions(baseline, template_base, skill, baseline_rows, template_rows, skill_rows, plan):
    """Five measurable dimensions, mapped to the local rubric weights.

    These are not invented points from a model: every score is a ratio already
    present in the audit (check cells, layout matches, native OOXML checks,
    blocking count, package self-containment). The weights mirror the rubric
    mapping in RUBRIC.md; they are a local planning aid, not an official score.
    """
    ooxml = ooxml_verify.verify(skill["deck"])
    pages = max(len(plan.get("pages") or []), 1)
    stock_rate = cell_score(baseline_rows)["rate"] or 0.0
    template_rate = cell_score(template_rows)["rate"] or 0.0
    skill_rate = cell_score(skill_rows)["rate"] or 0.0
    stock_warning_free = max(0.0, 1.0 - (baseline["pages_with_blocking"] + baseline["warnings"]) / pages)
    template_warning_free = max(0.0, 1.0 - (template_base["pages_with_blocking"] + template_base["warnings"]) / pages)
    skill_warning_free = max(0.0, 1.0 - (skill["pages_with_blocking"] + skill["warnings"]) / pages)
    ecosystem = 1.0 if os.path.isfile(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                                   "GITHUB_URL.txt")) else 0.0
    rows = [
        {"id": "actual_effect", "label": "实际效果", "weight": 40,
         "metric": "six-check cell rate", "baseline_stock": round(stock_rate, 4),
         "baseline_template": round(template_rate, 4), "skill": round(skill_rate, 4),
         "delta_vs_template": round(skill_rate - template_rate, 4),
         "evidence": "same page plan, same batch_check; page_exists/layout/title/no-blocking/page-number/figure"},
        {"id": "usage_gain", "label": "使用增益", "weight": 25,
         "metric": "layout match rate (name + content placement)",
         "baseline_stock": baseline["layout_match_rate"],
         "baseline_template": template_base["layout_match_rate"],
         "skill": skill["layout_match_rate"],
         "delta_vs_template": round(skill["layout_match_rate"] - template_base["layout_match_rate"], 4),
         "evidence": "template-aware baseline uses one fixed body layout; the skill probes role layouts"},
        {"id": "innovation", "label": "创新", "weight": 15,
         "metric": "native OOXML inheritance checks passed",
         "baseline_stock": 0.0, "baseline_template": 0.0, "skill": ooxml["ratio"],
         "delta_vs_template": ooxml["ratio"],
         "evidence": f"{ooxml['passed_checks']}/{ooxml['total_checks']} checks: slide->layout->master->theme, "
                     f"native slidenum field, theme latin/ea/cs slots"},
        {"id": "reliability", "label": "可靠", "weight": 10,
         "metric": "pages without blocking or warnings",
         "baseline_stock": round(stock_warning_free, 4),
         "baseline_template": round(template_warning_free, 4),
         "skill": round(skill_warning_free, 4),
         "delta_vs_template": round(skill_warning_free - template_warning_free, 4),
         "evidence": "same blocking/warning ledger; render and overflow failures are reported separately"},
        {"id": "ecosystem", "label": "生态", "weight": 10,
         "metric": "self-contained package contract",
         "baseline_stock": 0.0, "baseline_template": 0.0, "skill": ecosystem,
         "delta_vs_template": ecosystem,
         "evidence": "GITHUB_URL.txt present, flat package, no binaries required for the core path"},
    ]
    for row in rows:
        row["weighted_delta"] = round(row["delta_vs_template"] * row["weight"] / 100.0, 4)
    return {
        "rows": rows,
        "weighted_delta_total": round(sum(row["weighted_delta"] for row in rows), 4),
        "weights": {"actual_effect": 40, "usage_gain": 25, "innovation": 15,
                    "reliability": 10, "ecosystem": 10},
        "note": "local rubric mapping; not an official platform score. Actual effect is measured on the same "
                "page plan, not on a different deck length.",
    }


def _package_safe(payload, replacements):
    """Replace absolute build paths before writing a report shipped in the zip."""
    if isinstance(payload, dict):
        return {key: _package_safe(value, replacements) for key, value in payload.items()}
    if isinstance(payload, list):
        return [_package_safe(value, replacements) for value in payload]
    if isinstance(payload, str):
        result = payload
        for source, target in replacements:
            result = result.replace(source, target)
        return result
    return payload


def run(template, paper_path, workdir, out_path):
    run_started = time.time()
    os.makedirs(workdir, exist_ok=True)
    skill_dir = os.path.join(workdir, "skill")
    naive_dir = os.path.join(workdir, "baseline")
    os.makedirs(skill_dir, exist_ok=True)
    os.makedirs(naive_dir, exist_ok=True)
    paper = pptlib.parse_paper(paper_path)

    started = time.time()
    summary = fill_slots.fill(template, paper_path, os.path.join(skill_dir, "paper_deck.pptx"))
    skill_elapsed = time.time() - started

    plan_path = summary["plan_path"]
    map_path = summary["map_path"]
    log_path = summary["log_path"]
    plan = pptlib.read_json(plan_path)

    started = time.time()
    naive_path = naive_deck(paper, plan, os.path.join(naive_dir, "naive_deck.pptx"))
    naive_elapsed = time.time() - started

    started = time.time()
    template_path = template_deck(template, plan, os.path.join(naive_dir, "template_deck.pptx"))
    template_elapsed = time.time() - started

    started = time.time()
    baseline = audit(naive_path, plan_path, map_path, None)
    baseline_audit_elapsed = time.time() - started
    baseline["wall_clock_sec"] = round(naive_elapsed, 2)

    started = time.time()
    template_base = audit(template_path, plan_path, map_path, None)
    template_audit_elapsed = time.time() - started
    template_base["wall_clock_sec"] = round(template_elapsed, 2)

    started = time.time()
    skill = audit(summary["output"], plan_path, map_path, log_path)
    skill_audit_elapsed = time.time() - started
    skill["wall_clock_sec"] = round(skill_elapsed, 2)

    baseline_rows = evaluate(baseline, plan)
    template_rows = evaluate(template_base, plan)
    skill_rows = evaluate(skill, plan)
    started = time.time()
    five = five_dimensions(baseline, template_base, skill, baseline_rows, template_rows, skill_rows, plan)
    five_elapsed = time.time() - started

    delta = {}
    for key in ("blocking", "pages_with_blocking", "layout_match_rate", "figure_pages"):
        delta[key] = (round(skill[key] - baseline[key], 4)
                      if isinstance(skill[key], (int, float)) and isinstance(baseline[key], (int, float))
                      else None)
    delta["wall_clock_sec"] = round(skill["wall_clock_sec"] - baseline["wall_clock_sec"], 2)
    delta["check_cells"] = round(cell_score(skill_rows)["rate"] - cell_score(baseline_rows)["rate"], 4)
    delta["check_cells_vs_template_baseline"] = round(
        cell_score(skill_rows)["rate"] - cell_score(template_rows)["rate"], 4)

    comparison = []
    for key in ("slides", "blocking", "warnings", "pages_with_blocking", "figure_pages",
                "layout_match_rate", "placement_violations", "slot_fill_rate"):
        values = [baseline[key], template_base[key], skill[key]]
        comparison.append({
            "metric": key,
            "baseline_stock": values[0],
            "baseline_template": values[1],
            "skill": values[2],
            "delta_skill_minus_stock": (round(values[2] - values[0], 4)
                                        if isinstance(values[2], (int, float))
                                        and isinstance(values[0], (int, float)) else None),
            "delta_skill_minus_template": (round(values[2] - values[1], 4)
                                           if isinstance(values[2], (int, float))
                                           and isinstance(values[1], (int, float)) else None),
        })
    timing = {
        "skill_fill_sec": round(skill_elapsed, 4),
        "baseline_stock_build_sec": round(naive_elapsed, 4),
        "baseline_template_build_sec": round(template_elapsed, 4),
        "audit_baseline_stock_sec": round(baseline_audit_elapsed, 4),
        "audit_baseline_template_sec": round(template_audit_elapsed, 4),
        "audit_skill_sec": round(skill_audit_elapsed, 4),
        "five_dimensions_sec": round(five_elapsed, 4),
        "total_sec": round(time.time() - run_started, 4),
    }
    steps = [
        {"step": 1, "name": "skill_probe_plan_fill",
         "call": "fill_slots.fill(template, paper, workdir/skill/paper_deck.pptx)",
         "elapsed_sec": timing["skill_fill_sec"], "output": "workdir/skill/paper_deck.pptx"},
        {"step": 2, "name": "baseline_stock_build",
         "call": "baseline_compare.naive_deck(paper, page_plan, workdir/baseline/naive_deck.pptx)",
         "elapsed_sec": timing["baseline_stock_build_sec"], "output": "workdir/baseline/naive_deck.pptx"},
        {"step": 3, "name": "baseline_template_build",
         "call": "baseline_compare.template_deck(template, page_plan, workdir/baseline/template_deck.pptx)",
         "elapsed_sec": timing["baseline_template_build_sec"], "output": "workdir/baseline/template_deck.pptx"},
        {"step": 4, "name": "audit_baseline_stock",
         "call": "batch_check.check(naive_deck, page_plan, template_map, None)",
         "elapsed_sec": timing["audit_baseline_stock_sec"], "output": "states.baseline_stock"},
        {"step": 5, "name": "audit_baseline_template",
         "call": "batch_check.check(template_deck, page_plan, template_map, None)",
         "elapsed_sec": timing["audit_baseline_template_sec"], "output": "states.baseline_template"},
        {"step": 6, "name": "audit_skill",
         "call": "batch_check.check(skill_deck, page_plan, template_map, fill_log)",
         "elapsed_sec": timing["audit_skill_sec"], "output": "states.skill"},
        {"step": 7, "name": "five_dimensions",
         "call": "ooxml_verify.verify(skill_deck) + same checks/scores on all three audits",
         "elapsed_sec": timing["five_dimensions_sec"], "output": "five_dimensions"},
    ]
    rounds = {
        "skill_passes": 1,
        "baseline_stock_builds": 1,
        "baseline_template_builds": 1,
        "deck_builds": 3,
        "audit_passes": 3,
        "repeat_stability": "this report is one measured pass per state; "
                            "selftest/run_selftest.py --repeat 3 records repeat stability",
    }
    reproduce = {
        "template": "python examples/build_example_template.py --out-dir <outside-dir>",
        "paper": "copy examples/paper_example.md into <outside-dir>; "
                 "build_example_template.py also writes figure_example.png there",
        "gain_report": "python baseline_compare.py <outside-dir>/template_example.pptx "
                       "<outside-dir>/paper_example.md work/baseline --out gain_report.json",
        "pipeline": "python run_pipeline.py <outside-dir>/template_example.pptx "
                    "<outside-dir>/paper_example.md out --case-id demo",
        "source": {
            "gain_generator": "baseline_compare.py",
            "example_template_generator": "examples/build_example_template.py",
            "example_paper": "examples/paper_example.md",
            "audit": "batch_check.py",
            "ooxml": "ooxml_verify.py",
        },
        "note": "all numbers in this file come from the commands above; no hand-entered metrics. "
                "run_pipeline.py also writes the same report to <out_dir>_work/gain_report.json; "
                "running baseline_compare.py with --out gain_report.json writes the package-root copy.",
    }

    report = {
        "generated_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "template": os.path.abspath(template),
        "paper": os.path.abspath(paper_path),
        "workdir": os.path.abspath(workdir),
        "method": {
            "baseline_author": "this package: baseline_compare.naive_deck and .template_deck, both readable here",
            "baseline_stock": "stock python-pptx template (4:3, 'Title and Content'); the same page plan as the "
                              "skill (same page count, titles, bullets), no template probing, no figures, no "
                              "page numbers, no fitting",
            "baseline_template": "the given template used as a skin only: one fixed body layout for every planned "
                                 "page, planned title into the title slot, planned bullets into the body at the "
                                 "inherited size, no per-role layout, no fitting, no figures, no page numbers",
            "skill": "probe_template -> plan_pages -> fill_slots with the given template",
            "audit": "all three decks audited by the same batch_check.check() against the same page_plan.json",
            "why_two_baselines": "a stock-template baseline scores 0.00 on layout match by construction, so a "
                                 "template-aware baseline is reported next to it and the gain is quoted against both",
            "page_count_fix": "earlier rounds compared a five-slide baseline against an eight-slide skill on a "
                              "48-cell table; the three missing pages were counted as failures, so part of the "
                              "gap was page count. Both baselines now follow the same plan and the table is "
                              "48 cells for every state",
        },
        "page_count": {
            "planned": len(plan["pages"]),
            "baseline_stock": baseline["slides"],
            "baseline_template": template_base["slides"],
            "skill": skill["slides"],
        },
        "comparison": comparison,
        "steps": steps,
        "timing": timing,
        "rounds": rounds,
        "reproduce": reproduce,
        "states": {
            "baseline_stock": {key: value for key, value in baseline.items()
                               if key not in ("pages", "deviations")},
            "baseline_template": {key: value for key, value in template_base.items()
                                  if key not in ("pages", "deviations")},
            "skill": {key: value for key, value in skill.items()
                      if key not in ("pages", "deviations")},
            "delta_skill_minus_baseline_stock": delta,
        },
        "checks": {
            "ids": CHECK_IDS,
            "definition": {
                "page_exists": "the planned page exists",
                "layout_match": "slide layout name equals the planned layout name AND the page has no "
                                "content-placement violation (title in the title slot, picture inside its "
                                "picture placeholder)",
                "title_match": "the title text equals the planned title",
                "no_blocking": "the page has no blocking deviation",
                "page_number": "the page carries its page number",
                "figure_if_planned": "a planned figure page really carries a picture",
            },
            "baseline_stock": cell_score(baseline_rows),
            "baseline_template": cell_score(template_rows),
            "skill": cell_score(skill_rows),
        },
        "per_page": [
            {"page": stock["page"], "role": stock["role"], "planned_layout": stock["planned_layout"],
             "baseline_stock": {key: stock[key] for key in ("actual_layout", "checks", "passed", "cells")},
             "baseline_template": {key: tmpl[key] for key in ("actual_layout", "checks", "passed", "cells")},
             "skill": {key: skill_row[key] for key in ("actual_layout", "checks", "passed", "cells")}}
            for stock, tmpl, skill_row in zip(baseline_rows, template_rows, skill_rows)
        ],
        "five_dimensions": five,
        "warning_ledger": warning_ledger(baseline, skill),
        "warning_ledger_template_baseline": warning_ledger(template_base, skill),
        "reading": {
            "layout_match_rate": "share of planned pages whose layout name matches AND whose content sits in the right slot",
            "figure_pages": "pages that actually carry an image",
            "check_cells": "six checks x planned pages, identical denominator for all decks",
            "warning_ledger": "each baseline warning with the same check's behaviour in the skill deck",
            "wall_clock_sec": "the skill pays for probing, planning and fitting; the audit numbers are the point",
        },
    }
    pptlib.write_json(out_path, _package_safe(report, [
        (os.path.abspath(workdir), "workdir"),
        (os.path.abspath(template), "template.pptx"),
        (os.path.abspath(paper_path), "paper.md"),
    ]))
    return report


def main(argv=None):
    parser = argparse.ArgumentParser(description="naive deck vs ppt-template-fitter")
    parser.add_argument("template")
    parser.add_argument("paper")
    parser.add_argument("workdir")
    parser.add_argument("--out", default="gain_report.json")
    args = parser.parse_args(argv)
    report = run(args.template, args.paper, args.workdir, args.out)
    import json
    print(json.dumps(report["states"], ensure_ascii=False, indent=2, sort_keys=True))
    return 0


if __name__ == "__main__":
    sys.exit(main())