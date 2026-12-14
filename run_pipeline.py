"""run_pipeline.py -- one command from template + paper to a checked deck.

CLI
    python run_pipeline.py <template.pptx> <paper.md> <out_dir> [--case-id ID] [--contract contract.json]

Steps (each writes its own artefact, so a failure stops the chain with a trace)
    1. probe_template  -> template_map.json
    2. plan_pages      -> page_plan.json
    3. fill_slots      -> <out_dir>/deck.pptx + fill_log.json
    4. batch_check     -> deck_check.json
    5. render_diff     -> PDF export + render_diff.json (unknown when no converter)
    6. result.json     -> case_id, artefact paths, per-page status, failures, uncertainties
"""

from __future__ import annotations

import argparse
import os
import sys
import time
import traceback

import batch_check
import content_map
import contract_guard
import fill_slots
import plan_pages
import pptlib
import probe_template
import render_diff


def _plan_from_deck(source_path, map_data, case_id):
    """Plan an adaptation from the deck that was handed over.

    There is no paper in this mode, so the "plan" is the source deck's own
    outline: the same titles and the same bullets in the same order, bound to the
    target template's roles. batch_check then judges the produced deck against
    that outline, which is what "same content, compliant layout" means.
    """
    from pptx import Presentation
    source = Presentation(source_path)
    pages = []
    for index, slide in enumerate(source.slides, start=1):
        title_shape = slide.shapes.title
        # compare the XML element, not the proxy object (D-23); otherwise the
        # title is also harvested as a bullet and every placement check misfires
        title_element = title_shape._element if title_shape is not None else None
        title = (pptlib.plain_text(title_shape.text_frame.text).strip()
                 if title_shape is not None and title_shape.has_text_frame else "")
        bullets, pictures = [], 0
        for shape in slide.shapes:
            if shape._element is title_element:
                continue
            if shape.shape_type is not None and "PICTURE" in str(shape.shape_type):
                pictures += 1
            elif shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    if pptlib.plain_text(paragraph.text).strip():
                        bullets.append({"text": pptlib.plain_text(paragraph.text).strip(), "line": index, "origin": "source_deck"})
        role = "cover" if index == 1 else ("picture" if pictures and not bullets else "content")
        if role == "picture" and not bullets:
            figure = {"path": f"source-deck page {index} image", "caption": None}
        else:
            figure = None
        entry = map_data["roles"].get(role) or {}
        pages.append({
            "page": index,
            "role": role,
            "layout_name": entry.get("layout_name"),
            "layout_index": entry.get("layout_index"),
            "title": title,
            "bullets": bullets,
            "figure": figure,
            "evidence": {"source": f"source deck slide {index}"},
        })
    return {"paper": None, "template": map_data["template"], "title": pages[0]["title"] if pages else "",
            "pages": pages,
            "slide_count_target": len(pages), "slide_count_actual": len(pages),
            "slide_count_source": "case (the starting deck fixes the page count)",
            "slide_count_feasible": True, "slide_count_adjustments": [],
            "mode_note": "adapt: content and page order come from the handed-over deck"}


def run(template, paper_path, out_dir, case_id=None, contract_path=None, converter=None,
        slide_count=None, adapt_source=None, text_reader=None):
    os.makedirs(out_dir, exist_ok=True)
    started = time.time()
    deck_path = os.path.join(out_dir, "deck.pptx")
    map_path = os.path.join(out_dir, "template_map.json")
    plan_path = os.path.join(out_dir, "page_plan.json")
    check_path = os.path.join(out_dir, "deck_check.json")
    content_path = os.path.join(out_dir, "content_map.json")
    diff_path = os.path.join(out_dir, "render_diff.json")
    result_path = os.path.join(out_dir, "result.json")

    result = {"case_id": case_id or (os.path.splitext(os.path.basename(paper_path))[0]
                                    if paper_path else os.path.splitext(os.path.basename(adapt_source))[0]),
              "mode": "adapt" if adapt_source else "generate",
              "template": os.path.abspath(template),
              "paper": os.path.abspath(paper_path) if paper_path else None,
              "status": "running", "uncertainties": [], "failures": [], "limits": []}
    try:
        map_data = probe_template.probe(template)
        pptlib.write_json(map_path, map_data)
        result["template_map"] = os.path.abspath(map_path)

        if adapt_source:
            import adapt_deck
            adaptation = adapt_deck.adapt(adapt_source, template, out_dir)
            result["adapt"] = {key: adaptation[key] for key in
                               ("slides_source", "slides_output", "same_count",
                                "content_preserved", "layout_changes", "output")}
            result["pptx"] = adaptation["output"]
            if not adaptation["content_preserved"]:
                result["failures"].append({"check": "adapt_content_changed", "level": "blocking",
                                           "detail": "the adapted deck does not carry the source content verbatim; "
                                                     "see adapt_report.json page hashes"})
            # the plan for an adaptation is derived from the source deck: there is
            # no paper, and the promise is "same words, compliant layout"
            plan = _plan_from_deck(adapt_source, map_data, result["case_id"])
        else:
            paper = pptlib.parse_paper(paper_path)
            plan = plan_pages.build_plan(paper, map_data, slide_count)
        pptlib.write_json(plan_path, plan)
        result["page_plan"] = os.path.abspath(plan_path)
        result["slide_count_target"] = plan.get("slide_count_target")
        result["slide_count_actual"] = plan.get("slide_count_actual")
        result["slide_count_source"] = plan.get("slide_count_source")
        if plan.get("slide_count_feasible") is False:
            result["failures"].append({"check": "slide_count_infeasible", "level": "blocking",
                                       "detail": f"the case fixes {plan['slide_count_target']} pages and the paper "
                                                 f"only supports {plan['slide_count_actual']} without inventing "
                                                 f"content or dropping bullets"})

        if not adapt_source:
            summary = fill_slots.fill(template, paper_path, deck_path, map_path, plan_path)
            result["pptx"] = summary["output"]
            result["fill_log"] = summary["log_path"]
            deck_path = summary["output"]
            log_path = summary["log_path"]
        else:
            # an adapted deck has no fill log: every slot came from the source
            # deck, and the provenance is adapt_report.json instead
            summary = {"output": result["pptx"], "log_path": None, "deviations": []}
            deck_path = summary["output"]
            log_path = None

        check = batch_check.check(deck_path, plan_path, map_path, log_path)
        pptlib.write_json(check_path, check)
        result["deck_check"] = os.path.abspath(check_path)

        content = content_map.build(deck_path, plan_path)
        pptlib.write_json(content_path, content)
        result["content_map"] = os.path.abspath(content_path)
        result["content_delivery"] = content["summary"]

        diff = render_diff.run(deck_path, out_dir, diff_path, converter=converter, text_reader=text_reader)
        result["export_pdf"] = diff.get("pdf")
        result["render_diff"] = os.path.abspath(diff_path)

        page_status = []
        for page in check["pages"]:
            render_page = next((item for item in (diff.get("pages") or [])
                                if item["page"] == page["page"]), None)
            page_status.append({
                "page": page["page"],
                "role": next((planned["role"] for planned in plan["pages"]
                              if planned["page"] == page["page"]), None),
                "layout": page["layout_name"],
                "title": page["title_text"],
                "font_min_pt": page["font_sizes"]["min"],
                "blocking": page["blocking"],
                "warnings": page["warnings"],
                "render": (render_page or {}).get("status", "not_checked"),
                "render_text_coverage": (render_page or {}).get("text_coverage"),
            })
        result["pages"] = page_status

        failures = [item for item in check["deviations"] if item["level"] == "blocking"]
        result["failures"] = failures
        if summary["deviations"]:
            result["uncertainties"].extend(
                f"page {item['page']} slot {item['slot']}: {item['detail']}" for item in
                [{"page": entry["page"], "slot": entry["slot"], "detail": entry["detail"]}
                 for entry in pptlib.read_json(summary["log_path"])["deviations"]])
        if diff.get("status") == "unknown":
            result["uncertainties"].append(f"export comparison unknown: {diff.get('reason')}")
        if diff.get("text_drift_pages"):
            result["failures"].append({"check": "render_text_drift", "level": "blocking",
                                       "detail": f"pages {diff['text_drift_pages']} lost text in the PDF export"})
        if diff.get("title_wrap") is not None:
            result["title_wrap"] = diff["title_wrap"]
            if not diff["title_wrap"].get("ok", True):
                result["failures"].append({
                    "check": "title_break", "level": "blocking",
                    "detail": f"title drawn as {diff['title_wrap'].get('lines')} breaks a word or does not "
                              f"match the PDF: {diff['title_wrap'].get('problems')}"})
        if not content["summary"]["ok"]:
            missing = [(row["page"], item["kind"], item["text"])
                       for row in content["pages"] for item in row["items"] if not item["found"]]
            result["failures"].append({"check": "content_missing", "level": "blocking",
                                       "detail": f"{content['summary']['missing']} planned items never "
                                                 f"reached the deck: {missing[:5]}"})
        missing_fonts = map_data["theme"]["fonts"]
        if not missing_fonts.get("major") or not missing_fonts.get("minor"):
            result["uncertainties"].append("theme typefaces could not be read; fallback font declared in fill_log")

        ok = (not result["failures"]) and check["summary"]["ok"]
        result["all_pass"] = bool(ok and diff.get("ok") is not False)
        if not ok:
            result["status"] = "fail"
        elif summary["deviations"] or diff.get("status") != "measured":
            # delivered, but something was substituted or could not be measured:
            # never call that a clean pass
            result["status"] = "partial"
        else:
            result["status"] = "pass"
        result["elapsed_sec"] = round(time.time() - started, 2)
        result["environment"] = {
            "python": sys.version.split()[0],
            "platform": sys.platform,
            "python_pptx": getattr(__import__("pptx"), "__version__", "unknown"),
            "converter": diff.get("converter"),
            "converter_reason": diff.get("converter_reason"),
            "text_reader": diff.get("text_reader"),
            "probes": diff.get("environment"),
            "note": "the renderer is probed at run time; on Linux the chain starts with libreoffice headless, "
                    "PowerPoint COM only exists on win32 and is never imported elsewhere",
        }
    except Exception as exc:
        result["status"] = "failed"
        result["error"] = str(exc)
        result["traceback"] = traceback.format_exc()[-1500:]
        pptlib.write_json(result_path, result)
        raise

    if contract_path:
        contract = pptlib.read_json(contract_path)
        guard = contract_guard.validate(result, contract)
        result["contract"] = guard
        if not guard["ok"]:
            result["status"] = "fail"
            result["all_pass"] = False
    pptlib.write_json(result_path, result)
    return result


def main(argv=None):
    parser = argparse.ArgumentParser(description="template + paper (or an existing deck) -> checked deck")
    parser.add_argument("template")
    parser.add_argument("paper", nargs="?", default=None,
                       help="paper markdown; omit when --adapt is used")
    parser.add_argument("out_dir")
    parser.add_argument("--case-id", default=None)
    parser.add_argument("--contract", default=None)
    parser.add_argument("--slide-count", type=int, default=None,
                        help="page count fixed by the case; the plan is forced to exactly this")
    parser.add_argument("--adapt", default=None, metavar="SOURCE_PPTX",
                        help="adapt an existing deck: keep its content and page order, re-lay it out")
    parser.add_argument("--converter", default="auto",
                        choices=["auto", "platform", "libreoffice", "powerpoint-com", "none"])
    parser.add_argument("--text-reader", default="auto",
                        choices=["auto", "platform", "pdftotext", "pymupdf", "none"])
    args = parser.parse_args(argv)
    for path in (args.template, args.paper, args.adapt):
        if path and not os.path.isfile(path):
            print(f"input missing: {path}")
            return 2
    if not args.paper and not args.adapt:
        print("either a paper or --adapt <source.pptx> is required")
        return 2
    result = run(args.template, args.paper, args.out_dir, args.case_id, args.contract, args.converter,
                 slide_count=args.slide_count, adapt_source=args.adapt, text_reader=args.text_reader)
    print(f"status={result['status']} pages={len(result.get('pages', []))} "
          f"failures={len(result.get('failures', []))} uncertainties={len(result.get('uncertainties', []))} "
          f"converter={result.get('environment', {}).get('converter')}")
    return 0 if result["status"] in ("pass", "partial") else 1


if __name__ == "__main__":
    sys.exit(main())