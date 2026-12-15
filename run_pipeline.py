"""run_pipeline.py -- one command from template + paper to a checked deck.

CLI
    python run_pipeline.py <template.pptx> <paper.md> <out_dir> [--case-id ID]
                           [--contract contract.json] [--work-dir DIR] [--skip-baseline]

Output hygiene
    <out_dir>/presentation.pptx   the one deck the scorer may read
    <out_dir>/result.json         the machine-readable report (skeleton first)
    <work_dir>/...                every intermediate artefact, baseline decks,
                                 PDF/PNG renders and gain report

Steps (each writes its own artefact, so a failure stops the chain with a trace)
    1. probe_template       -> work/template_map.json
    2. plan_pages           -> work/page_plan.json
    3. fill_slots           -> work/presentation.pptx + work/fill_log.json
    4. batch_check          -> work/deck_check.json
    5. deviation_report     -> work/page_deviations.json
    6. ooxml_verify         -> work/ooxml_chain.json
    7. content_map          -> work/content_map.json
    8. render_diff          -> work/render/{pdf,png} + work/render_diff.json
    9. baseline_compare     -> work/gain_report.json (unless --skip-baseline)
   10. result.json          -> skeleton first, final status last
"""

from __future__ import annotations

import argparse
import os
import shutil
import sys
import time
import traceback

import baseline_compare
import batch_check
import content_map
import contract_guard
import deviation_report
import fill_slots
import ooxml_verify
import plan_pages
import pptlib
import probe_template
import render_diff

OUTPUT_DECK = "presentation.pptx"
OUTPUT_RESULT = "result.json"
KNOWN_STALE = {
    "deck.pptx", "template_map.json", "page_plan.json", "deck_check.json",
    "content_map.json", "render_diff.json", "fill_log.json", "page_deviations.json",
    "ooxml_chain.json", "gain_report.json", "checklist.json",
}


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
                        bullets.append({"text": pptlib.plain_text(paragraph.text).strip(), "line": index,
                                        "origin": "source_deck"})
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


def _default_work_dir(out_dir):
    """`/app/output` -> `/app/work`; any other output dir -> `<out>/_work`."""
    base = os.path.abspath(out_dir)
    if os.path.basename(base).lower() == "output":
        return os.path.join(os.path.dirname(base), "work")
    return base + "_work"


def _quarantine(out_dir, work_dir):
    """Move stale generated files out of the scorer's directory, never delete."""
    quarantine = os.path.join(work_dir, "quarantine")
    os.makedirs(quarantine, exist_ok=True)
    moved = []
    for name in list(os.listdir(out_dir)):
        path = os.path.join(out_dir, name)
        if not os.path.isfile(path):
            continue
        if name.lower().endswith(".pptx") and name != OUTPUT_DECK:
            shutil.move(path, os.path.join(quarantine, name))
            moved.append(name)
        elif name in KNOWN_STALE:
            shutil.move(path, os.path.join(quarantine, name))
            moved.append(name)
    return moved


def _write(path, payload):
    pptlib.write_json(path, payload)
    return path


def run(template, paper_path, out_dir, case_id=None, contract_path=None, converter=None,
        slide_count=None, adapt_source=None, text_reader=None, work_dir=None, baseline=True):
    out_dir = os.path.abspath(out_dir)
    work_dir = os.path.abspath(work_dir or _default_work_dir(out_dir))
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(work_dir, exist_ok=True)
    moved = _quarantine(out_dir, work_dir)

    started = time.time()
    work_deck = os.path.join(work_dir, OUTPUT_DECK)
    output_deck = os.path.join(out_dir, OUTPUT_DECK)
    map_path = os.path.join(work_dir, "template_map.json")
    plan_path = os.path.join(work_dir, "page_plan.json")
    check_path = os.path.join(work_dir, "deck_check.json")
    deviation_path = os.path.join(work_dir, "page_deviations.json")
    ooxml_path = os.path.join(work_dir, "ooxml_chain.json")
    content_path = os.path.join(work_dir, "content_map.json")
    diff_path = os.path.join(work_dir, "render_diff.json")
    gain_path = os.path.join(work_dir, "gain_report.json")
    result_path = os.path.join(out_dir, OUTPUT_RESULT)

    result = {
        "case_id": case_id or (os.path.splitext(os.path.basename(paper_path))[0]
                                if paper_path else os.path.splitext(os.path.basename(adapt_source))[0]),
        "mode": "adapt" if adapt_source else "generate",
        "template": os.path.abspath(template),
        "paper": os.path.abspath(paper_path) if paper_path else None,
        "status": "running",
        "all_pass": False,
        "pptx": output_deck,
        "result_path": result_path,
        "output_dir": out_dir,
        "work_dir": work_dir,
        "stages": [],
        "failures": [],
        "uncertainties": [],
        "limits": [],
        "page_count": None,
        "page_count_source": "unmeasured",
        "slide_count_feasible": None,
        "output_hygiene": {"quarantined": moved, "allowed": [OUTPUT_DECK, OUTPUT_RESULT]},
    }
    # skeleton first: even a crash leaves a result.json a reviewer can open
    _write(result_path, result)

    def stage(name, extra=None):
        entry = {"stage": name, "elapsed_sec": round(time.time() - started, 3)}
        if extra:
            entry.update(extra)
        result["stages"].append(entry)
        _write(result_path, result)

    def add_failure(check, detail, level="blocking"):
        """Record one failure per check; repeated stages must not duplicate it."""
        if not any(item.get("check") == check for item in result["failures"]):
            result["failures"].append({"check": check, "level": level, "detail": detail})
            _write(result_path, result)

    try:
        map_data = probe_template.probe(template)
        _write(map_path, map_data)
        result["template_map"] = map_path
        stage("probe_template", {"layouts": len(map_data["layouts"])})

        if adapt_source:
            import adapt_deck
            adaptation = adapt_deck.adapt(adapt_source, template, work_dir, out_name=OUTPUT_DECK)
            result["adapt"] = {key: adaptation[key] for key in
                               ("slides_source", "slides_output", "same_count",
                                "content_preserved", "layout_changes", "output")}
            work_deck = adaptation["output"]
            result["pptx"] = output_deck
            if not adaptation["content_preserved"]:
                result["failures"].append({"check": "adapt_content_changed", "level": "blocking",
                                           "detail": "the adapted deck does not carry the source content verbatim; "
                                                     "see adapt_report.json page hashes"})
            plan = _plan_from_deck(adapt_source, map_data, result["case_id"])
            log_path = None
        else:
            paper = pptlib.parse_paper(paper_path)
            plan = plan_pages.build_plan(paper, map_data, slide_count)
            log_path = os.path.join(work_dir, "fill_log.json")
        _write(plan_path, plan)
        result["page_plan"] = plan_path
        result["slide_count_target"] = plan.get("slide_count_target")
        result["slide_count_actual"] = plan.get("slide_count_actual")
        result["slide_count_source"] = plan.get("slide_count_source")
        result["slide_count_feasible"] = plan.get("slide_count_feasible")
        result["slide_count_adjustments"] = plan.get("slide_count_adjustments") or []
        if plan.get("slide_count_feasible") is False:
            detail = (f"the case fixes {plan['slide_count_target']} pages and the paper "
                      f"supports {plan['slide_count_actual']} after documented compaction; "
                      f"no bullet was dropped and no page was invented")
            add_failure("slide_count_infeasible", detail)
            result["limits"].append(detail)
        stage("plan_pages", {"pages": len(plan.get("pages", []))})

        if not adapt_source:
            summary = fill_slots.fill(template, paper_path, work_deck, map_path, plan_path)
            work_deck = summary["output"]
            log_path = summary["log_path"]
            result["fill_log"] = log_path
        else:
            summary = {"output": work_deck, "log_path": None, "deviations": []}
        stage("fill_slots", {"deck": os.path.basename(work_deck),
                             "deviations": (len(summary.get("deviations") or [])
                                            if isinstance(summary.get("deviations"), list)
                                            else int(summary.get("deviations") or 0))})

        check = batch_check.check(work_deck, plan_path, map_path, log_path)
        _write(check_path, check)
        result["deck_check"] = check_path
        result["deck_summary"] = check["summary"]
        stage("batch_check", {"blocking": check["summary"]["blocking"],
                              "warnings": check["summary"]["warnings"],
                              "ok": check["summary"]["ok"]})

        deviation = deviation_report.build(work_deck, plan_path, map_path, log_path)
        _write(deviation_path, deviation)
        result["page_deviations"] = deviation_path
        result["page_deviation_summary"] = deviation["summary"]
        stage("deviation_report", deviation["summary"])

        ooxml = ooxml_verify.verify(work_deck)
        _write(ooxml_path, ooxml)
        result["ooxml_chain"] = {
            "path": ooxml_path,
            "passed": ooxml["passed_checks"],
            "total": ooxml["total_checks"],
            "all_pass": ooxml["all_pass"],
            "counts": ooxml["counts"],
            "theme_non_empty": ooxml["theme"]["non_empty"],
            "theme_empty_slots": ooxml["theme"]["empty_slots"],
        }
        if not ooxml["all_pass"]:
            result["failures"].append({"check": "ooxml_chain", "level": "blocking",
                                       "detail": f"{ooxml['passed_checks']}/{ooxml['total_checks']} inheritance "
                                                 f"checks passed; see {os.path.basename(ooxml_path)}"})
        stage("ooxml_verify", {"passed": ooxml["passed_checks"], "total": ooxml["total_checks"]})

        content = content_map.build(work_deck, plan_path)
        _write(content_path, content)
        result["content_map"] = content_path
        result["content_delivery"] = content["summary"]
        stage("content_map", content["summary"])

        diff = render_diff.run(work_deck, os.path.join(work_dir, "render"), diff_path,
                               converter=converter, text_reader=text_reader)
        result["export_pdf"] = diff.get("pdf")
        result["render_diff"] = diff_path
        result["page_count"] = diff.get("pdf_page_count")
        result["page_count_source"] = (diff.get("pdf_page_count_source")
                                       or ("deck.pdf (measured)" if diff.get("pdf_page_count") is not None
                                           else "unmeasured"))
        result["pptx_slide_count"] = diff.get("slide_count")
        result["page_count_match"] = diff.get("page_count_match")
        result["render"] = {
            "status": diff.get("status"),
            "ok": diff.get("ok"),
            "page_count": diff.get("pdf_page_count"),
            "slide_count": diff.get("slide_count"),
            "page_count_match": diff.get("page_count_match"),
            "converter": diff.get("converter"),
            "converter_reason": diff.get("converter_reason"),
            "png_engine": (diff.get("png_render") or {}).get("engine"),
            "png_pages": len(diff.get("png_pages") or []),
            "visual_check": (diff.get("visual_check") or {}).get("all_pass"),
            "checklist_path": diff.get("render_checklist_path"),
        }
        if diff.get("status") == "unknown":
            result["uncertainties"].append(f"export comparison unknown: {diff.get('reason')}")
        if diff.get("page_count_match") is False:
            add_failure("page_count_mismatch",
                        f"deck.pdf has {diff.get('pdf_page_count')} pages but presentation.pptx "
                        f"has {diff.get('slide_count')} slides; result.json reports the PDF count")
        if result.get("slide_count_target") is not None and result.get("page_count") is not None:
            if result["page_count"] != result["slide_count_target"]:
                add_failure("page_count_target_mismatch",
                            f"target is {result['slide_count_target']} pages; the final PDF has "
                            f"{result['page_count']} pages; status cannot be pass")
                if not result["limits"]:
                    result["limits"].append(
                        f"target {result['slide_count_target']} pages, final PDF "
                        f"{result['page_count']} pages")
        if diff.get("text_drift_pages"):
            result["failures"].append({"check": "render_text_drift", "level": "blocking",
                                       "detail": f"pages {diff['text_drift_pages']} lost text in the PDF export"})
        if diff.get("visual_check") and not diff["visual_check"].get("all_pass"):
            result["failures"].append({"check": "render_visual_check", "level": "blocking",
                                       "detail": "at least one rendered page failed the PNG checklist; "
                                                 f"see {os.path.basename(diff.get('render_checklist_path') or '')}"})
        if diff.get("title_wrap") is not None:
            result["title_wrap"] = diff["title_wrap"]
            if not diff["title_wrap"].get("ok", True):
                result["failures"].append({
                    "check": "title_break", "level": "blocking",
                    "detail": f"title drawn as {diff['title_wrap'].get('lines')} breaks a word or does not "
                              f"match the PDF: {diff['title_wrap'].get('problems')}"})
        stage("render_diff", {"status": diff.get("status"), "ok": diff.get("ok"),
                             "png_pages": len(diff.get("png_pages") or [])})

        failures = [item for item in check["deviations"] if item["level"] == "blocking"]
        result["failures"].extend(failures)
        if summary.get("deviations") and summary.get("log_path"):
            result["uncertainties"].extend(
                f"page {item['page']} slot {item['slot']}: {item['detail']}" for item in
                [{"page": entry["page"], "slot": entry["slot"], "detail": entry["detail"]}
                 for entry in pptlib.read_json(summary["log_path"])["deviations"]])
        if not content["summary"]["ok"]:
            missing = [(row["page"], item["kind"], item["text"])
                       for row in content["pages"] for item in row["items"] if not item["found"]]
            result["failures"].append({"check": "content_missing", "level": "blocking",
                                       "detail": f"{content['summary']['missing']} planned items never "
                                                 f"reached the deck: {missing[:5]}"})
        missing_fonts = map_data["theme"]["fonts"]
        if not missing_fonts.get("major") or not missing_fonts.get("minor"):
            result["uncertainties"].append("theme typefaces could not be read; fallback font declared in fill_log")

        if baseline and not adapt_source and paper_path:
            try:
                gain = baseline_compare.run(template, paper_path, os.path.join(work_dir, "baseline"), gain_path)
                result["gain_report"] = gain_path
                result["baseline"] = {
                    "states": gain["states"],
                    "checks": gain["checks"],
                    "five_dimensions": gain.get("five_dimensions"),
                }
                stage("baseline_compare", {"report": os.path.basename(gain_path)})
            except Exception as exc:
                result["uncertainties"].append(f"baseline comparison could not run: {exc}")
                stage("baseline_compare", {"error": str(exc)})

        if os.path.isfile(work_deck):
            shutil.copy2(work_deck, output_deck)
            result["pptx"] = output_deck
            result["artifact_sha256"] = pptlib.sha256_file(output_deck)
            result["artifact_bytes"] = os.path.getsize(output_deck)
        result["pages"] = []
        deviation_pages = {page["page"]: page for page in deviation["pages"]}
        render_pages = {page["page"]: page for page in (diff.get("pages") or [])}
        for page in check["pages"]:
            dev_page = deviation_pages.get(page["page"], {})
            render_page = render_pages.get(page["page"], {})
            result["pages"].append({
                "page": page["page"],
                "role": next((planned["role"] for planned in plan["pages"]
                              if planned["page"] == page["page"]), None),
                "layout": page["layout_name"],
                "title": page["title_text"],
                "font_min_pt": page["font_sizes"]["min"],
                "effective_font_pt": {
                    "min": (dev_page.get("effective_font_pt") or {}).get("min"),
                    "max": (dev_page.get("effective_font_pt") or {}).get("max"),
                    "source": "page_deviations.json",
                },
                "blocking": page["blocking"],
                "warnings": page["warnings"],
                "render": render_page.get("status", "not_checked"),
                "render_text_coverage": render_page.get("text_coverage"),
                "deviation_path": deviation_path,
                "inheritance_pass": (dev_page.get("inheritance_chain") or {}).get("pass"),
                "geometry_pass": (dev_page.get("geometry_audit") or {}).get("pass"),
            })

        out_files = sorted(os.listdir(out_dir))
        pptx_files = [name for name in out_files if name.lower().endswith(".pptx")]
        extra_files = [name for name in out_files if name not in (OUTPUT_DECK, OUTPUT_RESULT)]
        result["output_hygiene"].update({
            "files": out_files,
            "pptx_files": pptx_files,
            "extra_files": extra_files,
            "single_presentation": pptx_files == [OUTPUT_DECK],
            "clean": pptx_files == [OUTPUT_DECK] and not extra_files,
        })
        if not result["output_hygiene"]["clean"]:
            result["failures"].append({"check": "output_hygiene", "level": "blocking",
                                       "detail": f"output dir must contain only {OUTPUT_DECK} and {OUTPUT_RESULT}; "
                                                 f"found {out_files}"})

        target_met = (result.get("slide_count_target") is None
                      or (result.get("page_count") is not None
                          and result.get("page_count") == result.get("slide_count_target")))
        result["page_count_target_met"] = target_met
        ok = ((not result["failures"]) and check["summary"]["ok"] and ooxml["all_pass"]
              and target_met)
        result["all_pass"] = bool(ok and diff.get("ok") is not False)
        if not ok:
            result["status"] = "fail"
        elif summary.get("deviations") or diff.get("status") != "measured":
            result["status"] = "partial"
        else:
            result["status"] = "pass"
        result["overflow_policy"] = {
            "silent_compression": False,
            "rule": "fit_text chooses a size from a documented ladder and records the size; if the chosen "
                    "size still does not fit, batch_check raises a blocking overflow and the page is not "
                    "accepted. No text is clipped or shrunk without a record.",
        }
        result["elapsed_sec"] = round(time.time() - started, 2)
        result["environment"] = {
            "python": sys.version.split()[0],
            "platform": sys.platform,
            "python_pptx": getattr(__import__("pptx"), "__version__", "unknown"),
            "converter": diff.get("converter"),
            "converter_reason": diff.get("converter_reason"),
            "text_reader": diff.get("text_reader"),
            "png_engine": (diff.get("png_render") or {}).get("engine"),
            "probes": diff.get("environment"),
            "note": "the renderer is probed at run time; on Linux the chain starts with libreoffice headless, "
                    "PowerPoint COM only exists on win32 and is never imported elsewhere",
        }
        stage("finalise", {"status": result["status"]})
    except Exception as exc:
        result["status"] = "failed"
        result["all_pass"] = False
        result["error"] = str(exc)
        result["traceback"] = traceback.format_exc()[-2000:]
        result["elapsed_sec"] = round(time.time() - started, 2)
        _write(result_path, result)
        return result

    if contract_path:
        contract = pptlib.read_json(contract_path)
        guard = contract_guard.validate(result, contract)
        result["contract"] = guard
        if not guard["ok"]:
            result["status"] = "fail"
            result["all_pass"] = False
    _write(result_path, result)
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
    parser.add_argument("--work-dir", default=None,
                        help="intermediate artefacts; default /app/work when out_dir is /app/output")
    parser.add_argument("--skip-baseline", action="store_true",
                        help="skip the no-template baseline (the default run includes it)")
    args = parser.parse_args(argv)
    for path in (args.template, args.paper, args.adapt):
        if path and not os.path.isfile(path):
            print(f"input missing: {path}")
            return 2
    if not args.paper and not args.adapt:
        print("either a paper or --adapt <source.pptx> is required")
        return 2
    result = run(args.template, args.paper, args.out_dir, args.case_id, args.contract, args.converter,
                 slide_count=args.slide_count, adapt_source=args.adapt, text_reader=args.text_reader,
                 work_dir=args.work_dir, baseline=not args.skip_baseline)
    print(f"status={result['status']} pages={len(result.get('pages', []))} "
          f"failures={len(result.get('failures', []))} uncertainties={len(result.get('uncertainties', []))} "
          f"converter={result.get('environment', {}).get('converter')}")
    return 0 if result["status"] in ("pass", "partial") else 1


if __name__ == "__main__":
    sys.exit(main())