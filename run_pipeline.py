"""run_pipeline.py -- one command from template + paper to a checked deck.

CLI
    python run_pipeline.py <template.pptx> <paper.md> <out_dir> [--case-id ID]
                           [--contract contract.json] [--work-dir DIR] [--skip-baseline]

Output hygiene
    <out_dir>/presentation.pptx   the final deck delivered to the user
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

import adaptation_audit
import baseline_compare
import batch_check
import content_map
import contract_guard
import deviation_report
import fill_slots
import input_sources
import ooxml_verify
import plan_pages
import pptlib
import probe_template
import render_diff

VERSION = "0.11.23"
OUTPUT_DECK = "presentation.pptx"
OUTPUT_PDF = "presentation.pdf"
OUTPUT_RESULT = "result.json"
FINAL_OUTPUT_NAMES = [OUTPUT_DECK, OUTPUT_PDF, OUTPUT_RESULT]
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
    """Output directory named `output` -> sibling `work`; any other output dir -> `<out>/_work`."""
    base = os.path.abspath(out_dir)
    if os.path.basename(base).lower() == "output":
        return os.path.join(os.path.dirname(base), "work")
    return base + "_work"


def _quarantine(out_dir, work_dir):
    """Move every stale file except the two pre-run contract outputs out of out_dir.

    The output directory is the final-delivery view. Before a run only presentation.pptx
    and result.json may stay; a previous run's exported PDF is also quarantined
    so a failed export can never masquerade as a fresh deliverable. Everything
    else (old decks, PDFs, JSON logs, stray text) is preserved under
    work_dir/quarantine and listed in result.output_hygiene.quarantined. Nothing
    is deleted.
    """
    quarantine = os.path.join(work_dir, "quarantine")
    os.makedirs(quarantine, exist_ok=True)
    moved = []
    allowed = {OUTPUT_DECK, OUTPUT_RESULT}
    for name in list(os.listdir(out_dir)):
        path = os.path.join(out_dir, name)
        if not os.path.isfile(path) or name in allowed:
            continue
        target = os.path.join(quarantine, name)
        if os.path.exists(target):
            stem, ext = os.path.splitext(name)
            target = os.path.join(quarantine, f"{stem}.{int(time.time() * 1000)}{ext}")
        shutil.move(path, target)
        moved.append(name)
    return moved


def _load_input_contract(contract_path, paper_path):
    """Read an explicit --contract or an adjacent input contract.json."""
    candidates = []
    if contract_path:
        candidates.append(contract_path)
    if paper_path:
        candidates.append(os.path.join(os.path.dirname(os.path.abspath(paper_path)), "contract.json"))
    for path in candidates:
        if not path or not os.path.isfile(path):
            continue
        try:
            return pptlib.read_json(path)
        except Exception:
            return None
    return None


def _contract_failure_status(contract):
    """Pick a failure status label permitted by the contract status enum."""
    specs = contract_guard.normalise_contract(contract) if contract is not None else {}
    spec = specs.get("status") if isinstance(specs, dict) else None
    allowed = spec.get("enum") if isinstance(spec, dict) else None
    if isinstance(allowed, list) and "fail" not in allowed:
        for candidate in ("failed", "partial"):
            if candidate in allowed:
                return candidate
    return "fail"


def _write_bad_input_result(out_dir, case_id, template, paper_path, adapt_source,
                            contract_path, message, work_dir=None, extra=None):
    """Persist a failed result.json even when CLI input validation stops early."""
    out_dir = os.path.abspath(out_dir)
    os.makedirs(out_dir, exist_ok=True)
    result_path = os.path.join(out_dir, OUTPUT_RESULT)
    fallback_id = "bad_input"
    if paper_path:
        fallback_id = os.path.splitext(os.path.basename(paper_path))[0]
    elif adapt_source:
        fallback_id = os.path.splitext(os.path.basename(adapt_source))[0]
    paths = {
        "template": template,
        "paper": paper_path,
        "adapt_source": adapt_source,
        "contract": contract_path,
    }
    evidence = {
        "inputs": {key: {"path": path, "exists": bool(path and os.path.isfile(path))}
                   for key, path in paths.items() if path},
        "validation": "CLI input validation happened before any template probe or deck build",
        "result_written_at": "input_validation_failure",
    }
    payload = {
        "case_id": case_id or fallback_id,
        "mode": "adapt" if adapt_source else "generate",
        "template": os.path.abspath(template) if template else None,
        "paper": os.path.abspath(paper_path) if paper_path else None,
        "status": "failed",
        "all_pass": False,
        "artifact_produced": False,
        "pptx": "",
        "pages": [],
        "failures": [{"check": "bad_input", "level": "blocking", "detail": message}],
        "uncertainties": [],
        "export_pdf": "",
        "pdf_path": "",
        "pdf_page_count": 0,
        "result_path": result_path,
        "output_dir": out_dir,
        "work_dir": os.path.abspath(work_dir) if work_dir else _default_work_dir(out_dir),
        "stages": [{"stage": "input_validation", "status": "failed", "detail": message}],
        "limits": [message],
        "notes": [message, "input validation failed; no presentation.pptx was produced"],
        "evidence": evidence,
        "error": message,
        "elapsed_sec": 0.0,
        "page_count": 0,
        "page_count_source": "not_produced",
        "output_hygiene": {"quarantined": [], "allowed": FINAL_OUTPUT_NAMES,
                           "clean": False},
    }
    if extra:
        payload["bad_input"] = extra
        if extra.get("candidates"):
            payload["evidence"]["candidates"] = extra["candidates"]
        if extra.get("code"):
            payload["error_code"] = extra["code"]
        if extra.get("field"):
            payload["input_field"] = extra["field"]
    contract_guard.apply_failure_defaults(payload, _load_input_contract(contract_path, paper_path))
    pptlib.write_json(result_path, payload)
    return payload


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
    adaptation_path = os.path.join(work_dir, "adaptation_evidence.json")
    result_path = os.path.join(out_dir, OUTPUT_RESULT)

    result = {
        "skill_version": VERSION,
        "case_id": case_id or (os.path.splitext(os.path.basename(paper_path))[0]
                                if paper_path else os.path.splitext(os.path.basename(adapt_source))[0]),
        "mode": "adapt" if adapt_source else "generate",
        "template": os.path.abspath(template),
        "paper": os.path.abspath(paper_path) if paper_path else None,
        "status": "running",
        "all_pass": False,
        "artifact_produced": False,
        "pptx": output_deck,
        "export_pdf": "",
        "pdf_path": "",
        "pdf_page_count": 0,
        "pages": [],
        "result_path": result_path,
        "output_dir": out_dir,
        "work_dir": work_dir,
        "stages": [],
        "failures": [],
        "warnings": [],
        "degradations": [],
        "uncertainties": [],
        "limits": [],
        "verification_limited": {
            "limited": False,
            "reasons": [],
            "render_measured": False,
            "geometry_measured": False,
            "pdf_verified": False,
        },
        "export_verified": False,
        "pdf_status": "not_generated",
        "page_count": None,
        "page_count_source": "unmeasured",
        "slide_count_feasible": None,
        "output_hygiene": {"quarantined": moved, "allowed": FINAL_OUTPUT_NAMES},
        "paper_source": None,
        "source_has_figures_unavailable": False,
        "source_figure_anchors": [],
        "source_table_anchors": [],
    }
    # skeleton first: even a crash leaves a result.json a reviewer can open
    _write(result_path, result)

    def stage(name, extra=None):
        entry = {"stage": name, "elapsed_sec": round(time.time() - started, 3)}
        if extra:
            entry.update(extra)
        result["stages"].append(entry)
        _write(result_path, result)

    def add_degradation(check, detail, category="delivery_adjustment", level="degraded"):
        """Record a visible delivery degradation or environment limit; never blocking.

        A valid deck can still be delivered when a font is substituted, a
        placeholder falls back to a text box, or an optional renderer is absent.
        Those facts belong in warnings/degradations/verification_limited, not
        in failures, and must not change status from pass to partial.
        """
        if not any(item.get("check") == check and item.get("detail") == detail
                   for item in result["degradations"]):
            result["degradations"].append({
                "check": check,
                "level": level,
                "category": category,
                "detail": detail,
            })
        if not any(item.get("check") == check and item.get("detail") == detail
                   for item in result["warnings"]):
            result["warnings"].append({
                "check": check,
                "level": "warning",
                "category": category,
                "detail": detail,
            })
        _write(result_path, result)

    def add_failure(check, detail, level="blocking"):
        """Record blocking failures; non-blocking levels are routed to warnings."""
        if level not in ("blocking", "", None):
            add_degradation(check, detail, category="nonblocking_check", level=str(level))
            return
        if not any(item.get("check") == check for item in result["failures"]):
            result["failures"].append({"check": check, "level": "blocking", "detail": detail})
            _write(result_path, result)

    def add_warning(check, detail, category="paper_source"):
        """Record an advisory input/extraction warning without changing status."""
        if not any(item.get("detail") == detail for item in result["warnings"]):
            result["warnings"].append({
                "check": check,
                "level": "warning",
                "category": category,
                "detail": detail,
            })
            _write(result_path, result)

    def record_paper_source(metadata, cache_path=None):
        """Expose extraction method/sha/pages/warnings/limits in result.json."""
        metadata = metadata or {}
        result["paper_source"] = {
            "path": cache_path,
            "method": metadata.get("method"),
            "source_sha256": metadata.get("source_sha256"),
            "pages": metadata.get("pages", 0),
            "source_kind": metadata.get("source_kind"),
            "warnings": list(metadata.get("warnings") or []),
            "limits": list(metadata.get("limits") or []),
            "page_anchors": list(metadata.get("page_anchors") or []),
        }
        for warning in metadata.get("warnings") or []:
            check = str(warning).split(":", 1)[0].strip() or "paper_source_warning"
            if check.startswith("pdf_text_method="):
                check = "paper_source_fallback"
            add_warning(check, str(warning))
        for limit in metadata.get("limits") or []:
            if str(limit) not in result["limits"]:
                result["limits"].append(str(limit))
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
            source_error = None
            paper = None
            try:
                paper = pptlib.parse_paper(paper_path, cache_dir=work_dir)
            except input_sources.PaperSourceError as exc:
                source_error = exc
                metadata = dict(exc.metadata or {})
                record_paper_source(metadata, os.path.join(work_dir, "paper_source.json"))
                empty_code, empty_detail = exc.code, exc.detail
            else:
                metadata = input_sources.source_metadata(paper_path, work_dir=work_dir)
                record_paper_source(metadata, os.path.join(work_dir, "paper_source.json"))
                empty_code, empty_detail = pptlib.empty_paper_reason(paper)
            if empty_code:
                result["status"] = "failed"
                result["all_pass"] = False
                result["artifact_produced"] = False
                result["pptx"] = ""
                result["pages"] = []
                result["export_pdf"] = ""
                result["pdf_path"] = ""
                result["pdf_page_count"] = 0
                result["page_count"] = 0
                result["page_count_source"] = "not_produced"
                result["slide_count_target"] = int(slide_count) if slide_count else None
                result["slide_count_actual"] = 0
                result["slide_count_feasible"] = False if slide_count else None
                result["slide_count_adjustments"] = []
                add_failure(empty_code, empty_detail)
                result["limits"].append(f"{empty_code}: {empty_detail}")
                if source_error is not None:
                    result["source_error"] = {"code": source_error.code,
                                              "detail": source_error.detail,
                                              "method": (source_error.metadata or {}).get("method"),
                                              "pages": (source_error.metadata or {}).get("pages", 0)}
                    result["bad_input"] = {"code": source_error.code,
                                           "detail": source_error.detail}
                    result["error_code"] = source_error.code
                if slide_count:
                    detail = (f"the case fixes {slide_count} pages and the paper has no usable "
                              f"section/body content; no page was invented")
                    add_failure("slide_count_infeasible", detail)
                    result["limits"].append(detail)
                stage("paper_validation", {"status": "failed", "check": empty_code,
                                           "detail": empty_detail})
                result["output_hygiene"].update({
                    "files": sorted(os.listdir(out_dir)),
                    "pptx_files": [],
                    "extra_files": [],
                    "primary_deck": None,
                    "export_pdf": None,
                    "pdf_path": None,
                    "metadata_file": OUTPUT_RESULT,
                    "single_presentation": False,
                    "clean": False,
                })
                result["page_count_target_met"] = False
                result["notes"] = ["paper validation failed before build_plan; "
                                   "no presentation.pptx or untitled cover was produced"]
                result["elapsed_sec"] = round(time.time() - started, 2)
                input_contract = _load_input_contract(contract_path, paper_path)
                contract_guard.apply_failure_defaults(result, input_contract)
                if input_contract is not None:
                    guard = contract_guard.validate(result, input_contract)
                    result["contract"] = guard
                    if not guard["ok"]:
                        result["status"] = "failed"
                        result["all_pass"] = False
                _write(result_path, result)
                return result
            plan = plan_pages.build_plan(paper, map_data, slide_count)
            log_path = os.path.join(work_dir, "fill_log.json")
        _write(plan_path, plan)
        result["page_plan"] = plan_path
        result["slide_count_target"] = plan.get("slide_count_target")
        result["slide_count_actual"] = plan.get("slide_count_actual")
        result["slide_count_source"] = plan.get("slide_count_source")
        result["slide_count_feasible"] = plan.get("slide_count_feasible")
        result["slide_count_adjustments"] = plan.get("slide_count_adjustments") or []
        result["source_has_figures_unavailable"] = bool(plan.get("source_has_figures_unavailable"))
        result["source_figure_anchors"] = plan.get("source_figure_anchors") or []
        result["source_table_anchors"] = plan.get("source_table_anchors") or []
        if plan.get("slide_count_feasible") is False:
            detail = (f"the case fixes {plan['slide_count_target']} pages and the paper "
                      f"supports {plan['slide_count_actual']} after documented compaction; "
                      f"no bullet was dropped and no page was invented")
            add_failure("slide_count_infeasible", detail)
            result["limits"].append(detail)
        gaps = plan.get("template_gaps") or {"missing_layouts": [], "placeholder_gaps": []}
        result["template_gaps"] = gaps
        missing_layouts = gaps.get("missing_layouts") or []
        placeholder_gaps = gaps.get("placeholder_gaps") or []
        if missing_layouts:
            detail = "; ".join(f"{item.get('role')} page {item.get('page')}: {item.get('reason')}"
                               for item in missing_layouts)
            add_failure("target_layout_missing", detail, level="blocking")
            result["limits"].extend(
                f"missing target layout: {item.get('role')} page {item.get('page')}: {item.get('reason')}"
                for item in missing_layouts)
            stage("plan_pages", {"pages": len(plan.get("pages", [])), "status": "failed",
                                 "check": "target_layout_missing"})
            result.update({
                "status": "failed", "all_pass": False, "artifact_produced": False,
                "pptx": "", "pages": [], "export_pdf": "", "pdf_path": "",
                "pdf_page_count": 0, "page_count": 0, "page_count_source": "not_produced",
                "slide_count_target": plan.get("slide_count_target"),
                "slide_count_actual": 0, "slide_count_feasible": False,
                "slide_count_adjustments": [],
                "output_hygiene": {
                    "quarantined": moved, "allowed": FINAL_OUTPUT_NAMES,
                    "files": sorted(os.listdir(out_dir)), "pptx_files": [], "pdf_files": [],
                    "extra_files": [], "primary_deck": None, "export_pdf": None, "pdf_path": None,
                    "metadata_file": OUTPUT_RESULT, "single_presentation": False, "clean": False,
                },
                "page_count_target_met": False,
                "notes": ["template has no usable layout for one or more required page roles; "
                          "refused to place pages on a blank/unrelated layout and produced no deck"],
                "elapsed_sec": round(time.time() - started, 2),
            })
            input_contract = _load_input_contract(contract_path, paper_path)
            contract_guard.apply_failure_defaults(result, input_contract)
            if input_contract is not None:
                result["contract"] = contract_guard.validate(result, input_contract)
            _write(result_path, result)
            return result
        if placeholder_gaps:
            detail = "; ".join(f"{item.get('role')} page {item.get('page')}: {item.get('detail')}"
                               for item in placeholder_gaps)
            add_degradation("placeholder_missing", detail, category="placeholder_fallback")
            result["limits"].extend(
                f"missing target placeholder: {item.get('role')} page {item.get('page')} "
                f"slot {item.get('slot')}: {item.get('detail')}" for item in placeholder_gaps)
        stage("plan_pages", {"pages": len(plan.get("pages", [])),
                             "missing_layouts": len(missing_layouts),
                             "placeholder_gaps": len(placeholder_gaps)})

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

        fill_log = {}
        if log_path and os.path.isfile(log_path):
            fill_log = pptlib.read_json(log_path)
        # Font measurement and substitution audit: the requested theme faces are
        # resolved with fontconfig; missing/substituted faces are recorded as a
        # warning/degradation while a complete deck remains deliverable.
        font_audit = {"font_availability": fill_log.get("font_availability") or {},
                      "measurements": [], "substituted_families": [], "missing_families": []}
        for slide_log in fill_log.get("slides") or []:
            for slot in ("title", "body"):
                decision = slide_log.get(slot) or {}
                measurement = decision.get("measurement")
                if measurement:
                    font_audit["measurements"].append({
                        "page": slide_log.get("page"), "slot": slot,
                        "font_family": measurement.get("font_family"),
                        "engine": measurement.get("engine"),
                        "confidence": measurement.get("confidence"),
                        "font_substituted": measurement.get("font_substituted"),
                        "font_missing": measurement.get("font_missing"),
                        "reason": measurement.get("reason"),
                    })
        for role in ("major", "minor"):
            info = (fill_log.get("font_availability") or {}).get(role)
            if info:
                if info.get("substituted") or info.get("exact") is False:
                    if info.get("requested") not in font_audit["substituted_families"]:
                        font_audit["substituted_families"].append(info.get("requested"))
                if not info.get("available") or info.get("exact") is None:
                    if info.get("requested") not in font_audit["missing_families"]:
                        font_audit["missing_families"].append(info.get("requested"))
        for measurement in font_audit["measurements"]:
            if measurement.get("font_substituted") and measurement.get("font_family") not in font_audit["substituted_families"]:
                font_audit["substituted_families"].append(measurement.get("font_family"))
            if measurement.get("font_missing") and measurement.get("font_family") not in font_audit["missing_families"]:
                font_audit["missing_families"].append(measurement.get("font_family"))
        available_engines = sorted({item.get("engine") for item in font_audit["measurements"] if item.get("engine")})
        font_audit["engines"] = available_engines
        font_audit["metrics_engine"] = "freetype_advance" if available_engines and all(
            engine in ("freetype_advance", "freetype_advance_fallback_font")
            for engine in available_engines) else "em_estimate_or_mixed"
        font_audit["ok"] = not font_audit["substituted_families"] and not font_audit["missing_families"] \
            and font_audit["metrics_engine"] == "freetype_advance"
        result["font_audit"] = font_audit
        _write(os.path.join(work_dir, "font_audit.json"), font_audit)
        if not font_audit["ok"]:
            reason_bits = []
            if font_audit["substituted_families"]:
                reason_bits.append("requested faces substituted: " + ", ".join(
                    str(item) for item in font_audit["substituted_families"]))
            if font_audit["missing_families"]:
                reason_bits.append("font unavailable: " + ", ".join(
                    str(item) for item in font_audit["missing_families"]))
            if font_audit["metrics_engine"] != "freetype_advance":
                reason_bits.append(f"measurement engine={font_audit['metrics_engine']}")
            detail = "; ".join(reason_bits) or "font substitution or font metric fallback observed"
            add_degradation("font_substitution", detail, category="font_fallback")
            result["limits"].append(f"font substitution/metric fallback: {detail}")

        for media in fill_log.get("invalid_media") or []:
            check_name = "invalid_image_source" if media.get("kind") == "invalid_image" else "missing_image_source"
            detail = f"page {media.get('page')} {media.get('kind')}: {media.get('detail')}"
            add_failure(check_name, detail, level="blocking")
            result["limits"].append(detail)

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
        overflow_path = os.path.join(work_dir, "overflow_compression.json")
        overflow_payload = {
            "schema": "ppt-template-fitter/overflow-compression-v1",
            "effect": "diagnostic_only",
            "deck": os.path.basename(work_deck),
            "pages": [{"page": page["page"], "role": page.get("role"),
                       **page["overflow_compression"]} for page in deviation["pages"]],
            "summary": {
                "pages": len(deviation["pages"]),
                "compression_pages": deviation["summary"].get("compression_pages", []),
                "compression_steps_total": deviation["summary"].get("compression_steps_total", 0),
                "overflow_estimated_pages": deviation["summary"].get("overflow_estimated_pages", []),
                "fill_model_risk_pages": deviation["summary"].get("fill_model_risk_pages", []),
                "max_fill_ratio": max((page["overflow_compression"].get("max_fill_ratio") or 0
                                       for page in deviation["pages"]), default=None),
            },
            "definition": ("Per-page record of the font ladder rung selected by fit_text and the independent "
                           "box-overflow re-estimate from batch_check. Evidence only; it never changes status."),
        }
        _write(overflow_path, overflow_payload)
        result["overflow_compression_path"] = overflow_path
        result["overflow_compression"] = overflow_payload["summary"]
        stage("deviation_report", {**deviation["summary"],
                                   "overflow_report": os.path.basename(overflow_path)})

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
            "placeholder_audit": {
                "summary": (ooxml.get("placeholder_audit") or {}).get("summary"),
                "warnings": (ooxml.get("placeholder_audit") or {}).get("warnings"),
                "effect": "warning_nonblocking",
                "diagnostic_only": True,
            },
            "theme_font_audit": {
                "summary": (ooxml.get("theme_font_audit") or {}).get("summary"),
                "warnings": (ooxml.get("theme_font_audit") or {}).get("warnings"),
                "effect": "warning_nonblocking",
                "diagnostic_only": True,
            },
            "table_audit": {
                "summary": (ooxml.get("table_audit") or {}).get("summary"),
                "effect": "diagnostic_only",
            },
            "notes_audit": {
                "summary": (ooxml.get("notes_audit") or {}).get("summary"),
                "effect": "diagnostic_only",
            },
        }
        if not ooxml["all_pass"]:
            result["failures"].append({"check": "ooxml_chain", "level": "blocking",
                                       "detail": f"{ooxml['passed_checks']}/{ooxml['total_checks']} inheritance "
                                                 f"checks passed; see {os.path.basename(ooxml_path)}"})
        placeholder_warnings = (ooxml.get("placeholder_audit") or {}).get("warnings") or []
        theme_warnings = (ooxml.get("theme_font_audit") or {}).get("warnings") or []
        if placeholder_warnings:
            detail = (f"{len(placeholder_warnings)} placeholder/master/layout inheritance warning(s): "
                      + "; ".join(f"page {item.get('page')} {item.get('check')}"
                                  for item in placeholder_warnings[:5]))
            add_degradation("placeholder_audit", detail, category="audit_warning")
            result["limits"].append(detail)
        if theme_warnings:
            detail = (f"{len(theme_warnings)} theme-font warning(s): "
                      + "; ".join(f"page {item.get('page')} {item.get('check')}"
                                  for item in theme_warnings[:5]))
            add_degradation("theme_font_audit", detail, category="audit_warning")
            result["limits"].append(detail)
        stage("ooxml_verify", {"passed": ooxml["passed_checks"], "total": ooxml["total_checks"],
                               "placeholder_warnings": len(placeholder_warnings),
                               "theme_font_warnings": len(theme_warnings)})

        content = content_map.build(work_deck, plan_path)
        _write(content_path, content)
        result["content_map"] = content_path
        result["content_delivery"] = content["summary"]
        stage("content_map", content["summary"])

        diff = render_diff.run(work_deck, os.path.join(work_dir, "render"), diff_path,
                               converter=converter, text_reader=text_reader)
        output_pdf = os.path.join(out_dir, OUTPUT_PDF)
        delivered_pdf = None
        delivery_attempts = []
        source_pdf = diff.get("pdf")
        if source_pdf and os.path.isfile(source_pdf):
            source_probe = render_diff.inspect_pdf(source_pdf)
            if source_probe.get("readable"):
                for delivery_try in range(1, 4):
                    shutil.copy2(source_pdf, output_pdf)
                    ok, probe = render_diff.wait_for_readable_pdf(
                        output_pdf, attempts=3, retry_delay=0.05)
                    delivery_attempts.append({
                        "attempt": delivery_try,
                        "readable": bool(ok),
                        "bytes": probe.get("bytes"),
                        "page_count": probe.get("page_count"),
                        "error": probe.get("error"),
                    })
                    if ok:
                        delivered_pdf = output_pdf
                        break
                    if delivery_try < 3:
                        time.sleep(0.1)
            else:
                delivery_attempts.append({
                    "attempt": 1,
                    "readable": False,
                    "bytes": source_probe.get("bytes"),
                    "page_count": source_probe.get("page_count"),
                    "error": source_probe.get("error"),
                })
        if delivered_pdf:
            output_probe = render_diff.inspect_pdf(delivered_pdf)
            result["export_pdf"] = delivered_pdf
            result["pdf_path"] = delivered_pdf
            result["pdf_page_count"] = output_probe.get("page_count")
            result["pdf_status"] = "delivered"
            result["pdf_delivery"] = {
                "source": source_pdf,
                "output": delivered_pdf,
                "bytes": os.path.getsize(delivered_pdf),
                "sha256": pptlib.sha256_file(delivered_pdf),
                "page_count": output_probe.get("page_count"),
                "readable": bool(output_probe.get("readable")),
                "attempts": delivery_attempts,
                "status": "delivered",
            }
        else:
            result["export_pdf"] = ""
            result["pdf_path"] = ""
            result["pdf_page_count"] = 0
            pdf_not_generated = diff.get("status") in ("unknown", None) or not source_pdf
            result["pdf_status"] = "not_generated" if pdf_not_generated else "failed"
            result["pdf_delivery"] = {
                "source": source_pdf,
                "output": None,
                "attempts": delivery_attempts,
                "status": result["pdf_status"],
            }
            if source_pdf and os.path.isfile(source_pdf) and diff.get("status") != "failed":
                result["failures"].append({
                    "check": "pdf_delivery_failed",
                    "level": "blocking",
                    "detail": f"final PDF could not be copied to {output_pdf} and reopened",
                })
        result["render_diff"] = diff_path
        result["page_count"] = diff.get("pdf_page_count")
        if delivered_pdf and result["page_count"] is not None:
            result["pdf_page_count"] = result["page_count"]
        result["page_count_source"] = (diff.get("pdf_page_count_source")
                                       or ("deck.pdf (measured)" if diff.get("pdf_page_count") is not None
                                           else "unmeasured"))
        pptx_slide_count = diff.get("slide_count")
        if pptx_slide_count is None and os.path.isfile(work_deck):
            try:
                from pptx import Presentation
                pptx_slide_count = len(Presentation(work_deck).slides)
            except Exception:
                pptx_slide_count = None
        result["pptx_slide_count"] = pptx_slide_count
        result["page_count_match"] = diff.get("page_count_match")
        result["export_verified"] = bool(
            delivered_pdf and diff.get("status") == "measured"
            and result.get("pdf_page_count") == pptx_slide_count)
        geometry = diff.get("geometry_audit") or {}
        geometry_status = geometry.get("status") or "unknown"
        geometry_reason = geometry.get("reason")
        if not geometry_reason and diff.get("status") != "measured":
            geometry_reason = "converter unavailable or export failed: " + str(diff.get("reason") or diff.get("status"))
        result["geometry_audit"] = {
            "status": geometry_status,
            "ok": geometry.get("ok"),
            "engine": geometry.get("engine"),
            "violations_count": len(geometry.get("violations") or []),
            "missing_words_pages": geometry.get("missing_words_pages") or [],
            "scope": geometry.get("scope") or "bbox geometry is measured on the exported PDF only; "
                                                "PowerPoint visual equivalence is not proven",
            "powerpoint_visual_equivalence": "not_proven",
            "reason": geometry_reason,
        }
        result["render"] = {
            "status": diff.get("status"),
            "ok": diff.get("ok"),
            "page_count": diff.get("pdf_page_count"),
            "slide_count": pptx_slide_count,
            "page_count_match": diff.get("page_count_match"),
            "converter": diff.get("converter"),
            "converter_reason": diff.get("converter_reason"),
            "png_engine": (diff.get("png_render") or {}).get("engine"),
            "png_pages": len(diff.get("png_pages") or []),
            "visual_check": (diff.get("visual_check") or {}).get("all_pass"),
            "geometry_status": geometry_status,
            "geometry_ok": geometry.get("ok"),
            "geometry_violations": len(geometry.get("violations") or []),
            "missing_words_pages": geometry.get("missing_words_pages") or [],
            "powerpoint_visual_equivalence": "not_proven",
            "checklist_path": diff.get("render_checklist_path"),
            "pdf_validation_attempts": diff.get("pdf_validation_attempts"),
            "measurement_attempts": diff.get("measurement_attempts"),
            "measurement_retries": diff.get("measurement_retries") or [],
        }
        if diff.get("status") == "unknown":
            reason = diff.get("reason") or "no converter or text reader available"
            result["uncertainties"].append(f"export comparison unknown: {reason}")
            add_degradation("render_unmeasured", f"export comparison unknown: {reason}",
                            category="environment_limit")
            result["limits"].append(f"render unmeasured: {reason}")
        if diff.get("status") == "failed":
            reason = diff.get("reason") or "PDF export could not be read after retries"
            add_failure("render_unmeasured", reason, level="blocking")
            result["limits"].append(f"render failed: {reason}")
        if diff.get("page_count_match") is False:
            add_failure("page_count_mismatch",
                        f"deck.pdf has {diff.get('pdf_page_count')} pages but presentation.pptx "
                        f"has {diff.get('slide_count')} slides; result.json reports the PDF count")
        target_count = result.get("page_count")
        target_source = "final PDF"
        if target_count is None and result.get("pptx_slide_count") is not None:
            target_count = result.get("pptx_slide_count")
            target_source = "presentation.pptx"
        if result.get("slide_count_target") is not None and target_count is not None:
            if target_count != result["slide_count_target"]:
                add_failure("page_count_target_mismatch",
                            f"target is {result['slide_count_target']} pages; {target_source} has "
                            f"{target_count} pages; status cannot be pass")
                if not any("target" in item and ("final PDF" in item or "presentation.pptx" in item)
                           for item in result["limits"]):
                    result["limits"].append(
                        f"target {result['slide_count_target']} pages, {target_source} "
                        f"{target_count} pages")
        if diff.get("text_drift_pages"):
            add_failure("render_text_drift",
                        f"pages {diff['text_drift_pages']} lost text in the PDF export", level="blocking")
        if diff.get("visual_check") and not diff["visual_check"].get("all_pass"):
            add_failure("render_visual_check",
                        "at least one rendered page failed the PNG/bbox checklist; "
                        f"see {os.path.basename(diff.get('render_checklist_path') or '')}",
                        level="blocking")
        if diff.get("status") == "measured" and geometry_status != "measured":
            detail = geometry.get("reason") or "PyMuPDF geometry unavailable"
            detail = "exported PDF bbox geometry was not measured: " + str(detail)
            add_degradation("geometry_unmeasured", detail, category="environment_limit")
            result["limits"].append(detail)
        elif diff.get("status") == "measured" and geometry_status == "measured" and geometry.get("ok") is not True:
            violation_rows = geometry.get("violations") or []
            types = sorted({item.get("type") for item in violation_rows})
            detail = (f"{len(violation_rows)} PDF bbox/word violation(s) across pages: {types[:8]}; "
                      f"missing-word pages={geometry.get('missing_words_pages') or []}")
            add_failure("render_geometry_violation", detail, level="blocking")
            if geometry.get("missing_words_pages"):
                add_failure("render_words_dropped",
                            f"words missing from exported PDF pages: {geometry.get('missing_words_pages')}",
                            level="blocking")
        if diff.get("title_wrap") is not None:
            result["title_wrap"] = diff["title_wrap"]
            if not diff["title_wrap"].get("ok", True):
                add_failure("title_break",
                            f"title drawn as {diff['title_wrap'].get('lines')} breaks a word or does not "
                            f"match the PDF: {diff['title_wrap'].get('problems')}", level="blocking")
        stage("render_diff", {"status": diff.get("status"), "ok": diff.get("ok"),
                             "png_pages": len(diff.get("png_pages") or []),
                             "geometry_status": geometry_status,
                             "geometry_ok": geometry.get("ok")})

        failures = [item for item in check["deviations"] if item["level"] == "blocking"]
        result["failures"].extend(failures)
        if fill_log:
            for entry in fill_log.get("fallbacks") or []:
                detail = f"page {entry.get('page')} slot {entry.get('slot')}: {entry.get('detail')}"
                if detail not in result["uncertainties"]:
                    result["uncertainties"].append(detail)
                if detail not in result["limits"]:
                    result["limits"].append(detail)
                if entry.get("kind") == "missing_placeholder":
                    add_degradation("placeholder_missing", detail, category="placeholder_fallback")
                elif entry.get("kind") == "layout_name_mismatch":
                    add_degradation("layout_name_mismatch", detail, category="layout_fallback")
                elif entry.get("kind") == "invalid_image":
                    add_failure("invalid_image_source", detail, level="blocking")
                elif entry.get("kind") == "missing_image":
                    add_failure("missing_image_source", detail, level="blocking")
        if summary.get("deviations") and summary.get("log_path") and not fill_log:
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
                    "mode": gain.get("mode", "non-agent"),
                    "agent_gain_status": gain.get("agent_gain_status", "non-agent"),
                    "usage_gain": gain.get("usage_gain", 0),
                    "usage_gain_reason": gain.get("usage_gain_reason"),
                }
                stage("baseline_compare", {"report": os.path.basename(gain_path)})
            except Exception as exc:
                result["uncertainties"].append(f"baseline comparison could not run: {exc}")
                stage("baseline_compare", {"error": str(exc)})

        if os.path.isfile(work_deck):
            shutil.copy2(work_deck, output_deck)
            result["pptx"] = output_deck
            result["artifact_produced"] = True
            result["artifact_sha256"] = pptlib.sha256_file(output_deck)
            result["artifact_bytes"] = os.path.getsize(output_deck)
        artifact_ok = False
        if result.get("artifact_produced") and os.path.isfile(output_deck):
            try:
                from pptx import Presentation
                opened = Presentation(output_deck)
                opened_slides = len(opened.slides)
                artifact_ok = opened_slides > 0 and opened_slides == len(plan.get("pages") or [])
                if not artifact_ok:
                    add_failure("pptx_invalid",
                                f"presentation.pptx has {opened_slides} slide(s) but the plan has "
                                f"{len(plan.get('pages') or [])}; the artifact is not deliverable")
            except Exception as exc:
                add_failure("pptx_invalid", f"presentation.pptx cannot be opened by python-pptx: {exc}")
        else:
            add_failure("pptx_missing", "presentation.pptx was not produced or copied to the output dir")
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
                "render_geometry_ok": render_page.get("geometry_ok"),
                "render_bbox_violations": render_page.get("geometry_violations") or [],
                "render_missing_words": render_page.get("missing_words") or [],
                "deviation_path": deviation_path,
                "inheritance_pass": (dev_page.get("inheritance_chain") or {}).get("pass"),
                "geometry_pass": (dev_page.get("geometry_audit") or {}).get("pass"),
                "overflow_compression": dev_page.get("overflow_compression"),
            })

        out_files = sorted(os.listdir(out_dir))
        pptx_files = [name for name in out_files if name.lower().endswith(".pptx")]
        pdf_files = [name for name in out_files if name.lower().endswith(".pdf")]
        extra_files = [name for name in out_files if name not in FINAL_OUTPUT_NAMES]
        result["output_hygiene"].update({
            "files": out_files,
            "allowed": FINAL_OUTPUT_NAMES,
            "pptx_files": pptx_files,
            "pdf_files": pdf_files,
            "extra_files": extra_files,
            "primary_deck": OUTPUT_DECK,
            "export_pdf": OUTPUT_PDF if delivered_pdf else None,
            "pdf_path": OUTPUT_PDF if delivered_pdf else None,
            "metadata_file": OUTPUT_RESULT,
            "single_presentation": pptx_files == [OUTPUT_DECK],
            "clean": (pptx_files == [OUTPUT_DECK] and not extra_files
                      and (delivered_pdf is None
                           or os.path.isfile(os.path.join(out_dir, OUTPUT_PDF)))),
        })
        if not result["output_hygiene"]["clean"]:
            result["failures"].append({"check": "output_hygiene", "level": "blocking",
                                       "detail": f"output dir must contain {OUTPUT_DECK}, "
                                                 f"{OUTPUT_PDF} (when measured) and {OUTPUT_RESULT}; "
                                                 f"found {out_files}"})

        adaptation = adaptation_audit.build(
            work_deck, plan_path, map_path, log_path, deviation_path, ooxml_path,
            diff_path, output_hygiene=result["output_hygiene"])
        _write(adaptation_path, adaptation)
        adaptation_summary = adaptation["summary"]
        result["adaptation_evidence"] = {
            "path": adaptation_path,
            "effect": "advisory_with_structural_gates",
            "gate_effect": "structural slide->layout->master->theme failures and measured PDF geometry "
                           "violations block; font/theme/placeholder audit mismatches are warnings and "
                           "do not turn a valid deck into partial",
            "placeholder_master": adaptation_summary["placeholder_master"],
            "theme_fonts": adaptation_summary["theme_fonts"],
            "tables": adaptation_summary["tables"],
            "notes": adaptation_summary["notes"],
            "images": adaptation_summary["images"],
            "render_visual": adaptation_summary["render_visual"],
            "output_hygiene": adaptation_summary["output_hygiene"],
            "diagnostic_warning_count": adaptation_summary["diagnostic_warning_count"],
        }
        adaptation_pages = {page["page"]: page for page in adaptation["pages"]}
        for row in result["pages"]:
            extra = adaptation_pages.get(row["page"]) or {}
            row["table_count"] = len(extra.get("tables") or [])
            row["table_cells"] = sum(item.get("cells", 0) for item in (extra.get("tables") or []))
            row["table_plan_matches"] = all(item.get("plan_matches")
                                            for item in (extra.get("tables") or [])) \
                if extra.get("tables") else None
            row["notes_present"] = bool((extra.get("notes") or {}).get("has_text"))
            row["notes_chars"] = (extra.get("notes") or {}).get("chars")
            row["pdf_fonts"] = extra.get("pdf_fonts") or []
            row["pdf_fonts_not_matching_theme"] = extra.get("pdf_fonts_not_matching_theme") or []
            row["table_binding"] = extra.get("tables") or []
            row["image_bindings"] = extra.get("images") or []
        stage("adaptation_audit", {
            "tables": adaptation_summary["tables"]["table_count"],
            "notes_pages": adaptation_summary["notes"]["pages_with_text"],
            "font_status": adaptation_summary["theme_fonts"]["font_substitution_status"],
            "diagnostic_warnings": adaptation_summary["diagnostic_warning_count"],
        })

        if not check["summary"]["ok"]:
            add_failure("deck_check",
                        f"batch_check summary not ok: blocking={check['summary'].get('blocking')}, "
                        f"missing_pages={check['summary'].get('missing_pages')}, "
                        f"numbering_gaps={check['summary'].get('numbering_gaps')}, "
                        f"duplicate_titles={check['summary'].get('duplicate_titles')}",
                        level="blocking")
        target_count = result.get("page_count")
        if target_count is None:
            target_count = result.get("pptx_slide_count")
        target_met = (result.get("slide_count_target") is None
                      or (target_count is not None
                          and target_count == result.get("slide_count_target")))
        result["page_count_target_met"] = target_met
        result["page_count_target_source"] = (
            "slide_count_target" if result.get("slide_count_target") is None else
            ("final_pdf" if result.get("page_count") is not None else "presentation.pptx"))
        blocking_failures = [item for item in result["failures"]
                             if item.get("level", "blocking") in ("blocking", "", None)]
        degraded_failures = [item for item in result["failures"]
                             if item.get("level") not in ("blocking", "", None)]
        result["blocking_failure_count"] = len(blocking_failures)
        result["degraded_failure_count"] = len(degraded_failures)
        render_measured = diff.get("status") == "measured"
        geometry_measured = geometry_status == "measured"
        limited_reasons = []
        if not render_measured:
            limited_reasons.append(
                f"render comparison not measured: status={diff.get('status')}; "
                f"{diff.get('reason') or 'no converter or text reader available'}")
        if render_measured and not geometry_measured:
            limited_reasons.append(
                "exported PDF geometry was not measured: "
                f"{geometry.get('reason') or 'PyMuPDF geometry unavailable'}")
        if not result.get("export_verified"):
            limited_reasons.append(
                f"PDF export not verified: pdf_status={result.get('pdf_status')}")
        result["verification_limited"] = {
            "limited": bool(limited_reasons),
            "reasons": limited_reasons,
            "render_measured": render_measured,
            "render_status": diff.get("status"),
            "geometry_measured": geometry_measured,
            "geometry_status": geometry_status,
            "pdf_generated": bool(delivered_pdf),
            "pdf_status": result.get("pdf_status"),
            "pdf_verified": bool(result.get("export_verified")),
            "export_verified": bool(result.get("export_verified")),
            "powerpoint_visual_equivalence": "not_proven",
        }
        hard_ok = (artifact_ok and (not blocking_failures) and check["summary"]["ok"]
                   and ooxml["all_pass"] and target_met)
        result["status"] = "pass" if hard_ok else "fail"
        result["all_pass"] = result["status"] == "pass"
        result["status_reasons"] = {
            "hard_ok": bool(hard_ok),
            "artifact_ok": bool(artifact_ok),
            "blocking_failures": [item.get("check") for item in blocking_failures],
            "degradation_checks": sorted({item.get("check") for item in result.get("degradations") or []}),
            "warning_count": len(result.get("warnings") or []),
            "verification_limited": bool(limited_reasons),
            "verification_limited_reasons": limited_reasons,
            "policy": "delivery status reflects the produced presentation.pptx; environment limits and "
                      "complete fallback substitutions are recorded in warnings/degradations/"
                      "verification_limited without downgrading a valid deck to partial",
        }
        result["overflow_policy"] = {
            "silent_compression": False,
            "rule": "fit_text chooses a size from a documented ladder using real font advance/bbox metrics "
                    "when the requested face resolves, records the size and measurement engine; if the "
                    "chosen size still does not fit, batch_check raises a blocking overflow and the page "
                    "is not accepted. Missing/substituted fonts are recorded as warnings/degradations; "
                    "a valid deck with a complete font fallback remains pass.",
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
        result["pages"] = []
        result["error"] = str(exc)
        result["traceback"] = traceback.format_exc()[-2000:]
        if not any(item.get("check") == "pipeline_exception" for item in result.get("failures") or []):
            result["failures"].append({
                "check": "pipeline_exception",
                "level": "blocking",
                "detail": f"{type(exc).__name__}: {exc}"[:500],
            })
        if not result.get("artifact_produced"):
            result["pptx"] = ""
            result["pdf_status"] = "not_generated"
            result["export_verified"] = False
        result["elapsed_sec"] = round(time.time() - started, 2)
        pdf_file = os.path.join(out_dir, OUTPUT_PDF)
        if os.path.isfile(pdf_file):
            result["export_pdf"] = pdf_file
            result["pdf_path"] = pdf_file
            result["pdf_page_count"] = render_diff.inspect_pdf(pdf_file).get("page_count") or 0
        else:
            result["export_pdf"] = ""
            result["pdf_path"] = ""
            result["pdf_page_count"] = 0
        input_contract = _load_input_contract(contract_path, paper_path)
        contract_guard.apply_failure_defaults(result, input_contract)
        if input_contract is not None:
            result["contract"] = contract_guard.validate(result, input_contract)
        _write(result_path, result)
        return result

    contract = None
    if contract_path:
        contract = pptlib.read_json(contract_path)
    else:
        contract = _load_input_contract(None, paper_path)
    if contract is not None:
        guard = contract_guard.validate(result, contract)
        result["contract"] = guard
        if not guard["ok"]:
            result["status"] = _contract_failure_status(contract)
            result["all_pass"] = False
    _write(result_path, result)
    return result


def _looks_paper_input(value):
    return os.path.splitext(str(value))[1].lower() in input_sources.PAPER_EXTENSIONS


def _looks_template_input(value):
    return os.path.splitext(str(value))[1].lower() == ".pptx"


def _looks_output_path(value):
    text = str(value or "")
    return (os.path.isdir(text) or text.endswith(("/", "\\"))
            or os.path.basename(text.rstrip("/\\")).lower() in ("out", "output", "work")
            or (not os.path.isfile(text) and not _looks_paper_input(text)
                and not _looks_template_input(text)))


def _resolve_cli_positionals(args, case_mode):
    """Map 0-3 positional values while keeping v0.11.21 positional compatibility."""
    values = [value for value in (args.template, args.paper, args.out_dir)
              if value is not None]
    template = paper = out_dir = None
    if not values:
        return template, paper, out_dir
    if not case_mode:
        template = values[0]
        if len(values) >= 2:
            if args.adapt and not _looks_paper_input(values[1]) and _looks_output_path(values[1]):
                out_dir = values[1]
            else:
                paper = values[1]
        if len(values) >= 3:
            paper = values[1]
            out_dir = values[2]
        return template, paper, out_dir
    if len(values) == 1:
        only = values[0]
        if _looks_template_input(only):
            template = only
        elif _looks_paper_input(only):
            paper = only
        elif _looks_output_path(only):
            out_dir = only
        else:
            template = only
        return template, paper, out_dir
    if len(values) == 2:
        first, second = values
        template = first
        if _looks_paper_input(second):
            paper = second
        elif _looks_output_path(second):
            out_dir = second
        else:
            paper = second
        return template, paper, out_dir
    return values[0], values[1], values[2]


def main(argv=None):
    parser = argparse.ArgumentParser(description="template + paper (or an existing deck) -> checked deck")
    parser.add_argument("template", nargs="?", default=None,
                        help="template pptx; optional when --case supplies one")
    parser.add_argument("paper", nargs="?", default=None,
                        help="paper markdown/plain text/PDF/DOCX; optional with --case or --adapt")
    parser.add_argument("out_dir", nargs="?", default=None,
                        help="output directory; default --out-dir / env PPT_FITTER_OUT_DIR / /app/output")
    parser.add_argument("--case", default=None,
                        help="case.json with template/paper/contract/deck page count; aliases and "
                             "relative paths are resolved from the case directory")
    parser.add_argument("--out-dir", dest="out_dir_flag", default=None,
                        help="explicit output directory (overrides the default /app/output)")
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
                        help="intermediate artefacts; default <out-parent>/work when out_dir basename is output")
    parser.add_argument("--skip-baseline", action="store_true",
                        help="skip the no-template baseline (the default run includes it)")
    args = parser.parse_args(argv)

    explicit_template, explicit_paper, explicit_out = _resolve_cli_positionals(args, bool(args.case))
    out_explicit = args.out_dir_flag or explicit_out
    out_dir = out_explicit or input_sources.default_out_dir()
    template = explicit_template
    paper_path = explicit_paper
    adapt_source = args.adapt
    contract_path = args.contract
    case_id = args.case_id
    slide_count = args.slide_count

    def fail_bad_input(message, extra=None):
        print(f"bad input: {message}")
        _write_bad_input_result(out_dir, case_id, template, paper_path,
                                adapt_source, contract_path, message, args.work_dir, extra=extra)
        return 2

    case_path = args.case
    if not case_path and not explicit_template and not explicit_paper and not adapt_source:
        case_path = input_sources.discover_case_path()
    if case_path:
        if not os.path.isfile(case_path):
            return fail_bad_input(f"case file missing: {case_path}",
                                  extra={"code": "CASE_MISSING", "field": "case"})
        try:
            resolved = input_sources.resolve_case(case_path)
        except input_sources.CaseResolutionError as exc:
            return fail_bad_input(exc.detail, extra={
                "code": exc.code, "field": exc.field, "candidates": exc.candidates,
            })
        if not explicit_template:
            template = resolved.get("template")
        if not explicit_paper:
            paper_path = resolved.get("paper")
        if not args.case_id:
            case_id = resolved.get("case_id")
        if args.slide_count is None:
            slide_count = resolved.get("slide_count")
        if not args.contract:
            contract_path = resolved.get("contract_path")
            if not contract_path and resolved.get("contract_inline") is not None:
                contract_work = os.path.abspath(args.work_dir or _default_work_dir(out_dir))
                os.makedirs(contract_work, exist_ok=True)
                contract_path = os.path.join(contract_work, "input_contract.json")
                pptlib.write_json(contract_path, resolved["contract_inline"])
        if not out_explicit and resolved.get("out_dir"):
            out_dir = resolved["out_dir"]

    for label, path in (("template", template), ("paper", paper_path), ("adapt", adapt_source)):
        if path and not os.path.isfile(path):
            return fail_bad_input(f"input missing ({label}): {path}")
    if not template:
        return fail_bad_input("template is required (positional argument or --case template field)")
    if not paper_path and not adapt_source:
        return fail_bad_input("either a paper or --adapt <source.pptx> is required")
    if contract_path:
        if not os.path.isfile(contract_path):
            return fail_bad_input(f"contract missing: {contract_path}")
        try:
            contract = pptlib.read_json(contract_path)
        except Exception as exc:
            return fail_bad_input(f"contract is not valid JSON: {contract_path}: {exc}")
        if not isinstance(contract, (dict, list)):
            return fail_bad_input("contract JSON must be an object or a list of field names")
    result = run(template, paper_path, out_dir, case_id, contract_path, args.converter,
                 slide_count=slide_count, adapt_source=adapt_source, text_reader=args.text_reader,
                 work_dir=args.work_dir, baseline=not args.skip_baseline)
    print(f"status={result['status']} pages={len(result.get('pages', []))} "
          f"failures={len(result.get('failures', []))} uncertainties={len(result.get('uncertainties', []))} "
          f"converter={result.get('environment', {}).get('converter')}")
    if result.get("bad_input") and result.get("status") == "failed":
        return 2
    return 0 if result["status"] in ("pass", "partial") else 1


if __name__ == "__main__":
    sys.exit(main())