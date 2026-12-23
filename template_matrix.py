#!/usr/bin/env python3
"""Four-template matrix for ppt-template-fitter.

Runs four template categories three times each and writes a readable JSON with
one record per page: slide index, layout name/match, element bboxes, image
ratio error, overflow pixels/text, export verification and PDF page counts.

    python3 template_matrix.py --repeat 3 --out template_matrix_results.json

All working templates, figures and decks are generated in a temporary directory;
the package itself only receives the UTF-8 JSON result.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)
EXAMPLES = os.path.join(HERE, "examples")
if EXAMPLES not in sys.path:
    sys.path.insert(0, EXAMPLES)

from pptx import Presentation  # noqa: E402

import build_example_template as example_builder  # noqa: E402
import fit_text  # noqa: E402
import pptlib  # noqa: E402
import run_pipeline  # noqa: E402

EMU_PER_INCH = 914400.0
DPI = 72.0
EXPECTED = {
    "normal_16x9": {
        "label": "真正 16:9 正常模板",
        "status": "pass",
        "failure_checks": [],
        "degradation_checks": [],
        "limits_empty": True,
        "aspect": "16:9",
        "all_pass": True,
    },
    "target_4x3": {
        "label": "真正 4:3 目标模板",
        "status": "pass",
        "failure_checks": [],
        "degradation_checks": [],
        "limits_empty": True,
        "aspect": "4:3",
        "all_pass": True,
    },
    "minimal_no_body": {
        "label": "缺正文占位符极简模板",
        "status": "pass",
        "failure_checks": [],
        "degradation_checks": ["placeholder_missing"],
        "limits_empty": False,
        "aspect": None,
        "all_pass": True,
    },
    "missing_font": {
        "label": "缺字体模板",
        "status": "pass",
        "failure_checks": [],
        "degradation_checks": ["font_substitution"],
        "limits_empty": False,
        "aspect": None,
        "all_pass": True,
    },
}


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def read_json(path):
    with open(path, "r", encoding="utf-8") as handle:
        return json.load(handle)


def build_16x9(path):
    """True 16:9 template with role names 封面 / 正文页."""
    example_builder.build_template(path)
    return pptlib.normalise_package(path)


def build_4x3(path):
    """True 4:3 template (10 x 7.5 in) using python-pptx default layouts."""
    prs = Presentation()
    prs.slide_width = example_builder.Inches(10)
    prs.slide_height = example_builder.Inches(7.5)
    for layout in prs.slide_layouts:
        if layout.name == "Title Slide":
            layout.name = "封面"
        elif layout.name == "Title and Content":
            layout.name = "正文页"
    prs.save(path)
    example_builder.rewrite_theme_fonts(path)
    return pptlib.normalise_package(path)


def build_minimal_no_body(path):
    """Keep only Blank and Title Only layouts: no body/subtitle/picture slots."""
    prs = Presentation()
    master = prs.slide_masters[0]
    keep = {"Blank", "Title Only"}
    layout_ids = master.element.sldLayoutIdLst
    for child, layout in zip(list(layout_ids), list(master.slide_layouts)):
        if layout.name not in keep:
            rel_id = child.rId
            layout_ids.remove(child)
            master.part.drop_rel(rel_id)
    prs.save(path)
    example_builder.rewrite_theme_fonts(path)
    return pptlib.normalise_package(path)


def build_missing_font(base, target):
    """Same geometry as base, only theme typefaces changed to a missing family."""
    missing_family = "MissingFontFamilyXYZ"
    with zipfile.ZipFile(base, "r") as source, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as sink:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "ppt/theme/theme1.xml":
                data = re.sub(r'typeface="[^"]+"', 'typeface="%s"' % missing_family,
                              data.decode("utf-8")).encode("utf-8")
            fresh = zipfile.ZipInfo(info.filename, date_time=(1980, 1, 1, 0, 0, 0))
            fresh.compress_type = zipfile.ZIP_DEFLATED
            fresh.external_attr = (0o100644 & 0xFFFF) << 16
            fresh.create_system = 3
            sink.writestr(fresh, data)
    return target


def stage_inputs(workdir):
    os.makedirs(workdir, exist_ok=True)
    paths = {
        "normal": os.path.join(workdir, "template_normal_16x9.pptx"),
        "target": os.path.join(workdir, "template_target_4x3.pptx"),
        "minimal": os.path.join(workdir, "template_minimal_no_body.pptx"),
        "fontbase": os.path.join(workdir, "template_fontbase.pptx"),
        "missing_font": os.path.join(workdir, "template_missing_font.pptx"),
    }
    build_16x9(paths["normal"])
    build_4x3(paths["target"])
    build_minimal_no_body(paths["minimal"])
    shutil.copy2(paths["normal"], paths["fontbase"])
    build_missing_font(paths["fontbase"], paths["missing_font"])
    example_builder.build_figure(os.path.join(workdir, "figure_example.png"))
    paper = os.path.join(workdir, "paper_example.md")
    shutil.copy2(os.path.join(HERE, "examples", "paper_example.md"), paper)
    return paths, paper


def page_size_from_pptx(path):
    prs = Presentation(path)
    width = prs.slide_width / EMU_PER_INCH
    height = prs.slide_height / EMU_PER_INCH
    return round(width, 4), round(height, 4), sorted({slide.slide_layout.name for slide in prs.slides})


def pdf_page_box(pdf_path):
    try:
        import fitz  # type: ignore
    except Exception:
        import pymupdf as fitz  # type: ignore
    document = fitz.open(pdf_path)
    boxes = []
    for index in range(document.page_count):
        rect = document[index].rect
        boxes.append((round(rect.width / DPI, 4), round(rect.height / DPI, 4)))
    document.close()
    return boxes


def ratio_value(width, height):
    return round(width / max(height, 1e-9), 4)


def overflow_pixels_from_violations(violations):
    pixels = 0.0
    texts = []
    for violation in violations or []:
        overflow = violation.get("overflow") or {}
        if isinstance(overflow, dict):
            amount_in = sum(max(float(overflow.get(key, 0) or 0), 0.0)
                            for key in ("left", "top", "right", "bottom"))
            pixels += amount_in * DPI
        if violation.get("text"):
            texts.append(str(violation.get("text"))[:120])
        elif violation.get("type"):
            texts.append(str(violation.get("type")))
    return round(pixels, 3), texts


def collect_pages(result, workdir):
    deck = read_json(os.path.join(workdir, "deck_check.json"))
    deviations = read_json(os.path.join(workdir, "page_deviations.json"))
    render_diff = read_json(os.path.join(workdir, "render_diff.json"))
    fill_log = read_json(os.path.join(workdir, "fill_log.json"))
    geometry_pages = {int(item.get("page")): item
                      for item in (render_diff.get("geometry_audit") or {}).get("pages", [])}
    dev_pages = {int(item.get("page")): item for item in deviations.get("pages", [])}
    fill_slides = {int(item.get("page")): item for item in fill_log.get("slides", [])}
    render = result.get("render") or {}
    pages = []
    for page in deck.get("pages", []):
        index = int(page.get("page"))
        dev = dev_pages.get(index, {})
        geometry = geometry_pages.get(index, {})
        fill = fill_slides.get(index, {})
        boxes = []
        for item in (dev.get("geometry_audit") or {}).get("boxes", []):
            raw = item.get("box") or {}
            boxes.append({
                "name": item.get("name"),
                "is_placeholder": bool(item.get("is_placeholder")),
                "inside_page": bool(item.get("inside_page")),
                "bbox_in": {
                    "left": round(float(raw.get("left", 0)) / EMU_PER_INCH, 4),
                    "top": round(float(raw.get("top", 0)) / EMU_PER_INCH, 4),
                    "width": round(float(raw.get("width", 0)) / EMU_PER_INCH, 4),
                    "height": round(float(raw.get("height", 0)) / EMU_PER_INCH, 4),
                },
            })
        # Image ratio: placement error from fill_log and actual PDF bbox error.
        picture = fill.get("picture") or {}
        image_present = bool(picture)
        placement_error = None
        pdf_ratio = None
        pdf_error = None
        source_ratio = picture.get("source_ratio")
        placed_ratio = picture.get("placed_ratio")
        if image_present and source_ratio:
            placement_error = round(abs(float(placed_ratio) - float(source_ratio)) / float(source_ratio), 6)
            pdf_images = geometry.get("pdf_images_bbox_in") or []
            if pdf_images:
                first = pdf_images[0]
                pdf_ratio = ratio_value(float(first.get("width", 0)), float(first.get("height", 0)))
                pdf_error = round(abs(pdf_ratio - float(source_ratio)) / float(source_ratio), 6)
        ratio_error = max([value for value in (placement_error, pdf_error) if value is not None] or [0.0])
        # Overflow pixels/text from measured PDF geometry plus fill overflow audits.
        violations = geometry.get("violations") or []
        overflow_pixels, violation_text = overflow_pixels_from_violations(violations)
        overflow_audits = page.get("overflow_audits") or []
        overflow_text = list(violation_text)
        for audit in overflow_audits:
            if audit.get("would_overflow"):
                overflow_text.append(str(audit.get("shape") or "shape"))
        missing_words = list(geometry.get("missing_words") or [])
        export_verify = {
            "ok": bool(render.get("ok")),
            "status": render.get("status"),
            "converter": render.get("converter"),
            "page_count": render.get("page_count"),
            "slide_count": render.get("slide_count"),
            "pdf_page_count": result.get("pdf_page_count"),
            "page_count_match": bool(render.get("page_count_match")),
            "page_box_match": render.get("page_box_match"),
            "visual_check": bool(render.get("visual_check")),
            "geometry_status": result.get("geometry_audit", {}).get("status"),
            "geometry_ok": result.get("geometry_audit", {}).get("ok"),
            "geom_valid": bool(geometry.get("ok")),
            "violations": len(violations),
            "missing_words": len(missing_words),
            "powerpoint_visual_equivalence": "not_proven",
        }
        pages.append({
            "slide_index": index,
            "layout_name": page.get("layout_name"),
            "layout_match": bool(page.get("layout_match")),
            "element_bbox": boxes,
            "image_present": image_present,
            "image_ratio_error": ratio_error,
            "image_ratio_error_detail": {
                "source_ratio": source_ratio,
                "placed_ratio": placed_ratio,
                "placement_error": placement_error,
                "pdf_bbox_ratio": pdf_ratio,
                "pdf_bbox_error": pdf_error,
                "unit": "relative_error",
            },
            "overflow_pixels": overflow_pixels,
            "overflow_text": overflow_text,
            "export_verify": export_verify,
        })
    return pages


def collect_font_engines(workdir):
    deck = read_json(os.path.join(workdir, "deck_check.json"))
    engines = []
    for page in deck.get("pages", []):
        for audit in page.get("overflow_audits") or []:
            measurement = audit.get("measurement") or {}
            engine = measurement.get("engine")
            if engine and engine not in engines:
                engines.append(engine)
    return sorted(engines)


def run_once(template_path, paper_path, out_dir, work_dir, case_id):
    result = run_pipeline.run(template_path, paper_path, out_dir, case_id=case_id,
                              baseline=False, work_dir=work_dir)
    if not os.path.isfile(os.path.join(out_dir, "result.json")):
        result = read_json(os.path.join(out_dir, "result.json"))
    pptx_path = os.path.join(out_dir, "presentation.pptx")
    pdf_path = os.path.join(out_dir, "presentation.pdf")
    width_in, height_in, deck_layout_names = page_size_from_pptx(pptx_path)
    pdf_boxes = pdf_page_box(pdf_path) if os.path.isfile(pdf_path) else []
    pages = collect_pages(result, work_dir)
    failure_rows = result.get("failures") or []
    return {
        "status": result.get("status"),
        "all_pass": bool(result.get("all_pass")),
        "page_count": result.get("page_count"),
        "pages_len": len(result.get("pages") or []),
        "pdf_page_count": result.get("pdf_page_count"),
        "pdf_page_count_matches": bool(result.get("pdf_page_count") == result.get("page_count")
                                         and result.get("pdf_page_count") == len(pages)),
        "export_pdf_basename": os.path.basename(result.get("export_pdf") or ""),
        "pdf_delivered": bool(os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0
                              and os.path.basename(result.get("export_pdf") or "") == "presentation.pdf"),
        "deck_size_in": {"width": width_in, "height": height_in},
        "deck_ratio": ratio_value(width_in, height_in),
        "pdf_page_size_in": ({"width": pdf_boxes[0][0], "height": pdf_boxes[0][1]} if pdf_boxes else None),
        "pdf_ratio": (ratio_value(*pdf_boxes[0]) if pdf_boxes else None),
        "pdf_page_sizes_consistent": len(set(pdf_boxes)) <= 1,
        "deck_layout_names": deck_layout_names,
        "failure_checks": [{"check": row.get("check"), "level": row.get("level")} for row in failure_rows],
        "degradation_checks": sorted({row.get("check") for row in (result.get("degradations") or [])}),
        "warning_count": len(result.get("warnings") or []),
        "verification_limited": result.get("verification_limited"),
        "export_verified": result.get("export_verified"),
        "pdf_status": result.get("pdf_status"),
        "limits": list(result.get("limits") or []),
        "uncertainties": len(result.get("uncertainties") or []),
        "font_audit_ok": (result.get("font_audit") or {}).get("ok"),
        "font_substituted_families": (result.get("font_audit") or {}).get("substituted_families") or [],
        "font_measurement_engines": collect_font_engines(work_dir),
        "template_gaps": result.get("template_gaps"),
        "export_verify": {
            "ok": bool((result.get("render") or {}).get("ok")),
            "status": (result.get("render") or {}).get("status"),
            "page_count_match": bool((result.get("render") or {}).get("page_count_match")),
            "visual_check": bool((result.get("render") or {}).get("visual_check")),
            "geometry_status": (result.get("geometry_audit") or {}).get("status"),
            "geometry_ok": (result.get("geometry_audit") or {}).get("ok"),
        },
        "deck_sha256": sha256_file(pptx_path),
        "pdf_bytes": os.path.getsize(pdf_path) if os.path.isfile(pdf_path) else 0,
        "pages": pages,
    }


def normalize_for_consistency(run):
    """Drop runtime-only values; keep every semantic per-page and result field."""
    keep = {
        "status", "all_pass", "page_count", "pages_len", "pdf_page_count", "pdf_page_count_matches",
        "export_pdf_basename", "pdf_delivered", "deck_size_in", "deck_ratio", "pdf_page_size_in",
        "pdf_ratio", "pdf_page_sizes_consistent", "deck_layout_names", "failure_checks",
        "degradation_checks", "warning_count", "verification_limited", "export_verified", "pdf_status",
        "limits", "uncertainties", "font_audit_ok", "font_substituted_families", "font_measurement_engines",
        "template_gaps", "export_verify", "pages",
    }
    return {key: run.get(key) for key in keep}


def aspect_matches(name, ratio):
    if name == "normal_16x9":
        return abs(ratio - 16.0 / 9.0) <= 0.01
    if name == "target_4x3":
        return abs(ratio - 4.0 / 3.0) <= 0.01
    return True


def sanitize_measurement(measurement):
    keep = ("font_family", "resolved_family", "engine", "confidence", "font_missing", "font_substituted", "reason")
    return {key: (measurement or {}).get(key) for key in keep}


def build_ablation_probe():
    """Actual single-factor comparison: em model vs real FreeType font metrics."""
    installed = example_builder.choose_installed_font()
    text = "这是一段用于测试真实字体度量的文本内容。"
    box_w, box_h = 6.0, 2.0
    control = fit_text.choose([text], box_w, box_h, family=None)
    treatment = fit_text.choose([text], box_w, box_h, family=installed)
    control_m = sanitize_measurement(control.get("measurement"))
    treatment_m = sanitize_measurement(treatment.get("measurement"))
    return {
        "factor": "font_metrics_engine",
        "text": text,
        "box_in": {"width": box_w, "height": box_h},
        "control": {
            "mode": "em_model_without_font_engine",
            "size_pt": control.get("size_pt"),
            "estimated_height_in": control.get("estimated_height_in"),
            "line_factor": control.get("line_factor"),
            "ink_factor": control.get("ink_factor"),
            "measurement": control_m,
        },
        "treatment": {
            "mode": "freetype_real_advance_bbox",
            "size_pt": treatment.get("size_pt"),
            "estimated_height_in": treatment.get("estimated_height_in"),
            "line_factor": treatment.get("line_factor"),
            "ink_factor": treatment.get("ink_factor"),
            "measurement": treatment_m,
        },
        "same_chosen_size": control.get("size_pt") == treatment.get("size_pt"),
        "engines_differ": (control_m.get("engine") == "em_estimate"
                           and treatment_m.get("engine") in
                           ("freetype_advance", "freetype_advance_fallback_font")),
        "treatment_measured": treatment_m.get("confidence") == "measured",
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="four-template matrix with per-page evidence")
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--out", default=os.path.join(HERE, "template_matrix_results.json"))
    parser.add_argument("--workdir", default=None)
    parser.add_argument("--keep-workdir", action="store_true")
    args = parser.parse_args(argv)
    if args.repeat < 1:
        raise SystemExit("--repeat must be >= 1")
    workroot = args.workdir or tempfile.mkdtemp(prefix="ppt-template-fitter-matrix-")
    os.makedirs(workroot, exist_ok=True)
    assets = os.path.join(workroot, "assets")
    paths, paper = stage_inputs(assets)
    templates = [
        ("normal_16x9", paths["normal"]),
        ("target_4x3", paths["target"]),
        ("minimal_no_body", paths["minimal"]),
        ("missing_font", paths["missing_font"]),
    ]
    matrix = {
        "schema": "ppt-template-fitter/template-matrix-v1",
        "generated_at": "2026-12-21",
        "package_version": run_pipeline.VERSION,
        "repeat": args.repeat,
        "templates": [],
        "all_consistent": True,
        "all_expectations_met": True,
        "powerpoint_visual_equivalence": "not_proven",
        "definition": "Each category runs the same example paper from a fresh output/work dir. Per-page records include "
                      "slide_index, layout_name, layout_match, element_bbox (inches), image ratio error, overflow "
                      "pixels/text, export_verify, page counts and PDF pages. PDF geometry is measured on LibreOffice "
                      "output and does not prove Microsoft PowerPoint per-page visual equivalence.",
    }
    for name, template_path in templates:
        runs = []
        for repeat in range(1, args.repeat + 1):
            out_dir = os.path.join(workroot, "runs", name, "out%d" % repeat)
            work_dir = os.path.join(workroot, "runs", name, "work%d" % repeat)
            run = run_once(template_path, paper, out_dir, work_dir, "matrix_%s_r%d" % (name, repeat))
            run["run"] = repeat
            runs.append(run)
        normalized = [json.dumps(normalize_for_consistency(run), ensure_ascii=False, sort_keys=True)
                      for run in runs]
        consistent = len(set(normalized)) == 1
        expectation = EXPECTED[name]
        last = runs[-1]
        checks = {
            "status": last.get("status") == expectation["status"],
            "all_pass": last.get("all_pass") == expectation["all_pass"],
            "failure_checks": [row.get("check") for row in last.get("failure_checks", [])]
                              == expectation["failure_checks"],
            "degradation_checks": sorted(last.get("degradation_checks") or [])
                                  == sorted(expectation["degradation_checks"]),
            "limits_empty": (not last.get("limits")) == expectation["limits_empty"],
            "pdf_pages_match_page_count": all(run.get("pdf_page_count_matches") is True for run in runs),
            "pdf_delivered": all(run.get("pdf_delivered") is True for run in runs),
            "export_verify_ok": all((run.get("export_verify") or {}).get("ok") is True
                                    and (run.get("export_verify") or {}).get("geometry_status") == "measured"
                                    and (run.get("export_verify") or {}).get("geometry_ok") is True
                                    for run in runs),
            "page_count_consistent": len({run.get("page_count") for run in runs}) == 1,
            "pdf_page_count_consistent": len({run.get("pdf_page_count") for run in runs}) == 1,
            "ratio_expected": aspect_matches(name, last.get("deck_ratio") or 0.0)
                              and (last.get("pdf_ratio") is None or aspect_matches(name, last.get("pdf_ratio"))),
        }
        if name in ("minimal_no_body", "missing_font"):
            expected_degradation = expectation["degradation_checks"][0]
            checks["degradation_explicit"] = (
                expected_degradation in (last.get("degradation_checks") or [])
                and bool(last.get("limits"))
                and (last.get("warning_count") or 0) > 0
            )
        if name == "missing_font":
            checks["font_gate_explicit"] = (last.get("font_audit_ok") is False
                                            and any("MissingFontFamilyXYZ" in str(item)
                                                    for item in last.get("font_substituted_families", []))
                                            and any("freetype_advance_fallback_font" == engine or
                                                    engine == "em_estimate" for engine in
                                                    last.get("font_measurement_engines", [])))
        expectations_met = all(checks.values()) and consistent
        matrix["templates"].append({
            "id": name,
            "label": expectation["label"],
            "template_sha256": sha256_file(template_path),
            "runs": runs,
            "normalized_consistent": consistent,
            "consistency_checks": checks,
            "expectations_met": expectations_met,
            "summary": {
                "status": last.get("status"),
                "all_pass": last.get("all_pass"),
                "page_count": last.get("page_count"),
                "pdf_page_count": last.get("pdf_page_count"),
                "deck_size_in": last.get("deck_size_in"),
                "deck_ratio": last.get("deck_ratio"),
                "pdf_ratio": last.get("pdf_ratio"),
                "failure_checks": last.get("failure_checks"),
                "degradation_checks": last.get("degradation_checks"),
                "warning_count": last.get("warning_count"),
                "export_verified": last.get("export_verified"),
                "limits_count": len(last.get("limits") or []),
                "font_audit_ok": last.get("font_audit_ok"),
            },
        })
        matrix["all_consistent"] = matrix["all_consistent"] and consistent
        matrix["all_expectations_met"] = matrix["all_expectations_met"] and expectations_met
    probe = build_ablation_probe()
    matrix["single_factor_ablation_probe"] = probe
    matrix["all_expectations_met"] = matrix["all_expectations_met"] and bool(
        probe.get("engines_differ") and probe.get("treatment_measured"))
    matrix["source_package_files"] = {
        name: sha256_file(os.path.join(HERE, name))
        for name in ("run_pipeline.py", "fit_text.py", "pptlib.py", "render_diff.py",
                     "probe_template.py", "examples/build_example_template.py", "SKILL.md")
    }
    out_path = os.path.abspath(args.out)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with open(out_path, "w", encoding="utf-8", newline="\n") as handle:
        json.dump(matrix, handle, ensure_ascii=False, indent=2, sort_keys=True)
        handle.write("\n")
    if not args.keep_workdir:
        shutil.rmtree(workroot, ignore_errors=True)
    print(json.dumps({
        "out": os.path.basename(out_path),
        "package_version": matrix["package_version"],
        "repeat": matrix["repeat"],
        "all_consistent": matrix["all_consistent"],
        "all_expectations_met": matrix["all_expectations_met"],
        "categories": {item["id"]: item["summary"]["status"] for item in matrix["templates"]},
    }, ensure_ascii=False, indent=2))
    return 0 if matrix["all_consistent"] and matrix["all_expectations_met"] else 1


if __name__ == "__main__":
    sys.exit(main())