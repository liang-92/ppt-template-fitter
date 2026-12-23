"""adaptation_audit.py -- consolidated, read-only template adaptation evidence.

This module aggregates read-only evidence from the saved deck and earlier
stages. Structural slide->layout->master->theme chain failures and measured
PDF render-geometry violations remain blocking; placeholder/theme-font audit
mismatches and font substitutions are advisory warnings/degradations, while
tables, notes, image bindings and overflow history are diagnostic:

    placeholder/master/layout inheritance  <- ooxml_chain.json
    theme fonts vs rendered PDF fonts      <- ooxml_chain.json + render_diff.json
    native table binding                   <- slide XML + page_plan.json
    speaker notes                          <- slide notes XML + page_plan.json
    image binding                          <- fill_log.json + deck
    page deviation / overflow / compression<- page_deviations.json
    output hygiene                         <- run_pipeline result

The output is `adaptation_evidence.json`; each section declares its own
`effect` (advisory_with_structural_gates / warning_nonblocking /
blocking_on_measured_violations / diagnostic_only) so a reviewer can see
which records gate delivery and which are evidence-only.

CLI
    python adaptation_audit.py <deck.pptx> --plan page_plan.json --map template_map.json \
        --log fill_log.json --deviations page_deviations.json --ooxml ooxml_chain.json \
        --render-diff render_diff.json --out adaptation_evidence.json
"""

from __future__ import annotations

import argparse
import hashlib
import os
import re
import sys

from pptx import Presentation

import pptlib

SUBSET_PREFIX = re.compile(r"^[A-Z]{6}\+")
ALNUM = re.compile(r"[^a-z0-9]+")


def _norm_font(value):
    value = SUBSET_PREFIX.sub("", str(value or ""))
    return ALNUM.sub("", value.lower())


def _font_matches(pdf_face, declared_faces):
    candidate = _norm_font(pdf_face)
    if not candidate:
        return False
    for face in declared_faces:
        declared = _norm_font(face)
        if declared and (declared in candidate or candidate in declared):
            return True
    return False


def _shape_box_in(shape):
    return {
        "left": pptlib.inches(shape.left),
        "top": pptlib.inches(shape.top),
        "width": pptlib.inches(shape.width),
        "height": pptlib.inches(shape.height),
    }


def _table_rows(shape):
    table = shape.table
    rows = []
    for row in table.rows:
        rows.append([cell.text for cell in row.cells])
    return rows


def _notes_text(slide):
    if not getattr(slide, "has_notes_slide", False):
        return "", False
    try:
        text = slide.notes_slide.notes_text_frame.text.strip()
    except Exception:
        text = ""
    return text, bool(text)


def _image_bindings(slide, slide_width, slide_height):
    bindings = []
    tolerance = int(0.05 * pptlib.EMU_PER_INCH)
    for shape in slide.shapes:
        is_picture = shape.element.tag.endswith("}pic")
        if not is_picture:
            shape_type = str(getattr(shape, "shape_type", "") or "")
            is_picture = "PICTURE" in shape_type or bool(shape.element.findall(
                ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
        if not is_picture:
            continue
        try:
            blob = shape.image.blob
            digest = hashlib.sha256(blob).hexdigest()
            content_type = shape.image.content_type
        except Exception:
            digest, content_type = None, None
        left, top = int(shape.left or 0), int(shape.top or 0)
        right, bottom = left + int(shape.width or 0), top + int(shape.height or 0)
        inside = (left >= -tolerance and top >= -tolerance
                  and right <= int(slide_width) + tolerance
                  and bottom <= int(slide_height) + tolerance)
        bindings.append({
            "shape_id": shape.shape_id,
            "name": shape.name,
            "sha256": digest,
            "content_type": content_type,
            "box_in": _shape_box_in(shape),
            "inside_page": bool(inside),
            "crop": pptlib.picture_crop_info(shape),
        })
    return bindings


def build(deck_path, plan_path=None, map_path=None, log_path=None, deviation_path=None,
          ooxml_path=None, render_diff_path=None, output_hygiene=None):
    plan = pptlib.read_json(plan_path) if plan_path and os.path.isfile(plan_path) else {}
    map_data = pptlib.read_json(map_path) if map_path and os.path.isfile(map_path) else {}
    fill_log = pptlib.read_json(log_path) if log_path and os.path.isfile(log_path) else {}
    deviation = pptlib.read_json(deviation_path) if deviation_path and os.path.isfile(deviation_path) else {}
    ooxml = pptlib.read_json(ooxml_path) if ooxml_path and os.path.isfile(ooxml_path) else {}
    render_diff = pptlib.read_json(render_diff_path) if render_diff_path and os.path.isfile(render_diff_path) else {}

    prs = Presentation(deck_path)
    slides = list(prs.slides)
    slide_w, slide_h = int(prs.slide_width), int(prs.slide_height)
    planned_pages = {page["page"]: page for page in plan.get("pages", [])}
    fill_pages = {page["page"]: page for page in fill_log.get("slides", [])}
    dev_pages = {page["page"]: page for page in deviation.get("pages", [])}
    ooxml_pages = {page["page"]: page for page in (ooxml.get("placeholder_audit") or {}).get("slides", [])}
    render_pages = {page["page"]: page for page in render_diff.get("pages", [])}
    notes_rows = {page["page"]: page for page in (ooxml.get("notes_audit") or {}).get("slides", [])}

    declared_faces = sorted({item["typeface"].strip()
                             for item in (ooxml.get("theme") or {}).get("slots", {}).values()
                             if item.get("present") and (item.get("typeface") or "").strip()})
    all_pdf_faces = set()
    page_rows = []
    total_tables = total_table_cells = 0
    plan_table_matches = 0
    tables_inside = True
    notes_pages = notes_text_pages = 0
    notes_expected_matches = 0
    image_pages = 0
    image_bindings = []
    pdf_font_warnings = []

    for index, slide in enumerate(slides, start=1):
        planned = planned_pages.get(index, {})
        fill_page = fill_pages.get(index, {})
        dev_page = dev_pages.get(index, {})
        ooxml_page = ooxml_pages.get(index, {})
        render_page = render_pages.get(index, {})
        planned_table = planned.get("table")
        tables = []
        for shape in slide.shapes:
            if not getattr(shape, "has_table", False):
                continue
            values = _table_rows(shape)
            expected = []
            if planned_table:
                expected = [list(planned_table.get("header") or [])] + [
                    list(row) for row in (planned_table.get("rows") or [])]
            matches = bool(expected) and values == expected
            box = _shape_box_in(shape)
            left = shape.left or 0
            top = shape.top or 0
            right = left + (shape.width or 0)
            bottom = top + (shape.height or 0)
            tol = int(0.05 * pptlib.EMU_PER_INCH)
            inside = (left >= -tol and top >= -tol and right <= slide_w + tol and bottom <= slide_h + tol)
            table_row = {
                "page": index,
                "shape_id": shape.shape_id,
                "shape_name": shape.name,
                "rows": len(values),
                "cols": len(values[0]) if values else 0,
                "cells": sum(len(row) for row in values),
                "header": values[0] if values else [],
                "data_rows": max(len(values) - 1, 0),
                "box_in": box,
                "inside_page": bool(inside),
                "plan_matches": matches,
                "source_line": (planned_table or {}).get("source_line"),
                "caption": (planned_table or {}).get("caption"),
                "font_pt": ((fill_page.get("table") or {}).get("size_pt")
                            if fill_page.get("table") else None),
                "placement_origin": (fill_page.get("table") or {}).get("origin"),
                "inherited_placeholder": (fill_page.get("table") or {}).get("inherited_placeholder"),
                "effect": "diagnostic_only",
            }
            tables.append(table_row)
            total_tables += 1
            total_table_cells += table_row["cells"]
            tables_inside = tables_inside and inside
            if matches:
                plan_table_matches += 1
        notes_text, has_text = _notes_text(slide)
        if has_text:
            notes_text_pages += 1
        if getattr(slide, "has_notes_slide", False):
            notes_pages += 1
        if notes_text and planned.get("notes"):
            notes_expected_matches += 1 if notes_text.strip() == str(planned.get("notes")).strip() else 0
        bindings = _image_bindings(slide, slide_w, slide_h)
        if bindings:
            image_pages += 1
        for binding in bindings:
            image_bindings.append({"page": index, **binding})
        pdf_faces = [face for face in (render_page.get("pdf_fonts") or []) if face]
        all_pdf_faces.update(pdf_faces)
        unmatched = [face for face in pdf_faces if not _font_matches(face, declared_faces)]
        if unmatched:
            pdf_font_warnings.append({"page": index, "pdf_fonts_not_matching_theme": unmatched})
        page_rows.append({
            "page": index,
            "role": planned.get("role", fill_page.get("role")),
            "layout_part": ooxml_page.get("layout_part"),
            "master_part": ooxml_page.get("master_part"),
            "placeholder_entries": ooxml_page.get("entries") or [],
            "tables": tables,
            "notes": {
                "has_notes_slide": bool(getattr(slide, "has_notes_slide", False)),
                "has_text": has_text,
                "chars": len(notes_text),
                "planned_chars": len(str(planned.get("notes") or "")),
                "matches_plan": bool(notes_text and planned.get("notes")
                                      and notes_text.strip() == str(planned.get("notes")).strip()),
                "effect": "diagnostic_only",
            },
            "images": bindings,
            "pdf_fonts": pdf_faces,
            "pdf_fonts_matching_theme": [face for face in pdf_faces if face not in unmatched],
            "pdf_fonts_not_matching_theme": unmatched,
            "page_deviation": {
                "format_fit": dev_page.get("format_fit"),
                "geometry_pass": (dev_page.get("geometry_audit") or {}).get("pass"),
                "inheritance_pass": (dev_page.get("inheritance_chain") or {}).get("pass"),
                "overflow_compression": dev_page.get("overflow_compression"),
            },
            "render": {
                "status": render_page.get("status"),
                "text_coverage": render_page.get("text_coverage"),
                "images_pdf": render_page.get("images_pdf"),
                "images_pptx": render_page.get("images_pptx"),
                "geometry_audit": render_page.get("geometry_audit"),
            },
        })

    placeholder_audit = ooxml.get("placeholder_audit") or {}
    theme_font_audit = ooxml.get("theme_font_audit") or {}
    table_audit = ooxml.get("table_audit") or {}
    notes_audit = ooxml.get("notes_audit") or {}
    visual = render_diff.get("visual_check") or {}
    checklist = visual.get("checklist") or []
    coverages = [row.get("text_coverage") for row in (render_diff.get("pages") or [])
                 if isinstance(row.get("text_coverage"), (int, float))]
    chain_rows = ooxml.get("slides") or []
    chain_counts = {
        "slides": len(chain_rows),
        "slide_to_layout": sum(1 for row in chain_rows if (row.get("chain") or {}).get("slide_to_layout")),
        "layout_to_master": sum(1 for row in chain_rows if (row.get("chain") or {}).get("layout_to_master")),
        "master_to_theme": sum(1 for row in chain_rows if (row.get("chain") or {}).get("master_to_theme")),
        "native_slide_number": sum(1 for row in chain_rows if row.get("native_slide_number")),
    }
    pdf_substitutions = []
    for pdf_face in sorted(all_pdf_faces):
        if not _font_matches(pdf_face, declared_faces):
            pdf_substitutions.append(pdf_face)
    font_status = ("not_measured" if not all_pdf_faces
                   else "substitution_or_fallback_observed" if pdf_substitutions
                   else "rendered_pdf_fonts_match_theme")
    summary = {
        "deck": os.path.basename(deck_path),
        "deck_sha256": pptlib.sha256_file(deck_path),
        "slides": len(slides),
        "diagnostic_only": False,
        "effect": "advisory_with_structural_gates",
        "gate_summary": "structural slide->layout->master->theme failures and measured PDF geometry "
                        "violations block; placeholder/theme-font audit mismatches and missing or "
                        "substituted fonts are recorded as warnings/degradations without blocking a valid deck",
        "template": {
            "masters": len(map_data.get("masters") or []),
            "layouts": len(map_data.get("layouts") or []),
            "slide_size_in": {"width": round(slide_w / pptlib.EMU_PER_INCH, 3),
                              "height": round(slide_h / pptlib.EMU_PER_INCH, 3)},
        },
        "placeholder_master": {
            "summary": placeholder_audit.get("summary"),
            "warnings_count": len(placeholder_audit.get("warnings") or []),
            "warnings": placeholder_audit.get("warnings") or [],
            "inheritance_chain": chain_counts,
            "effect": "warning_nonblocking",
            "diagnostic_only": True,
            "gate": "placeholder/master/layout warnings are recorded as degradations; structural chain "
                    "failures remain blocking in ooxml_verify",
            "definition": placeholder_audit.get("definition"),
        },
        "theme_fonts": {
            "declared_theme_typefaces": declared_faces,
            "theme_font_audit_summary": theme_font_audit.get("summary"),
            "run_fonts_not_in_theme": theme_font_audit.get("not_in_theme") or [],
            "pdf_fonts_observed": sorted(all_pdf_faces),
            "pdf_fonts_not_matching_theme": pdf_substitutions,
            "pdf_font_warning_pages": pdf_font_warnings,
            "font_substitution_status": font_status,
            "effect": "warning_degradation",
            "diagnostic_only": True,
            "gate": "run fonts outside the theme and missing/substituted faces are recorded as warnings and "
                    "degradations; a complete fallback remains deliverable",
        },
        "tables": {
            "table_count": total_tables,
            "cell_count": total_table_cells,
            "ooxml_table_count": (table_audit.get("summary") or {}).get("table_count"),
            "plan_matches": plan_table_matches,
            "all_plan_tables_bound": plan_table_matches == total_tables,
            "all_inside_page": bool(tables_inside),
            "pages": [{"page": row["page"], "table_count": len(row["tables"])}
                      for row in page_rows if row["tables"]],
            "effect": "diagnostic_only",
        },
        "notes": {
            "pages_with_notes_slide": notes_pages,
            "pages_with_text": notes_text_pages,
            "ooxml_pages_with_notes": (notes_audit.get("summary") or {}).get("pages_with_notes"),
            "pages_matching_plan": notes_expected_matches,
            "all_pages_have_text": notes_text_pages == len(slides) and bool(slides),
            "effect": "diagnostic_only",
        },
        "images": {
            "pages_with_images": image_pages,
            "image_count": len(image_bindings),
            "all_inside_page": all(item["inside_page"] for item in image_bindings),
            "all_crop_free": all(not (item.get("crop") or {}).get("applied")
                                 for item in image_bindings),
            "bindings": image_bindings,
            "effect": "diagnostic_only",
        },
        "page_deviation": deviation.get("summary") or {},
        "overflow_compression": {
            "pages_with_fill_risk": (deviation.get("summary") or {}).get("fill_model_risk_pages", []),
            "overflow_estimated_pages": (deviation.get("summary") or {}).get("overflow_estimated_pages", []),
            "compression_pages": (deviation.get("summary") or {}).get("compression_pages", []),
            "compression_steps_total": (deviation.get("summary") or {}).get("compression_steps_total", 0),
            "effect": "diagnostic_only",
        },
        "render_visual": {
            "status": render_diff.get("status"),
            "converter": render_diff.get("converter"),
            "text_reader": render_diff.get("text_reader"),
            "pdf_page_count": render_diff.get("pdf_page_count"),
            "slide_count": render_diff.get("slide_count"),
            "page_count_match": render_diff.get("page_count_match"),
            "visual_check_all_pass": visual.get("all_pass"),
            "png_pages": len(render_diff.get("png_pages") or []),
            "checklist_pages": len(checklist),
            "min_text_coverage": min(coverages) if coverages else None,
            "text_drift_pages": render_diff.get("text_drift_pages") or [],
            "image_count_mismatch_pages": render_diff.get("image_count_mismatch_pages") or [],
            "title_wrap_ok": (render_diff.get("title_wrap") or {}).get("ok"),
            "geometry_audit": render_diff.get("geometry_audit"),
            "powerpoint_visual_equivalence": render_diff.get("powerpoint_visual_equivalence", "not_proven"),
            "effect": "blocking_on_measured_violations",
            "diagnostic_only": False,
            "gate": "measured PDF geometry violations block; an unavailable renderer or unmeasured geometry "
                    "is recorded in verification_limited without downgrading a valid deck; PowerPoint "
                    "visual parity is never claimed",
        },
        "output_hygiene": output_hygiene or {},
        "diagnostic_warning_count": (len(placeholder_audit.get("warnings") or [])
                                     + len(theme_font_audit.get("warnings") or [])
                                     + len(pdf_font_warnings)),
        "note": "structural inheritance chain and measured render geometry gate delivery; "
                "placeholder/master audits, theme-font audits and font substitutions are recorded as "
                "warnings/degradations, and table, notes, image bindings and overflow records remain evidence",
    }
    return {
        "schema": "ppt-template-fitter/adaptation-evidence-v1",
        "effect": "advisory_with_structural_gates",
        "diagnostic_only": False,
        "summary": summary,
        "pages": page_rows,
        "definition": {
            "placeholder_master": "slide->layout->master->theme chain and p:ph idx/type matches from saved OPC XML",
            "theme_fonts": "theme major/minor latin/ea/cs declared faces vs run fonts and PDF-rendered fonts; "
                           "mismatches and substitutions are advisory warnings/degradations",
            "tables": "native a:tbl shapes compared cell-for-cell with page_plan.json tables",
            "notes": "slide notesSlide presence and text compared with page_plan.json notes",
            "images": "picture shape sha256, box and page bounds from the saved deck",
            "page_deviation": "per-page format_fit / geometry / inheritance / overflow_compression summary",
            "render_visual": "PDF page count, PNG render checklist and text/image coverage from render_diff.json",
            "output_hygiene": "final out_dir allow-list state from run_pipeline result",
        },
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="build consolidated template adaptation evidence")
    parser.add_argument("deck")
    parser.add_argument("--plan", default=None)
    parser.add_argument("--map", dest="map_path", default=None)
    parser.add_argument("--log", default=None)
    parser.add_argument("--deviations", default=None)
    parser.add_argument("--ooxml", default=None)
    parser.add_argument("--render-diff", default=None)
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)
    if not os.path.isfile(args.deck):
        print(f"deck not found: {args.deck}")
        return 2
    payload = build(args.deck, args.plan, args.map_path, args.log, args.deviations,
                    args.ooxml, args.render_diff)
    if args.out:
        pptlib.write_json(args.out, payload)
    import json
    print(json.dumps(payload["summary"], ensure_ascii=False, indent=2, sort_keys=True))
    return 0


if __name__ == "__main__":
    sys.exit(main())