"""run_selftest.py -- build stress decks, run each three times, prove stability.

CLI
    python selftest/run_selftest.py [--out /tmp/ppt-template-fitter-test_report.json] [--repeat 3] [--workdir DIR] [--keep]

Cases
    case_01_normal            示例模板（改名版式）+ 示例论文，正常路径
    case_02_minimal_template  只保留 Blank / Title Only 的模板 + 双图长段落论文：
                              没有图片占位符、没有副标题占位符、页面会溢出，
                              用来验证"缺什么就记什么"，而不是崩掉
    case_03_fixed_12          case 固定 12 页的论文：公式只给 8 页，必须精确拆到 12
    case_04_adapt_deck        给定一份 8 页错版式 deck：只改版式，逐页内容签名不变
    case_05_target_6_compact  目标 6 页、初始计划 8 页：删目录页 + 合并相邻小节，
                              断言 PDF 页数、result.page_count 与 pages 长度一致
    case_06_target_6_infeasible
                              目标 6 页、每节 5 条要点：不能合并到 6 页，
                              断言 status 不是 pass，且 failures/limits 写明原因
    case_07_pymupdf_fallback PyMuPDF 不可用时走现有 PDF 文本/未知回退，不因缺少该依赖变成 failed
    case_08_bad_input        缺输入/非法 contract JSON 时仍写出 failed 的 result.json（含 evidence/notes），rc=2

Each run lands in the same directory, so a second run must overwrite cleanly.
Idempotency is judged on `pptlib.deck_fingerprint` (layout, geometry, text),
not on zip bytes.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
PACKAGE = os.path.dirname(HERE)
sys.path.insert(0, PACKAGE)

import contract_guard  # noqa: E402
import plan_pages  # noqa: E402
import pptlib  # noqa: E402
import render_diff  # noqa: E402
import run_pipeline  # noqa: E402


def build_normal_template(path):
    sys.path.insert(0, os.path.join(PACKAGE, "examples"))
    import build_example_template
    return build_example_template.build_template(path)


def stage_example_paper(assets_dir):
    """Copy the example paper next to a freshly drawn figure.

    The paper refers to `figure_example.png` relatively, and binaries are not
    shipped in the package, so the figure has to be rebuilt for every run.
    """
    sys.path.insert(0, os.path.join(PACKAGE, "examples"))
    import build_example_template
    build_example_template.build_figure(os.path.join(assets_dir, "figure_example.png"))
    staged = os.path.join(assets_dir, "paper_example.md")
    shutil.copy(os.path.join(PACKAGE, "examples", "paper_example.md"), staged)
    return staged


def build_minimal_template(path):
    """Keep two layouts only, to force every fallback path.

    Layouts are dropped through the master's `sldLayoutIdLst` and the matching
    relationship, so the saved package really only carries `Blank` and
    `Title Only`; a template like this has no picture and no subtitle
    placeholder at all.
    """
    from pptx import Presentation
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
    sys.path.insert(0, os.path.join(PACKAGE, "examples"))
    import build_example_template
    build_example_template.rewrite_theme_fonts(path)
    return path


def build_twelve_page_paper(path):
    """Six sections, three bullets each: the formula says 8 pages, the case says 12."""
    sections = [
        ("研究背景", ["高盐体系下工业酶失活同时存在构象与聚集两种机制",
                       "已有报道多在单一盐浓度下测试，跨浓度区间不可比",
                       "本工作在同一批酶样上做连续滴定，排除批次差异"]),
        ("材料与方法", ["以 0.1 摩尔每升为步长，从 0 到 4 摩尔每升连续改变盐浓度",
                         "每个浓度点重复五次并取中位数作为该点活性",
                         "圆二色谱跟踪二级结构，温度恒定为 25 摄氏度"]),
        ("活性结果", ["1 摩尔每升以内活性基本保持，斜率在误差范围内",
                       "超过 2 摩尔每升后活性快速下降，呈明显拐点",
                       "3.5 摩尔每升时只剩初始活性的百分之十二"]),
        ("谱学证据", ["alpha 螺旋含量与活性在同一盐浓度区间同步下降",
                       "215 纳米处的负峰随盐浓度升高而减弱",
                       "峰位没有明显位移，说明不是整体解折叠"]),
        ("讨论", ["聚集只在 3 摩尔每升以上才明显，属于次要机制",
                   "工业应用上限建议设在 2.5 摩尔每升附近",
                   "配合渗透保护剂可再提高约 0.5 摩尔每升的耐受"]),
        ("结论", ["高盐失活以构象变化为主，聚集是次要机制",
                   "工艺窗口建议设在 2.5 摩尔每升以下",
                   "后续将用定点突变验证关键构象位点"]),
    ]
    lines = ["# 高盐环境下酶活性的稳定性评估", "", "作者：示例作者 D", ""]
    for heading, bullets in sections:
        lines.extend([f"## {heading}", ""])
        lines.extend(f"- {item}" for item in bullets)
        lines.append("")
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write("\n".join(lines))
    return path


def build_six_section_paper(path, bullets_per_section):
    """Six sections, no figures: the plan needs cover + outline + six pages."""
    sections = ["背景", "方法", "结果", "讨论", "验证", "结论"]
    lines = ["# 目标页数回归样例", "", "作者：测试", ""]
    for index, heading in enumerate(sections):
        lines.extend([f"## {heading}", ""])
        for bullet in range(bullets_per_section):
            lines.append(f"- 第{index + 1}节第{bullet + 1}条要点，内容保持不丢失")
        lines.append("")
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write("\n".join(lines))
    return path


def build_starter_deck(path, figure_path):
    """A handed-over deck in the wrong shape: stock layout everywhere, no design.

    This is the case the task definition calls "an actual starting deck where
    edit/adapt requires one": the content is fine, the layout is not.
    """
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()  # stock 4:3 template, nothing from the target design
    layout = prs.slide_layouts[1]  # "Title and Content"
    pages = [
        ("高盐环境下酶活性的稳定性评估", []),
        ("研究背景", ["工业酶在高盐体系中容易失活",
                       "构象变化与聚集两种机制并存",
                       "跨浓度区间的可比性需要连续滴定"]),
        ("方法", ["0 到 4 摩尔每升连续改变盐浓度",
                   "每点重复五次取中位数",
                   "圆二色谱跟踪二级结构"]),
        ("活性结果", ["1 摩尔每升以内活性保持",
                       "2 摩尔每升以上快速下降"]),
        ("圆二色谱", []),
        ("讨论", ["聚集只在 3 摩尔每升以上明显",
                   "工艺上限建议 2.5 摩尔每升"]),
        ("局限", ["未做定点突变验证",
                   "单一酶种，外推需谨慎"]),
        ("结论", ["失活以构象变化为主", "工艺窗口设在 2.5 摩尔每升以下"]),
    ]
    for index, (title, bullets) in enumerate(pages):
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = title
        body = slide.placeholders[1]
        if index == 4:
            slide.shapes.add_picture(figure_path, Inches(0.8), Inches(1.8), width=Inches(6.2))
            body.text_frame.text = ""
        else:
            frame = body.text_frame
            frame.text = ""
            for position, bullet in enumerate(bullets):
                paragraph = frame.paragraphs[0] if position == 0 else frame.add_paragraph()
                paragraph.text = bullet
    prs.save(path)
    return path


def build_stress_paper(path, figure_dir):
    """Two figures, long paragraphs, a section without bullets."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import numpy as np

    rng = np.random.default_rng(21)
    for index in (1, 2):
        figure, axis = plt.subplots(figsize=(7, 3))
        axis.plot(np.linspace(0, 6, 60), rng.normal(0, 1, 60).cumsum(), label=f"run {index}")
        axis.legend(frameon=False)
        figure.tight_layout()
        figure.savefig(os.path.join(figure_dir, f"fig{index}.png"), dpi=180)
        plt.close(figure)

    text = """# 高盐环境下酶活性的稳定性评估

作者：示例作者 C

## 研究背景

工业酶在高盐反应体系中容易失活，失活机理既有构象变化也有聚集，两种机制的相对贡献随盐浓度改变，因此需要分别测量并给出定量结论。

已有报道多在单一盐浓度下测试，跨浓度区间的可比性差，本工作在同一批次酶样上做连续滴定，避免批次差异干扰结论。

## 方法

我们以 0.1 摩尔每升为步长，从 0 到 4 摩尔每升连续改变氯化钠浓度，每个浓度点重复五次，取中位数作为该点的活性值，并用圆二色谱跟踪二级结构变化。

- 反应温度恒定在 25 摄氏度，避免温度与盐浓度的交互
- 活性用初始速率表征，避免产物抑制的干扰
- 每个样本在测量前统一透析，去除储存缓冲液的影响

## 结果

活性在 1 摩尔每升以内基本保持，超过 2 摩尔每升后快速下降，3.5 摩尔每升时只剩初始活性的百分之十二。

![](fig1.png)

**图 1.** 盐浓度滴定的活性曲线。

圆二色谱显示 alpha 螺旋含量在同一区间同步下降，说明构象变化是主要机制。

![](fig2.png)

**图 2.** 圆二色谱随盐浓度的变化。

## 讨论

聚集只在 3 摩尔每升以上才明显，因此工业应用的上限应设在 2.5 摩尔每升附近，并配合渗透保护剂使用。

## 结论

高盐失活以构象变化为主，聚集是次要机制，工艺窗口建议设在 2.5 摩尔每升以下。
"""
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(text)
    return path


def build_prefilled_template(base, target):
    """Template that already carries sample slides and notes; real decks often do."""
    from pptx import Presentation
    prs = Presentation(base)
    layout = prs.slide_layouts[1]
    for index, label in enumerate(("旧示例页一", "旧示例页二"), start=1):
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = label
        body = next((ph for ph in slide.placeholders if ph.placeholder_format.idx != 0), None)
        if body is not None:
            body.text_frame.text = f"模板自带旧内容 {index}，应由本次生成替换"
        slide.notes_slide.notes_text_frame.text = f"模板旧备注 {index}"
    prs.save(target)
    return target


def build_missing_font_template(base, target):
    """Rewrite theme typefaces to a family that is not installed on this machine."""
    import re
    import zipfile
    with zipfile.ZipFile(base, "r") as source, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as sink:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "ppt/theme/theme1.xml":
                text = data.decode("utf-8")
                text = re.sub(r'typeface="[^"]+"', 'typeface="MissingFontFamilyXYZ"', text)
                data = text.encode("utf-8")
            sink.writestr(info, data)
    return target


def build_long_title_paper(assets_dir, target):
    source = os.path.join(PACKAGE, "examples", "paper_example.md")
    lines = pptlib.read_text(source).splitlines()
    lines[0] = "# 微流控芯片上细菌趋化行为的定量表征与单细胞水平的时空动力学分析及高盐环境稳定性评估"
    with open(target, "w", encoding="utf-8", newline="\n") as handle:
        handle.write("\n".join(lines) + "\n")
    return target


def build_table_paper(target):
    text = """# 表格与备注回归样例

作者：测试作者 T

## 研究背景

酶活性在高盐环境中会下降，需要同时给出定量数据表和讲解备注。

- 盐浓度范围为零到四摩尔每升
- 每个浓度点重复五次

## 实验结果

| 盐浓度 | 相对活性 | 现象 |
| --- | --- | --- |
| 0 M | 100% | 基准 |
| 1 M | 96% | 基本稳定 |
| 3 M | 18% | 明显失活 |

**表 1.** 盐浓度与相对活性汇总表。

## 结论

- 高盐条件会显著降低酶活性
- 工艺窗口建议控制在二点五摩尔每升以下
"""
    with open(target, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(text)
    return target


def run_boundary_case(name, template_path, paper_path, workdir):
    out_dir = os.path.join(workdir, name, "out")
    work_dir = os.path.join(workdir, name, "work")
    try:
        result = run_pipeline.run(template_path, paper_path, out_dir, baseline=False, work_dir=work_dir)
        error = None
    except Exception as exc:  # pragma: no cover
        result = {}
        error = str(exc)
    fill_log = {}
    log_path = result.get("fill_log")
    if log_path and os.path.isfile(log_path):
        fill_log = pptlib.read_json(log_path)
    adaptation = result.get("adaptation_evidence") or {}
    font_info = adaptation.get("theme_fonts") or {}
    table_info = adaptation.get("tables") or {}
    notes_info = adaptation.get("notes") or {}
    return {
        "case": name,
        "error": error,
        "status": result.get("status"),
        "pages": len(result.get("pages") or []),
        "page_count": result.get("page_count"),
        "failures": [item.get("check") for item in (result.get("failures") or [])],
        "uncertainties": len(result.get("uncertainties") or []),
        "content_delivery_rate": (result.get("content_delivery") or {}).get("content_delivery_rate"),
        "template_slides_removed": fill_log.get("template_slides_removed"),
        "output_hygiene_clean": (result.get("output_hygiene") or {}).get("clean"),
        "placeholder_warnings": ((result.get("ooxml_chain") or {}).get("placeholder_audit") or {}).get(
            "summary", {}).get("warnings_count"),
        "font_substitution_status": font_info.get("font_substitution_status"),
        "pdf_fonts_not_matching_theme": font_info.get("pdf_fonts_not_matching_theme"),
        "table_count": table_info.get("table_count"),
        "table_plan_matches": table_info.get("plan_matches"),
        "notes_pages": notes_info.get("pages_with_text"),
        "title_wrap_ok": ((result.get("title_wrap") or {}).get("ok")),
        "diagnostic_only": result.get("status") in ("pass", "partial"),
    }


def run_case(case_dir, template_path, paper_path, repeat, expect, slide_count=None, adapt_source=None,
             repeat_override=None):
    if repeat_override is not None:
        repeat = repeat_override
    runs = []
    for index in range(1, repeat + 1):
        out_dir = os.path.join(case_dir, f"run{index}")
        try:
            result = run_pipeline.run(template_path, paper_path, out_dir,
                                      slide_count=slide_count, adapt_source=adapt_source,
                                      baseline=False,
                                      work_dir=os.path.join(os.path.dirname(out_dir),
                                                            f"work_run{index}"))
            error = None
        except Exception as exc:  # pragma: no cover
            result = {}
            error = f"{exc}\n{traceback.format_exc()[-600:]}"
        deck = os.path.join(out_dir, "presentation.pptx")
        check_path = result.get("deck_check")
        deck_summary = {}
        if check_path and os.path.isfile(check_path):
            deck_summary = pptlib.read_json(check_path)["summary"]
        expected_pdf = os.path.join(out_dir, "presentation.pdf")
        runs.append({
            "run": index,
            "error": error,
            "status": result.get("status"),
            "pages": len(result.get("pages") or []),
            "page_count": result.get("page_count"),
            "pdf_path_basename": os.path.basename(result.get("pdf_path") or ""),
            "pdf_path_matches": result.get("pdf_path") == expected_pdf if result.get("page_count") is not None
            else result.get("pdf_path") in ("", None),
            "pdf_page_count": result.get("pdf_page_count"),
            "page_count_source": result.get("page_count_source"),
            "page_count_match": result.get("page_count_match"),
            "slide_count_target": result.get("slide_count_target"),
            "slide_count_actual": result.get("slide_count_actual"),
            "slide_count_feasible": result.get("slide_count_feasible"),
            "slide_count_adjustments": result.get("slide_count_adjustments"),
            "failure_checks": [item.get("check") for item in (result.get("failures") or [])],
            "limits": result.get("limits"),
            "content_preserved": (result.get("adapt") or {}).get("content_preserved"),
            "layout_changes": (result.get("adapt") or {}).get("layout_changes"),
            "failures": len(result.get("failures") or []),
            "uncertainties": len(result.get("uncertainties") or []),
            "converter": (result.get("environment") or {}).get("converter"),
            "text_reader": (result.get("environment") or {}).get("text_reader"),
            "output_hygiene": result.get("output_hygiene"),
            "overflow_compression": result.get("overflow_compression"),
            "render_matched": sum(1 for page in (result.get("pages") or [])
                                  if page.get("render") == "matched"),
            "content_delivery_rate": (result.get("content_delivery") or {}).get("content_delivery_rate"),
            "slot_fill_rate": deck_summary.get("slot_fill_rate"),
            "layout_match_rate": deck_summary.get("layout_match_rate"),
            "placement_violations": deck_summary.get("placement_violations"),
            "warnings": deck_summary.get("warnings"),
            "deck_sha256": pptlib.sha256_file(deck) if os.path.isfile(deck) else None,
            "deck_fingerprint": pptlib.deck_fingerprint(deck) if os.path.isfile(deck) else None,
            # deterministic report: no wall-clock timestamp or per-run elapsed
            # seconds, so repeated builds produce byte-identical reports
        })
    fingerprints = {item["deck_fingerprint"] for item in runs}
    statuses = {item["status"] for item in runs}
    idempotent = len(fingerprints) == 1 and len(statuses) == 1 and None not in fingerprints
    expectation_met = True
    if expect.get("status"):
        expectation_met = statuses == {expect["status"]}
    if expect.get("status_not_pass"):
        expectation_met = expectation_met and all(item["status"] != "pass" for item in runs)
    if expect.get("min_pages") is not None:
        expectation_met = expectation_met and all(item["pages"] >= expect["min_pages"] for item in runs)
    if expect.get("pages_exact") is not None:
        expectation_met = expectation_met and all(item["pages"] == expect["pages_exact"] for item in runs)
    if expect.get("page_count") is not None:
        expectation_met = expectation_met and all(item["page_count"] == expect["page_count"] for item in runs)
    if expect.get("page_count_matches_pages"):
        expectation_met = expectation_met and all(
            item["page_count"] is not None and item["page_count"] == item["pages"] for item in runs)
    expectation_met = expectation_met and all(
        item["pdf_path_matches"] is True
        and (item["pdf_page_count"] == item["page_count"] if item["page_count"] is not None
             else item["pdf_page_count"] == 0)
        for item in runs)
    if expect.get("failure_check"):
        expectation_met = expectation_met and all(
            expect["failure_check"] in (item["failure_checks"] or []) for item in runs)
    if expect.get("limits_present"):
        expectation_met = expectation_met and all(bool(item["limits"]) for item in runs)
    if not any(key != "note" for key in expect):
        expectation_met = None
    if expectation_met is not None and expect.get("content_delivery") is not None:
        expectation_met = expectation_met and all(
            (item["content_delivery_rate"] or 0) >= expect["content_delivery"] for item in runs)
    if expectation_met is not None and expect.get("render_matched_all") is not None:
        expectation_met = expectation_met and all(
            item["render_matched"] == item["pages"] for item in runs)
    if expectation_met is not None and expect.get("content_preserved") is not None:
        expectation_met = expectation_met and all(
            item["content_preserved"] is True for item in runs)
    if expectation_met is not None and expect.get("layout_changes_min") is not None:
        expectation_met = expectation_met and all(
            (item["layout_changes"] or 0) >= expect["layout_changes_min"] for item in runs)
    if expectation_met is not None and expect.get("placement_clean") is not None:
        expectation_met = expectation_met and all(
            (item["placement_violations"] or 0) == 0 for item in runs)
    return {
        "runs": runs,
        "idempotent": idempotent,
        "byte_identical": len({item["deck_sha256"] for item in runs}) == 1,
        "expectation": expect,
        "expectation_met": expectation_met,
        "distinct_fingerprints": len(fingerprints),
    }


def package_snapshot():
    """Count the files that would ship: no caches, no temporary run directories."""
    files = []
    for base, dirs, names in os.walk(PACKAGE):
        dirs[:] = sorted(d for d in dirs if d not in
                         {".git", "__pycache__", ".pytest_cache", "_tmp", "dist"})
        for name in names:
            if name.endswith((".pyc", ".pyo")):
                continue
            files.append(os.path.join(base, name))
    return {"files": len(files), "bytes": sum(os.path.getsize(path) for path in files)}


def main(argv=None):
    parser = argparse.ArgumentParser(description="two stress decks, three runs each")
    parser.add_argument("--out", default=os.path.join(tempfile.gettempdir(),
                                                      "ppt-template-fitter-test_report.json"))
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--workdir", default=None)
    parser.add_argument("--keep", action="store_true")
    args = parser.parse_args(argv)

    workdir = args.workdir or tempfile.mkdtemp(prefix="ppt-fitter-selftest-")
    assets = os.path.join(workdir, "assets")
    os.makedirs(assets, exist_ok=True)

    before_examples = package_snapshot()
    normal_template = build_normal_template(os.path.join(assets, "template_normal.pptx"))
    minimal_template = build_minimal_template(os.path.join(assets, "template_minimal.pptx"))
    normal_paper = stage_example_paper(assets)
    after_examples = package_snapshot()
    example_untouched = before_examples == after_examples
    stress_paper = build_stress_paper(os.path.join(assets, "paper_stress.md"), assets)

    cases = []
    normal = run_case(os.path.join(workdir, "case_01_normal"), normal_template, normal_paper,
                      args.repeat, {"status": "pass", "content_delivery": 1.0, "render_matched_all": True,
                                    "note": "正常模板与正常论文应全过，且每条论文要点都要落到具体页"})
    cases.append(dict(normal, case_id="case_01_normal"))
    minimal = run_case(os.path.join(workdir, "case_02_minimal_template"), minimal_template,
                       stress_paper, args.repeat,
                       {"status": "partial", "min_pages": 8,
                        "note": "模板只有 Blank / Title Only：没有图片、正文、副标题占位符，"
                                "应当仍然产出完整页数、每个替代位置都写进 fill_log，状态降为 partial"})
    cases.append(dict(minimal, case_id="case_02_minimal_template"))

    twelve_paper = build_twelve_page_paper(os.path.join(assets, "paper_twelve.md"))
    fixed12 = run_case(os.path.join(workdir, "case_03_fixed_12"), normal_template, twelve_paper,
                       args.repeat,
                       {"status": "pass", "pages_exact": 12, "content_delivery": 1.0,
                        "placement_clean": True,
                        "note": "case 固定 12 页：计划公式只给 8 页，必须靠拆页精确到 12，且不多不少"},
                       slide_count=12)
    cases.append(dict(fixed12, case_id="case_03_fixed_12"))

    starter = build_starter_deck(os.path.join(assets, "starter_deck.pptx"),
                                 os.path.join(assets, "figure_example.png"))
    adapted = run_case(os.path.join(workdir, "case_04_adapt_deck"), normal_template, None,
                       args.repeat,
                       {"status": "partial", "failure_check": "font_substitution",
                        "pages_exact": 8, "content_preserved": True,
                        "layout_changes_min": 6, "placement_clean": True,
                        "note": "给定一份 8 页错版式默认字体 deck：改版式不改内容，逐页内容签名必须一致；"
                                "默认主题字体在本机缺失须显式 partial 并记 font_substitution"},
                       adapt_source=starter)
    cases.append(dict(adapted, case_id="case_04_adapt_deck"))

    compact_paper = build_six_section_paper(os.path.join(assets, "paper_compact.md"), 1)
    compact = run_case(os.path.join(workdir, "case_05_target_6_compact"), normal_template, compact_paper,
                       args.repeat,
                       {"status": "pass", "pages_exact": 6, "page_count": 6,
                        "page_count_matches_pages": True, "content_delivery": 1.0,
                        "note": "目标 6 页、初始计划 8 页：先删目录页，再合并两个相邻小节，"
                                "所有要点保留；PDF 页数、result.page_count 与 pages 长度必须一致"},
                       slide_count=6, repeat_override=1)
    cases.append(dict(compact, case_id="case_05_target_6_compact"))

    tight_paper = build_six_section_paper(os.path.join(assets, "paper_tight.md"), 5)
    tight = run_case(os.path.join(workdir, "case_06_target_6_infeasible"), normal_template, tight_paper,
                     args.repeat,
                     {"status_not_pass": True, "pages_exact": 7, "page_count": 7,
                      "page_count_matches_pages": True, "failure_check": "slide_count_infeasible",
                      "limits_present": True,
                      "note": "目标 6 页、每节 5 条要点：合并任两节都会超过每页 5 条上限，"
                              "必须如实报 blocking，不能自报 pass"},
                     slide_count=6, repeat_override=1)
    cases.append(dict(tight, case_id="case_06_target_6_infeasible"))

    summary = {
        "cases": len(cases),
        "repeat": args.repeat,
        "idempotent_cases": sum(1 for case in cases if case["idempotent"]),
        "byte_identical_cases": sum(1 for case in cases if case["byte_identical"]),
        "expectations_met": sum(1 for case in cases if case["expectation_met"]),
        "decks_produced": sum(1 for case in cases if case["runs"][-1]["deck_fingerprint"]),
        "converters_used": sorted({run["converter"] for case in cases for run in case["runs"]
                                   if run["converter"]}),
        "package_files": before_examples["files"],
        "package_unchanged_after_example": example_untouched,
        "ok": all(case["idempotent"] for case in cases) and
              all(case["expectation_met"] for case in cases) and example_untouched,
    }

    # negative control: break the clean deck five ways and require the same
    # batch_check to fire. Without this, "15 warnings -> 0" could just mean the
    # checks were switched off.
    import negative_control
    control = negative_control.run(normal_template, normal_paper, os.path.join(workdir, "negative_control"))
    summary["negative_control"] = control["summary"]
    summary["ok"] = summary["ok"] and control["summary"]["ok"]

    # title wrapping: every line must be a contiguous slice and every cut must
    # fall outside a protected word. The last probe is a deliberately bad wrap
    # ("定量表" / "征") and must be rejected.
    import fit_text
    title_cases = [
        "微流控芯片上细菌趋化行为的定量表征",
        "微流控芯片上细菌趋化行为的定量表征与单细胞水平的时空动力学分析",
        "A microfluidic device for bacterial chemotaxis at 25 C",
    ]
    title_rows = []
    for text in title_cases:
        decision = fit_text.title_layout(text, 12.1, 0.9)
        check = fit_text.title_lines_valid(text, decision["lines"])
        title_rows.append({"title": text, "size_pt": decision["size_pt"],
                           "lines": decision["lines"], "boundary_ok": check["ok"],
                           "cuts_ok": decision["cuts_ok"], "total_lines": decision["total_lines"]})
    narrow = "微流控芯片上细菌趋化行为的定量表征与单细胞水平的时空动力学分析"
    narrow_decision = fit_text.title_layout(narrow, 4.0, 1.2)
    narrow_check = fit_text.title_lines_valid(narrow, narrow_decision["lines"])
    title_rows.append({"title": narrow, "size_pt": narrow_decision["size_pt"],
                       "lines": narrow_decision["lines"], "boundary_ok": narrow_check["ok"],
                       "cuts_ok": narrow_decision["cuts_ok"],
                       "total_lines": narrow_decision["total_lines"],
                       "box_in": {"width": 4.0, "height": 1.2}})
    bad = fit_text.title_lines_valid("微流控芯片上细菌趋化行为的定量表征",
                                     ["微流控芯片上细菌趋化行为的定量表", "征"])
    summary["title_wrap"] = {
        "cases": len(title_rows),
        "all_boundaries_ok": all(row["boundary_ok"] and row["cuts_ok"] for row in title_rows),
        "wrapped_case_present": any(row["total_lines"] > 1 for row in title_rows),
        "bad_wrap_rejected": not bad["ok"],
        "bad_wrap_problems": bad["problems"],
        "rows": title_rows,
        "ok": all(row["boundary_ok"] and row["cuts_ok"] for row in title_rows)
              and not bad["ok"] and any(row["total_lines"] > 1 for row in title_rows),
    }
    summary["ok"] = summary["ok"] and summary["title_wrap"]["ok"]

    # role probe: rename every layout to "Layout NN" and require the same
    # structural roles. A platform template will not use our words.
    import probe_template
    from pptx import Presentation
    base = probe_template.probe(normal_template)
    renamed_prs = Presentation(normal_template)
    for position, layout in enumerate(renamed_prs.slide_layouts):
        layout._element.cSld.set("name", "Layout %02d" % position)
    renamed_path = os.path.join(workdir, "renamed_template.pptx")
    renamed_prs.save(renamed_path)
    renamed = probe_template.probe(renamed_path)

    def role_types(probe, role):
        index = probe["roles"][role]["layout_index"]
        if index is None:
            return set()
        return set(probe["layouts"][index]["types"])

    role_rows = {}
    for role in ("cover", "content", "picture"):
        role_rows[role] = {
            "layout_index_base": base["roles"][role]["layout_index"],
            "layout_index_renamed": renamed["roles"][role]["layout_index"],
            "types": sorted(role_types(renamed, role)),
            "name_hit_renamed": renamed["roles"][role].get("name_hit"),
        }
    role_ok = (
        role_rows["cover"]["layout_index_base"] == role_rows["cover"]["layout_index_renamed"]
        and role_rows["content"]["layout_index_base"] == role_rows["content"]["layout_index_renamed"]
        and role_rows["picture"]["layout_index_base"] == role_rows["picture"]["layout_index_renamed"]
        and any("CENTER_TITLE" in kind for kind in role_rows["cover"]["types"])
        and any("SUBTITLE" in kind for kind in role_rows["cover"]["types"])
        and any("BODY" in kind or "OBJECT" in kind for kind in role_rows["content"]["types"])
        and any("PICTURE" in kind for kind in role_rows["picture"]["types"])
        and not any(row["name_hit_renamed"] for row in role_rows.values())
    )
    summary["role_probe"] = {
        "renamed_layouts": len(renamed_prs.slide_layouts),
        "rows": role_rows,
        "ok": role_ok,
        "definition": "roles are resolved by placeholder types and geometry; the name is a 0.5-point "
                      "tie-breaker, so renaming every layout must not change the chosen index",
    }
    summary["ok"] = summary["ok"] and role_ok

    # diagnostic evidence: placeholder chain, theme fonts and per-page
    # overflow/compression records must exist on the normal case, while never
    # becoming a separate pass/fail gate in run_pipeline.py
    normal_result_path = os.path.join(workdir, "case_01_normal", "run1", "result.json")
    normal_result = pptlib.read_json(normal_result_path) if os.path.isfile(normal_result_path) else {}
    normal_work = normal_result.get("work_dir") or os.path.join(workdir, "case_01_normal", "work_run1")
    ooxml_report = (pptlib.read_json(os.path.join(normal_work, "ooxml_chain.json"))
                    if os.path.isfile(os.path.join(normal_work, "ooxml_chain.json")) else {})
    overflow_report = (pptlib.read_json(os.path.join(normal_work, "overflow_compression.json"))
                       if os.path.isfile(os.path.join(normal_work, "overflow_compression.json")) else {})
    ph_summary = (ooxml_report.get("placeholder_audit") or {}).get("summary") or {}
    tf_summary = (ooxml_report.get("theme_font_audit") or {}).get("summary") or {}
    overflow_pages = overflow_report.get("pages") or []
    diagnostic_ok = bool(
        ooxml_report.get("all_pass") is True
        and ph_summary.get("slide_placeholders", 0) > 0
        and ph_summary.get("matched_layout") == ph_summary.get("slide_placeholders")
        and ph_summary.get("matched_master") == ph_summary.get("slide_placeholders")
        and tf_summary.get("run_font_families", 0) > 0
        and len(overflow_pages) == 8
        and all(all(key in page for key in ("title", "body", "overflow_audits"))
                for page in overflow_pages)
    )
    summary["diagnostic_audits"] = {
        "ok": diagnostic_ok,
        "placeholder_summary": ph_summary,
        "theme_font_summary": tf_summary,
        "overflow_pages": len(overflow_pages),
        "overflow_summary": overflow_report.get("summary"),
        "effect": "overflow evidence remains diagnostic; placeholder/master inheritance and theme-font audits are blocking gates, font substitution forces partial",
    }
    summary["ok"] = summary["ok"] and diagnostic_ok

    # PyMuPDF missing: the render comparison must fall back or report unknown,
    # never turn into status=failed. The same run also proves stray output files
    # are quarantined and the final output dir holds the three deliverables.
    fallback_root = os.path.join(workdir, "pymupdf_fallback")
    fallback_out = os.path.join(fallback_root, "out")
    os.makedirs(fallback_out, exist_ok=True)
    for stale_name in ("old_deck.pptx", "notes.txt", "render_diff.json"):
        with open(os.path.join(fallback_out, stale_name), "wb") as sink:
            sink.write(b"stale-artifact-for-selftest")
    original_pymupdf_module = render_diff.pymupdf_module
    try:
        render_diff.pymupdf_module = lambda: None
        fallback_result = run_pipeline.run(
            normal_template, normal_paper, fallback_out, baseline=False,
            work_dir=os.path.join(fallback_root, "work"))
    finally:
        render_diff.pymupdf_module = original_pymupdf_module
    fb_hygiene = fallback_result.get("output_hygiene") or {}
    fallback_ok = bool(
        fallback_result.get("status") in ("pass", "partial")
        and fallback_result.get("status") != "failed"
        and not fallback_result.get("error")
        and len(fallback_result.get("pages") or []) == 8
        and fb_hygiene.get("clean") is True
        and fb_hygiene.get("files") == ["presentation.pdf", "presentation.pptx", "result.json"]
        and fallback_result.get("export_pdf") == os.path.join(fallback_out, "presentation.pdf")
        and fallback_result.get("pdf_path") == os.path.join(fallback_out, "presentation.pdf")
        and fallback_result.get("pdf_page_count") == 8
        and os.path.isfile(os.path.join(fallback_out, "presentation.pdf"))
        and set(fb_hygiene.get("quarantined") or []) >= {"old_deck.pptx", "notes.txt", "render_diff.json"}
        and ((fallback_result.get("environment") or {}).get("probes") or {}).get("pymupdf") is None
    )
    summary["pymupdf_fallback"] = {
        "ok": fallback_ok,
        "status": fallback_result.get("status"),
        "failures": len(fallback_result.get("failures") or []),
        "uncertainties": len(fallback_result.get("uncertainties") or []),
        "text_reader": (fallback_result.get("environment") or {}).get("text_reader"),
        "page_count_source": fallback_result.get("page_count_source"),
        "pymupdf_probe": ((fallback_result.get("environment") or {}).get("probes") or {}).get("pymupdf"),
        "output_hygiene": fb_hygiene,
        "definition": "render_diff.pymupdf_module is temporarily replaced by None; the pipeline must "
                      "fall back or report unknown/partial, never failed, and quarantine every stray output file",
    }
    summary["ok"] = summary["ok"] and fallback_ok

    # PDF fault regression: a briefly locked/unreadable export must be retried
    # and recovered, while a genuinely corrupt PDF must fail honestly instead of
    # hiding behind page_count=null + partial.
    valid_pdf = normal_result.get("export_pdf")
    normal_deck = normal_result.get("pptx") or os.path.join(
        workdir, "case_01_normal", "run1", "presentation.pptx")
    normal_prs = Presentation(normal_deck)

    original_inspect = render_diff.inspect_pdf
    probe_state = {"calls": 0}

    def flaky_inspect(pdf_path):
        probe_state["calls"] += 1
        if probe_state["calls"] <= 2:
            return {"path": os.path.abspath(pdf_path), "exists": True, "bytes": 0,
                    "openable": False, "page_count": None, "readable": False,
                    "reader": "simulated", "reader_available": True,
                    "error": "simulated temporary unreadable pdf"}
        return original_inspect(pdf_path)

    validation_log = []
    try:
        render_diff.inspect_pdf = flaky_inspect
        wait_ok, last_probe = render_diff.wait_for_readable_pdf(
            valid_pdf, attempts=4, retry_delay=0.01, log=validation_log)
    finally:
        render_diff.inspect_pdf = original_inspect
    validation_ok = bool(
        wait_ok and last_probe.get("readable")
        and last_probe.get("page_count") == 8
        and [row.get("readable") for row in validation_log] == [False, False, True]
    )

    original_read_text = render_diff.read_text
    read_state = {"calls": 0}

    def flaky_read_text(pdf_path, preferred="auto"):
        read_state["calls"] += 1
        if read_state["calls"] == 1:
            return None, "simulated transient pdf read lock", []
        return original_read_text(pdf_path, preferred)

    try:
        render_diff.read_text = flaky_read_text
        transient_measure = render_diff.compare_with_retry(
            normal_deck, valid_pdf, normal_prs, "auto",
            attempts=render_diff.PDF_READ_ATTEMPTS, retry_delay=0.01)
    finally:
        render_diff.read_text = original_read_text
    transient_ok = bool(
        transient_measure.get("status") == "measured"
        and transient_measure.get("ok") is True
        and transient_measure.get("pdf_page_count") == 8
        and transient_measure.get("measurement_attempts") == 2
        and read_state["calls"] == 2
        and len(transient_measure.get("measurement_retries") or []) == 1
    )

    corrupt_dir = os.path.join(workdir, "pdf_fault_corrupt")
    os.makedirs(corrupt_dir, exist_ok=True)
    corrupt_pdf = os.path.join(corrupt_dir, "broken.pdf")
    with open(corrupt_pdf, "wb") as handle:
        handle.write(b"%PDF-1.4\n1 0 obj\n<< /Type /Catalog >>\nendobj\nnot-a-valid-pdf\n")
    corrupt_measure = render_diff.compare_with_retry(
        normal_deck, corrupt_pdf, normal_prs, "auto", attempts=3, retry_delay=0.01)
    corrupt_ok = bool(
        corrupt_measure.get("status") == "failed"
        and corrupt_measure.get("ok") is False
        and corrupt_measure.get("pdf_page_count") is None
        and corrupt_measure.get("measurement_attempts") == 3
        and len(corrupt_measure.get("measurement_retries") or []) == 3
    )

    original_convert = render_diff.convert_with_libreoffice
    corrupt_out = os.path.join(workdir, "pdf_fault_pipeline", "out")
    corrupt_work = os.path.join(workdir, "pdf_fault_pipeline", "work")

    def corrupt_converter(binary, deck, out_dir, **kwargs):
        os.makedirs(out_dir, exist_ok=True)
        fake = os.path.join(out_dir, "corrupt_export.pdf")
        shutil.copyfile(corrupt_pdf, fake)
        return fake

    try:
        render_diff.convert_with_libreoffice = corrupt_converter
        corrupt_pipeline = run_pipeline.run(
            normal_template, normal_paper, corrupt_out, baseline=False,
            work_dir=corrupt_work, converter="libreoffice")
    finally:
        render_diff.convert_with_libreoffice = original_convert
    corrupt_pipeline_checks = [item.get("check") for item in (corrupt_pipeline.get("failures") or [])]
    corrupt_pipeline_ok = bool(
        corrupt_pipeline.get("status") == "fail"
        and corrupt_pipeline.get("all_pass") is False
        and "render_unmeasured" in corrupt_pipeline_checks
        and corrupt_pipeline.get("page_count") is None
        and corrupt_pipeline_checks == ["render_unmeasured"]
    )

    fault_ok = validation_ok and transient_ok and corrupt_ok and corrupt_pipeline_ok
    summary["pdf_fault_regression"] = {
        "ok": fault_ok,
        "temporary_unreadable_validation": {
            "ok": validation_ok,
            "probes": len(validation_log),
            "readable_sequence": [row.get("readable") for row in validation_log],
            "page_count": last_probe.get("page_count") if last_probe else None,
        },
        "temporary_unreadable_measurement": {
            "ok": transient_ok,
            "status": transient_measure.get("status"),
            "pdf_page_count": transient_measure.get("pdf_page_count"),
            "measurement_attempts": transient_measure.get("measurement_attempts"),
            "read_calls": read_state["calls"],
        },
        "corrupt_pdf_measurement": {
            "ok": corrupt_ok,
            "status": corrupt_measure.get("status"),
            "pdf_page_count": corrupt_measure.get("pdf_page_count"),
            "measurement_attempts": corrupt_measure.get("measurement_attempts"),
            "retries": len(corrupt_measure.get("measurement_retries") or []),
        },
        "corrupt_pdf_pipeline": {
            "ok": corrupt_pipeline_ok,
            "status": corrupt_pipeline.get("status"),
            "all_pass": corrupt_pipeline.get("all_pass"),
            "page_count": corrupt_pipeline.get("page_count"),
            "failure_checks": corrupt_pipeline_checks,
        },
        "definition": "a temporarily unreadable/locked PDF is retried until readable; a genuinely "
                      "corrupt PDF still fails with render_unmeasured and status=fail after retries",
    }
    summary["ok"] = summary["ok"] and fault_ok

    # boundary regressions: renamed layouts, duplicate placeholders, empty
    # template, prefilled slides, missing theme font, long title, table + notes.
    # All are measured with the same pipeline; diagnostic fields never decide
    # status in run_pipeline, so the normal cases must stay pass.
    sys.path.insert(0, HERE)
    import probe_variants
    variant_dir = os.path.join(workdir, "probe_variants")
    os.makedirs(variant_dir, exist_ok=True)
    probe_payload = probe_variants.run(out_path=os.path.join(variant_dir, "variants.json"),
                                       workdir=variant_dir)
    dup_template = os.path.join(assets, "template_dup_body.pptx")
    probe_variants.variant_dup_body(normal_template, dup_template)
    empty_template = os.path.join(assets, "template_empty_all.pptx")
    probe_variants.variant_empty_all(normal_template, empty_template)
    prefilled_template = build_prefilled_template(
        normal_template, os.path.join(assets, "template_prefilled.pptx"))
    missing_font_template = build_missing_font_template(
        normal_template, os.path.join(assets, "template_missing_font.pptx"))
    long_paper = build_long_title_paper(assets, os.path.join(assets, "paper_long_title.md"))
    table_paper = build_table_paper(os.path.join(assets, "paper_table_notes.md"))

    boundary_dir = os.path.join(workdir, "boundary")
    os.makedirs(boundary_dir, exist_ok=True)
    boundary_rows = {}
    boundary_rows["duplicate_placeholders"] = run_boundary_case(
        "duplicate_placeholders", dup_template, normal_paper, boundary_dir)
    boundary_rows["empty_template"] = run_boundary_case(
        "empty_template", empty_template, normal_paper, boundary_dir)
    boundary_rows["prefilled_slides"] = run_boundary_case(
        "prefilled_slides", prefilled_template, normal_paper, boundary_dir)
    boundary_rows["missing_font"] = run_boundary_case(
        "missing_font", missing_font_template, normal_paper, boundary_dir)
    boundary_rows["long_title"] = run_boundary_case(
        "long_title", normal_template, long_paper, boundary_dir)
    boundary_rows["table_notes"] = run_boundary_case(
        "table_notes", normal_template, table_paper, boundary_dir)

    boundary_checks = {
        "all_renamed": role_ok,
        "duplicate_placeholders": bool(
            probe_payload["checks"].get("dup_body_keeps_cover_content")
            and boundary_rows["duplicate_placeholders"]["status"] == "pass"
            and boundary_rows["duplicate_placeholders"]["pages"] == 8),
        "empty_template": bool(
            probe_payload["checks"].get("empty_all_keeps_all_three")
            and boundary_rows["empty_template"]["status"] == "pass"
            and boundary_rows["empty_template"]["pages"] == 8),
        "prefilled_slides": bool(
            boundary_rows["prefilled_slides"]["status"] == "pass"
            and boundary_rows["prefilled_slides"]["pages"] == 8
            and boundary_rows["prefilled_slides"]["template_slides_removed"] == 2
            and boundary_rows["prefilled_slides"]["output_hygiene_clean"] is True),
        "missing_font": bool(
            boundary_rows["missing_font"]["status"] == "partial"
            and boundary_rows["missing_font"]["pages"] == 8
            and "font_substitution" in (boundary_rows["missing_font"].get("failures") or [])
            and boundary_rows["missing_font"]["font_substitution_status"]
            in ("substitution_or_fallback_observed", "not_measured")),
        "long_title": bool(
            boundary_rows["long_title"]["status"] == "pass"
            and boundary_rows["long_title"]["pages"] == 8
            and boundary_rows["long_title"]["title_wrap_ok"] is True),
        "table_notes": bool(
            boundary_rows["table_notes"]["status"] == "pass"
            and boundary_rows["table_notes"]["table_count"] == 1
            and boundary_rows["table_notes"]["table_plan_matches"] == 1
            and boundary_rows["table_notes"]["notes_pages"] == boundary_rows["table_notes"]["pages"]
            and boundary_rows["table_notes"]["content_delivery_rate"] == 1.0),
        "corrupt_pdf": fault_ok,
    }
    boundary_ok = all(boundary_checks.values())
    summary["boundary_regression"] = {
        "ok": boundary_ok,
        "checks": boundary_checks,
        "rows": boundary_rows,
        "probe_variants_ok": probe_payload.get("ok"),
        "definition": "all_renamed + duplicate/empty/minimal-template/prefilled/missing-font/long-title/"
                      "table+notes/corrupt-PDF boundary checks; normal boundary decks keep status=pass, "
                      "while missing/substituted font must force partial and corrupt PDF must fail honestly",
    }
    summary["ok"] = summary["ok"] and boundary_ok

    # bad input: missing template and malformed contract JSON both return rc=2
    # and still leave a failed result.json with evidence and notes
    import contextlib
    import io
    bad_cases = []
    bad_contract_path = os.path.join(workdir, "bad_contract.json")
    with open(bad_contract_path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write("{ this is not valid json")
    bad_specs = [
        ("missing_template", [os.path.join(workdir, "missing_template.pptx"), normal_paper,
                              os.path.join(workdir, "bad_input_missing"), "--case-id", "bad_missing"]),
        ("malformed_contract", [normal_template, normal_paper,
                                os.path.join(workdir, "bad_input_contract"),
                                "--contract", bad_contract_path, "--case-id", "bad_contract"]),
    ]
    for name, argv in bad_specs:
        out_dir = argv[2]
        buffer = io.StringIO()
        with contextlib.redirect_stdout(buffer):
            rc = run_pipeline.main(argv)
        result_path = os.path.join(out_dir, "result.json")
        payload = pptlib.read_json(result_path) if os.path.isfile(result_path) else {}
        required_fields = ("case_id", "status", "pptx", "pages", "failures",
                           "uncertainties", "all_pass", "export_pdf", "pdf_path", "pdf_page_count")
        case_ok = bool(
            rc == 2
            and os.path.isfile(result_path)
            and payload.get("status") == "failed"
            and payload.get("all_pass") is False
            and isinstance(payload.get("pages"), list)
            and payload.get("pages") == []
            and isinstance(payload.get("pptx"), str)
            and isinstance(payload.get("failures"), list)
            and isinstance(payload.get("uncertainties"), list)
            and isinstance(payload.get("all_pass"), bool)
            and isinstance(payload.get("export_pdf"), str)
            and payload.get("export_pdf") == ""
            and payload.get("pdf_path") == ""
            and payload.get("pdf_page_count") == 0
            and all(field in payload for field in required_fields)
            and bool(payload.get("evidence"))
            and bool(payload.get("notes"))
            and any(item.get("check") == "bad_input" for item in (payload.get("failures") or []))
        )
        bad_cases.append({
            "case": name, "ok": case_ok, "rc": rc,
            "result_written": os.path.isfile(result_path),
            "status": payload.get("status"),
            "failure_checks": [item.get("check") for item in (payload.get("failures") or [])],
            "has_evidence": bool(payload.get("evidence")),
            "has_notes": bool(payload.get("notes")),
            "pages_is_empty_list": payload.get("pages") == [],
        })
    bad_ok = all(item["ok"] for item in bad_cases)
    summary["bad_input"] = {"ok": bad_ok, "cases": bad_cases,
                            "definition": "bad input returns rc=2 and writes result.json status=failed "
                                          "with evidence/notes, a bad_input failure row and all required "
                                          "failure-contract fields including pages=[]"}
    summary["ok"] = summary["ok"] and bad_ok

    # Failure contract skeleton and empty-paper rejection: no untitled cover,
    # no presentation.pptx, explicit failure code and pages=[] in result.json.
    sentence_parts = plan_pages.split_sentences(
        "处理组浓度为 10.6 mg/L，低剂量组 15.1 mg/L，高剂量组 18.1 mg/L；"
        "线性回归 R² 为 0.87，均方根误差为 2.4 MPa，验证组 R² 为 0.63。"
        "另设 12.4、18.7 与 6.3 三组。")
    sentence_text = " | ".join(sentence_parts)
    sentence_ok = bool(
        all(token in sentence_text
            for token in ("10.6", "15.1", "18.1", "0.87", "2.4", "0.63", "12.4", "18.7", "6.3"))
        and not any(part.strip().endswith(".")
                    and len(part.strip()) > 1
                    and part.strip()[-2].isdigit()
                    for part in sentence_parts)
    )
    summary["sentence_split"] = {
        "ok": sentence_ok,
        "parts": sentence_parts,
        "definition": "decimal points are never sentence boundaries; 10.6/15.1/18.1/0.87/2.4/0.63 and 12.4/18.7/6.3 stay intact",
    }
    summary["ok"] = summary["ok"] and sentence_ok

    empty_paper_path = os.path.join(assets, "paper_empty.md")
    with open(empty_paper_path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write("# 空论文\n\n")
    empty_cases = []
    for name, slide_count in (("empty_no_target", None), ("empty_target_3", 3)):
        out_dir = os.path.join(workdir, name, "out")
        work_dir = os.path.join(workdir, name, "work")
        payload = run_pipeline.run(normal_template, empty_paper_path, out_dir,
                                   slide_count=slide_count, baseline=False, work_dir=work_dir)
        result_path = os.path.join(out_dir, "result.json")
        disk_payload = pptlib.read_json(result_path) if os.path.isfile(result_path) else {}
        checks = [item.get("check") for item in (payload.get("failures") or [])]
        case_ok = bool(
            payload.get("status") == "failed"
            and payload.get("all_pass") is False
            and payload.get("pages") == []
            and disk_payload.get("pages") == []
            and payload.get("pdf_path") == ""
            and payload.get("pdf_page_count") == 0
            and "EMPTY_PAPER" in checks
            and (slide_count is None or "slide_count_infeasible" in checks)
            and not os.path.isfile(os.path.join(out_dir, "presentation.pptx"))
            and not os.path.isfile(os.path.join(out_dir, "presentation.pdf"))
            and os.path.isfile(result_path)
        )
        empty_cases.append({
            "case": name,
            "ok": case_ok,
            "status": payload.get("status"),
            "failure_checks": checks,
            "pages": disk_payload.get("pages"),
            "page_count": disk_payload.get("page_count"),
            "deck_written": os.path.isfile(os.path.join(out_dir, "presentation.pptx")),
        })
    empty_ok = all(item["ok"] for item in empty_cases)
    summary["empty_paper"] = {
        "ok": empty_ok,
        "cases": empty_cases,
        "definition": "empty paper fails before build_plan with EMPTY_PAPER, pages=[] and no untitled cover",
    }
    summary["ok"] = summary["ok"] and empty_ok

    probe_contract = {
        "properties": {
            "case_id": {"type": "string"},
            "status": {"type": "string", "enum": ["pass", "partial", "fail", "failed"]},
            "pptx": {"type": "string"},
            "pages": {"type": "array"},
            "failures": {"type": "array"},
            "uncertainties": {"type": "array"},
            "all_pass": {"type": "boolean"},
            "export_pdf": {"type": "string"},
            "pdf_path": {"type": "string"},
            "pdf_page_count": {"type": "integer"},
        }
    }
    skeleton = contract_guard.apply_failure_defaults(
        {"case_id": "skeleton_probe", "status": "failed",
         "failures": [{"check": "bad_input", "level": "blocking", "detail": "probe"}]},
        probe_contract)
    skeleton_guard = contract_guard.validate(skeleton, probe_contract)
    bad_enum_contract = {"properties": {"status": {"type": "string", "enum": ["failed", "partial"]}}}
    bad_enum_guard = contract_guard.validate({"status": "pass"}, bad_enum_contract)
    contract_ok = bool(
        skeleton_guard.get("ok") is True and skeleton.get("pages") == []
        and isinstance(skeleton.get("export_pdf"), str)
        and isinstance(skeleton.get("pdf_path"), str) and skeleton.get("pdf_path") == ""
        and skeleton.get("pdf_page_count") == 0
        and bad_enum_guard.get("ok") is False and bool(bad_enum_guard.get("enum_violations"))
    )
    summary["failure_contract"] = {
        "ok": contract_ok,
        "guard": skeleton_guard,
        "enum_guard": bad_enum_guard,
        "definition": "contract_guard.apply_failure_defaults yields typed required fields including "
                      "pdf_path/pdf_page_count and pages=[]; validate rejects out-of-enum status labels",
    }
    summary["ok"] = summary["ok"] and contract_ok

    after_selftest = package_snapshot()
    package_untouched = after_selftest == before_examples
    summary["package_unchanged_after_selftest"] = package_untouched
    summary["ok"] = summary["ok"] and package_untouched

    report = {
        "python": sys.version.split()[0],
        "workdir": "selftest/_tmp/selftest_run",
        "summary": summary,
        "cases": cases,
        "negative_control": control,
    }
    # The report ships inside the zip: replace build-machine paths with a stable
    # relative root, never leave a build-machine path in the package.
    replacements = [
        (os.path.abspath(workdir), "selftest/_tmp/selftest_run"),
        (workdir, "selftest/_tmp/selftest_run"),
    ]

    def clean(value):
        if isinstance(value, dict):
            return {key: clean(item) for key, item in value.items()}
        if isinstance(value, list):
            return [clean(item) for item in value]
        if isinstance(value, str):
            for source, target in replacements:
                value = value.replace(source, target)
        return value

    report = clean(report)
    output = args.out if os.path.isabs(args.out) else os.path.join(PACKAGE, args.out)
    pptlib.write_json(output, report)
    if not args.keep:
        shutil.rmtree(workdir, ignore_errors=True)
        report["workdir"] = "removed after the run (use --keep to inspect artefacts)"
    print(json.dumps(summary, ensure_ascii=False, indent=2, sort_keys=True))
    return 0 if summary["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())