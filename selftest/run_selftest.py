"""run_selftest.py -- build two stress decks, run each three times, prove stability.

CLI
    python selftest/run_selftest.py [--out selftest/test_report.json] [--repeat 3] [--workdir DIR] [--keep]

Cases
    case_01_normal            示例模板（改名版式）+ 示例论文，正常路径
    case_02_minimal_template  只保留 Blank / Title Only 的模板 + 双图长段落论文：
                              没有图片占位符、没有副标题占位符、页面会溢出，
                              用来验证"缺什么就记什么"，而不是崩掉
    case_03_fixed_12          case 固定 12 页的论文：公式只给 8 页，必须精确拆到 12
    case_04_adapt_deck        给定一份 8 页错版式 deck：只改版式，逐页内容签名不变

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
import time
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
PACKAGE = os.path.dirname(HERE)
sys.path.insert(0, PACKAGE)

import pptlib  # noqa: E402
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


def run_case(case_dir, template_path, paper_path, repeat, expect, slide_count=None, adapt_source=None):
    runs = []
    for index in range(1, repeat + 1):
        out_dir = os.path.join(case_dir, f"run{index}")
        started = time.time()
        try:
            result = run_pipeline.run(template_path, paper_path, out_dir,
                                      slide_count=slide_count, adapt_source=adapt_source)
            error = None
        except Exception as exc:  # pragma: no cover
            result = {}
            error = f"{exc}\n{traceback.format_exc()[-600:]}"
        deck = os.path.join(out_dir, "deck.pptx")
        check_path = result.get("deck_check")
        deck_summary = {}
        if check_path and os.path.isfile(check_path):
            deck_summary = pptlib.read_json(check_path)["summary"]
        runs.append({
            "run": index,
            "error": error,
            "status": result.get("status"),
            "pages": len(result.get("pages") or []),
            "slide_count_target": result.get("slide_count_target"),
            "slide_count_actual": result.get("slide_count_actual"),
            "content_preserved": (result.get("adapt") or {}).get("content_preserved"),
            "layout_changes": (result.get("adapt") or {}).get("layout_changes"),
            "failures": len(result.get("failures") or []),
            "uncertainties": len(result.get("uncertainties") or []),
            "converter": (result.get("environment") or {}).get("converter"),
            "text_reader": (result.get("environment") or {}).get("text_reader"),
            "render_matched": sum(1 for page in (result.get("pages") or [])
                                  if page.get("render") == "matched"),
            "content_delivery_rate": (result.get("content_delivery") or {}).get("content_delivery_rate"),
            "slot_fill_rate": deck_summary.get("slot_fill_rate"),
            "layout_match_rate": deck_summary.get("layout_match_rate"),
            "placement_violations": deck_summary.get("placement_violations"),
            "warnings": deck_summary.get("warnings"),
            "deck_sha256": pptlib.sha256_file(deck) if os.path.isfile(deck) else None,
            "deck_fingerprint": pptlib.deck_fingerprint(deck) if os.path.isfile(deck) else None,
            "elapsed_sec": round(time.time() - started, 2),
        })
    fingerprints = {item["deck_fingerprint"] for item in runs}
    statuses = {item["status"] for item in runs}
    idempotent = len(fingerprints) == 1 and len(statuses) == 1 and None not in fingerprints
    expectation_met = statuses == {expect["status"]} if expect.get("status") else None
    if expectation_met is not None and expect.get("min_pages") is not None:
        expectation_met = expectation_met and all(item["pages"] >= expect["min_pages"] for item in runs)
    if expectation_met is not None and expect.get("pages_exact") is not None:
        expectation_met = expectation_met and all(item["pages"] == expect["pages_exact"] for item in runs)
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


def main(argv=None):
    parser = argparse.ArgumentParser(description="two stress decks, three runs each")
    parser.add_argument("--out", default=os.path.join(HERE, "test_report.json"))
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--workdir", default=None)
    parser.add_argument("--keep", action="store_true")
    args = parser.parse_args(argv)

    workdir = args.workdir or tempfile.mkdtemp(prefix="ppt-fitter-selftest-")
    assets = os.path.join(workdir, "assets")
    os.makedirs(assets, exist_ok=True)

    normal_template = build_normal_template(os.path.join(assets, "template_normal.pptx"))
    minimal_template = build_minimal_template(os.path.join(assets, "template_minimal.pptx"))
    normal_paper = stage_example_paper(assets)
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
                       {"status": "pass", "pages_exact": 8, "content_preserved": True,
                        "layout_changes_min": 6, "placement_clean": True,
                        "note": "给定一份 8 页错版式 deck：改版式不改内容，逐页内容签名必须一致"},
                       adapt_source=starter)
    cases.append(dict(adapted, case_id="case_04_adapt_deck"))

    summary = {
        "cases": len(cases),
        "repeat": args.repeat,
        "idempotent_cases": sum(1 for case in cases if case["idempotent"]),
        "byte_identical_cases": sum(1 for case in cases if case["byte_identical"]),
        "expectations_met": sum(1 for case in cases if case["expectation_met"]),
        "decks_produced": sum(1 for case in cases if case["runs"][-1]["deck_fingerprint"]),
        "converters_used": sorted({run["converter"] for case in cases for run in case["runs"]
                                   if run["converter"]}),
        "ok": all(case["idempotent"] for case in cases) and
              all(case["expectation_met"] for case in cases),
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

    report = {
        "generated_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "python": sys.version.split()[0],
        "workdir": workdir,
        "summary": summary,
        "cases": cases,
        "negative_control": control,
    }
    output = args.out if os.path.isabs(args.out) else os.path.join(PACKAGE, args.out)
    pptlib.write_json(output, report)
    if not args.keep:
        shutil.rmtree(workdir, ignore_errors=True)
        report["workdir"] = "removed after the run (use --keep to inspect artefacts)"
    print(json.dumps(summary, ensure_ascii=False, indent=2, sort_keys=True))
    return 0 if summary["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())