# 本轮改动与证据（题 B：ppt-template-fitter）

本文件只记录改了什么、命令、实测值和证据落在哪个文件；不把本地实测换算成平台得分。

## 1. 真实继承与 OOXML 关系链

改动：`fill_slots.py:102` 的 `apply_font()` 按主题 `major_families`/`minor_families` 分写 `a:latin`、`a:ea`、`a:cs`；`fill_slots.py:287` 的 `_add_native_slide_number()` 写原生 `<a:fld type="slidenum">`；`fill_slots.py:325` 的 `add_page_number()` 优先使用版式的页码占位符。`adapt_deck.py` 走同一函数，改编路径也保留原生页码。

校验：`ooxml_verify.py:112` 的 `verify()` 打开保存后的 zip，按 `ppt/presentation.xml` 的 `sldIdLst` 解析页序，逐页校验 `slide→layout→master→theme`、原生 `a:fld type="slidenum"`，再查主题 major/minor × latin/ea/cs 六槽。

命令与原始输出：

```
python ooxml_verify.py out/presentation.pptx --out out/ooxml_chain.json
```

```
OOXML chain: 38/38 checks passed; slide_number=8/8; theme_fonts=6/6
```

主题六槽均存在；模板原有的 ea/cs 为空槽，未伪造填充，run 级已按三族写入，报告在 `ooxml_chain.json` 中如实记录 `theme.non_empty=2`、`theme.empty_slots=major.cs,major.ea,minor.cs,minor.ea`。

## 2. 逐页偏差

改动：新增 `deviation_report.py`，每页记录 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`，输出 `page_deviations.json`。构建入口在 `deviation_report.py:159` 的 `build()`；`run_pipeline.py` 把 `pages[].deviation_path` 写进 `result.json`。

实测 8 页汇总：

| 指标 | 值 |
| --- | ---: |
| format_fit_pass | 8/8 |
| inheritance_pass | 8/8 |
| geometry_pass | 8/8 |
| native_slide_number | 8/8 |
| blocking | 0 |

第 1 页：13.333×7.5 in 与模板一致；layout=`封面`；slide→layout、layout→master、master→theme 三项均 true；native placeholders=2；font min/max=10/32 pt；所有盒子 inside_page=true；标题/正文重叠为空。

## 3. 渲染复核与输出卫生

改动：`render_diff.py` 在 PDF 后逐页渲染 PNG，写 `render_checklist.json`；每页检查 `png_exists`、`not_blank`、`text_coverage`、`image_count`、`title_wrap`。`run_pipeline.py:109` 的 `_default_work_dir()` 把 `/app/output` 映射到 `/app/work`；`run_pipeline.py:161` 先写 `result.json` 骨架，`run_pipeline.py:373` 复核输出目录。

实测：

```
python run_pipeline.py template.pptx paper.md out --case-id demo
```

```
status=pass pages=8 failures=0 uncertainties=0 converter=libreoffice
```

输出目录只有 `presentation.pptx`（105,179 B）与 `result.json`；`render.png_pages=8`、`render.visual_check=true`、`output_hygiene.clean=true`、`output_hygiene.single_presentation=true`。

## 4. 基线对照

改动：`baseline_compare.py:201` 的 `five_dimensions()` 输出五维差值；`gain_report.json` 同时保留 stock、template、skill 三臂和逐页判定。

| 指标 | stock 基线 | 仅套模板基线 | 本包 |
| --- | ---: | ---: | ---: |
| 页数 | 8 | 8 | 8 |
| 六项逐页判定 | 30/48 | 36/48 | 48/48 |
| 版式匹配率 | 0.00 | 0.75 | 1.00 |
| 告警数 | 18 | 12 | 0 |
| blocking | 1 | 1 | 0 |
| OOXML 关系链 | 未校验 | 未校验 | 38/38 |

`weighted_delta_total=0.5125`，这是本地规划口径，不是平台得分。

## 5. 目标页数硬门禁

改动：`plan_pages.resize()` 的压缩顺序固定为“续页合并 → 删除目录页 → 相邻小节合并”，相邻小节只有在合并后要点数仍不超过 `MAX_BULLETS=5` 时才合并，标题用两个原标题以 `/` 连接，逐条记录 `slide_count_adjustments`。`run_pipeline.py` 的 `result.page_count` 只从最终 PDF 的 `pymupdf document.page_count` 读取，不从计划页数、输入 deck 页数或 PDF 文本块数推算；目标页数存在时，`page_count != slide_count_target` 写 `page_count_target_mismatch`，`status` 不得为 `pass`。

同一输入：目标 6 页，论文初始计划 8 页，每节 5 条要点，压缩后仍为 7 页。

| 字段 | v0.11.6 | v0.11.7 |
| --- | ---: | ---: |
| `status` | fail | fail |
| `all_pass` | false | false |
| `result.pages` 长度 | 7 | 7 |
| `result.page_count` | 字段不存在 | 7 |
| `slide_count_target` | 6 | 6 |
| `slide_count_actual` | 7 | 7 |
| `failures[].check` | `slide_count_infeasible` | `slide_count_infeasible`, `page_count_target_mismatch` |
| `limits` 条数 | 0 | 1 |
| `deck.pdf` 实际页数 | 7 | 7 |

可压缩输入：目标 6 页、初始计划 8 页、每节 1 条要点；删除目录页后合并“背景 / 方法”，输出 6 页，`status=pass`、`page_count=6`、`page_count_match=true`、`failures=[]`，调整记录为 `drop_outline` + `merge_sections`。

命令：

```
python run_pipeline.py template.pptx paper.md out --slide-count 6 --work-dir work
python -c "import pymupdf; print(pymupdf.open(r'work/render/presentation.pdf').page_count)"
```

## 6. 示例脚本与包体

改动：`examples/build_example_template.py:58` 的 `build_examples(out_dir)` 接受输出目录；`__main__` 的 `--out-dir` 默认使用系统临时目录，不再写 `HERE`。`examples/README.md` 与 `README.md` 的命令都改为包外路径；`selftest/run_selftest.py` 增加包快照断言：示例构建前后包内文件数与总字节相同，不再把文件数写死。

实测：

```
python examples/build_example_template.py
```

输出到系统临时目录下的 `ppt-template-fitter-examples-*`；包内 `before_files=40`、`after_files=40`，前后字节相同。`examples/` 下不再有 `.pptx` 或 `.png`。

自测：

```
python selftest/run_selftest.py --repeat 3 --out /tmp/ppt-template-fitter-test_report.json
```

6 个案例；期望结果 6/6；字节一致 6/6；幂等 6/6；负控 7/7；role probe 通过；title wrap 通过；`summary.package_files=40`、`summary.package_unchanged_after_example=true`、`ok=true`。新增 `case_05_target_6_compact`（6 页可压缩，`status=pass`）与 `case_06_target_6_infeasible`（7 页不可压缩，`status=fail`，`failures` 与 `limits` 均有记录）。自测报告与增益报告已移出包外，不随包提交。

## 7. 复现入口

```
python ooxml_verify.py out/presentation.pptx --out out/ooxml_chain.json
python deviation_report.py out/presentation.pptx --plan out/page_plan.json --map out/template_map.json --log out/fill_log.json --out out/page_deviations.json
python run_pipeline.py template.pptx paper.md out --case-id demo
python baseline_compare.py template.pptx paper.md out --out /tmp/ppt-template-fitter-gain_report.json
python selftest/run_selftest.py --repeat 3 --out /tmp/ppt-template-fitter-test_report.json
```

## 8. 依赖声明与契约核验

`PyMuPDF` 不是 `v0.11.7` 新引入。`v0.11.6` 的 `render_diff.py:111-117` 已有同一个 `pymupdf_module()`：先 `import pymupdf`，失败回退 `import fitz`。本轮补的是缺失的依赖声明：新增 `requirements.txt`，并在 `README.md`、`SKILL.md`、`USAGE.md` 写清版本。

干净环境命令：

```
python -m venv %TEMP%\ppt-fitter-clean-env
set PIP_NO_INDEX=1
%TEMP%\ppt-fitter-clean-env\Scripts\python.exe -m pip install -r requirements.txt --find-links <offline-wheelhouse>
```

实测输出：

```
pymupdf 2.2
python-pptx 1.0.2
matplotlib 3.11.2
numpy 2.5.5
Pillow 13.0.0
lxml 6.2.1
pymupdf_module pymupdf
page_count 7
```

`pymupdf_module()` 在 `render_diff.py:111`；`import pymupdf` 在 `:113`，兼容回退 `import fitz` 在 `:117`；最终 PDF 页数读取在 `render_diff.py:509`。

契约核验对象是包内唯一可核的 `examples/contract_example.json`。`output_contract.required` 7 项全部存在且类型一致：`case_id:string`、`status:string`、`pptx:string`、`pages:array`、`failures:array`、`uncertainties:array`、`all_pass:boolean`；可选 `export_pdf:string`、`elapsed_sec:number` 也在。`status` 只声明 `type:string`，没有 enum，`fail` 未被禁止；契约没有 `additionalProperties:false`，新增的 `page_count:integer`、`page_count_source:string`、`pptx_slide_count:integer`、`page_count_match:boolean`、`page_count_target_met:boolean` 按 JSON Schema 默认允许。`contract_guard.py` 实测 `ok=true`、`missing=[]`、`wrong_type=[]`。

## 9. 空目录三案例复跑

解压后的包目录执行三个案例各 1 次，产物全部写到包外：`normal`、`target_6_compact`、`target_6_infeasible`。跑前跑后包内快照一致：

```
file_count 相同
total_bytes 相同
sha256 相同
unchanged=true
```

具体文件数、总字节与哈希以最终 zip 和 `compliance_report.json` 为准；三个案例的产物没有写回包内。

| 案例 | page_count | status | all_pass | failures |
| --- | ---: | --- | --- | --- |
| normal | 8 | pass | true | 无 |
| target_6_compact | 6 | pass | true | 无 |
| target_6_infeasible | 7 | fail | false | `slide_count_infeasible`、`page_count_target_mismatch` |

三个案例的 `page_count_source` 都是 `pymupdf document.page_count`，`page_count_match=true`。不可压缩案例的 `slide_count_target=6`、`slide_count_actual=7`、`page_count_target_met=false`，`limits` 写明“不丢要点、不造页”。

## 10. 正式测试输出移出包外

两份正式测试输出不再随包提交：自测报告与增益报告移到包外，包内只留 `selftest/run_selftest.py`、`selftest/probe_variants.py`、`selftest/template_variants.json`。`SKILL.md` 的“自查方法”改为两份报告写包外；`LIMITS.md`、`CHANGELOG.md`、`defect_log.md` 同步。`compliance_report.json` 按移除后的最终文件重新生成。

未提交、未填表、未推 GitHub。