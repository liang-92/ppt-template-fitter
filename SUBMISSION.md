# 好任务 / 好作品 / 好效果

版本：v0.11.19（2026-12-20）。包体 49 个文本文件；总字节、单文件大小、zip 与 SHA256 以最终冻结记录和 `compliance_report.json` 为准。

## 好任务：题目本身就是可判定的

"按模板做 PPT"这句话没法判分。这道题把它拆成能测的事：

- **版式对不对**：每页 `slide.slide_layout.name` 是否等于计划里的版式名，且内容是否落在正确占位符里；名字对、内容错位仍算失败。
- **继承是不是真的**：保存后的包里逐页走 `slide→layout→master→theme`，并检查原生 `a:fld type="slidenum"` 页码域与主题 latin/ea/cs 六槽。
- **内容有没有丢**：每个章节是否都有页，要点是否都能追回源文本的行号。
- **导出后还是不是那个样子**：真实导出 PDF，逐页算文字覆盖率、图片数量，并把每页渲染成 PNG 逐页检查。

阈值先写下再执行：版式名完全相等；文字覆盖率 ≥ 0.9；图片数量逐页相等；页面盒子误差 ≤ 1 mm；图片比例误差 ≤ 1 %；溢出即 blocking。

## 好作品：每一步都能追回去

- `template_map.json` 里有角色匹配的规则原文：占位符类型 + 几何结构优先，名字只做 0.5 分 tie-breaker，索引只做同分兜底。
- `page_plan.json` 里每页都带 `evidence`：标题来自第 1 行、要点来自第 N 行、用的是哪条版式规则。
- `fill_log.json` 里记每页实际字号、盒子、图片比例、页码域来源，以及所有 `fallbacks`。
- `deck_check.json` 逐页给 blocking/warning，阈值写在同一文件的 `thresholds` 里。
- `page_deviations.json` 逐页给 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`；`result.json.pages[]` 用 `deviation_path` 指回页码。
- `ooxml_chain.json` 给出 `passed/total`，不通过项带具体页与部件；`placeholder_audit`（slide→layout 按 idx、layout→master 按类型、几何继承来源）与 `theme_font_audit`（run 字体对主题三族声明）的 warning 在 v0.11.17 起进入 `audit_failures` 并阻断 `all_pass`；`table_audit` 与 `notes_audit` 保留为证据。
- `adaptation_evidence.json`（位于 `work_dir`，`result.json` 同步摘要）按页合并模板继承链、占位符/母版审计、主题字体与 PDF 字体替换观察、表格计划匹配与单元格、备注页文本、图片 sha256 绑定、逐页偏差和渲染几何核对；继承/主题字体/渲染几何标 blocking 或 blocking_or_partial，其余证据字段保持 diagnostic。每页结果在 `result.json.pages[]` 可追回。
- `render_diff.json` 给每页 `characters_expected` / `characters_matched` / `missing_characters` 与 `geometry_audit`（文本行/图片可见 bbox 对页面与所属形状/占位符边界、重叠、丢词）；`render/render_checklist.json` 给每页 PNG 的非空、文字覆盖、图片数、标题断行结果。无渲染器或无法测量时明确 unknown/partial，不声称 PowerPoint 逐页视觉一致。
- `overflow_compression.json`（位于 `work_dir`，`result.json` 同步摘要）逐页记录标题/正文从请求字号到选用字号的下降档数、压缩比、逐形状拟合记录，与真实字体 advance/bbox 拟合结果对照。

## 好效果：数字对得上

示例模板 + 示例论文，同一条流水线：

```
status=pass pages=8 failures=0 uncertainties=0
```

同页计划下与两个基线比：

| 指标 | stock 基线 | 仅套模板基线 | 本包 |
| --- | ---: | ---: | ---: |
| 页数 | 8 | 8 | 8 |
| 六项逐页判定 | 30/48 | 36/48 | 48/48 |
| 版式匹配率 | 0.00 | 0.75 | 1.00 |
| 含图页 | 0 | 0 | 1 |
| 告警数 | 18 | 12 | 0 |
| blocking | 1 | 1 | 0 |
| 内容交付率 | 0.9231 | 0.9231 | 1.00 |
| PDF 渲染匹配率 | 0.875 | 0.875 | 1.00 |
| 人工修改页代理 | 8 | 8 | 0 |
| OOXML 关系链 | 未校验 | 未校验 | 38/38 |

压力案例（模板只剩 `Blank` / `Title Only`）：8 页照出，替补记录全在 `fill_log` 里，状态 `partial` 而不是假装 `pass`；负控 8 处破坏（含 `picture_crop`）全部被同一套检查抓到。能力边界写在报告里，不写在注释里。

## 随包证据

- `gain_report.json`（包根）：用示例模板与示例论文真实运行 `baseline_compare.py` 得到的基线对照报告，含 `comparison` 指标表（内容交付率、版式/页数偏差、溢出数、渲染匹配、人工修改页代理、耗时）、`states`、`checks`、`per_page`、`five_dimensions`、`steps`、`timing`、`rounds`、`outputs` 三态真实输出路径和 `reproduce` 复算命令；上方表格数字与之一致。
- `selftest/selftest_report.json`：从干净副本运行 `selftest/run_selftest.py` 的真实报告，6 个主案例 + `pymupdf_fallback`/`bad_input`/`pdf_fault_regression` 与 8 项 `boundary_regression`、重复运行幂等、负控 8/8、`summary.ok=true`；报告不含绝对路径、用户名、令牌或墙钟时间字段。
- `examples/example_case.json`：引用 `examples/paper_example.md`，声明与 `examples/contract_example.json`、`run_pipeline.py` 实际 `result.json` 一致的 `output_contract`（7 个 required 字段），`contract_guard.py` 校验 `rc=0`。
- 以上三份均为可复跑的文本证据，包内不含 PPTX/PDF/PNG 等二进制；运行时生成物全部写到包外或临时目录。

## 一句话

"测得出、说得清、对得上"——每一条结论都指向一个文件里的一行数字，且那条数字能被重跑复现。