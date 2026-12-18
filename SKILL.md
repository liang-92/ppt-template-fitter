---
name: ppt-template-fitter
description: 把论文填进指定 PPT 模板或改编现成 deck，交付可验证的成稿：探测模板（版式、占位符、主题字体）→ 分页（固定页数优先，表格独立成页）→ 按占位符填充并记字号/备注 → 逐页体检、偏差与 OOXML 继承 → 真实导出比对 PDF/PNG。证据落盘，缺占位符用比例替补框，缺转换器写 unknown，正常案例保持 pass。
---

# 学术 PPT 模板与格式适配

输入是一份模板 `.pptx` 与一篇论文（Markdown/纯文本），或一份需改版式的 deck；输出继承模板版式的成稿、逐页体检、导出比对与 `result.json`。做不到就写清楚，不靠改需求让检查变绿。

## 依赖

`requirements.txt` 固定依赖：`python-pptx==1.0.2`、`PyMuPDF==2.2`（可选，缺失回退 pdftotext/unknown，不 failed）、`matplotlib==3.11.2`、`numpy==2.5.5`、`Pillow==13.0.0`、`lxml==6.2.1`。PyMuPDF 懒加载用于 PDF 几何、页数与 PNG。

## 什么时候用

- 有指定模板（学校/课题组/会议），要求"按模板做"，版式名、占位符、主题字体不能被改坏。
- 有论文/报告文本要拆成封面、目录、背景、方法、结果、讨论、结论这类页面；或已有 deck 只需改版式。

不要用于：从零设计视觉风格；没有文本来源、只要求"做个 PPT"。

## 输入

| 文件 | 必需 | 说明 |
| --- | --- | --- |
| `template.pptx` | 是 | 目标模板。版式名、占位符、主题字体、页面尺寸都从文件本身读 |
| `paper.md` | 是 | 论文正文。`#` 为题目，`##` 为章节，`-` 为要点，Markdown pipe table 为表格（`**表 N.**` 或 `**Table N.**` 为表题），`![](path)` 为图，紧随的 `**图 N.**` 为图注 |
| `source.pptx` | 否 | 给定的起始 deck，走改编路径；页数与内容由它固定 |
| `out_dir` | 是 | 最终产物目录：`presentation.pptx`、`presentation.pdf`、`result.json`；中间件落 `work_dir` |

## 步骤

1. **探测模板**：`python probe_template.py template.pptx --out out/template_map.json`。读页面尺寸、`theme1.xml` 的 major/minor 字体与配色、每个版式的占位符（idx、类型、位置、尺寸）。角色按占位符类型与几何打分，名字仅 0.5 分 tie-breaker，依据写 `roles`。
2. **规划分页**：`python plan_pages.py paper.md out/template_map.json --out out/page_plan.json [--slide-count N]`。封面取标题与作者行；目录一行一章节；含图章节单独成图片页，要点另页；每张表单独成 `table` 页，标题带 `（表格）`；结论页 `role=conclusion`。要点优先显式列表，否则按句切句原样搬运并记来源行号；切句保护小数点（`10.6`、`0.87` 不拆段）；每页生成 `notes`。空/无 section/无正文的论文在 `build_plan` 前失败，不生成 `untitled` 封面。
3. **填充**：`python fill_slots.py template.pptx paper.md work/presentation.pptx --map … --plan …`。`add_slide(layout)` 建页并继承版式；标题 major、正文 minor，按 `major_families`/`minor_families` 写 `a:latin`、`a:ea`、`a:cs`（空槽回退记入 `fill_log`）；标题单行最大字号，换行只在词边界写 `<a:br/>`；图片 contain 等比；Markdown 表转原生 DrawingML 表格并记录绑定；备注写入 notes slide；页码用原生 `<a:fld type="slidenum">`；缺占位符按页面比例替补并记入 `fill_log.fallbacks`。
4. **逐页体检**：`python batch_check.py work/presentation.pptx --plan … --map … --log … --out work/deck_check.json`。查版式名、内容落位（错位 blocking）、空标题、继承比例、最小字号（<9 pt 告警）、溢出、越界、图片比例（1 %）、图号、页码、空占位符、标题正文重叠（>10 % blocking）。`layout_match` = 名称 + 落位都过，仅名称相同另报 `layout_name_match`。
5. **逐页偏差**：`python deviation_report.py … --out work/page_deviations.json`。每页记录 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`、`overflow_compression`（字号阶梯、压缩比、形状溢出估算；只作诊断）。
6. **OOXML 关系链**：`python ooxml_verify.py work/presentation.pptx --out work/ooxml_chain.json`。校验 `slide→layout→master→theme`、原生 `a:fld type=slidenum`、主题六槽；附只读 `placeholder_audit`、`theme_font_audit`、`table_audit`、`notes_audit`，只报 warning。
7. **导出比对**：`python render_diff.py work/presentation.pptx work/render --out work/render_diff.json [...]`。按资源清单或 LibreOffice/COM 导出 PDF，比对页数、页面盒子、字符覆盖率、图片数与 PDF 字体；逐页渲染 PNG 并写 `render_checklist.json` 查非空、文字覆盖、图片数与标题断行；全缺时 `status=unknown`。可读 PDF 复制到 `out_dir/presentation.pdf` 复验后写 `result.export_pdf`/`pdf_path`/`pdf_page_count`；短暂失败重试 3 次。
8. **内容映射**：`python content_map.py work/presentation.pptx work/page_plan.json --out work/content_map.json`。逐页核对标题、每条要点（前 10 字符）、图片页是否真有图、图注是否落页；缺一项即 blocking `content_missing`。
9. **一次跑完**：`python run_pipeline.py template.pptx paper.md out_dir [--case-id …] [--slide-count N] [--work-dir …] [--contract …]` 串联 1–8，默认跑 `baseline_compare.py`。`out_dir` 只放 `presentation.pptx`、`presentation.pdf`、`result.json`，其余（含旧 PDF）移入 `work_dir/quarantine/`；中间件、渲染、`adaptation_evidence.json`、基线落 `work_dir`。`result.json` 先写骨架；缺输入或非法 contract JSON 返回 2 并写 `status=failed`、`pages=[]` 等必填字段；空论文在规划前写 `EMPTY_PAPER`/`NO_SECTION` 失败并保留结构化 `pages`（契约显式 `minItems>0` 时只放 `produced=false` 诊断项，不生成封面/deck）。运行时报告写 `work_dir/gain_report.json`；新增审计只作 `diagnostic_only`/warning，不新增降档门禁。

**页数优先级**：case 指定 > 模板单页容量 > 长度公式。`--slide-count N` 必须等于 N：`plan_pages.resize()` 依次合并续页、删目录页、在每页要点上限内合并相邻小节，必要时把图片节要点页移至图片页前再合并（保留全部要点与图片页），每步记进 `slide_count_adjustments`；做不到就 `fail` + `slide_count_infeasible`。`result.page_count` 只读最终 PDF 的 `pymupdf document.page_count`；与目标不等写 `page_count_target_mismatch`，不得为 `pass`。

10. **改编已有 deck**：`python run_pipeline.py template.pptx out_dir --adapt source.pptx`（或 `python adapt_deck.py source.pptx template.pptx out_dir`）。逐页读原 deck，按角色换成目标版式，保留页序与文字；写后逐页比对内容签名（标题 + 段落文字 + 图片 sha256），一致才 `content_preserved=true`，否则 blocking `adapt_content_changed`。这是"给定起始 deck"主线，不是从模板新建。

## 状态怎么定

| status | 含义 |
| --- | --- |
| `pass` | 无 blocking、`fill_log` 无替补、OOXML 关系链全过、导出比对与 PNG 清单实测通过 |
| `partial` | 已产出且无 blocking，但有替补/丢弃记录，或导出比对 `unknown` |
| `fail` | 有 blocking（溢出、越界、比例失真、导出丢字、OOXML 链断、输出卫生、契约不满足、页数不符） |
| `failed` | 流程抛错、坏输入或空论文；`result.json` 有明确 failures 与契约骨架，不生成伪封面 |

`all_pass` 只在"无 failures 且导出比对不否"时为真；`partial` 永不算 all_pass。

## 输出

| 文件 | 内容 |
| --- | --- |
| `presentation.pptx` | 成稿（`out_dir` 只留这一个 PPTX），版式与主题继承自模板 |
| `presentation.pdf` | 最终渲染 PDF（复验可读后复制到 `out_dir`，`result.export_pdf`/`pdf_path` 指向它） |
| `result.json` | 骨架先行：状态、`pptx`、`export_pdf`/`pdf_path`、`page_count`/`pdf_page_count`、`pages[]`、`ooxml_chain`、`render`、`adaptation_evidence`、`output_hygiene`、`baseline`、failures、uncertainties |
| `template_map.json` | 模板探测与角色规则；主题字体含 major/minor 三族 |
| `page_plan.json` | 每页角色、版式、标题、要点、表格、`notes`、图与来源行号，含 `slide_count_target/actual` |
| `fill_log.json` | 每页字号/盒子/图片比例/表格/备注/页码域来源，以及全部 `fallbacks` |
| `deck_check.json` | 逐页体检与统计（blocking/warnings/图号/最小字号/`layout_match_rate`） |
| `page_deviations.json` | 逐页 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`、`overflow_compression` |
| `overflow_compression.json` | 逐页压缩与溢出诊断汇总；`effect=diagnostic_only`，不改 status |
| `ooxml_chain.json` | `slide→layout→master→theme`、原生页码、主题六槽；附占位符、字体、表格与备注只读审计 |
| `adaptation_evidence.json` | 模板适配合并证据：继承链、占位符/母版、主题字体与 PDF 替换、表格/备注、图片绑定、逐页偏差、渲染与输出卫生；`effect=diagnostic_only` |
| `render_diff.json` | 导出 PDF、页数、页面盒子、字符覆盖率、图片数、字体、`converter`/`text_reader` |
| `render/render_checklist.json` | 每页 PNG 清单：非空、文字覆盖、图片数、标题断行；PNG 在 `render/png/` |
| `content_map.json` | 计划要点 → 页 → 元素的逐条核对，含 `content_delivery_rate` |
| `gain_report.json` | 三态基线对照：`comparison`、六项判定、五维、步骤/耗时/轮次、`outputs`、`reproduce`；运行时写 `work_dir`，包根同名文件为发布证据 |
| `selftest/selftest_report.json` | 包内自测报告：6 主案例 + PyMuPDF 回退/坏输入/PDF 读取重试/空论文/失败契约/8 项边界回归、负控 7/7、role probe、title wrap |
| `examples/example_case.json` | 示例案例声明：引用 `examples/paper_example.md`，内嵌 `output_contract`（与 `contract_example.json`、实际 `result.json` 一致） |

三个比率各管一件事，不要混用：`slot_fill_rate`（占位符是否填了，1.0 只证明没漏槽）、`text_coverage`（导出后是否丢字）、`content_delivery_rate`（要点是否真进了对应页）；版式看 `layout_match_rate`（名字 + 落位），不是 `layout_name_match`。

## 失败与降级

- 模板无可用版式：`plan_pages` 报错，不生成空稿。
- 缺图片/正文/副标题占位符：比例替补框并记 `fallbacks`，降 `partial`。
- 正文放不下：`fit_text.py` 阶梯降字号（正文 24→12，标题 36→20 pt），仍溢出 blocking。
- 图片缺失：保留标题与图注并记账，不伪造占位图。
- 无转换器/缺 PyMuPDF：比对 `unknown`，整题 `partial`，不判 `failed`。
- 坏输入：缺路径或非法 contract JSON 返回 2，仍写 `status=failed` 的 `result.json`，必填失败字段齐全（默认 `pages=[]`）。
- 空论文：标题-only、零 section 或无正文返回 `status=failed`，failures 含 `EMPTY_PAPER`/`NO_SECTION`，不生成 `untitled` 封面或 deck。
- 幂等：`normalise_package()` 固定 zip 时间戳与 core properties；跨机/跨库不保证。
- 给定起始 deck：走改编路径，页数由源 deck 固定。

## 自查方法

复跑时把 `--out`/`--report` 指到包外目录，不改冻结包体：

```
python selftest/run_selftest.py --out <outside-dir>/selftest_report_recheck.json
python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out <outside-dir>/gain_report_recheck.json
python negative_control.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/negative_control
python compliance_check.py . --report <outside-dir>/compliance_report_recheck.json
python contract_guard.py --result <outside-dir>/out/result.json --contract examples/example_case.json
```

包内报告是冻结证据；复跑写包外。示例与运行物只写 `<outside-dir>`，`examples/` 不多出 `.pptx`/`.png`。合规报告打包时生成；跑前后包内文件数与总字节不变。