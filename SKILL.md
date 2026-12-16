---
name: ppt-template-fitter
description: 把论文填进指定 PPT 模板，或把现成 deck 改版式，交付可验证的成稿。探测模板（版式、占位符、主题字体）→ 规划分页（case 指定页数优先）→ 按占位符填充并自适应字号 → 逐页体检（版式名+内容落位、溢出、越界、图片比例、图号、页码）→ 核对要点是否落页 → 真实导出比对（LibreOffice 优先，COM 仅 Windows）。缺占位符用按页面比例算的替补框并记账，缺转换器写 unknown。
---

# 学术 PPT 模板与格式适配

输入是一份模板 `.pptx` 与一篇论文（Markdown 或纯文本），或一份需改版式的现成 deck；输出继承模板版式的成稿、逐页体检、导出比对与 `result.json`。做不到就写清楚，不靠改需求让检查变绿。

## 依赖

`requirements.txt` 固定直接依赖：`python-pptx==1.0.2`、`PyMuPDF==2.2`、`matplotlib==3.11.2`、`numpy==2.5.5`、`Pillow==13.0.0`、`lxml==6.2.1`。Python 3.13 实测。`PyMuPDF` 在 `render_diff.py:111` 的 `pymupdf_module()` 中懒加载，用于 PDF 几何、页数与 PNG 渲染；`page_count` 的读取点是 `render_diff.py:509`。没有 `PyMuPDF` 时相关检查降级为 `unknown`/文本块页数，不会伪造实测值。

## 什么时候用

- 有指定模板（学校/课题组/会议），要求"按模板做"，版式名、占位符、主题字体不能被改坏。
- 有论文/报告文本要拆成封面、目录、背景、方法、结果、讨论、结论这类页面；或已有 deck 只需改版式。

不要用于：从零设计视觉风格；纯排版审校；没有文本来源、只要求"做个 PPT"。

## 输入

| 文件 | 必需 | 说明 |
| --- | --- | --- |
| `template.pptx` | 是 | 目标模板。版式名、占位符、主题字体、页面尺寸都从文件本身读 |
| `paper.md` | 是 | 论文正文。`#` 为题目，`##` 为章节，`-` 为要点，`![](path)` 为图，紧随的 `**图 N.**` 为图注 |
| `source.pptx` | 否 | 给定的起始 deck，走改编路径；页数与内容由它固定 |
| `out_dir` | 是 | 产物目录，中间件与 `result.json` 都落这里 |

## 步骤

1. **探测模板**：`python probe_template.py template.pptx --out out/template_map.json`。读页面尺寸、`theme1.xml` 的 major/minor 字体与配色、每个版式的占位符（idx、类型、位置、尺寸）。角色按占位符类型与几何打分，名字仅 0.5 分 tie-breaker，依据写 `roles`。
2. **规划分页**：`python plan_pages.py paper.md out/template_map.json --out out/page_plan.json [--slide-count N]`。封面取标题与作者行；目录一行一章节；含图章节单独成图片页（只放图与图注），要点另起一页；结论页 `role=conclusion`。要点优先用显式列表，否则按句号切句原样搬运并记来源行号。
3. **填充**：`python fill_slots.py template.pptx paper.md work/presentation.pptx --map … --plan …`。`add_slide(layout)` 建页、占位符继承版式；标题 major、正文 minor，按主题 `major_families` / `minor_families` 分别写 `a:latin`、`a:ea`、`a:cs`（主题槽为空时在 run 级回退并在 `fill_log` 记录）；标题先试单行最大字号，须换行时只在词边界拆并写 `<a:br/>`；图片 contain 等比；页脚用布局占位符（没有才用比例替补框），页码写原生 `<a:fld type="slidenum">` 域，不写死数字。缺占位符按**页面比例**算替补框并记入 `fill_log.fallbacks`。
4. **逐页体检**：`python batch_check.py work/presentation.pptx --plan … --map … --log … --out work/deck_check.json`。查版式名、**内容是否落对槽位**（名字对但错位即 blocking `content_placement`）、空标题、继承比例、最小字号（<9 pt 告警）、溢出（按字体度量重估行高）、越界（出页面即 blocking）、图片比例（1 %）、图号连续性、页码、空占位符、标题与正文重叠（>10 % blocking）。`layout_match` = 版式名 + 落位都过，仅名字相同另报 `layout_name_match`。
5. **逐页偏差**：`python deviation_report.py work/presentation.pptx --plan … --map … --log … --out work/page_deviations.json`。每页独立记录 `format_fit`、`inheritance_chain`（slide→layout→master→theme）、`effective_font_pt`（显式/继承来源）、`geometry_audit`（盒子、页面边界、溢出、标题重叠）；`result.json.pages[].deviation_path` 指回本文件与页码。
6. **OOXML 关系链**：`python ooxml_verify.py work/presentation.pptx --out work/ooxml_chain.json`。逐页校验 `slide→layout→master→theme`、原生 `a:fld type=slidenum`，再查主题 major/minor × latin/ea/cs 六个槽；CLI 打印 `OOXML chain: passed/total`，`result.json.ooxml_chain` 保存通过项数。
7. **导出比对**：`python render_diff.py work/presentation.pptx work/render --out work/render_diff.json [...]`。先读 `environment/resources.yaml` 里 office-renderer 与 pdf-text-tool 的描述（命令、参数形式）按其调用；没有描述再试子命令式、`--in/--out` 式、`soffice --headless --convert-to pdf` 式三种形状。比对页数、页面盒子、字符覆盖率与图片数；再将 PDF 逐页渲染为 PNG（PyMuPDF，缺则 pdftoppm），写 `render_checklist.json`，逐页查非空、文字覆盖、图片数、标题断行。全缺时 converter=none、status=unknown，仍写报告。
8. **内容映射**：`python content_map.py work/presentation.pptx work/page_plan.json --out work/content_map.json`。逐页核对标题、每条要点（前 10 字符）、图片页是否真有图、图注是否落页；缺一项即 blocking `content_missing`。
9. **一次跑完**：`python run_pipeline.py template.pptx paper.md out_dir [--case-id …] [--slide-count N] [--work-dir …] [--contract …]` 串联 1–8，默认再跑 `baseline_compare.py`。`out_dir` 只放 `presentation.pptx` 与 `result.json`；中间件、渲染、基线全部落 `work_dir`（`/app/output` 时默认 `/app/work`）。`result.json` 在流程开始先写骨架，异常也保留；`result.pages[]` 带 `deviation_path` 与页码。运行时增益报告写 `work_dir/gain_report.json`；包根 `gain_report.json` 为发布证据，用 `baseline_compare.py ... --out gain_report.json` 复算（见 README）。

**页数优先级**：case 指定 > 模板单页容量 > 长度公式。`--slide-count N` 必须精确等于 N：`plan_pages.resize()` 先合并续页，再删除目录页，最后在每页要点上限内合并相邻小节，每步记进 `slide_count_adjustments`；做不到就 `fail` + `slide_count_infeasible`，不多一页也不少一页。`result.page_count` 只读最终 PDF 的 `pymupdf document.page_count`；目标页数存在且不相等时写 `page_count_target_mismatch`，`status` 不得为 `pass`。

10. **改编已有 deck**：`python run_pipeline.py template.pptx out_dir --adapt source.pptx`（或 `python adapt_deck.py source.pptx template.pptx out_dir`）。逐页读原 deck，按角色换成目标版式，保留页序与文字；写完逐页比对内容签名（标题 + 段落层级与文字 + 图片 sha256），一致才 `content_preserved=true`，否则 blocking `adapt_content_changed`。这是"给定起始 deck"主线，不是从模板新建。

## 状态怎么定

| status | 含义 |
| --- | --- |
| `pass` | 无 blocking、`fill_log` 无替补、OOXML 关系链全过、导出比对与 PNG 清单实测通过 |
| `partial` | 已产出且无 blocking，但有替补/丢弃记录，或导出比对 `unknown` |
| `fail` | 有 blocking（溢出、越界、比例失真、导出丢字、OOXML 链断、输出卫生、契约不满足、页数不符） |
| `failed` | 流程抛错，`result.json` 有 `error` 与 `traceback` |

`all_pass` 只在"无 failures 且导出比对不否"时为真；`partial` 永不算 all_pass。

## 输出

| 文件 | 内容 |
| --- | --- |
| `presentation.pptx` | 成稿（`out_dir` 只留这一个 PPTX），版式与主题继承自模板 |
| `result.json` | 骨架先行：状态、`pptx`、`page_count`（最终 PDF 实测）、`pages[]`（含 `deviation_path`）、`ooxml_chain`、`render`、`output_hygiene`、`baseline`、failures、uncertainties |
| `template_map.json` | 模板探测结果与角色匹配规则；主题字体含 `major_families`/`minor_families` 三族 |
| `page_plan.json` | 每页角色、版式、标题、要点、图与来源行号，含 `slide_count_target/actual` |
| `fill_log.json` | 每页实际字号/盒子/图片比例/页码域来源，以及全部 `fallbacks` |
| `deck_check.json` | 逐页体检与全稿统计（blocking/warnings/图号/最小字号/`layout_match_rate`） |
| `page_deviations.json` | 逐页 `format_fit`、`inheritance_chain`、`effective_font_pt`、`geometry_audit`，独立文件 |
| `ooxml_chain.json` | 逐页 slide→layout→master→theme、原生页码域、主题六槽的通过项数 |
| `render_diff.json` | 导出 PDF、页数、页面盒子、逐页字符覆盖率与图片数、`converter`/`text_reader` |
| `render/render_checklist.json` | 每页 PNG 清单：非空、文字覆盖、图片数、标题断行；PNG 在 `render/png/` |
| `content_map.json` | 计划要点 → 页 → 元素的逐条核对，含 `content_delivery_rate` |
| `gain_report.json` | 增益报告：两基线 vs 本技能，`comparison`、六项逐页判定、`five_dimensions`、`steps`/`timing`/`rounds`、`reproduce`；运行时写 `work_dir`，包根同名文件是发布证据 |
| `selftest/selftest_report.json` | 包内自测报告：6 案例重复、负控 7/7、role probe、title wrap；干净副本 `--out selftest/selftest_report.json` 生成 |
| `examples/example_case.json` | 示例案例声明：引用 `examples/paper_example.md`，内嵌 `output_contract`（与 `contract_example.json`、实际 `result.json` 一致） |

三个比率各管一件事，不要混用：`slot_fill_rate`（占位符是否填了，1.0 只证明没漏槽）、`text_coverage`（导出后是否丢字）、`content_delivery_rate`（要点是否真进了对应页）；版式看 `layout_match_rate`（名字 + 落位），不是 `layout_name_match`。

## 失败与降级

- 模板没有任何可用版式：`plan_pages` 报错退出，不生成空稿。
- 模板缺图片/正文/副标题占位符：按比例算替补框，记 `fallbacks`，状态降 `partial`。
- 正文放不下：`fit_text.py` 阶梯降字号（正文 24→12 pt，标题 36→20 pt），仍溢出则 blocking。
- 图片缺失：保留标题与图注并记账，不伪造占位图。
- 无转换器：导出比对 `unknown`，其余照常，整题降 `partial`。
- 幂等：`normalise_package()` 固定 zip 时间戳与 core properties；跨机或跨库版本不保证，见 `LIMITS.md`。
- 给定起始 deck：走第 8 步改编路径，页数由源 deck 固定，不套公式。

## 自查方法

复跑时把 `--out`/`--report` 指到包外目录，不改冻结包体：

```
python selftest/run_selftest.py --out <outside-dir>/selftest_report_recheck.json
python baseline_compare.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/gain_work --out <outside-dir>/gain_report_recheck.json
python negative_control.py <outside-dir>/template_example.pptx <outside-dir>/paper_example.md <outside-dir>/negative_control
python ooxml_verify.py <outside-dir>/out/presentation.pptx --out <outside-dir>/out/ooxml_chain.json
python deviation_report.py <outside-dir>/out/presentation.pptx --plan <outside-dir>/out_work/page_plan.json --map <outside-dir>/out_work/template_map.json --log <outside-dir>/out_work/fill_log.json --out <outside-dir>/out_work/page_deviations.json
python compliance_check.py . --report <outside-dir>/compliance_report_recheck.json
python contract_guard.py --result <outside-dir>/out/result.json --contract examples/example_case.json
```

包内两份报告是冻结证据；复跑写包外，不覆盖包内副本。示例与运行物只写 `<outside-dir>`，`examples/` 不会多出 `.pptx`/`.png`。合规报告按最终文件打包时生成；跑前后包内文件数与总字节不变。