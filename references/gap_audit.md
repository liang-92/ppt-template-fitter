# 五维差距审计（v0.11.19，本地口径）

本文件是本地自审，不是官方评分表，也不写平台得分或预计分。权重沿用 `RUBRIC.md` 的本地规划口径（实际效果 40、使用增益 25、创新 15、可靠 10、生态 10）；官方 rubric 未在本地提供。表中“本轮补齐”只列本包可复跑的证据，不声称平台会给出对应分数。

## 1. 逐项差距与代码落点

| 维度 | 上一版主要缺口 | 本轮补齐 | 代码/字段 | 实测证据（示例论文 + 示例模板） |
| --- | --- | --- | --- | --- |
| 实际效果 40 | 只有文字/图片交付；没有把表格和备注纳入计划、填充与核对；审计证据分散 | 论文 Markdown 表格解析为独立 table 页，填充原生表格并保留表题/来源行；每页生成并写入演讲者备注；导出 PDF 和 OOXML 双向核对 | `pptlib.parse_paper()` 的 `tables`；`plan_pages._notes_for()`/`build_plan()`；`probe_template.ROLE_RULES` 的 `table`；`fill_slots._table_box()`/`add_table()`/`write_notes()`；`content_map.page_text()`/`table_shapes()`；`render_diff._pdf_page_fonts()`；`ooxml_verify._table_audit()`/`_notes_audit()` | 主示例 8 页 `status=pass`、`page_count=8`；表格边界样例 6 页 `table_count=1`、`table_plan_matches=1`、`notes_pages=6`、`content_delivery_rate=1.0`；示例 `content_delivery_rate=1.0`（stock/template 为 0.9259）；三态同页计划六项判定 48/48、36/48、30/48 |
| 使用增益 25 | 审计项只有总数，缺少一页一份的合并证据；基线对照缺少内容交付率、渲染匹配和人工修改页代理 | 新增 `adaptation_evidence.json` 汇总每页占位符、表格、备注、图片绑定、PDF 字体、偏差与渲染；基线对照在同一输入、同一计划下真实产出并由 `render_diff` 复核 | `adaptation_audit.py`；`baseline_compare._enrich_state()`/`run(render=True)`；`run_pipeline.py` 的 `adaptation_evidence` 与每页新字段 | 示例三态对照（stock / 仅套模板 / 本包）：`layout_match_rate` 0.00 / 0.75 / 1.00；`render_match_rate` 0.875 / 0.875 / 1.00；`manual_fix_pages` 8 / 8 / 0；耗时实测 7.09 / 7.23 / 7.19 s（包含导出、渲染与审计，机器相关，不是加速承诺） |
| 创新 15 | 继承链与占位符审计已有，但没有表格/备注原生对象和 PDF 字体替换观测 | 真实 `add_slide(layout)` 继承继续保留；原生 DrawingML 表格按 table/body/fallback 几何放置；原生 notes slide；只读 OOXML 表格/备注审计；PDF 字体与主题声明对比 | `fill_slots.py`；`ooxml_verify._placeholder_audit()`/`_table_audit()`/`_notes_audit()`；`adaptation_audit.py` 的 `placeholder_master`/`tables`/`notes`/`theme_fonts` | 示例：slide→layout 匹配 17/17、layout→master 匹配 17/17、geometry_from_layout=16；`theme_font_audit.warnings_count=0`；示例模板经 `build_example_template.py` 改写为主题精确安装字体；v0.11.17 起主题字体越界 blocking、缺失/替换强制 partial |
| 可靠 10 | PDF 临时不可读已修复；边界模板/缺字体/长标题/预填页未在同一自测中覆盖 | 保留 PDF 存在/可打开/页数可读校验与 `compare_with_retry()`；增加 8 类外部边界回归（各 3 次）与渲染几何审计；字体替换/版式或占位符缺失/几何越界按 blocking 或 partial/unknown 如实降档 | `render_diff.inspect_pdf()`/`wait_for_readable_pdf()`/`compare_with_retry()`；`selftest/run_selftest.py` 的 `boundary_regression`/`pdf_fault_regression` | 包内 selftest 仅作开发自测；外部 8 个新边界：缺版式 failed/无 deck、缺占位符 partial、字体替换 partial、超长标题 fail+geometry blocking、损坏图源 fail、无转换器 partial、转换器失败 fail、14 页多页模板 pass；真实损坏 PDF 仍 `status=fail`、`render_unmeasured` |
| 生态 10 | 新增脚本后需要保持纯文本、文件数与合规；证据分散不便复查 | `references/gap_audit.md` 与包根报告形成固定入口；`README.md`/`SUBMISSION.md`/`SKILL.md` 更新到 v0.11.19，完善图片自动裁剪门禁、Windows 字体注册表解析与 PowerPoint COM 渲染路径；包内仍无二进制 | `compliance_check.py`；`compliance_report.json`；`selftest/selftest_report.json`；`gain_report.json` | 纯文本文件数、总字节、最大文件、zip 哈希以冻结验收记录为准；`compliance_report.json.ok=true`；包内示例不新增 `.pptx`/`.png` |

## 2. 模板适配证据对应表

| 证据项 | 落盘文件/字段 | 是否参与状态判定 |
| --- | --- | --- |
| 模板尺寸、母版、版式数量 | `template_map.json`；`adaptation_evidence.json.summary.template` | 否 |
| 占位符 → 版式 → 母版继承链、几何是否来自版式、重复 idx 告警 | `ooxml_chain.json.placeholder_audit`；`adaptation_evidence.json.summary.placeholder_master` | 是，warning 进入 `audit_failures` 阻断 `all_pass`；缺版式 blocking、缺占位符 degraded→partial |
| 主题三族字体声明、run 字体是否落在主题内、PDF 实际字体与替换观察 | `ooxml_chain.json.theme_font_audit`；`adaptation_evidence.json.summary.theme_fonts`；`font_audit.json`；`render_diff.json.pages[].pdf_fonts` | 是，主题越界 blocking；请求字体缺失/替换强制 partial |
| 逐页偏差（字号、溢出压缩、几何、继承） | `page_deviations.json`；`result.json.pages[].deviation_path`；`adaptation_evidence.json.pages[].page_deviation` | 部分：实测渲染几何/丢词 blocking；overflow_compression 仍为辅助证据 |
| 表格计划匹配、单元格、位置、绑定 | `plan_pages` 的 `table`；`fill_log.json`；`ooxml_chain.json.table_audit`；`adaptation_evidence.json.summary.tables` | 否，仅诊断；表格内容缺失仍由 `content_map` 的原 blocking 规则负责 |
| 备注页文本与页数 | `ooxml_chain.json.notes_audit`；`adaptation_evidence.json.summary.notes` | 否，仅诊断 |
| 图片 sha256、盒子、页面内判定 | `fill_log.json`；`adaptation_evidence.json.summary.images`；`result.json.pages[].image_bindings` | 否，仅诊断 |
| 导出后 PPTX/PDF 页数与视觉核对、逐页文本框/图片 bbox | `render_diff.json`；`render/render_checklist.json`；`geometry_audit`；`adaptation_evidence.json.summary.render_visual` | 是：实测越界/重叠/丢词 blocking；无渲染器/无 PyMuPDF unknown/partial；不证明 PowerPoint 视觉一致 |
| 输出目录卫生 | `result.json.output_hygiene`（只留 `presentation.pptx`、`presentation.pdf`、`result.json`） | 自 v0.11.16 纳入最终 PDF；旧稿/旧 PDF 仍隔离 |

## 3. 基线对照定义与边界

`baseline_compare.py` 对同一模板、同一论文、同一 `page_plan.json` 生成三份真实 deck：`baseline_stock`（默认模板+纯文本框）、`baseline_template`（只套模板的简明实现）、`skill`（本包流水线）。三份都写实际文件到工作目录并保留各自渲染结果，指标来源如下：

- `content_delivery_rate`：`content_map.py` 对计划页的标题/要点/图内容核对结果。
- `layout_mismatch_pages`、`overflow_count`：同一 `batch_check.py` 口径。
- `render_match_rate` / `render_pages_checked`：对三份 deck 的真实导出与 `render_diff.compare()` 结果。
- `manual_fix_pages`：可量化代理值——计划页的六项检查任一失败、内容项缺失，或 PDF 渲染页未匹配，即计为“需要人工修一页”。它不是人工实测，不替代真实用户计时。
- `wall_clock_sec`：构造、审计、内容映射和渲染的墙钟耗时；仅比较同一台机器同一次运行的三组实测，跨机器不可直接横比，也不保证每次复跑数值相同。

## 4. 尚未闭合的差距

1. 只支持“一个模板 + 一篇文本”，不做多模板合并、母版级视觉重设计、动画和图表数据绑定。
2. 备注由论文原文自动生成，保证可讲解且可追溯，不做语义润色；表格只做原生表格与基础斑马纹/表头样式，不替代人工信息图设计。
3. 字体解析依赖本机 fontconfig/FreeType：有精确字体时用真实 advance/bbox，缺字体时显式 partial 并回退 em 模型；不能证明其他机器字形度量完全一致。
4. 视觉核对基于 LibreOffice/PyMuPDF 的文本行与图片可见 bbox、覆盖、图片数和标题断行，能检测越界/重叠/丢词，但不是像素级对齐评分，且明确 `powerpoint_visual_equivalence=not_proven`，不能替代真实 PowerPoint 目视验收。
5. Agent 使用增益为 0/non-agent：本地缺同模型同权限真实双 Agent 臂，脚本基线不计为 Agent 臂；需外部补齐两臂原始输出、日志、耗时与返工页数。
6. 公开同题仓库的分数仅为“仓库自述、未核实”，来源与核验事实见 `references/public_research_notes.md`，本审计不采用其作为平台成绩或预测依据。